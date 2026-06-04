from pathlib import Path
import re
import zipfile

from docx import Document
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from .models import EditSession


PHOTOS_PER_PAGE = 6
ATTACHMENT_ROWS = 3
ATTACHMENT_COLUMNS = 2
PHOTO_WIDTH = Inches(2.75)
PHOTO_HEIGHT = Inches(1.85)
ATTACHMENT_ROW_HEIGHT = Inches(2.85)


def sanitize_filename(value: str, fallback: str = "未命名项目") -> str:
    value = value.strip() or fallback
    return re.sub(r'[\\/:*?"<>|]+', "_", value)


def generate_notice_docx(template_path: Path, session: EditSession, output_path: Path) -> Path:
    doc = Document(str(template_path))
    _fill_header_paragraphs(doc, session)
    _fill_notice_body(doc, session)
    _append_photo_attachment(doc, session)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output_path)
    _remove_document_protection(output_path)
    return output_path


def _fill_header_paragraphs(doc: Document, session: EditSession) -> None:
    for paragraph in doc.paragraphs:
        text = paragraph.text
        if text.startswith("工程名称："):
            _replace_paragraph_with_runs(
                paragraph,
                [
                    ("工程名称：", False),
                    (_field_value(session.project_name, "__________"), True),
                    ("    编号：", False),
                    (_field_value(session.notice_no, "__________"), True),
                ],
            )


def _fill_notice_body(doc: Document, session: EditSession) -> None:
    if not doc.tables:
        return

    cell = doc.tables[0].cell(0, 0)
    paragraphs = cell.paragraphs
    start = _find_first_index(paragraphs, "事由：")
    end = _find_first_index(paragraphs, "现要求你部：")
    if start is None or end is None or start >= end:
        return

    inspection = _format_chinese_date(session.inspection_date)
    deadline = _format_chinese_date(session.deadline_date)
    contractor = session.contractor or "施工项目经理部"

    _replace_paragraph_with_runs(
        paragraphs[1],
        [
            ("致：", False),
            (_field_value(contractor, "____________________"), True),
            ("（施工项目经理部）", False),
        ],
    )
    _replace_paragraph_text(
        paragraphs[start],
        f"事由：{inspection}监理部组织建设单位、施工单位对施工现场安全巡查，及本次发现以下安全隐患：",
        bold=False,
    )

    hazard_lines = [
        f"{index}、{_clean_description(item.description) or item.photo_name}。（图{index}）"
        for index, item in enumerate(session.items, start=1)
    ]
    replacement_lines = hazard_lines or ["1、暂无隐患描述。（图1）"]

    reusable = paragraphs[start + 1 : end]
    for index, paragraph in enumerate(reusable):
        if index < len(replacement_lines):
            _replace_paragraph_text(paragraph, replacement_lines[index], bold=False)
        else:
            _replace_paragraph_text(paragraph, "", bold=False)

    if len(replacement_lines) > len(reusable):
        anchor = reusable[-1] if reusable else paragraphs[start]
        for line in replacement_lines[len(reusable) :]:
            new_para = _insert_paragraph_after(anchor, line)
            anchor = new_para

    for paragraph in paragraphs:
        if "限于" in paragraph.text and "之前落实好各项整改措施" in paragraph.text:
            _replace_paragraph_with_runs(
                paragraph,
                [
                    ("限于", False),
                    (_field_value(deadline, "__________"), True),
                    ("之前落实好各项整改措施并向我单位提出复查申请。", False),
                ],
            )
        elif paragraph.text.startswith("抄送："):
            _replace_paragraph_text(paragraph, f"抄送：{session.copy_to}", bold=False)
        elif paragraph.text.startswith("总/专业监理工程师"):
            _replace_paragraph_with_runs(
                paragraph,
                [
                    ("总/专业监理工程师：", False),
                    (_field_value(session.supervisor, "__________"), True),
                ],
            )
        elif paragraph.text.startswith("日    期："):
            _replace_paragraph_with_runs(
                paragraph,
                [
                    ("日    期：", False),
                    (_field_value(inspection, "__________"), True),
                ],
            )


def _append_photo_attachment(doc: Document, session: EditSession) -> None:
    if not session.items:
        return

    for page_start in range(0, len(session.items), PHOTOS_PER_PAGE):
        doc.add_page_break()
        _add_attachment_title(doc)
        page_items = session.items[page_start : page_start + PHOTOS_PER_PAGE]
        table = doc.add_table(rows=ATTACHMENT_ROWS, cols=ATTACHMENT_COLUMNS)
        table.style = "Table Grid"
        table.autofit = False
        _set_table_width(table, _usable_page_width(doc))
        _set_attachment_row_heights(table)

        for slot in range(PHOTOS_PER_PAGE):
            row = slot // ATTACHMENT_COLUMNS
            col = slot % ATTACHMENT_COLUMNS
            cell = table.cell(row, col)
            cell.width = _usable_page_width(doc) // ATTACHMENT_COLUMNS
            if slot >= len(page_items):
                _clear_cell(cell)
                continue
            global_index = page_start + slot + 1
            _fill_photo_cell(cell, page_items[slot], global_index)


def _add_attachment_title(doc: Document) -> None:
    title = doc.add_paragraph("监理通知单附件")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.runs[0] if title.runs else title.add_run()
    run.font.bold = True
    run.font.size = Pt(16)


def _fill_photo_cell(cell, item, index: int) -> None:
    _clear_cell(cell)
    image_para = cell.paragraphs[0]
    image_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = image_para.add_run()
    try:
        run.add_picture(item.photo_path, width=PHOTO_WIDTH, height=PHOTO_HEIGHT)
    except Exception:
        run.add_text(f"[图片无法读取：{item.photo_name}]")

    caption = cell.add_paragraph(f"图{index}：{_clean_description(item.description)}")
    caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in caption.runs:
        run.font.size = Pt(10)


def _clear_cell(cell) -> None:
    for paragraph in cell.paragraphs:
        for run in paragraph.runs:
            run.text = ""


def _replace_paragraph_text(paragraph, text: str, bold: bool | None = None) -> None:
    _clear_paragraph_numbering(paragraph)
    for run in paragraph.runs:
        run.text = ""
    run = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
    run.text = text
    if bold is not None:
        run.bold = bold


def _replace_paragraph_with_runs(paragraph, parts: list[tuple[str, bool]]) -> None:
    _clear_paragraph_numbering(paragraph)
    for run in paragraph.runs:
        run.text = ""
    for text, underline in parts:
        run = paragraph.add_run(text)
        run.underline = underline


def _field_value(value: str, placeholder: str) -> str:
    return (value or "").strip() or placeholder


def _clear_paragraph_numbering(paragraph) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    num_pr = p_pr.find(qn("w:numPr"))
    if num_pr is not None:
        p_pr.remove(num_pr)


def _clean_description(value: str) -> str:
    return re.sub(r"^\s*\d+\s*[、.．]\s*", "", (value or "").strip())


def _usable_page_width(doc: Document) -> int:
    section = doc.sections[-1]
    return section.page_width - section.left_margin - section.right_margin


def _set_table_width(table, width: int) -> None:
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(width))
    tbl_w.set(qn("w:type"), "dxa")


def _set_attachment_row_heights(table) -> None:
    for row in table.rows:
        row.height = ATTACHMENT_ROW_HEIGHT
        row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY


def _find_first_index(paragraphs, keyword: str) -> int | None:
    for index, paragraph in enumerate(paragraphs):
        if keyword in paragraph.text:
            return index
    return None


def _insert_paragraph_after(paragraph, text: str):
    new_p = OxmlElement("w:p")
    paragraph._p.addnext(new_p)
    new_para = paragraph.__class__(new_p, paragraph._parent)
    new_para.add_run(text)
    return new_para


def _format_chinese_date(value: str) -> str:
    parts = value.replace("/", "-").split("-")
    if len(parts) != 3:
        return value
    year, month, day = parts
    return f"{year}年{int(month)}月{int(day)}日"


def _remove_document_protection(docx_path: Path) -> None:
    with zipfile.ZipFile(docx_path, "a") as archive:
        try:
            settings = archive.read("word/settings.xml").decode("utf-8")
        except KeyError:
            return
        cleaned_settings = re.sub(r"<w:documentProtection\b[^>]*/>", "", settings)
        if cleaned_settings == settings:
            return

    temp_path = docx_path.with_suffix(".tmp.docx")
    with zipfile.ZipFile(docx_path, "r") as source:
        with zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED) as target:
            for item in source.infolist():
                if item.filename == "word/settings.xml":
                    target.writestr(item, cleaned_settings)
                else:
                    target.writestr(item, source.read(item.filename))
    temp_path.replace(docx_path)

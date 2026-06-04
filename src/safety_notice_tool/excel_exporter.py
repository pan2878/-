from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .models import EditSession


HEADERS = [
    "序号",
    "项目名称",
    "通知编号",
    "巡查日期",
    "整改截止日期",
    "图号",
    "隐患描述",
    "照片文件名",
    "照片原始路径",
]


def export_summary(session: EditSession, output_path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "隐患汇总"
    ws.append(HEADERS)

    for index, item in enumerate(session.items, start=1):
        ws.append(
            [
                index,
                session.project_name,
                session.notice_no,
                session.inspection_date,
                session.deadline_date,
                f"图{index}",
                item.description,
                item.photo_name,
                item.photo_path,
            ]
        )

    header_fill = PatternFill("solid", fgColor="D9EAF7")
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    widths = [8, 22, 18, 14, 14, 10, 46, 26, 60]
    for col_index, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col_index)].width = width

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path

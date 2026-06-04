import shutil
import tempfile
import unittest
from pathlib import Path

from docx import Document
from PIL import Image

from src.safety_notice_tool.document_generator import generate_notice_docx
from src.safety_notice_tool.models import EditSession, HazardItem


ROOT = Path(__file__).resolve().parents[1]


class DocumentGeneratorTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = Path(tempfile.mkdtemp(prefix="safety_notice_test_"))

    def tearDown(self):
        shutil.rmtree(self.temp_dir, ignore_errors=True)

    def test_attachment_uses_editable_tables_with_six_fixed_photo_slots_per_page(self):
        photos = []
        for index in range(7):
            path = self.temp_dir / f"photo_{index + 1}.jpg"
            Image.new("RGB", (900, 600), color=(40 + index * 20, 90, 150)).save(path)
            photos.append(path)

        session = EditSession(
            project_name="测试项目",
            notice_no="TZ-001",
            contractor="测试施工单位",
            supervisor="张三",
            inspection_date="2026-06-04",
            deadline_date="2026-06-10",
            output_date="2026-06-04",
            items=[
                HazardItem(str(path), f"第{index + 1}处隐患描述")
                for index, path in enumerate(photos)
            ],
        )

        output_path = self.temp_dir / "notice.docx"
        generate_notice_docx(ROOT / "tongzhidan.docx", session, output_path)

        doc = Document(str(output_path))
        attachment_tables = doc.tables[1:]

        self.assertEqual(2, len(attachment_tables))
        self.assertEqual((3, 2), (len(attachment_tables[0].rows), len(attachment_tables[0].columns)))
        self.assertEqual((3, 2), (len(attachment_tables[1].rows), len(attachment_tables[1].columns)))
        self.assertIn("图1：第1处隐患描述", attachment_tables[0].cell(0, 0).text)
        self.assertIn("图6：第6处隐患描述", attachment_tables[0].cell(2, 1).text)
        self.assertIn("图7：第7处隐患描述", attachment_tables[1].cell(0, 0).text)

        inline_shapes = len(doc.inline_shapes)
        self.assertEqual(7, inline_shapes)

    def test_notice_body_removes_duplicate_user_numbering_and_compacts_supervisor_line(self):
        photo = self.temp_dir / "photo.jpg"
        Image.new("RGB", (900, 600), color=(80, 90, 150)).save(photo)
        session = EditSession(
            project_name="测试项目",
            notice_no="TZ-002",
            contractor="测试施工单位",
            supervisor="潘 sad 是",
            inspection_date="2026-06-04",
            deadline_date="2026-06-10",
            output_date="2026-06-04",
            items=[
                HazardItem(str(photo), "1、水电费发给对方"),
                HazardItem(str(photo), "2、啊是哒是哒舒肤佳"),
            ],
        )

        output_path = self.temp_dir / "notice_compact.docx"
        generate_notice_docx(ROOT / "tongzhidan.docx", session, output_path)

        doc = Document(str(output_path))
        body_text = "\n".join(paragraph.text for paragraph in doc.tables[0].cell(0, 0).paragraphs)
        self.assertIn("1、水电费发给对方。（图1）", body_text)
        self.assertIn("2、啊是哒是哒舒肤佳。（图2）", body_text)
        self.assertNotIn("1、1、", body_text)
        self.assertNotIn("2、2、", body_text)
        self.assertIn("总/专业监理工程师：潘 sad 是", body_text)


if __name__ == "__main__":
    unittest.main()

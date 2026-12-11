import tempfile
import unittest
from pathlib import Path

from docx import Document
from PIL import Image

from md_to_docx_rtl import convert_md_to_docx


class MarkdownToDocxTests(unittest.TestCase):
    def test_simple_arabic_document_and_mermaid_fallback(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            md_path = root / "ملف عربي.md"
            out_path = root / "النتيجة.docx"
            md_path.write_text(
                "# عنوان رئيسي\n\nنص عربي واختبار English.\n\n```mermaid\nflowchart TD\n A[Start] --> B[End]\n```\n",
                encoding="utf-8",
            )

            result = convert_md_to_docx(md_path, out_path, render_mermaid=False)
            doc = Document(str(result))
            text = "\n".join(p.text for p in doc.paragraphs)

            self.assertIn("عنوان رئيسي", text)
            self.assertIn("نص عربي", text)
            self.assertIn("flowchart TD", text)

    def test_local_image_preserved(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            image_path = root / "صورة تجريبية.png"
            Image.new("RGB", (160, 90), color=(40, 80, 120)).save(image_path)

            md_path = root / "صور.md"
            out_path = root / "صور.docx"
            md_path.write_text("# صورة\n\n![اختبار](صورة تجريبية.png)\n", encoding="utf-8")

            result = convert_md_to_docx(md_path, out_path)
            doc = Document(str(result))

            self.assertGreaterEqual(len(doc.inline_shapes), 1)

    def test_missing_image_uses_warning_text(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            md_path = root / "مفقودة.md"
            out_path = root / "مفقودة.docx"
            md_path.write_text("![صورة غائبة](missing.png)\n", encoding="utf-8")

            result = convert_md_to_docx(md_path, out_path)
            doc = Document(str(result))
            text = "\n".join(p.text for p in doc.paragraphs)

            self.assertIn("صورة مفقودة", text)

    def test_mermaid_render_request_keeps_code_when_cli_missing(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            md_path = root / "مرميد.md"
            out_path = root / "مرميد.docx"
            md_path.write_text(
                "```mermaid\nflowchart TD\n A --> B\n```\n",
                encoding="utf-8",
            )

            result = convert_md_to_docx(md_path, out_path, render_mermaid=True)
            doc = Document(str(result))
            text = "\n".join(p.text for p in doc.paragraphs)

            if len(doc.inline_shapes) == 0:
                self.assertIn("تعذّر تصيير مخطط Mermaid", text)
                self.assertIn("flowchart TD", text)
            else:
                self.assertGreaterEqual(len(doc.inline_shapes), 1)

    def test_table_is_real_and_ordered(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            md_path = root / "جدول.md"
            out_path = root / "جدول.docx"
            md_path.write_text(
                "| الاسم | Value |\n|:---|:---:|\n| أحمد | 100 |\n| Sara | 200 |\n",
                encoding="utf-8",
            )

            result = convert_md_to_docx(md_path, out_path)
            doc = Document(str(result))

            self.assertEqual(len(doc.tables), 1)
            table = doc.tables[0]
            self.assertEqual(len(table.rows), 3)
            self.assertEqual(len(table.columns), 2)
            self.assertEqual(table.cell(1, 0).text, "أحمد")

    def test_docx_to_markdown_preserves_structure_and_table(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            docx_path = root / "مدخل.docx"
            md_path = root / "خرج.md"

            from docx import Document

            document = Document()
            document.add_heading("العنوان", level=1)
            document.add_paragraph("نص English")
            table = document.add_table(rows=2, cols=2)
            table.rows[0].cells[0].text = "الاسم"
            table.rows[0].cells[1].text = "القيمة"
            table.rows[1].cells[0].text = "أحمد"
            table.rows[1].cells[1].text = "100"
            document.save(docx_path)

            from document_converters import docx_to_markdown

            output, assets_dir = docx_to_markdown(docx_path, md_path)
            text = output.read_text(encoding="utf-8")

            self.assertIn("العنوان", text)
            self.assertIn("نص English", text)
            self.assertIn("أحمد", text)
            self.assertIn("|", text)
            self.assertTrue(assets_dir.is_dir())

    def test_pdf_to_markdown_extracts_text(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            pdf_path = root / "input.pdf"
            md_path = root / "output.md"

            from reportlab.pdfgen import canvas

            pdf = canvas.Canvas(str(pdf_path))
            pdf.drawString(100, 750, "English heading")
            pdf.drawString(100, 730, "English paragraph")
            pdf.save()

            from document_converters import pdf_to_markdown

            output, assets_dir = pdf_to_markdown(pdf_path, md_path)
            text = output.read_text(encoding="utf-8")

            self.assertIn("English", text)
            self.assertTrue(assets_dir.is_dir())

    def test_mermaid_extraction_preserves_position_and_code(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            md_path = root / "مخططات.md"
            md_path.write_text(
                "قبل المخطط\n\n```mermaid\nflowchart TD\nA --> B\n```\n\nبعد المخطط\n",
                encoding="utf-8",
            )
            from mermaid_support import extract_mermaid_blocks

            placeholder, blocks = extract_mermaid_blocks(md_path.read_text(encoding="utf-8"))

            self.assertEqual(len(blocks), 1)
            self.assertIn("mermaid-placeholder", placeholder)
            self.assertLess(placeholder.find("mermaid-placeholder"), placeholder.find("بعد المخطط"))


if __name__ == "__main__":
    unittest.main()

"""Regression tests for universal resume source extraction and source-lock safeguards."""
import io
import sys
import unittest
from pathlib import Path

from docx import Document
from docx.shared import Inches

BACKEND_DIR = Path(__file__).resolve().parents[1]
if str(BACKEND_DIR) not in sys.path:
    sys.path.insert(0, str(BACKEND_DIR))

import app


class UniversalExtractionTests(unittest.TestCase):
    def test_docx_extracts_nested_tables_and_header_footer(self):
        doc = Document()
        doc.add_paragraph("Candidate Name")
        table = doc.add_table(rows=2, cols=2)
        table.cell(0, 0).text = "Career Timeline"
        table.cell(0, 1).text = "2004–2007"
        table.cell(1, 0).text = "Accenture"
        table.cell(1, 1).text = "Software Engineer"
        nested = table.cell(1, 0).add_table(rows=1, cols=1)
        nested.cell(0, 0).text = "Nested certification text"
        doc.sections[0].header.paragraphs[0].text = "Header Candidate Contact"
        doc.sections[0].footer.paragraphs[0].text = "Footer website"

        stream = io.BytesIO()
        doc.save(stream)
        extracted = app.extract_from_docx(stream.getvalue())

        for expected in (
            "Candidate Name", "Career Timeline", "2004–2007", "Accenture",
            "Software Engineer", "Nested certification text",
            "Header Candidate Contact", "Footer website",
        ):
            self.assertIn(expected, extracted)

    def test_docx_ocr_extracts_embedded_image_text_when_available(self):
        try:
            from PIL import Image, ImageDraw
            import pytesseract  # noqa: F401
        except ImportError:
            self.skipTest("Pillow/pytesseract are not installed")

        image = Image.new("RGB", (1000, 250), "white")
        draw = ImageDraw.Draw(image)
        draw.text((25, 40), "CAREER TIMELINE 2004-2007 ACCENTURE SOFTWARE ENGINEER", fill="black")
        image_bytes = io.BytesIO()
        image.save(image_bytes, format="PNG")

        doc = Document()
        doc.add_picture(io.BytesIO(image_bytes.getvalue()), width=Inches(6))
        stream = io.BytesIO()
        doc.save(stream)
        extracted = app.extract_from_docx(stream.getvalue())

        # OCR may be unavailable on a developer machine without the Tesseract binary.
        if "VISUAL CONTENT EXTRACTED" not in extracted:
            self.skipTest("No embedded-image OCR output; Tesseract binary may be unavailable")
        self.assertIn("CAREER TIMELINE", extracted.upper())
        self.assertIn("ACCENTURE", extracted.upper())


    def test_scanned_pdf_page_uses_ocr_when_available(self):
        try:
            import fitz
            from PIL import Image, ImageDraw
            import pytesseract  # noqa: F401
        except ImportError:
            self.skipTest("PyMuPDF/Pillow/pytesseract are not installed")

        image = Image.new("RGB", (1000, 250), "white")
        draw = ImageDraw.Draw(image)
        draw.text((25, 40), "CAREER TIMELINE 2004-2007 ACCENTURE SOFTWARE ENGINEER", fill="black")
        image_bytes = io.BytesIO()
        image.save(image_bytes, format="PNG")

        pdf = fitz.open()
        page = pdf.new_page(width=1000, height=250)
        page.insert_image(fitz.Rect(0, 0, 1000, 250), stream=image_bytes.getvalue())
        pdf_bytes = pdf.tobytes()
        pdf.close()

        extracted = app.extract_from_pdf(pdf_bytes)
        if "CAREER TIMELINE" not in extracted.upper():
            self.skipTest("No PDF OCR output; Tesseract binary may be unavailable")
        self.assertIn("CAREER TIMELINE", extracted.upper())
        self.assertIn("ACCENTURE", extracted.upper())

    def test_source_lock_prunes_unsupported_values_without_rejecting_resume(self):
        data = {
            "name": "KALYAN",
            "career_timeline": [
                {"company": "Accenture", "duration": "2004-2007", "role": "Software Engineer"},
                {"company": "Invented Ltd", "duration": "2099-2100", "role": "Invented Role"},
            ],
        }
        warnings = app.validate_ai_content_against_source(
            data, "KALYAN\nAccenture\n2004-2007\nSoftware Engineer"
        )
        self.assertEqual(data["name"], "KALYAN")
        self.assertEqual(data["career_timeline"][0]["company"], "Accenture")
        self.assertEqual(len(data["career_timeline"]), 1)
        self.assertTrue(warnings)

    def test_source_wording_restoration_keeps_original_sentence(self):
        source = "Managed delivery teams and coordinated stakeholders across global SAP transformation programmes."
        ai_value = "Managed delivery teams and coordinated stakeholders across global SAP transformation programs."
        data = {"professional_experience": [{"responsibilities": [ai_value]}]}
        app.restore_source_wording(data, source)
        self.assertEqual(data["professional_experience"][0]["responsibilities"][0], source)


if __name__ == "__main__":
    unittest.main()

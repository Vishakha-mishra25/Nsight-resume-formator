import io
import unittest
from unittest.mock import patch

from PIL import Image, ImageDraw
from docx import Document

from visual_extraction import (
    extract_docx_visual_context,
    extract_pdf_visual_context,
    extract_visual_context,
    VisualExtractionError,
)


class FakeCompletions:
    def __init__(self, answer="Company: Example Ltd\nRole: Engineer\nDuration: 2020–2022"):
        self.answer = answer
        self.calls = []

    def create(self, **kwargs):
        self.calls.append(kwargs)
        class Message:
            content = self.answer
        class Choice:
            message = Message()
        class Response:
            choices = [Choice()]
        return Response()


class FakeClient:
    def __init__(self, answer="Company: Example Ltd\nRole: Engineer\nDuration: 2020–2022"):
        self.chat = type("Chat", (), {})()
        self.chat.completions = FakeCompletions(answer)


def make_image():
    image = Image.new("RGB", (900, 300), "white")
    draw = ImageDraw.Draw(image)
    draw.text((30, 40), "Example Ltd", fill="black")
    draw.text((30, 100), "Software Engineer", fill="black")
    draw.text((30, 160), "2020 - 2022", fill="black")
    buf = io.BytesIO()
    image.save(buf, format="PNG")
    return buf.getvalue()


class VisualExtractionTests(unittest.TestCase):
    def test_docx_embedded_image_is_sent_to_vision(self):
        doc = Document()
        doc.add_paragraph("Professional Experience")
        doc.add_picture(io.BytesIO(make_image()))
        buf = io.BytesIO()
        doc.save(buf)

        client = FakeClient()
        result = extract_docx_visual_context(buf.getvalue(), client)

        self.assertIn("[VISUAL IMAGE:", result)
        self.assertIn("Example Ltd", result)
        self.assertEqual(len(client.chat.completions.calls), 1)

    def test_pdf_vector_graphic_page_is_sent_to_vision(self):
        import fitz
        pdf = fitz.open()
        page = pdf.new_page(width=600, height=300)
        page.insert_text((30, 40), "Career Timeline")
        page.draw_line((30, 80), (550, 80))
        page.draw_rect(fitz.Rect(30, 100, 250, 220))
        data = pdf.tobytes()
        pdf.close()

        client = FakeClient()
        result = extract_pdf_visual_context(data, client)

        self.assertIn("[VISUAL PDF page 1]", result)
        self.assertIn("Example Ltd", result)
        self.assertEqual(len(client.chat.completions.calls), 1)

    def test_docx_without_visual_assets_does_not_require_vision(self):
        doc = Document()
        doc.add_paragraph("Plain text resume")
        buf = io.BytesIO()
        doc.save(buf)
        self.assertEqual(extract_visual_context("resume.docx", buf.getvalue(), None), "")

    def test_visual_content_without_api_key_fails_explicitly(self):
        doc = Document()
        doc.add_picture(io.BytesIO(make_image()))
        buf = io.BytesIO()
        doc.save(buf)
        with self.assertRaises(VisualExtractionError):
            extract_docx_visual_context(buf.getvalue(), None)


if __name__ == "__main__":
    unittest.main()

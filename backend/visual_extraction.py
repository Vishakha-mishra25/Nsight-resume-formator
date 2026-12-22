"""Visual extraction for resume graphics without requiring OS-level OCR binaries.

Uses the application's configured OpenAI vision model to transcribe embedded images and
visual PDF pages. The result is appended as source evidence; the existing source-lock and
DOCX integrity checks remain in force.
"""
from __future__ import annotations

import base64
import hashlib
import io
import os
import re
import zipfile
from typing import Iterable


class VisualExtractionError(RuntimeError):
    """Raised when a resume contains visual content that could not be inspected safely."""


def _image_data_url(data: bytes, mime: str) -> str:
    return f"data:{mime};base64,{base64.b64encode(data).decode('ascii')}"


def _transcribe_image(client, image_bytes: bytes, mime: str, label: str) -> str:
    if client is None:
        raise VisualExtractionError(
            f"{label} contains visual content, but OPENAI_API_KEY is not configured for visual extraction."
        )
    model = os.getenv("NSIGHT_VISION_MODEL", "gpt-4o-mini")
    prompt = (
        "Transcribe all readable text in this resume image/page as faithfully as possible. "
        "Do not rewrite, correct, summarize, or invent text. Preserve punctuation, dates, "
        "company names, job titles, technologies, and bullet wording. Preserve visual structure "
        "using explicit row/column labels. For career timelines, experience charts, or graphical "
        "employment histories, create one separate record per visible employer/role segment and "
        "keep each company, designation, date range, and technology together only when their "
        "spatial alignment clearly establishes that relationship. If alignment is uncertain, "
        "write [RELATIONSHIP UNCLEAR] and list the visible text separately instead of guessing. "
        "Include text in logos, callouts, legends, labels, and sidebars when readable. "
        "Do not infer missing words."
    )
    try:
        response = client.chat.completions.create(
            model=model,
            messages=[{
                "role": "user",
                "content": [
                    {"type": "text", "text": f"Source visual: {label}\n{prompt}"},
                    {"type": "image_url", "image_url": {"url": _image_data_url(image_bytes, mime), "detail": "high"}},
                ],
            }],
            max_completion_tokens=5000,
        )
        text = (response.choices[0].message.content or "").strip()
        if not text:
            raise VisualExtractionError(f"Visual extraction returned no text for {label}.")
        return text
    except VisualExtractionError:
        raise
    except Exception as exc:
        raise VisualExtractionError(f"Could not inspect {label} with the configured vision model: {exc}") from exc


def _docx_visual_assets(file_bytes: bytes):
    """Return embedded images and chart/SmartArt XML text from a DOCX package."""
    images = []
    xml_text = []
    with zipfile.ZipFile(io.BytesIO(file_bytes)) as archive:
        names = archive.namelist()
        for name in names:
            lower = name.lower()
            if lower.startswith("word/media/") and not lower.endswith("/"):
                data = archive.read(name)
                ext = lower.rsplit(".", 1)[-1] if "." in lower else ""
                if ext in {"png", "jpg", "jpeg", "gif", "bmp", "tif", "tiff", "webp"}:
                    images.append((name, data, "image/jpeg"))
                elif ext in {"svg"}:
                    # SVG text nodes are also collected from diagram/chart XML below when present.
                    # Do not silently claim that unsupported vector artwork was OCR'd.
                    xml_text.append(f"[SVG ASSET: {name} - vector image not rasterized]")
                else:
                    raise VisualExtractionError(
                        f"Unsupported embedded visual format '{ext or 'unknown'}' in {name}. "
                        "Export the resume as PDF so the visual page can be inspected."
                    )
            elif lower.startswith(("word/charts/", "word/diagrams/")) and lower.endswith(".xml"):
                try:
                    from lxml import etree
                    root = etree.fromstring(archive.read(name))
                    parts = root.xpath(".//*[local-name()='t']/text()")
                    parts = [re.sub(r"\s+", " ", str(x)).strip() for x in parts if str(x).strip()]
                    if parts:
                        xml_text.append(f"[{name}]\n" + "\n".join(parts))
                except Exception:
                    continue
    return images, xml_text


def extract_docx_visual_context(file_bytes: bytes, client) -> str:
    images, xml_text = _docx_visual_assets(file_bytes)
    sections = list(xml_text)
    seen = set()
    max_images = int(os.getenv("NSIGHT_MAX_VISUAL_IMAGES", "30"))
    for name, data, mime in images[:max_images]:
        digest = hashlib.sha256(data).hexdigest()
        if digest in seen:
            continue
        seen.add(digest)
        sections.append(f"[VISUAL IMAGE: {name}]\n" + _transcribe_image(client, data, mime, name))
    if len(images) > max_images:
        raise VisualExtractionError(
            f"The DOCX contains {len(images)} embedded images; the configured visual-image limit is "
            f"{max_images}. Increase NSIGHT_MAX_VISUAL_IMAGES rather than silently skipping images."
        )
    return "\n\n".join(sections)


def extract_pdf_visual_context(file_bytes: bytes, client) -> str:
    try:
        import fitz
        from PIL import Image
    except Exception as exc:
        raise VisualExtractionError(f"PDF visual inspection dependencies are unavailable: {exc}") from exc

    sections = []
    with fitz.open(stream=file_bytes, filetype="pdf") as pdf:
        max_pages = int(os.getenv("NSIGHT_MAX_VISUAL_PAGES", "30"))
        visual_pages = []
        for index, page in enumerate(pdf):
            # Embedded images and vector drawings commonly hold timelines, charts and infographic layouts.
            if page.get_images(full=True) or page.get_drawings():
                visual_pages.append((index, page))
        if len(visual_pages) > max_pages:
            raise VisualExtractionError(
                f"The PDF has {len(visual_pages)} visually complex pages; the configured limit is "
                f"{max_pages}. Increase NSIGHT_MAX_VISUAL_PAGES rather than silently skipping pages."
            )
        for index, page in visual_pages:
            pix = page.get_pixmap(matrix=fitz.Matrix(1.6, 1.6), alpha=False)
            image = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            image.thumbnail((2200, 2200))
            buf = io.BytesIO()
            image.save(buf, format="JPEG", quality=88, optimize=True)
            label = f"PDF page {index + 1}"
            sections.append(f"[VISUAL {label}]\n" + _transcribe_image(client, buf.getvalue(), "image/jpeg", label))
    return "\n\n".join(sections)


def extract_visual_context(filename: str, file_bytes: bytes, client) -> str:
    lower = filename.lower()
    if lower.endswith(".docx"):
        return extract_docx_visual_context(file_bytes, client)
    if lower.endswith(".pdf"):
        return extract_pdf_visual_context(file_bytes, client)
    return ""

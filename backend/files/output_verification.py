"""
output_verification.py - checks that the PDF produced from the final DOCX really matches it.

    verify_pdf_matches_docx(docx_bytes, pdf_bytes) -> {"errors": [...], "warnings": [...], "pages": n}

Errors  : words of the DOCX body missing in the PDF (cut-off / lost content), unexpected blank pages,
          Nsight header logo not rendered on page 1.
Warnings: header text not found on every page.
"""
import io
import re
from collections import Counter


def _tokens(text):
    return Counter(t.lower() for t in re.findall(r"[A-Za-z0-9]+", text or ""))


def docx_body_text(docx_bytes):
    from docx import Document
    doc = Document(io.BytesIO(docx_bytes))
    parts = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            seen = set()
            for cell in row.cells:
                if cell._tc in seen:
                    continue
                seen.add(cell._tc)
                parts.append(cell.text)
    return "\n".join(parts)


def _header_info(docx_bytes):
    from docx import Document
    from docx.oxml.ns import qn
    doc = Document(io.BytesIO(docx_bytes))
    hdr = doc.sections[0].header
    has_drawing = any(el.tag in (qn("w:drawing"), qn("w:pict")) for el in hdr._element.iter())
    text = " ".join(p.text for p in hdr.paragraphs)
    return has_drawing, text


def verify_pdf_matches_docx(docx_bytes, pdf_bytes):
    import fitz
    errors, warnings = [], []
    pdf = fitz.open(stream=pdf_bytes, filetype="pdf")
    pages = [pg.get_text("text") or "" for pg in pdf]
    n_pages = len(pages)

    # 1. content: every word of the DOCX body must be in the PDF (header/footer words are extra in the PDF only)
    missing = _tokens(docx_body_text(docx_bytes)) - _tokens(" ".join(pages))
    if missing:
        sample = ", ".join(list(missing)[:10])
        errors.append("DOCX content missing from the PDF (cut off or lost): %s" % sample)

    # 2. blank pages
    if n_pages > 1:
        for i, t in enumerate(pages, 1):
            body_words = len(re.findall(r"[A-Za-z0-9]+", t))
            if body_words < 8:
                errors.append("Page %d of the PDF is (almost) blank." % i)

    # 3. header logo and header text
    has_drawing, header_text = _header_info(docx_bytes)
    if has_drawing and n_pages and not pdf[0].get_images():
        errors.append("The Nsight header logo is not rendered on page 1 of the PDF.")
    first_word = next(iter(re.findall(r"[A-Za-z]{3,}", header_text)), None)
    if first_word:
        for i, t in enumerate(pages, 1):
            if first_word.lower() not in t.lower():
                warnings.append("Header text not found on PDF page %d." % i)
    pdf.close()
    return {"errors": errors, "warnings": warnings, "pages": n_pages}


# ───────────────────────── template + section audits ─────────────────────────

APPROVED_HEADINGS = {"professional summary", "technical skills", "certification", "certifications",
                     "professional certifications", "professional experience", "education"}
FORBIDDEN_HEADINGS = {"key points", "notable accomplishments", "accomplishments", "achievements",
                      "career timeline", "professional highlights", "highlights", "key skills", "projects",
                      "key achievements", "career path"}


def audit_sections(docx_bytes):
    """Errors for any unapproved heading in the DOCX body; warnings for the same text in two sections."""
    from docx import Document
    doc = Document(io.BytesIO(docx_bytes))
    errors, warnings, seen_in = [], [], {}
    section = None
    for p in doc.paragraphs:
        t = (p.text or "").strip()
        if not t:
            continue
        h = re.sub(r"[:\s]+$", "", t).lower()
        runs = [r for r in p.runs if r.text.strip()]
        is_bold = bool(runs) and all(r.bold for r in runs)
        if h in FORBIDDEN_HEADINGS and is_bold and len(t) < 40:
            errors.append("Unapproved section heading in the document: %r" % t)
        if h in APPROVED_HEADINGS and is_bold:
            section = h
            continue
        if len(t) > 25 and section:
            seen_in.setdefault(t, set()).add(section)
    for t, secs in seen_in.items():
        if len(secs) > 1:
            # may be a genuine repetition in the candidate's own resume, so this is a warning, not an error
            warnings.append("The same text appears in more than one section (%s): %.60s" % (", ".join(sorted(secs)), t))
    return {"errors": errors, "warnings": warnings}


def verify_template_preserved(template_path, docx_bytes):
    """The output must carry the official template's header text, footer, page size and margins unchanged.
    (A practice logo may be added to the header; header TEXT and the footer must be identical.)"""
    from docx import Document
    errors = []
    t = Document(template_path)
    o = Document(io.BytesIO(docx_bytes))
    ts, os_ = t.sections[0], o.sections[0]
    for attr in ("page_width", "page_height", "left_margin", "right_margin", "top_margin", "bottom_margin",
                 "header_distance", "footer_distance"):
        if getattr(ts, attr) != getattr(os_, attr):
            errors.append("Page setup differs from the template: %s" % attr)
    def part_text(sec, kind):
        part = getattr(sec, kind)
        return re.sub(r"\s+", " ", " ".join(p.text for p in part.paragraphs) + " " + " ".join(
            c.text for tb in part.tables for r in tb.rows for c in r.cells)).strip()
    for kind in ("header", "footer"):
        if part_text(ts, kind) != part_text(os_, kind):
            errors.append("The %s text differs from the official template." % kind)
    if len(t.sections) != len(o.sections):
        errors.append("Number of sections differs from the template.")
    return errors

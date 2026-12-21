"""
source_content.py - source-preserving resume pipeline for the Nsight Resume Formatter.

    Original resume
        -> extract_source_items()   exact text, order, location, bullet/bold flags  (NO AI, NO rewriting)
        -> map_resume()             deterministic rules assign every source item to an Nsight section
        -> validate_integrity()     independent exact-text check of the mapped data against the source items
        -> app.generate_nsight_docx()

Rules this module follows
  * Text is never paraphrased, corrected, summarised, merged or invented. Every string that ends up in the
    returned `data` is the original item text, or an exact fragment of it (e.g. the part after "Client:").
  * Anything that cannot be placed confidently stays in `review_items` (never silently dropped).
  * Only formatting characters are removed from the source: a leading bullet glyph and surrounding whitespace.
"""
import io
import re
import zipfile
import html as _html
from collections import Counter

# ════════════════════════════════════════════════════
# Constants
# ════════════════════════════════════════════════════

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"


def _q(tag):
    return "{%s}%s" % (W_NS, tag)


_FALLBACK = "{%s}Fallback" % MC_NS

BULLET_RE = re.compile(
    "^\\s*(?:[\u2022\u25CF\u25AA\u25A0\u25E6\u25CB\u2023\u2043\u00B7\u27A2\u27A4\u2794\u2713\u2714"
    "\uf0b7\uf0a7\uf0d8\uf076\uf0fc\uf0a8*]|[-\u2013\u2014](?=\\s))\\s*")
BULLET_ONLY_RE = re.compile("^\\s*[\u2022\u25CF\u25AA\u25A0\u25E6\u25CB\u2023\u00B7\uf0b7\uf0a7\uf0d8\uf076\uf0fc*]\\s*$")

EMAIL_RE = re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+")
PHONE_RE = re.compile(r"\+?\d[\d\s().-]{7,}\d")

_MON = r"(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?,?\s*'?\d{2,4}"
_DTOK = r"(?:%s|\d{1,2}\s*[/.-]\s*\d{2,4}|(?:19|20)\d{2})" % _MON
DATE_RANGE_RE = re.compile(
    r"%s\s*(?:-|\u2013|\u2014|to|till|until)\s*(?:%s|present|current|till\s*date|till\s*now|to\s*date|date|now|ongoing)"
    % (_DTOK, _DTOK), re.I)

ROLE_WORDS = {
    "engineer", "developer", "consultant", "manager", "analyst", "architect", "lead", "specialist",
    "administrator", "admin", "director", "associate", "tester", "designer", "programmer", "officer",
    "executive", "intern", "head", "sme", "scientist", "coordinator", "supervisor", "technician",
    "trainee", "president", "owner", "advisor", "adviser", "strategist", "evangelist", "expert",
}

# heading aliases (compared after norm_heading)
SUMMARY_H = {"professional summary", "summary", "profile", "professional profile", "career summary",
             "executive summary", "summary of qualifications", "profile summary", "career objective",
             "objective", "about me", "summary of experience", "professional overview", "overview"}
SKILLS_H = {"technical skills", "technical skill", "skills", "technical skill set", "core competencies",
            "technical expertise", "technical proficiency", "skill set", "tools and technologies",
            "areas of expertise", "technical summary", "key skills", "key skill", "technical competencies",
            "it skills", "skills summary"}
CERT_H = {"certification", "certifications", "certificates", "professional certifications",
          "licenses and certifications", "certifications and trainings", "certifications and training",
          "certification and trainings"}
EXP_H = {"professional experience", "work experience", "experience", "employment history", "work history",
         "employment", "career history", "professional background", "project experience", "projects",
         "project details", "employment details", "work experience details", "relevant experience"}
EDU_H = {"education", "educational qualification", "educational qualifications", "academic qualification",
         "academic qualifications", "academics", "education and training", "academic background",
         "educational details", "education details", "qualification", "qualifications"}
EXTRA_KEY_POINTS_H = {"key points", "key highlights", "highlights", "professional highlights"}
EXTRA_ACCOMPL_H = {"accomplishments", "notable accomplishments", "achievements", "key achievements",
                   "awards and achievements", "awards", "awards and recognition"}
EXTRA_TIMELINE_H = {"career timeline", "career path", "career progression", "employment timeline"}
OTHER_KNOWN_H = {"languages", "language", "personal details", "personal information", "personal profile",
                 "declaration", "references", "hobbies", "interests", "publications", "trainings", "training",
                 "courses", "additional information", "extra curricular activities", "volunteer experience",
                 "links", "linkedin", "strengths", "personal skills", "soft skills"}
KEY_SKILLS_LABELS = {"key skills", "key skill"}

INLINE_OK = SUMMARY_H | CERT_H          # "Summary: text" on one line -> heading + remainder

# Labels inside experience blocks
EXP_LABELS = {
    "company": {"company", "company name", "employer", "employer name", "organization", "organisation",
                "organization name", "organisation name"},
    "client": {"client", "client name", "customer"},
    "project": {"project", "project name", "project title"},
    "role": {"role", "designation", "position", "job title", "title"},
    "duration": {"duration", "period", "tenure", "dates", "working period", "employment period"},
    "location": {"location", "place", "work location"},
    "technologies": {"environment", "technologies", "technology", "tools", "tools and technologies",
                     "technology stack", "tech stack", "platform", "platforms", "technologies used",
                     "tools used", "skills used"},
    "about_client": {"about client", "about the client", "client description", "client profile",
                     "about client company"},
    "resp": {"responsibilities", "roles and responsibilities", "role and responsibilities",
             "key responsibilities", "job responsibilities", "roles responsibilities",
             "responsibilities and achievements", "duties"},
    "extra": {"project description", "description", "project summary", "project details", "summary",
              "job description"},
}
LABEL_LOOKUP = {lab: fld for fld, labs in EXP_LABELS.items() for lab in labs}
HEADER_FIELDS = {"company", "client", "project", "role", "duration", "location"}

# words that are allowed to remain when a source item is split into labelled fields
LABEL_TOKENS = set()
for _labs in EXP_LABELS.values():
    for _lab in _labs:
        LABEL_TOKENS.update(_lab.split())
LABEL_TOKENS.update({"and", "name", "email", "e", "mail", "phone", "mobile", "contact", "tel", "cell", "ph",
                     "address", "location", "candidate", "full"})

LABEL_RE = re.compile(r"^\s*([A-Za-z][A-Za-z &/]{1,40}?)\s*:\s*(.*)$", re.S)

# Which mapped sections are printed in the final DOCX
# STRICT ALLOWLIST: the only sections that can ever be printed (Key Skills is printed inside Technical Skills).
RENDERED_SECTIONS = {"name", "title", "summary", "technical_skills", "key_skills", "certification",
                     "experience", "education"}
APPROVED_DATA_KEYS = ("name", "title", "email", "phone", "location", "summary", "technical_skills", "key_skills",
                      "certifications", "education", "professional_experience", "region", "practice")
PLACE_IN_SUMMARY_KINDS = {"key_points", "accomplishments"}   # source sections with no template heading
TIMELINE_KIND = "career_timeline"


def annotate_src_kind(items):
    """it['src_kind'] = kind of the nearest heading above the item (summary, key_points, ...), in source order."""
    cur = None
    for it in sorted(items, key=lambda x: x["order"]):
        if it.get("_ks") or it["kind"] in ("header", "footer"):
            it["src_kind"] = None
            continue
        kind, _rem = _detect_heading(it, cur)
        if kind:
            cur = kind
            it["src_kind"] = None
        else:
            it["src_kind"] = cur
    return items


def extras_blocked(items):
    """
    Ids of items under Key Points / Accomplishments / Career Timeline headings that must NOT be printed because
    their text is already printed elsewhere (or earlier in another unapproved section). Prevents the same bullet
    appearing twice; genuine repetitions inside the approved sections are untouched.
    """
    ordered = sorted(items, key=lambda x: x["order"])
    base = Counter(canon(i["text"]) for i in ordered
                   if i.get("src_kind") not in PLACE_IN_SUMMARY_KINDS | {TIMELINE_KIND}
                   and i["kind"] not in ("header", "footer") and not _detect_heading(i, None)[0])
    seen, blocked = set(), {}
    for i in ordered:
        if i.get("src_kind") in PLACE_IN_SUMMARY_KINDS:
            c = canon(i["text"])
            if base[c] > 0:
                blocked[i["id"]] = "Identical text is already printed in another section"
            elif c in seen:
                blocked[i["id"]] = "Identical text already printed once from an unapproved section"
            seen.add(c)
    return blocked


class ExtractionIncomplete(Exception):
    """Raised when the source text cannot be extracted completely. Processing must stop."""


# ════════════════════════════════════════════════════
# Small helpers
# ════════════════════════════════════════════════════

def canon(s):
    """Whitespace-normalised text used for exact comparison (formatting whitespace is the only difference ignored)."""
    return re.sub(r"\s+", " ", s or "").strip()


def norm_heading(s):
    s = (s or "").lower().replace("&", " and ")
    s = re.sub(r"[^a-z0-9 ]+", " ", s)
    return " ".join(s.split())


def _alnum_count(s):
    return sum(1 for c in s if c.isalnum())


def _words(s):
    return len((s or "").split())


def _strip_bullet(text):
    m = BULLET_RE.match(text)
    if m:
        return text[m.end():], True
    return text, False


def _item(text, location, kind="paragraph", bold=False, style="", is_bullet=False, table_pos=None, tpositions=None):
    return {"id": None, "text": text, "order": None, "heading": None, "location": location, "kind": kind,
            "bold": bold, "style": style, "is_bullet": is_bullet, "table_pos": table_pos,
            "section": None, "review_reason": None, "_tpos": tpositions or []}


# ════════════════════════════════════════════════════
# 1. EXTRACTION
# ════════════════════════════════════════════════════

def _collect_text(el, out):
    for ch in el:
        tag = ch.tag
        if tag == _q("t"):
            out.append(ch.text or "")
        elif tag == _q("tab"):
            out.append("\t")
        elif tag in (_q("br"), _q("cr")):
            if ch.get(_q("type")) != "page":
                out.append("\n")
        elif tag == _q("noBreakHyphen"):
            out.append("-")
        elif tag in (_q("txbxContent"), _FALLBACK, _q("del"), _q("instrText"), _q("delText"), _q("pPr"),
                     _q("rPr"), _q("p")):
            continue
        else:
            _collect_text(ch, out)


def _paragraph_items(p, style_names, tc_pos, loc_prefix, kind):
    """Yield item dicts for one w:p (line breaks inside the paragraph become separate items)."""
    tc, in_box = None, False
    for a in p.iterancestors():
        if a.tag == _FALLBACK:
            return []
        if a.tag == _q("txbxContent"):
            in_box = True
        if a.tag == _q("tc") and a in tc_pos:
            tc = a
    parts = []
    _collect_text(p, parts)
    raw = "".join(parts)
    if not raw.strip():
        return []

    pPr = p.find(_q("pPr"))
    style, numbered = "", False
    if pPr is not None:
        ps = pPr.find(_q("pStyle"))
        if ps is not None:
            sid = ps.get(_q("val"))
            style = style_names.get(sid, sid or "")
        np_ = pPr.find(_q("numPr"))
        if np_ is not None:
            nid = np_.find(_q("numId"))
            numbered = nid is not None and nid.get(_q("val")) not in ("0", None)

    bolds = []
    for r in p.iter(_q("r")):
        txt = "".join(t.text or "" for t in r.findall(_q("t")))
        if not txt.strip():
            continue
        rpr = r.find(_q("rPr"))
        b = rpr.find(_q("b")) if rpr is not None else None
        bolds.append(b is not None and b.get(_q("val")) not in ("0", "false"))
    all_bold = bool(bolds) and all(bolds)

    tpos, tposs = None, []
    if tc is not None:
        tposs = tc_pos[tc]
        tpos = tposs[0]
        loc_prefix = "table %d, row %d, cell %d" % (tpos[0] + 1, tpos[1] + 1, tpos[2] + 1)
    if in_box:
        loc_prefix += " (text box)"

    lines = [l.strip() for l in raw.split("\n")]
    lines = [l for l in lines if l]
    out = []
    for n, line in enumerate(lines):
        text, glyph = _strip_bullet(line)
        text = text.strip()
        if not text:
            continue
        loc = loc_prefix if len(lines) == 1 else "%s (line %d)" % (loc_prefix, n + 1)
        out.append(_item(text, loc, kind=kind, bold=all_bold, style=style, is_bullet=(numbered or glyph),
                         table_pos=tpos, tpositions=tposs))
    return out


def _raw_docx_alnum(file_bytes):
    """Independent character count straight from the XML (used only to detect incomplete extraction)."""
    with zipfile.ZipFile(io.BytesIO(file_bytes)) as z:
        xml = z.read("word/document.xml").decode("utf8", "ignore")
        diagram_text = 0
        for name in z.namelist():
            if name.startswith("word/diagrams/data"):
                dx = z.read(name).decode("utf8", "ignore")
                diagram_text += sum(_alnum_count(_html.unescape(t)) for t in re.findall(r"<a:t>(.*?)</a:t>", dx, re.S))
        has_pictures = "<pic:pic" in xml
    xml = re.sub(r"<mc:Fallback>.*?</mc:Fallback>", "", xml, flags=re.S)
    xml = re.sub(r"<w:del\b[^>]*>.*?</w:del>", "", xml, flags=re.S)
    total = sum(_alnum_count(_html.unescape(t)) for t in re.findall(r"<w:t(?:\s[^>]*)?>(.*?)</w:t>", xml, re.S))
    return total, diagram_text, has_pictures


def extract_docx_items(file_bytes):
    """All text of a DOCX in document order: body paragraphs, table cells (merged cells once), text boxes,
    page headers and footers. Returns a list of source-item dicts."""
    from docx import Document

    try:
        doc = Document(io.BytesIO(file_bytes))
    except Exception as e:
        raise ExtractionIncomplete("The DOCX file could not be opened (%s)." % e)

    body = doc.element.body
    try:
        style_names = {s.style_id: s.name for s in doc.styles}
    except Exception:
        style_names = {}

    tc_pos = {}
    for ti, table in enumerate(doc.tables):
        for ri, row in enumerate(table.rows):
            first_in_row = {}
            for ci, cell in enumerate(row.cells):
                if cell._tc not in first_in_row:
                    first_in_row[cell._tc] = ci
                    tc_pos.setdefault(cell._tc, []).append((ti, ri, ci))

    body_items, pcount = [], 0
    for p in body.iter(_q("p")):
        pcount += 1
        body_items.extend(_paragraph_items(p, style_names, tc_pos, "paragraph %d" % pcount, "paragraph"))

    head_items, foot_items, seen = [], [], set()
    for section in doc.sections:
        for part, kind, bucket in ((section.header, "header", head_items), (section.footer, "footer", foot_items)):
            try:
                if part.is_linked_to_previous:
                    continue
                for p in part._element.iter(_q("p")):
                    for it in _paragraph_items(p, style_names, {}, "page " + kind, kind):
                        if (kind, it["text"]) not in seen:
                            seen.add((kind, it["text"]))
                            bucket.append(it)
            except Exception:
                continue

    # completeness: body text vs. an independent XML count; unreadable embedded content
    raw_total, diagram_text, has_pictures = _raw_docx_alnum(file_bytes)
    got = sum(_alnum_count(i["text"]) for i in body_items)
    if got < raw_total * 0.99:
        raise ExtractionIncomplete(
            "Text extraction was incomplete (%d of %d characters read). Processing stopped." % (got, raw_total))
    if diagram_text:
        raise ExtractionIncomplete("The document contains SmartArt text that cannot be extracted safely.")
    if has_pictures and got < 150:
        raise ExtractionIncomplete("The document appears to be image-based (almost no selectable text).")

    if got < 40:
        raise ExtractionIncomplete("Almost no text could be extracted from the DOCX (%d characters)." % got)

    items = head_items + body_items + foot_items
    for n, it in enumerate(items, 1):
        it["id"], it["order"] = "S%04d" % n, n
    return items


# ---- PDF ----------------------------------------------------------------------------------------------

def _pdf_page_texts(file_bytes):
    """Per page text, choosing the richer of PyMuPDF / pdfplumber; OCR (extraction only) for scanned pages."""
    import fitz
    doc = fitz.open(stream=file_bytes, filetype="pdf")
    if doc.needs_pass:
        raise ExtractionIncomplete("The PDF is password-protected.")
    plumber_pages = []
    try:
        import pdfplumber
        with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
            plumber_pages = [(pg.extract_text() or "") for pg in pdf.pages]
    except Exception:
        plumber_pages = []

    pages, ocr_pages = [], []
    for n, page in enumerate(doc):
        a = page.get_text("text") or ""
        b = plumber_pages[n] if n < len(plumber_pages) else ""
        txt = a if _alnum_count(a) >= _alnum_count(b) else b
        if _alnum_count(txt) < 20 and page.get_images():
            try:
                import pytesseract
                from PIL import Image
                pix = page.get_pixmap(dpi=300)
                img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
                txt = pytesseract.image_to_string(img)
                ocr_pages.append(n + 1)
            except Exception:
                raise ExtractionIncomplete(
                    "Page %d of the PDF is scanned/image-based and OCR (pytesseract + Tesseract) is not "
                    "available. Install OCR or supply a text-based PDF. Processing stopped." % (n + 1))
            if _alnum_count(txt) < 20:
                raise ExtractionIncomplete("OCR could not read page %d of the PDF." % (n + 1))
        pages.append(txt)
    doc.close()
    return pages, ocr_pages


def extract_pdf_items(file_bytes):
    pages, ocr_pages = _pdf_page_texts(file_bytes)
    if sum(_alnum_count(p) for p in pages) < 40:
        raise ExtractionIncomplete("Almost no text could be extracted from the PDF.")

    items, pending_bullet = [], False
    for pno, txt in enumerate(pages, 1):
        for lno, line in enumerate(txt.splitlines(), 1):
            s = line.strip()
            if not s:
                continue
            if BULLET_ONLY_RE.match(s):
                pending_bullet = True
                continue
            text, glyph = _strip_bullet(s)
            text = text.strip()
            if not text:
                continue
            is_bullet = glyph or pending_bullet
            pending_bullet = False
            prev = items[-1] if items else None
            if (prev is not None and not is_bullet and prev["_page"] == pno and _is_wrap_continuation(prev, text)):
                prev["text"] = prev["text"] + " " + text            # re-joins a visually wrapped line
                prev["location"] += "-%d" % lno
                continue
            it = _item(text, "page %d, line %d" % (pno, lno), kind="ocr" if pno in ocr_pages else "pdf",
                       is_bullet=is_bullet)
            it["_page"] = pno
            items.append(it)
    for n, it in enumerate(items, 1):
        it["id"], it["order"] = "S%04d" % n, n
        it.pop("_page", None)
    return items


def _is_wrap_continuation(prev, text):
    if norm_heading(text) in _ALL_HEADINGS or LABEL_RE.match(text) and _label_field(text):
        return False
    if DATE_RANGE_RE.fullmatch(text.strip()):
        return False
    if prev["text"].rstrip().endswith((".", ":", ";", "!", "?")) and not text[:1].islower():
        return False
    if prev["is_bullet"]:
        return text[:1].islower() or not prev["text"].rstrip().endswith((".", ")", ":"))
    return _words(prev["text"]) >= 10 and (text[:1].islower() or not prev["text"].rstrip().endswith("."))


def extract_source_items(filename, file_bytes):
    name = filename.lower()
    if name.endswith(".docx"):
        return extract_docx_items(file_bytes)
    if name.endswith(".pdf"):
        return extract_pdf_items(file_bytes)
    raise ExtractionIncomplete("Unsupported file type.")


# ════════════════════════════════════════════════════
# 2. SECTION MAPPING (deterministic)
# ════════════════════════════════════════════════════

_ALL_HEADINGS = (SUMMARY_H | SKILLS_H | CERT_H | EXP_H | EDU_H | EXTRA_KEY_POINTS_H | EXTRA_ACCOMPL_H
                 | EXTRA_TIMELINE_H | OTHER_KNOWN_H)


def _heading_kind(norm):
    if norm in SUMMARY_H: return "summary"
    if norm in SKILLS_H: return "technical_skills"
    if norm in CERT_H: return "certification"
    if norm in EXP_H: return "experience"
    if norm in EDU_H: return "education"
    if norm in EXTRA_KEY_POINTS_H: return "key_points"
    if norm in EXTRA_ACCOMPL_H: return "accomplishments"
    if norm in EXTRA_TIMELINE_H: return "career_timeline"
    if norm in OTHER_KNOWN_H: return "other"
    return None


def _label_field(text):
    m = LABEL_RE.match(text)
    if m:
        return LABEL_LOOKUP.get(norm_heading(m.group(1)))
    return None


def _has_role_word(t):
    return any(w in ROLE_WORDS for w in re.findall(r"[a-z]+", t.lower()))


def _split_label(t):
    m = LABEL_RE.match(t)
    if not m:
        return None, None
    fld = LABEL_LOOKUP.get(norm_heading(m.group(1)))
    if not fld:
        return None, None
    return fld, m.group(2).strip()


def _detect_heading(it, current):
    """Returns (kind, remainder_text_or_None) when the item is a section heading, else (None, None)."""
    if it["is_bullet"]:
        return None, None
    t = it["text"].strip()
    if _words(t) <= 7:
        k = _heading_kind(norm_heading(t))
        if k:
            return k, None
    m = re.match(r"^([A-Za-z &]{3,40}?)\s*:\s*(\S.*)$", t)
    if m and norm_heading(m.group(1)) in INLINE_OK and _words(m.group(1)) <= 4:
        return _heading_kind(norm_heading(m.group(1))), m.group(2).strip()
    style = (it.get("style") or "").lower()
    if (style.startswith("heading") or style == "title") and _words(t) <= 8 and not t.endswith("."):
        return "other", None
    letters = re.sub(r"[^A-Za-z]", "", t)
    if (letters and t.upper() == t and 1 <= _words(t) <= 4 and re.fullmatch(r"[A-Za-z &/]+:?", t)
            and current in (None, "other", "summary", "certification", "education")):
        return "other", None
    return None, None


def _new_entry():
    return {"duration": "", "role": "", "company": "", "location": "", "project": "", "client": "",
            "technologies": "", "about_client": "", "header_lines": [], "extra_lines": [],
            "responsibilities": []}


def _date_parts(t):
    """(duration_text, remainder_text) when the line holds a date range, else (None, t)."""
    m = DATE_RANGE_RE.search(t)
    if not m:
        return None, t
    rest = (t[:m.start()] + " " + t[m.end():]).strip()
    rest = re.sub(r"^[\s()\[\]|,:\u2013\u2014-]+|[\s()\[\]|,:\u2013\u2014-]+$", "", rest)
    return m.group(0).strip(), rest


def _map_experience(seq, mark):
    """seq: source items of the experience section in order. Returns the list of entries.
    mark(item, note) is called for every item that is used."""
    entries, cur, state, pending = [], None, "none", None
    about_lines, extra_cur = [], None

    def start():
        nonlocal cur, state, pending
        cur = _new_entry()
        cur["_about"] = []
        entries.append(cur)
        state, pending = "header", None

    def lookahead_header(i):
        for nxt in seq[i + 1:i + 4]:
            if nxt.get("_heading"):
                return False
            if nxt["is_bullet"]:
                return False
            f = _label_field(nxt["text"])
            if f in HEADER_FIELDS or DATE_RANGE_RE.search(nxt["text"]):
                return True
        return False

    for i, it in enumerate(seq):
        t = it["text"]
        if it.get("_heading"):                       # e.g. a "Projects" sub-heading: next block starts fresh
            cur, state, pending = None, "none", None
            continue
        fld, val = _split_label(t)
        mark(it, None)

        if it["is_bullet"]:
            if cur is None:
                start()
            cur["responsibilities"].append(t)
            state, pending = "resp", None
            continue

        if fld == "resp":
            if cur is None:
                start()
            state, pending = "resp", None
            if val:
                cur["responsibilities"].append(val)
            continue
        if fld == "technologies":
            if cur is None:
                start()
            if cur["technologies"]:
                cur["extra_lines"].append(t)
            elif val:
                cur["technologies"] = val
            else:
                pending = "technologies"
            continue
        if fld == "about_client":
            if cur is None:
                start()
            state = "about"
            if val:
                cur["_about"].append(val)
            continue
        if fld == "extra":
            if cur is None:
                start()
            state = "extra"
            cur["extra_lines"].append(t)
            continue

        wc = _words(t)
        dur, rest = _date_parts(t)
        header_like = (fld in HEADER_FIELDS
                       or (fld is None and dur is not None and wc <= 16 and not t.rstrip().endswith(".")
                           and (state != "resp" or _words(rest) <= 8))
                       or (fld is None and wc <= 10 and not t.rstrip().endswith(".") and state == "resp"
                           and lookahead_header(i)))

        if pending == "technologies" and not header_like:
            cur["technologies"] = t
            pending = None
            continue
        if state == "about" and cur is not None and not header_like:
            cur["_about"].append(t)
            continue
        if state == "extra" and cur is not None and not header_like:
            cur["extra_lines"].append(t)
            continue

        if cur is None:
            start()
        elif header_like:
            if state == "resp":
                start()
            elif fld in HEADER_FIELDS and cur[fld]:
                start()
            elif fld is None and dur is not None and cur["duration"]:
                start()
        pending = None

        if fld in HEADER_FIELDS:
            if val:
                cur[fld] = val
            else:
                cur["header_lines"].append(t)
            state = "header" if state != "resp" else state
            continue

        if fld is None and dur is not None and header_like:
            cur["duration"] = dur
            state = "header"
            if rest:
                pieces = [p.strip() for p in re.split(r"\t+|\s*\|\s*|\s+[\u2013\u2014-]\s+", rest) if p.strip()]
                for k, piece in enumerate(pieces):
                    if _has_role_word(piece) and not cur["role"] and _words(piece) <= 8:
                        cur["role"] = piece
                    elif not cur["company"] and not _has_role_word(piece) and k == 0 and "," not in piece:
                        cur["company"] = piece
                    else:
                        cur["header_lines"].append(piece)
            continue

        if state == "header":
            if wc <= 14 and not t.rstrip().endswith("."):
                if _has_role_word(t) and not cur["role"] and wc <= 8:
                    cur["role"] = t
                else:
                    cur["header_lines"].append(t)
            else:
                cur["responsibilities"].append(t)
                state = "resp"
        elif state == "resp":
            cur["responsibilities"].append(t)
        else:
            cur["header_lines"].append(t)

    for e in entries:
        e["about_client"] = "\n".join(e.pop("_about", []))
    return [e for e in entries if any(e[k] for k in e)]


def _map_skills(seq):
    out = []
    for i, it in enumerate(seq):
        t = it["text"]
        m = re.match(r"^([^:]{1,60}?)\s*:\s*(\S.*)$", t, re.S)
        if m and not m.group(2).startswith("//"):
            out.append({"category": m.group(1).strip(), "detail": m.group(2).strip()})
        elif t.rstrip().endswith(":") and _words(t) <= 8:
            out.append({"category": t.rstrip().rstrip(":").strip(), "detail": ""})
        elif (it["bold"] and not it["is_bullet"] and _words(t) <= 6 and i + 1 < len(seq) and seq[i + 1]["is_bullet"]):
            out.append({"category": t, "detail": ""})
        else:
            out.append({"category": "", "detail": t})
    return out


def preassign_key_skills(items, key_skill_cells):
    """Items inside the Key Skills table (found by the existing extraction) are assigned deterministically."""
    ks = set()
    for it in items:
        if it["table_pos"] is not None and any(p in (key_skill_cells or set()) for p in it["_tpos"]):
            it["section"] = "heading" if norm_heading(it["text"]) in KEY_SKILLS_LABELS else "key_skills"
            it["_ks"] = True
            ks.add(it["id"])
    return ks


def reset_sections(items):
    """Clears a previous mapping (Key Skills cells keep their deterministic assignment)."""
    items[:] = [i for i in items if not i.get("_inline_of")]
    for it in items:
        if not it.get("_ks"):
            it["section"], it["review_reason"], it["heading"] = None, None, None
            it.pop("_heading", None)


def map_resume(items, key_skills=None, key_skill_cells=None):
    """
    Assigns every source item to exactly one Nsight section (item["section"]) and builds the `data` dict
    that app.py renders. Nothing is generated: all strings are source text or exact fragments of it.

    key_skills / key_skill_cells: result of app.extract_key_skills_from_docx (kept as-is).
    Returns (data, review_items, warnings).
    """
    key_skills = key_skills or []
    key_skill_cells = key_skill_cells or set()
    warnings = []

    def review(it, reason):
        it["section"], it["review_reason"] = "review", reason

    data = {"name": "", "title": "", "email": "", "phone": "", "location": "",
            "summary": [], "technical_skills": [], "key_skills": key_skills, "certifications": [],
            "education": [], "professional_experience": []}

    ks_items = preassign_key_skills(items, key_skill_cells)
    annotate_src_kind(items)
    blocked = extras_blocked(items)

    # ── pass 1: header zone, headings and per-section collection ───────
    current, heading_text, header_zone = None, None, True
    buckets = {k: [] for k in ("summary", "technical_skills", "certification", "experience", "education")}
    name_done = title_done = False
    contact_seen = False
    work = list(items)
    n = 0
    while n < len(work):
        it = work[n]
        n += 1
        if it["id"] in ks_items:
            it["heading"] = it["heading"] or heading_text
            continue
        text = it["text"]

        if it["kind"] == "footer":
            review(it, "Page footer text")
            continue
        if it["kind"] == "header" and re.fullmatch(r"(?i)\s*page\s*\d*\s*(of\s*\d+)?\s*", text):
            review(it, "Page number header")
            continue

        kind, remainder = _detect_heading(it, current)
        if kind:
            header_zone = False
            it["section"], it["heading"] = "heading", None
            heading_text = text
            current = kind
            if kind == "experience":
                it["_heading"] = True            # sub-headings such as "Projects" separate experience blocks
            if remainder:
                child = dict(it)
                child.update({"id": it["id"] + "a", "text": remainder, "section": None, "heading": text,
                              "is_bullet": False, "_inline_of": it["id"]})
                work.insert(n, child)
                items.append(child)
            continue

        it["heading"] = heading_text

        if header_zone:
            lowered = canon(text).lower()
            if re.fullmatch(r"(resume|curriculum vitae|cv)", lowered):
                review(it, "Document label")
                continue
            has_email = EMAIL_RE.search(text)
            pm = PHONE_RE.search(text)
            has_phone = pm and 8 <= sum(c.isdigit() for c in pm.group(0)) <= 15
            stripped = EMAIL_RE.sub(" ", text)
            if has_phone:
                stripped = stripped.replace(pm.group(0), " ")
            leftover = [w for w in re.findall(r"[A-Za-z0-9]+", stripped) if w.lower() not in LABEL_TOKENS]
            labelled = re.match(r"(?i)^\s*(location|address|current location|linkedin|github|dob|nationality)\s*:", text)
            if has_email or (has_phone and not leftover) or labelled:
                it["section"] = "contact"
                contact_seen = True
                if has_email and not data["email"]:
                    data["email"] = has_email.group(0)
                if has_phone and not data["phone"]:
                    data["phone"] = pm.group(0).strip()
                lm = re.match(r"(?i)^\s*(?:current\s+)?(?:location|address)\s*:\s*(.+)$", text)
                if lm and not data["location"]:
                    data["location"] = lm.group(1).strip()
                continue
            if not name_done:
                nm = re.match(r"(?i)^\s*(?:candidate\s+name|full\s+name|name)\s*:\s*(.+)$", text)
                val = nm.group(1).strip() if nm else text
                if _words(val) <= 6 and not re.search(r"\d|@", val):
                    data["name"], it["section"], name_done = val, "name", True
                    continue
            elif not title_done:
                tm = re.match(r"(?i)^\s*(?:designation|role|title|position)\s*:\s*(.+)$", text)
                val = tm.group(1).strip() if tm else text
                if _words(val) <= 14 and not val.rstrip().endswith("."):
                    data["title"], it["section"], title_done = val, "title", True
                    continue
            if (not data["location"] and _words(text) <= 5 and "," in text and not re.search(r"\d|@", text)
                    and not _has_role_word(text)):
                it["section"], data["location"] = "contact", text.strip()
                continue
            if _words(text) >= 8:
                it["section"] = "summary"
                buckets["summary"].append(it)
                warnings.append({"code": "SUMMARY_BY_POSITION", "source_ids": [it["id"]],
                                 "message": "Text before the first heading was placed under Professional Summary "
                                            "because of its position; please confirm."})
            else:
                review(it, "Text before the first section heading could not be mapped confidently")
            continue

        if current in PLACE_IN_SUMMARY_KINDS:
            if it["id"] in blocked:
                review(it, blocked[it["id"]])
            else:                                    # no template heading: placed in the existing summary section
                it["section"] = "summary"
                buckets["summary"].append(it)
                warnings.append({"code": "EXTRA_SECTION_PLACED", "source_ids": [it["id"]],
                                 "message": "'%s' content was placed under Professional Summary (the template "
                                            "has no such section); please confirm." % (heading_text or current)})
        elif current == TIMELINE_KIND:
            review(it, "Career timeline repeats Professional Experience; not printed as a separate section")
        elif current in buckets:
            it["section"] = current
            buckets[current].append(it)
            if current == "experience":
                it["_heading"] = False
        elif current == "other":
            review(it, "Section '%s' has no place in the Nsight template" % (heading_text or ""))
        else:
            review(it, "No section could be determined")

    # sub-headings inside experience (e.g. "Projects") keep the flow of blocks: mark them for the block mapper
    exp_seq = []
    for it in items:
        if it["section"] == "experience":
            exp_seq.append(it)
        elif it["section"] == "heading" and it.get("_heading"):
            exp_seq.append(it)

    # ── pass 2: build the data fields from the collected items ───────
    data["summary"] = [i["text"] for i in sorted(buckets["summary"], key=lambda x: x["order"])]
    data["certifications"] = [i["text"] for i in buckets["certification"]]
    data["education"] = [{"institution": i["text"], "location": "", "year": "", "degree": ""}
                         for i in buckets["education"]]
    data["technical_skills"] = _map_skills(buckets["technical_skills"])

    def used(it, note):
        pass

    data["professional_experience"] = _map_experience(exp_seq, used)

    if key_skills:
        warnings.append({"code": "KEY_SKILLS_PLACEMENT", "source_ids": sorted(ks_items),
                         "message": "The candidate's 'Key Skills' block is printed inside Technical Skills "
                                    "(headings and wording unchanged); no separate Key Skills section exists."})

    review_items = [{"id": i["id"], "text": i["text"], "location": i["location"], "heading": i["heading"],
                     "reason": i["review_reason"]} for i in items if i["section"] == "review"]
    for i in items:                                          # nothing may stay unassigned
        if i["section"] is None:
            i["section"] = "review"
            i["review_reason"] = "Not assigned to any section"
            review_items.append({"id": i["id"], "text": i["text"], "location": i["location"],
                                 "heading": i["heading"], "reason": i["review_reason"]})
    if review_items:
        warnings.append({"code": "UNMAPPED_CONTENT", "source_ids": [r["id"] for r in review_items],
                         "message": "%d source item(s) could not be placed in the Nsight template and are listed "
                                    "for review; they are not printed in the final resume." % len(review_items)})
    return data, review_items, warnings


# ════════════════════════════════════════════════════
# 3. INTEGRITY VALIDATION (independent, exact text)
# ════════════════════════════════════════════════════

def _all_entries(data):
    """(entry, group_index) for every experience entry incl. nested project entries (they share the parent's
    group so the cross-employer check treats one employer block as one)."""
    out = []
    for n, e in enumerate(data.get("professional_experience") or []):
        out.append((e, n))
        for sub in e.get("sub_entries") or []:
            out.append((sub, n))
    return out


def _units_from_data(data):
    """Every text string that will be printed (or stored as contact data), tagged with its section."""
    u = []

    def add(section, text, entry=None):
        text = canon(text)
        if text:
            u.append({"section": section, "text": text, "entry": entry})

    add("name", data.get("name"))
    add("title", data.get("title"))
    for k in ("email", "phone", "location"):
        add("contact", data.get(k))
    for s in data.get("summary") or []:
        add("summary", s)
    ai_labels = {canon(x) for x in (data.get("_ai_labels") or [])}
    for s in data.get("technical_skills") or []:
        if canon(s.get("category")) not in ai_labels:          # AI-chosen category labels are reported, not source text
            add("technical_skills", s.get("category"))
        parts = s.get("parts") or []
        if parts and ", ".join(parts) == (s.get("detail") or ""):
            for part in parts:
                add("technical_skills", part)
        else:
            add("technical_skills", s.get("detail"))
    for g in data.get("key_skills") or []:
        add("key_skills", g.get("heading"))
        for i in g.get("items") or []:
            add("key_skills", i)
    for c in data.get("certifications") or []:
        add("certification", c)
    for e in data.get("education") or []:
        for k in ("institution", "location", "year", "degree"):
            add("education", e.get(k))
    for e, n in _all_entries(data):
        for k in ("duration", "role", "company", "location", "project", "client", "technologies"):
            add("experience", e.get(k), n)
        for line in (e.get("about_client") or "").split("\n"):
            add("experience", line, n)
        for k in ("header_lines", "extra_lines", "responsibilities"):
            for line in e.get(k) or []:
                add("experience", line, n)
    return u


_TOKEN_RE = re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+|\d[\d,.]*\d|\d")


def validate_integrity(data, items):
    """
    Checks `data` (what will be printed) against the source items, using exact text only:
      1. every source item is accounted for (mapped, heading, contact or review);
      2. nothing printed that is not in the source (added / reworded text);
      3. nothing in a printed section omitted - including partial omissions inside one item;
      4. no extra duplicates, and no source duplicate removed;
      5. e-mail addresses, phone numbers, dates and figures are identical in source and output;
      6. text of one employer/project block is not mixed with another block.
    Returns {"ok", "errors", "warnings", "stats"}.
    """
    errors, warnings = [], []

    def err(code, message, ids=None, text=None):
        errors.append({"code": code, "message": message, "source_ids": ids or [], "text": text})

    seen_ids = set()
    for it in items:
        if it["id"] in seen_ids:
            err("DUPLICATE_ID", "Duplicate source id %s" % it["id"], [it["id"]])
        seen_ids.add(it["id"])
        if not it.get("section"):
            err("UNACCOUNTED_ITEM", "Source item is not assigned to any section.", [it["id"]], it["text"])

    # corrected items: the change from the original text must be a small, safe spelling/grammar edit
    for it in items:
        orig = it.get("original_text", it["text"])
        if canon(orig) != canon(it["text"]) and not it.get("approved_change"):
            ok, why = evaluate_change(orig, it["text"], max_changes=12)
            if not ok:
                err("UNSAFE_CORRECTION", "Text differs from the original in a way that is not a safe "
                    "spelling/grammar correction: " + "; ".join(why), [it["id"]], orig)
    ai_labels = [canon(x) for x in (data.get("_ai_labels") or [])]
    for lab in ai_labels:
        if _words(lab) > 4 or re.search(r"\d|@", lab):
            err("BAD_AI_LABEL", "AI category label is not a short neutral heading.", [], lab)

    units = _units_from_data(data)
    by_section_units, by_section_items = {}, {}
    for x in units:
        by_section_units.setdefault(x["section"], []).append(x)
    for it in items:
        if it.get("section") in RENDERED_SECTIONS:
            by_section_items.setdefault(it["section"], []).append(it)

    entry_orders = {}
    for sec in set(by_section_units) | set(by_section_items):
        if sec == "contact":
            continue
        us, its = by_section_units.get(sec, []), by_section_items.get(sec, [])
        rem = {it["id"]: canon(it["text"]) for it in its}
        unit_item = [None] * len(us)

        for ui, x in enumerate(us):                                  # pass 1: exact item = exact unit
            for it in its:
                if rem[it["id"]] == x["text"] and canon(it["text"]) == x["text"]:
                    rem[it["id"]] = ""
                    unit_item[ui] = it
                    break
        for ui in sorted((i for i in range(len(us)) if unit_item[i] is None),
                         key=lambda i: -len(us[i]["text"])):          # pass 2: exact fragment of an item
            x = us[ui]
            for it in its:
                if x["text"] in rem[it["id"]]:
                    rem[it["id"]] = rem[it["id"]].replace(x["text"], "", 1)
                    unit_item[ui] = it
                    break
            if unit_item[ui] is None:
                err("ADDED_OR_MODIFIED",
                    "Printed text in '%s' does not exist in the source (added, reworded, or duplicated)." % sec,
                    [], x["text"])
        for it in its:                                               # leftovers = omitted words
            left = [w for w in re.findall(r"[A-Za-z0-9]+", rem[it["id"]]) if w.lower() not in LABEL_TOKENS]
            if left:
                err("OMITTED_CONTENT", "Source text is missing (fully or partly) from the output.",
                    [it["id"]], it["text"])
        if sec == "experience":
            for ui, x in enumerate(us):
                if unit_item[ui] is not None and x["entry"] is not None:
                    entry_orders.setdefault(x["entry"], []).append(unit_item[ui]["order"])

    # contact data must come from the source
    contact_text = " || ".join(canon(i["text"]) for i in items if i.get("section") == "contact")
    for x in by_section_units.get("contact", []):
        if x["text"] not in contact_text:
            err("ADDED_OR_MODIFIED", "Contact detail does not exist in the source.", [], x["text"])

    # protected tokens: e-mails, phone numbers, dates, figures
    src_tokens, out_tokens = Counter(), Counter()
    for it in items:
        if it.get("section") in RENDERED_SECTIONS:
            src_tokens.update(_TOKEN_RE.findall(it["text"]))
    for x in units:
        if x["section"] in RENDERED_SECTIONS:
            out_tokens.update(_TOKEN_RE.findall(x["text"]))
    # label-split fragments never contain digits, so the two multisets must be identical
    for tok, c in (src_tokens - out_tokens).items():
        err("PROTECTED_TOKEN_MISSING", "Date/number/e-mail '%s' from the source is missing in the output." % tok,
            [], tok)
    for tok, c in (out_tokens - src_tokens).items():
        err("PROTECTED_TOKEN_ADDED", "Date/number/e-mail '%s' appears in the output but not in the source." % tok,
            [], tok)

    # Employer/project attribution heuristic.
    # The source-to-output matcher above is section-wide and does not retain a
    # reliable source-item -> experience-entry relationship. Repeated generic
    # text (for example, identical role labels, dates, or responsibility lines)
    # can therefore be matched to the wrong duplicate source occurrence and
    # create overlapping spans even when the output entries are not mixed.
    # Keep this signal visible for review, but do not block an otherwise
    # verbatim, complete resume on this heuristic alone. Exact-content,
    # omission, duplication, correction, and protected-token checks remain hard
    # errors above.
    spans = sorted((min(v), max(v), k) for k, v in entry_orders.items())
    for a, b in zip(spans, spans[1:]):
        if b[0] <= a[1]:
            warnings.append({
                "code": "CROSS_ENTRY_MIX_REVIEW",
                "message": ("Experience blocks %d and %d have overlapping source-order matches. "
                            "Review employer/project attribution before finalising." %
                            (a[2] + 1, b[2] + 1)),
                "source_ids": [],
            })

    stats = {"source_items": len(items),
             "by_section": dict(Counter(i.get("section") for i in items)),
             "printed_units": len([x for x in units if x["section"] in RENDERED_SECTIONS])}
    return {"ok": not errors, "errors": errors, "warnings": warnings, "stats": stats}


# ════════════════════════════════════════════════════
# 4. CORRECTION GUARD  (Python decides what an AI-proposed spelling/grammar fix may change)
# ════════════════════════════════════════════════════

import difflib

FUNCTION_WORDS = {"a", "an", "the", "of", "in", "on", "to", "for", "with", "and", "by", "at", "is", "are", "was",
                  "were", "be", "been", "has", "have", "had", "as", "from", "that", "which", "it", "its", "this",
                  "these", "those", "using", "into", "or"}


def _wtokens(text):
    return [w for w in text.split() if w]


def _bare(w):
    return w.strip(".,;:!?()[]{}\"'")


def _is_protected(w, first=False):
    b = _bare(w)
    if not b:
        return False
    if re.search(r"\d|[@/_+#&\\-]", b) or "." in b:
        return True
    if any(c.isupper() for c in b[1:]):                      # SAP, S4HANA, camelCase
        return True
    if b[:1].isupper() and not first:                        # proper nouns / product names mid-sentence
        return True
    return False


def evaluate_change(orig, new, max_changes=4, protected_words=None):
    """
    (ok, reasons). True only for small spelling / grammar / punctuation edits:
      * names, numbers, e-mails, acronyms, product names and any capitalised/mixed-case term are unchanged;
      * replaced words must be near-identical spellings (typos) or function words (grammar);
      * words may only be inserted/deleted when they are function words (a, the, of, is ...).
    """
    a, b = _wtokens(orig), _wtokens(new)
    reasons = []
    pa = Counter(_bare(w) for k, w in enumerate(a) if _is_protected(w, k == 0))
    pb = Counter(_bare(w) for k, w in enumerate(b) if _is_protected(w, k == 0))
    if pa != pb:
        reasons.append("protected term changed: %s" % ", ".join(sorted(set((pa - pb) + (pb - pa)))))
    sm = difflib.SequenceMatcher(a=[_bare(w).lower() for w in a], b=[_bare(w).lower() for w in b], autojunk=False)
    changes = 0
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        wa, wb = [_bare(w).lower() for w in a[i1:i2]], [_bare(w).lower() for w in b[j1:j2]]
        changes += max(len(wa), len(wb))
        hit = [w for w in wa + wb if protected_words and w in protected_words and w not in FUNCTION_WORDS]
        if hit:
            reasons.append("touches a name/skill/title/product term from the resume: %s" % ", ".join(hit))
        if tag in ("insert", "delete"):
            if not all(w in FUNCTION_WORDS for w in wa + wb):
                reasons.append("content word added/removed: %s" % " ".join(wa + wb))
        else:
            if len(wa) == len(wb):
                for x, y in zip(wa, wb):
                    if x == y:
                        continue
                    if not ((x in FUNCTION_WORDS and y in FUNCTION_WORDS)
                            or difflib.SequenceMatcher(a=x, b=y).ratio() >= 0.6):
                        reasons.append("word replaced by a different word: %s -> %s" % (x, y))
            elif not all(w in FUNCTION_WORDS for w in wa + wb):
                reasons.append("phrase replaced: %s -> %s" % (" ".join(wa), " ".join(wb)))
    if changes > max_changes:
        reasons.append("too many words changed (%d)" % changes)
    return (not reasons), reasons


def find_correctable(data, items):
    """Ids of items whose whole text is printed as a summary line, responsibility, about-client or description
    line. Company, client, role, dates, technologies, skills, certifications and education are never auto-corrected."""
    pool = Counter()
    for e, _n in _all_entries(data):
        for line in (e.get("responsibilities") or []) + (e.get("extra_lines") or []) \
                + (e.get("about_client") or "").split("\n"):
            pool[canon(line)] += 1
    ids = set()
    for it in items:
        if it["section"] == "summary":
            ids.add(it["id"])
        elif it["section"] == "experience" and pool[canon(it["text"])] > 0:
            pool[canon(it["text"])] -= 1
            ids.add(it["id"])
    return ids


def apply_corrections(items, proposals, correctable_ids, protected_words=None):
    """
    proposals: [{"id", "find", "replace", "type", "meaning_risk", "reason"}] from the AI.
    Applies a proposal only when Python's guard passes and the AI rated the risk 'low'; everything else is
    logged as needs_review. The original text is kept in item["original_text"]. Returns the correction log.
    """
    by_id = {i["id"]: i for i in items}
    log = []
    for p in proposals or []:
        if not isinstance(p, dict):
            continue
        rid, find, rep = str(p.get("id", "")), p.get("find"), p.get("replace")
        rec = {"id": rid, "find": find, "replace": rep, "type": p.get("type", ""), "reason": p.get("reason", ""),
               "ai_meaning_risk": p.get("meaning_risk", ""), "status": "needs_review", "note": ""}
        it = by_id.get(rid)
        if it is None or not isinstance(find, str) or not isinstance(rep, str) or not find.strip():
            rec["note"] = "invalid proposal"
        elif find not in it["text"]:
            rec["note"] = "text to correct not found in the source item"
        elif canon(find) == canon(rep):
            continue
        elif rid not in correctable_ids:
            rec["note"] = "this field is never corrected automatically"
        elif str(p.get("meaning_risk", "high")).lower() != "low":
            rec["note"] = "AI rated the change as possibly affecting meaning"
        else:
            ok, why = evaluate_change(find, rep, protected_words=protected_words)
            new_text = it["text"].replace(find, rep, 1)
            ok2, why2 = evaluate_change(it["original_text"], new_text, max_changes=12)
            if ok and ok2:
                it["text"] = new_text
                rec["status"], rec["note"] = "applied", "passed the Python safety guard"
            else:
                rec["note"] = "not applied: " + "; ".join(why + why2)
        log.append(rec)
    return log


def spelling_flags(items, limit=60):
    """Offline fallback (no AI): possible spelling errors for HUMAN review. The text is never changed."""
    try:
        from spellchecker import SpellChecker
    except Exception:
        return []
    spell = SpellChecker()
    flags, seen = [], set()
    for it in items:
        if it.get("section") not in ("summary", "experience", "education", "certification"):
            continue
        for w in re.findall(r"\b[a-z]{5,}\b", it["text"]):
            if w in seen or w not in spell.unknown([w]):
                continue
            seen.add(w)
            cand = spell.correction(w)
            flags.append({"id": it["id"], "word": w, "suggestion": cand if cand and cand != w else None,
                          "context": it["text"][:120]})
            if len(flags) >= limit:
                return flags
    return flags


# ════════════════════════════════════════════════════
# 5. AI PLAN RESOLVER  (AI returns REFERENCES to source items; Python builds the text from the source)
# ════════════════════════════════════════════════════

_NAME_PREFIX = re.compile(r"(?i)^\s*(?:candidate\s+name|full\s+name|name)\s*:\s*")
_TITLE_PREFIX = re.compile(r"(?i)^\s*(?:designation|role|title|position|job\s+title)\s*:\s*")


def _is_label_only(text):
    fld, val = _split_label(text)
    return bool(fld) and not val


def _collect_review(items, data_warnings):
    review_items = []
    for i in items:
        if i["section"] is None:
            i["section"], i["review_reason"] = "review", "Not assigned to any section"
        if i["section"] == "review":
            review_items.append({"id": i["id"], "text": i["text"], "location": i["location"],
                                 "heading": i["heading"], "reason": i["review_reason"]})
    if review_items:
        data_warnings.append({"code": "UNMAPPED_CONTENT", "source_ids": [r["id"] for r in review_items],
                              "message": "%d source item(s) could not be placed in the Nsight template and are "
                                         "listed for review; they are not printed in the final resume."
                                         % len(review_items)})
    return review_items


def apply_plan(plan, items, key_skills, ks_ids):
    """
    plan: JSON from the AI - ids / exact fragments only (see ai_understanding.PLAN_SYSTEM).
    Builds the same `data` dict as map_resume, but every string is taken from the source items. References to
    unknown ids or to text that is not in the source are ignored (and the item falls back to review).
    Returns (data, review_items, warnings).
    """
    warnings = []
    by_id = {i["id"]: i for i in items}
    annotate_src_kind(items)
    blocked = extras_blocked(items)         # repeats of already-printed text under unapproved headings
    order_ids = [i["id"] for i in sorted(items, key=lambda x: x["order"])]
    idx = {rid: n for n, rid in enumerate(order_ids)}

    def warn(code, message, ids=None):
        warnings.append({"code": code, "source_ids": ids or [], "message": message})

    def refs(x):
        out = []
        if x is None:
            return out
        for e in (x if isinstance(x, list) else [x]):
            if isinstance(e, dict):
                frag = e.get("text")
                out.append((str(e.get("id", "")).strip(), frag if isinstance(frag, str) and frag.strip() else None))
            elif isinstance(e, str):
                m = re.fullmatch(r"\s*(S\d+a?)\s*(?:-|\u2013|to)\s*(S\d+a?)\s*", e)
                if m and m.group(1) in idx and m.group(2) in idx:
                    out.extend((order_ids[k], None) for k in range(idx[m.group(1)], idx[m.group(2)] + 1))
                else:
                    out.append((e.strip(), None))
        return out

    def resolve(rid, frag, strip_label=False):
        it = by_id.get(rid)
        if it is None:
            warn("AI_REF_INVALID", "The AI referred to an unknown source id (%s); ignored." % rid)
            return None, None
        if rid in ks_ids:
            return None, None
        if rid in blocked:
            if it["section"] is None:
                it["section"], it["review_reason"] = "review", blocked[rid]
            return None, None
        text = it["text"]
        if frag:
            f = frag.strip()
            if f in text:
                return it, f
            if canon(f) in (canon(text), canon(it["original_text"])):
                return it, text
            if canon(f) in canon(text):
                return it, canon(f)
            warn("AI_REF_INVALID", "AI text is not part of source item %s; ignored." % rid, [rid])
            return None, None
        if strip_label:
            fld, val = _split_label(text)
            if fld:
                return it, val                      # val == "" -> a bare label such as "Responsibilities:"
        return it, text

    # A source line may be split into distinct verbatim fragments (for example,
    # "Databases: Oracle, SQL Server" -> category + detail). However, the AI
    # must not print the same fragment twice by reusing one source reference.
    # The old check only compared section names, so a repeated ref within the
    # same section was accepted and later caused ADDED_OR_MODIFIED /
    # PROTECTED_TOKEN_ADDED at download time.
    assigned_fragments = {}

    def assign(it, section, text=None):
        if it["section"] not in (None, section):
            if it["section"] not in ("key_skills",):
                warn("AI_CONFLICT", "Source item %s was given to two sections; first assignment kept." % it["id"],
                     [it["id"]])
            return False

        fragment = canon(text if text is not None else it["text"])
        if not fragment:
            return False
        previous = assigned_fragments.setdefault(it["id"], [])
        # Exact repeats and overlapping whole-line/fragment reuse are duplicates.
        if any(fragment == used or fragment in used or used in fragment for used in previous):
            warn("AI_DUPLICATE_REF", "Repeated/overlapping use of source item %s was ignored." % it["id"],
                 [it["id"]])
            return False

        previous.append(fragment)
        it["section"] = section
        return True

    def whole_list(x, section, strip_label=False, pairs=False):
        found = []
        for rid, frag in refs(x):
            it, t = resolve(rid, frag, strip_label)
            if it is None:
                continue
            if t == "":
                if it["section"] is None:
                    it["section"] = "heading"
                continue
            if assign(it, section, t):
                found.append((it["order"], t))
        found.sort(key=lambda z: z[0])
        return found if pairs else [t for _, t in found]

    data = {"name": "", "title": "", "email": "", "phone": "", "location": "",
            "summary": [], "technical_skills": [], "key_skills": key_skills or [], "certifications": [],
            "education": [], "professional_experience": []}

    # name, designation, contact
    for field, section, prefix in (("name", "name", _NAME_PREFIX), ("title", "title", _TITLE_PREFIX)):
        for rid, frag in refs(plan.get(field))[:1]:
            it, t = resolve(rid, frag)
            if it is not None and assign(it, section, t):
                data[field] = prefix.sub("", t).strip()
    for rid, frag in refs(plan.get("contact_ids")):
        it, t = resolve(rid, frag)
        if it is not None and assign(it, "contact", t):
            em, pm = EMAIL_RE.search(it["text"]), PHONE_RE.search(it["text"])
            if em and not data["email"]:
                data["email"] = em.group(0)
            if pm and not data["phone"] and 8 <= sum(c.isdigit() for c in pm.group(0)) <= 15:
                data["phone"] = pm.group(0).strip()
    for rid, frag in refs(plan.get("location"))[:1]:
        it, t = resolve(rid, frag, strip_label=True)
        if it is not None and t and assign(it, "contact", t):
            data["location"] = re.sub(r"(?i)^\s*(?:current\s+)?(?:location|address)\s*:\s*", "", t).strip()

    summary_pairs = whole_list(plan.get("summary_ids"), "summary", pairs=True)
    data["certifications"] = whole_list(plan.get("certification_ids"), "certification")
    data["education"] = [{"institution": t, "location": "", "year": "", "degree": ""}
                         for t in whole_list(plan.get("education_ids"), "education")]

    # technical skills: groups of source fragments under a category (a source line, or a short AI label)
    ai_labels = []
    for g in plan.get("skills") or []:
        if not isinstance(g, dict):
            continue
        cat_text, cat_id, cat_item = "", None, None
        c = g.get("category")
        if isinstance(c, dict) and "label" in c and "id" not in c:
            label = str(c["label"]).strip()
            if label and _words(label) <= 4 and not re.search(r"\d|[@/]", label):
                cat_text = label
                ai_labels.append(label)
            else:
                warn("AI_REF_INVALID", "AI category label rejected: %r" % label)
        elif c:
            for rid, frag in refs(c)[:1]:
                it, t = resolve(rid, frag)
                if it is None:
                    continue
                m = re.match(r"^([^:]{1,60}?)\s*:\s*(\S.*)$", t, re.S)
                cat_text, cat_id, cat_item = (m.group(1).strip(), rid, it) if (m and frag is None) \
                    else (t.rstrip().rstrip(":").strip(), None, it)
        parts = []
        for rid, frag in refs(g.get("items")):
            it, t = resolve(rid, frag)
            if it is None:
                continue
            if frag is None and rid == cat_id:
                t = re.match(r"^([^:]{1,60}?)\s*:\s*(\S.*)$", t, re.S).group(2).strip()
            if assign(it, "technical_skills", t):
                parts.append((it["order"], t))
        if cat_item is not None:
            assign(cat_item, "technical_skills", cat_text)
        parts = [t for _, t in sorted(parts, key=lambda z: z[0])]
        if cat_text or parts:
            data["technical_skills"].append({"category": cat_text, "detail": ", ".join(parts), "parts": parts})
    data["_ai_labels"] = ai_labels

    # professional experience / project experience
    spans, built = [], []
    for n_plan, e in enumerate(plan.get("experience") or []):
        if not isinstance(e, dict):
            continue
        entry = {"duration": "", "role": "", "company": "", "location": "", "project": "", "client": "",
                 "technologies": "", "about_client": "", "header_lines": [], "extra_lines": [],
                 "responsibilities": []}
        orders = []
        for k in ("company", "client", "role", "duration", "project", "location", "technologies"):
            for rid, frag in refs(e.get(k))[:1]:
                it, t = resolve(rid, frag, strip_label=True)
                if it is None:
                    continue
                if t == "":
                    if it["section"] is None:
                        it["section"] = "heading"
                    continue
                if assign(it, "experience", t):
                    entry[k] = t
                    orders.append(it["order"])
        for key, lst in (("about_ids", "about_client"), ("header_ids", "header_lines"),
                         ("extra_ids", "extra_lines"), ("responsibility_ids", "responsibilities")):
            found = []
            for rid, frag in refs(e.get(key)):
                it, t = resolve(rid, frag, strip_label=(key in ("about_ids", "responsibility_ids")))
                if it is None:
                    continue
                if t == "":
                    if it["section"] is None:
                        it["section"] = "heading"
                    continue
                if assign(it, "experience", t):
                    found.append((it["order"], t))
                    orders.append(it["order"])
            vals = [t for _, t in sorted(found, key=lambda z: z[0])]
            entry[lst] = "\n".join(vals) if lst == "about_client" else vals
        if not orders:
            continue
        built.append((n_plan, str(e.get("kind", "")).lower() == "project", e.get("belongs_to"), entry))
        spans.append((min(orders), max(orders), entry))

    # Project blocks are NOT a separate section: a project belonging to an employer entry is nested inside it,
    # any other project block is an ordinary Professional Experience entry. No "Projects" heading exists.
    by_plan_idx = {bi: ent for bi, is_proj, _bel, ent in built if not is_proj}
    for bi, is_proj, bel, ent in built:
        parent = by_plan_idx.get(bel) if (is_proj and isinstance(bel, int)) else None
        if parent is not None and parent is not ent:
            parent.setdefault("sub_entries", []).append(ent)
        else:
            data["professional_experience"].append(ent)

    # headings and items the AI listed as unmapped
    for rid, frag in refs(plan.get("heading_ids")):
        it = by_id.get(rid)
        if it is not None and it["section"] is None and rid not in ks_ids and _words(it["text"]) <= 6:
            it["section"] = "heading"
    for u in plan.get("unmapped") or []:
        rid = u.get("id") if isinstance(u, dict) else u
        it = by_id.get(str(rid))
        if it is not None and it["section"] is None and str(rid) not in ks_ids:
            it["section"] = "review"
            it["review_reason"] = (u.get("reason") if isinstance(u, dict) else None) or "Marked as unmapped by the AI"

    # Key Points / Accomplishments / Highlights have no template heading: whatever the AI did not place in an
    # approved section goes to Professional Summary; Career Timeline repeats Experience and is listed for review.
    for it in sorted(items, key=lambda x: x["order"]):
        if it["id"] in ks_ids:
            continue
        if it["id"] in blocked:
            if it["section"] in (None, "review"):
                it["section"], it["review_reason"] = "review", blocked[it["id"]]
            continue
        if it.get("src_kind") in PLACE_IN_SUMMARY_KINDS and it["section"] in (None, "review"):
            it["section"], it["review_reason"] = "summary", None
            summary_pairs.append((it["order"], it["text"]))
            warn("EXTRA_SECTION_PLACED", "Source item %s (from an unapproved section) was placed under "
                 "Professional Summary; please confirm." % it["id"], [it["id"]])
        elif it.get("src_kind") == TIMELINE_KIND and it["section"] is None:
            it["section"], it["review_reason"] = "review", \
                "Career timeline repeats Professional Experience; not printed as a separate section"
    data["summary"] = [t for _, t in sorted(summary_pairs, key=lambda z: z[0])]

    # items the AI forgot: headings/labels, then recovery inside an entry's own span, else review
    for it in sorted(items, key=lambda x: x["order"]):
        if it["section"] is not None:
            continue
        if it["kind"] == "footer":
            it["section"], it["review_reason"] = "review", "Page footer text"
        elif _detect_heading(it, None)[0] or _is_label_only(it["text"]):
            it["section"] = "heading"
        else:
            hit = [sp for sp in spans if sp[0] < it["order"] < sp[1]]
            if len(hit) == 1:
                entry = hit[0][2]
                entry["responsibilities"].append(it["text"])
                it["section"] = "experience"
                warn("AI_RECOVERED", "Source item %s was missed by the AI and was added to the experience block "
                     "it sits inside." % it["id"], [it["id"]])
            else:
                it["section"], it["review_reason"] = "review", "Not classified by the AI"
    for sp in spans:                                      # keep source order after recovery
        resp = sp[2]["responsibilities"]
        order_of = {}
        for it in items:
            if it["section"] == "experience":
                order_of.setdefault(it["text"], it["order"])
        resp.sort(key=lambda t: order_of.get(t, 10 ** 9))

    if key_skills:
        warnings.append({"code": "KEY_SKILLS_PLACEMENT", "source_ids": sorted(ks_ids),
                         "message": "The candidate's 'Key Skills' block is printed inside Technical Skills "
                                    "(headings and wording unchanged)."})
    review_items = _collect_review(items, warnings)
    return data, review_items, warnings


# ════════════════════════════════════════════════════
# 6. PIPELINE
# ════════════════════════════════════════════════════

class AIUnavailable(Exception):
    """AI classification could not be completed. Generation must stop (no silent rule-based substitute)."""


def protected_words_from(data):
    """Words of names, titles, skills, certifications, products etc. that corrections must never touch."""
    texts = []
    for sk in data.get("technical_skills") or []:
        texts += [sk.get("category", ""), sk.get("detail", "")]
    for g in data.get("key_skills") or []:
        texts += [g.get("heading", "")] + list(g.get("items") or [])
    texts += list(data.get("certifications") or [])
    for e, _n in _all_entries(data):
        texts += [e.get(k, "") for k in ("company", "client", "role", "project", "technologies", "location",
                                         "duration")]
    texts += [data.get("name", ""), data.get("title", "")]
    return {w for t in texts for w in re.findall(r"[a-z0-9+#./-]{3,}", (t or "").lower())
            if w not in FUNCTION_WORDS}


def enforce_approved_sections(data):
    """
    STRICT SECTION ALLOWLIST (runs before every DOCX generation). Only approved keys survive.
    Legacy / AI-supplied key_points + accomplishments text is moved into Professional Summary unless the same
    text is already printed (no duplicates); career_timeline is dropped (it repeats experience); a legacy
    'projects' list becomes ordinary Professional Experience entries (no "Projects" heading).
    Returns (clean_data, notes).
    """
    data = data or {}
    notes = []
    clean = {k: data[k] for k in data if k in APPROVED_DATA_KEYS or k.startswith("_")}
    clean.setdefault("summary", [])
    clean.setdefault("professional_experience", [])
    clean["professional_experience"] = list(clean.get("professional_experience") or [])
    printed = Counter()
    for t in clean.get("summary") or []:
        printed[canon(t)] += 1
    for c in clean.get("certifications") or []:
        printed[canon(c)] += 1
    for e, _n in _all_entries(clean):
        for t in (e.get("responsibilities") or []) + (e.get("extra_lines") or []):
            printed[canon(t)] += 1
    for key in ("key_points", "accomplishments"):
        for t in data.get(key) or []:
            if isinstance(t, str) and t.strip() and printed[canon(t)] == 0:
                clean["summary"] = list(clean["summary"]) + [t]
                printed[canon(t)] += 1
                notes.append("%s text moved into Professional Summary" % key)
            elif isinstance(t, str) and t.strip():
                notes.append("%s text already printed elsewhere; not repeated" % key)
    if data.get("career_timeline"):
        notes.append("career_timeline not printed (repeats Professional Experience)")
    for e in data.get("projects") or []:
        clean["professional_experience"].append(e)
        notes.append("projects list merged into Professional Experience (no Projects heading)")
    return clean, notes


def _entry_count(data):
    return sum(1 for _ in _all_entries(data))


def _finalize(items, data, review_items, warnings, corrections, validation, engine, ai, plan):
    public_items = [{k: v for k, v in i.items() if not k.startswith("_")} for i in items]
    data["_source"] = {"items": public_items}
    data["_review_items"] = review_items
    data["_warnings"] = warnings
    data["_corrections"] = corrections
    data["_spelling_flags"] = spelling_flags(items) if engine == "rules" else []
    data["_validation"] = validation
    data["_plan"] = plan
    data["_ai"] = {"engine": engine, "model": getattr(ai, "model", None) if ai else None,
                   "corrections_proposed": len(corrections),
                   "corrections_applied": sum(1 for c in corrections if c["status"] in ("applied", "approved_by_reviewer"))}
    data.setdefault("_ai_labels", [])
    return data


def build_source_model(filename, file_bytes, key_skills=None, key_skill_cells=None, ai=None,
                       allow_rules_fallback=False):
    """
    extraction -> AI understanding (references to source ids) -> Python resolver -> AI correction proposals ->
    Python safety guard -> integrity validation.

    AI is REQUIRED: if it is not configured, fails, or returns nothing usable, AIUnavailable is raised and no
    resume is produced. Only with allow_rules_fallback=True (controlled recovery, NSIGHT_ALLOW_RULES_FALLBACK=1)
    is the rule-based mapper used - and then the validation carries a blocking AI_NOT_USED error so the output
    cannot be downloaded without an authorised reviewer's override.
    """
    import copy
    items = extract_source_items(filename, file_bytes)
    for it in items:
        it["original_text"] = it["text"]
    ks_ids = preassign_key_skills(items, key_skill_cells or set())
    plan, pre_warnings, engine = None, [], "ai"

    def ai_failed(reason):
        if not allow_rules_fallback:
            raise AIUnavailable(reason)
        pre_warnings.append({"code": "AI_FALLBACK", "source_ids": [],
                             "message": reason + " The rule-based mapper was used for controlled recovery - "
                                                 "the result must be reviewed by an authorised user."})

    if ai is None:
        ai_failed("AI is not configured (OPENAI_API_KEY missing).")
    else:
        try:
            plan = ai.plan([i for i in items if i["id"] not in ks_ids])
            if not isinstance(plan, dict):
                raise ValueError("AI returned no usable plan")
        except Exception as e:                                  # never include secrets in the message
            plan = None
            ai_failed("AI classification failed (%s %s)." % (type(e).__name__, getattr(e, "status_code", "")))

    def run_map():
        reset_sections(items)
        if plan is not None:
            return apply_plan(plan, items, key_skills, ks_ids)
        return map_resume(items, key_skills, key_skill_cells)

    data, review_items, warnings = run_map()
    if plan is not None:
        if not (data["summary"] or data["technical_skills"] or data["professional_experience"]
                or data["certifications"] or data["education"]):
            plan = None
            ai_failed("The AI classification mapped no content.")
            data, review_items, warnings = run_map()
        else:                                                  # controlled cross-check against the rules
            rule_items = copy.deepcopy(items)
            reset_sections(rule_items)
            rdata, _, _ = map_resume(rule_items, key_skills, key_skill_cells)
            if _entry_count(rdata) != _entry_count(data):
                warnings.append({"code": "AI_RULE_MISMATCH", "source_ids": [],
                                 "message": "The AI found %d experience block(s), the rule-based check found %d. "
                                            "Please verify the experience section." % (_entry_count(data),
                                                                                       _entry_count(rdata))})
    if plan is None:
        engine = "rules-recovery"

    # spelling / grammar: AI proposes, Python guard decides
    corrections = []
    if ai is not None and plan is not None:
        try:
            correctable = find_correctable(data, items)
            batch = [{"id": i["id"], "text": i["text"]} for i in items if i["id"] in correctable]
            proposals = []
            for k in range(0, len(batch), 80):
                proposals.extend(ai.corrections(batch[k:k + 80]) or [])
            corrections = apply_corrections(items, proposals, correctable, protected_words_from(data))
            if any(c["status"] == "applied" for c in corrections):
                data, review_items, warnings = run_map()       # rebuild from the corrected item texts
        except Exception as e:
            if not allow_rules_fallback:
                raise AIUnavailable("AI spelling/grammar check failed (%s %s)." % (
                    type(e).__name__, getattr(e, "status_code", "")))
            pre_warnings.append({"code": "AI_CORRECTIONS_SKIPPED", "source_ids": [],
                                 "message": "Spelling/grammar check by the AI could not be completed."})
    if any(c["status"] == "needs_review" for c in corrections):
        warnings.append({"code": "CORRECTIONS_NEED_REVIEW", "source_ids": [c["id"] for c in corrections
                                                                          if c["status"] == "needs_review"],
                         "message": "Some proposed corrections were not applied automatically; please review "
                                    "them in _corrections."})

    validation = validate_integrity(data, items)
    if engine == "rules-recovery":
        validation["errors"].append({"code": "AI_NOT_USED", "source_ids": [], "text": None,
                                     "message": "AI classification was not used; the structure was produced by the "
                                                "rule-based recovery mapper and needs authorised review."})
        validation["ok"] = False
    return _finalize(items, data, review_items, pre_warnings + warnings, corrections, validation, engine, ai, plan)


def apply_approved_corrections(data, approve_indices, reviewer="reviewer"):
    """
    A human approves proposed corrections that were flagged needs_review. The page is rebuilt from the source
    items + the stored AI plan (no new AI call), the approved edits are applied, and the result is re-validated.
    """
    src = (data or {}).get("_source", {}).get("items")
    plan = (data or {}).get("_plan")
    if not src or not isinstance(plan, dict):
        raise ValueError("The source items / AI plan are missing; re-format the resume first.")
    items = copy_items = [dict(i) for i in src]
    by_id = {i["id"]: i for i in items}
    ks_ids = {i["id"] for i in items if i.get("section") == "key_skills"
              or (i.get("section") == "heading" and i.get("table_pos") is not None
                  and norm_heading(i["text"]) in KEY_SKILLS_LABELS)}
    for i in items:
        i["_ks"] = i["id"] in ks_ids
        i["_tpos"] = []
    corrections = [dict(c) for c in (data.get("_corrections") or [])]
    for idx in approve_indices:
        if not isinstance(idx, int) or not (0 <= idx < len(corrections)):
            continue
        c = corrections[idx]
        it = by_id.get(c.get("id"))
        if c.get("status") != "needs_review" or it is None or not c.get("find") or c["find"] not in it["text"]:
            continue
        it["text"] = it["text"].replace(c["find"], c["replace"], 1)
        it["approved_change"] = True
        c["status"], c["note"] = "approved_by_reviewer", "approved by %s" % reviewer
    key_skills = data.get("key_skills") or []
    reset_sections(items)
    new, review_items, warnings = apply_plan(plan, items, key_skills, ks_ids)
    validation = validate_integrity(new, items)
    out = _finalize(items, new, review_items, warnings, corrections, validation,
                    (data.get("_ai") or {}).get("engine", "ai"), None, plan)
    for k in ("region", "practice"):
        if data.get(k):
            out[k] = data[k]
    out["_ai"] = dict(data.get("_ai") or {}, corrections_applied=sum(
        1 for c in corrections if c["status"] in ("applied", "approved_by_reviewer")))
    return out

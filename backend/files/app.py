from flask import Flask, request, jsonify, send_file
from flask_cors import CORS
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os, io, sys, shutil, subprocess, tempfile, traceback, hmac, re
import sys
from pathlib import Path

PROJECT_ROOT = str(Path(__file__).resolve().parent.parent)

if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)
import sharepoint
from source_content import (build_source_model, validate_integrity, apply_approved_corrections,
                            enforce_approved_sections, ExtractionIncomplete, AIUnavailable)
from ai_understanding import OpenAIProvider
from output_verification import verify_pdf_matches_docx, audit_sections, verify_template_preserved

try:                                    # load credentials (SharePoint etc.) from the project's .env, if present
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

app = Flask(__name__)
CORS(app)

# AI (OpenAI) understands and classifies the resume, but only returns REFERENCES to the original text; Python
# builds the document from the source and validates it. Key comes from the environment / .env - never hard-coded.
#   OPENAI_API_KEY, NSIGHT_OPENAI_MODEL (default gpt-5.4-mini)
#   NSIGHT_AI_REQUIRED=1 (default)  AI failure -> error, nothing is generated. There is NO silent rule-based substitute.
#   NSIGHT_ALLOW_RULES_FALLBACK=1   developer/recovery only: use the rule-based mapper when the AI is down; the
#                                   result is then blocked from download until an authorised reviewer overrides.
#   NSIGHT_OVERRIDE_TOKEN           lets an authorised reviewer download a resume whose integrity check failed
AI = OpenAIProvider.from_env()
AI_REQUIRED = os.getenv("NSIGHT_AI_REQUIRED", "1") != "0"
ALLOW_RULES_FALLBACK = os.getenv("NSIGHT_ALLOW_RULES_FALLBACK", "0") == "1" and not AI_REQUIRED
# Project root: backend folder (one level above files/)
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
# The official Nsight resume template. Every resume is built ON this file, so the header (logo, "Nsight, Inc.",
# email), footer (head-office address, website), page setup, fonts and bullet styles are always exactly the
# template's. To adopt a new version of the template, just replace this file.
TEMPLATE_PATH      = os.path.join(BASE_DIR, "Nsight__Sample_Resume_Template.docx")
# Optional practice logos (SAP, Oracle, Salesforce ...): drop files named sap.png / oracle.jpg / salesforce.png ...
PRACTICE_LOGO_DIR  = os.path.join(BASE_DIR, "practice_logos")

# The final document contains ONLY the approved Nsight sections: Name, Designation, Professional Summary,
# Technical Skills, Certification, Professional Experience, Education. Key Points / Accomplishments / Key Skills /
# Career Timeline / Projects are never printed as headings (see enforce_approved_sections and audit_sections).

# ── Startup check ──
print(f"[STARTUP] BASE_DIR  : {BASE_DIR}")
print(f"[STARTUP] Template  : {TEMPLATE_PATH} → exists={os.path.exists(TEMPLATE_PATH)}")
print(f"[STARTUP] Practice logos: {PRACTICE_LOGO_DIR} → exists={os.path.isdir(PRACTICE_LOGO_DIR)}")
print(f"[STARTUP] AI enabled: {AI is not None} (model={getattr(AI, 'model', None)}) required={AI_REQUIRED} "
      f"rules_fallback={ALLOW_RULES_FALLBACK}")
if not os.path.exists(TEMPLATE_PATH):
    print("[STARTUP][ERROR] The official Nsight template is missing - no resume can be generated until "
          f"{TEMPLATE_PATH} is in place.")
print(f"[STARTUP] Override token configured: {bool(os.getenv('NSIGHT_OVERRIDE_TOKEN'))}")

# ════════════════════════════════════════════════════
# DATA NORMALIZER  (fixes: 'list' object has no attribute 'strip')
# ════════════════════════════════════════════════════

def to_text(v):
    """Always return a clean string."""
    if v is None:
        return ""
    if isinstance(v, str):
        return v.strip()
    if isinstance(v, (list, tuple)):
        return ", ".join(t for t in (to_text(x) for x in v) if t)
    if isinstance(v, dict):
        return ", ".join(f"{k}: {to_text(x)}" for k, x in v.items() if to_text(x))
    return str(v).strip()


def to_list(v):
    """Always return a list of non-empty strings."""
    if v is None:
        return []
    if isinstance(v, str):
        return [v.strip()] if v.strip() else []
    if isinstance(v, (list, tuple)):
        return [t for t in (to_text(x) for x in v) if t]
    return [to_text(v)]


def normalize_resume(d):
    d, _notes = enforce_approved_sections(d or {})      # strict allowlist: unapproved sections never survive
    out = {k: to_text(d.get(k)) for k in ["name", "title", "email", "phone", "location"]}
    # Optional, set by the TA team (not by the AI): used for the file name and the header practice logo
    out["region"]   = to_text(d.get("region"))
    out["practice"] = to_text(d.get("practice"))
    out["summary"]        = to_list(d.get("summary"))
    out["certifications"] = to_list(d.get("certifications"))

    skills = []
    for s in d.get("technical_skills") or []:
        if isinstance(s, dict):
            sk = {"category": to_text(s.get("category")), "detail": to_text(s.get("detail"))}
            if s.get("parts"):
                sk["parts"] = to_list(s.get("parts"))          # verbatim source fragments of "detail"
            skills.append(sk)
        else:
            skills.append({"category": "", "detail": to_text(s)})
    out["technical_skills"] = skills
    
    # Key Skills: an ordered list of {"heading", "items"} groups, keeping EVERY heading found in the
    # candidate's resume (no predefined heading list). A legacy {heading: [items]} dict is also accepted.
    key_skills = d.get("key_skills") or []
    if isinstance(key_skills, dict):
        key_skills = [{"heading": k, "items": v} for k, v in key_skills.items()]
    groups = []
    for g in key_skills if isinstance(key_skills, (list, tuple)) else []:
        if not isinstance(g, dict):
            continue
        heading, items = to_text(g.get("heading")), to_list(g.get("items"))
        if heading or items:
            groups.append({"heading": heading, "items": items})
    out["key_skills"] = groups


    edu = []
    for e in d.get("education") or []:
        if isinstance(e, dict):
            edu.append({k: to_text(e.get(k)) for k in ["institution", "location", "year", "degree"]})
        else:
            edu.append({"institution": to_text(e), "location": "", "year": "", "degree": ""})
    out["education"] = edu

    def norm_entries(items):
        res = []
        for it in items or []:
            if not isinstance(it, dict):
                continue
            entry = {k: to_text(it.get(k)) for k in
                     ["duration", "role", "company", "location", "project",
                      "client", "technologies"]}
            # about_client may hold several source lines separated by "\n" - keep them, do not flatten
            ac = it.get("about_client")
            entry["about_client"] = "\n".join(to_list(ac)) if isinstance(ac, (list, tuple)) else \
                (ac.strip() if isinstance(ac, str) else to_text(ac))
            entry["header_lines"]     = to_list(it.get("header_lines"))   # unlabelled header lines, verbatim
            entry["extra_lines"]      = to_list(it.get("extra_lines"))    # e.g. "Project Description: ...", verbatim
            entry["responsibilities"] = to_list(it.get("responsibilities"))
            if it.get("sub_entries"):                                          # project blocks nested in an employer
                entry["sub_entries"] = norm_entries(it.get("sub_entries"))
            res.append(entry)
        return res

    out["professional_experience"] = norm_entries(d.get("professional_experience"))

    # Source-preservation metadata (original items, review list, validation) travels with the data unchanged
    for k in ("_source", "_review_items", "_warnings", "_spelling_flags", "_validation", "_corrections", "_ai",
              "_ai_labels", "_plan"):
        if k in d:
            out[k] = d[k]
    return out

import re

def build_download_name(data, fallback="resume", region=None):
    """
    Nsight file-naming convention (no extension): Nsight_CandidateName_JobTitle_Region
    e.g. Nsight_JohnSmith_NetworkEngineer_Onsite. Special characters and spaces are removed.
    A part that is not known (e.g. no region chosen) is left out rather than invented.
    """
    def clean(s):
        return re.sub(r"[\W_]+", "", to_text(s))          # keep letters/digits only

    region = to_text(region) or to_text(data.get("region"))
    if region.lower() in ("onsite", "offshore"):
        region = region.capitalize()
    parts = [clean(data.get("name")), clean(data.get("title")), clean(region)]
    parts = [p for p in parts if p]
    if parts:
        return "_".join(["Nsight"] + parts)
    return "Nsight_" + (clean(fallback) or "Resume")


def build_db_row(data):
    """Builds the row dict for the SharePoint candidate database from normalized resume data."""
    skills = data.get("technical_skills", [])
    skills_text = "; ".join(
        f"{s.get('category')}: {s.get('detail')}" if s.get('category') else s.get('detail', '')
        for s in skills if s.get('detail') or s.get('category')
    )
    return {
        "Name": data.get("name", ""),
        "Role": data.get("title", ""),
        "Email": data.get("email", ""),
        "Phone": data.get("phone", ""),
        "Location": data.get("location", ""),
        "Technical Skills": skills_text,
    }



# ════════════════════════════════════════════════════
# KEY SKILLS TABLE EXTRACTION  (existing logic, unchanged)
# ════════════════════════════════════════════════════

KEY_SKILLS_LABELS = {"key skills", "key skill"}


def _norm_label(s):
    return " ".join((s or "").lower().replace(":", " ").split())


def _cell_items(cell):
    """Every non-empty line of a cell, in order. Line breaks inside a paragraph are separate items."""
    items = []
    for paragraph in cell.paragraphs:
        for line in paragraph.text.splitlines():
            line = re.sub(r"^\s*(?:[\u2022\u25CF\u25AA\u25E6\u00B7]|[-\u2013\u2014](?=\s))\s*", "", line).strip()
            if line:
                items.append(line)
    return items


def extract_key_skills_from_docx(file_bytes):
    """
    Finds the 'Key Skills' block of a multi-column DOCX layout:
        [ Key Skills ]                       <- label row (single cell)
        [ Heading A ][ Heading B ] ...       <- heading row (any number of columns, any heading text)
        [ items A   ][ items B   ] ...       <- one or more content rows
    Returns (groups, used_cells):
        groups     = [{"heading": <text exactly as in the resume>, "items": [<each line>]}, ...] in
                     left-to-right order. No heading is predefined, renamed, merged or dropped.
        used_cells = {(table_index, row_index, first_grid_col)} of every cell consumed, so the caller can
                     keep them out of the AI text (otherwise the AI would repeat them elsewhere).
    Returns ([], set()) when the resume has no such block.
    """
    from docx import Document

    try:
        doc = Document(io.BytesIO(file_bytes))
    except Exception as e:
        print(f"Key Skills extraction failed: {e}")
        return [], set()

    for ti, table in enumerate(doc.tables):
        # rows[ri] = [(first_col, last_col, cell), ...] for the distinct cells of that row
        rows = []
        for row in table.rows:
            spans = {}
            for ci, cell in enumerate(row.cells):
                if cell._tc in spans:
                    spans[cell._tc][1] = ci
                else:
                    spans[cell._tc] = [ci, ci, cell]
            rows.append([tuple(v) for v in spans.values()])

        def filled(r):
            return [c for c in rows[r] if c[2].text.strip()]

        for ri in range(len(rows)):
            lab = filled(ri)
            if len(lab) != 1 or _norm_label(lab[0][2].text) not in KEY_SKILLS_LABELS:
                continue

            # heading row = next row that has 2+ filled cells (blank spacer rows are skipped)
            hr = ri + 1
            while hr < len(rows) and not filled(hr):
                hr += 1
            if hr >= len(rows) or len(filled(hr)) < 2:
                continue
            heads = filled(hr)

            # content rows = following rows that still have 2+ filled cells
            content_rows = []
            r = hr + 1
            while r < len(rows) and len(filled(r)) >= 2:
                content_rows.append(r)
                r += 1
            if not content_rows:
                continue

            groups = [{"heading": " ".join(c[2].text.split()), "items": []} for c in heads]
            used = {(ti, ri, lab[0][0])}
            used.update((ti, hr, c[0]) for c in heads)
            for cr in content_rows:
                for first, last, cell in filled(cr):
                    # attach to the heading whose grid columns overlap this cell the most
                    best = max(range(len(heads)),
                               key=lambda i: min(last, heads[i][1]) - max(first, heads[i][0]))
                    groups[best]["items"].extend(_cell_items(cell))
                    used.add((ti, cr, first))
            if any(g["items"] for g in groups):
                return groups, used

    return [], set()



# ════════════════════════════════════════════════════
# DOCX GENERATION — BUILT ON THE OFFICIAL NSIGHT TEMPLATE
# ════════════════════════════════════════════════════

_MONTHS = {m: i for i, m in enumerate(
    ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], 1)}
_DATE_RE    = re.compile(r"(?:(\d{1,2})\s*/\s*(\d{4}))|(?:\b([A-Za-z]{3,9})\.?,?\s*(\d{4}))|(?:\b((?:19|20)\d{2})\b)")
_PRESENT_RE = re.compile(r"\b(present|till\s*date|till\s*now|to\s*date|current|currently|ongoing|now)\b", re.I)


def _duration_key(text):
    """(start, end) as comparable month numbers, or None when the duration can't be read reliably."""
    text = to_text(text)
    points = []
    for m in _DATE_RE.finditer(text):
        if m.group(1):
            month, year = int(m.group(1)), int(m.group(2))
        elif m.group(3):
            month, year = _MONTHS.get(m.group(3)[:3].lower()), int(m.group(4))
            if not month:
                continue
        else:
            month, year = 1, int(m.group(5))
        if not 1 <= month <= 12:
            return None
        points.append(year * 12 + month)
    if not points:
        return None
    end = float("inf") if _PRESENT_RE.search(text) else points[-1]
    return points[0], end


def sort_reverse_chronological(entries):
    """
    Nsight guideline: most recent experience first. Entries are re-ordered ONLY when every entry's duration
    can be read; otherwise the resume's own order is kept (nothing is guessed).
    """
    if len(entries) < 2:
        return entries
    keys = [_duration_key(e.get("duration")) for e in entries]
    if any(k is None for k in keys):
        return entries
    order = sorted(range(len(entries)), key=lambda i: (keys[i][1], keys[i][0]), reverse=True)
    return [entries[i] for i in order]


def find_practice_logo(practice):
    """Path of practice_logos/<practice>.(png|jpg|jpeg) - matched ignoring case/spaces - or None."""
    key = re.sub(r"[\W_]+", "", to_text(practice)).lower()
    if not key or not os.path.isdir(PRACTICE_LOGO_DIR):
        return None
    for fn in sorted(os.listdir(PRACTICE_LOGO_DIR)):
        stem, ext = os.path.splitext(fn)
        if ext.lower() in (".png", ".jpg", ".jpeg") and re.sub(r"[\W_]+", "", stem).lower() == key:
            return os.path.join(PRACTICE_LOGO_DIR, fn)
    return None


def add_practice_logo_to_header(doc, logo_path):
    """
    Puts the practice logo in the header right after the Nsight logo, at the same height, and removes just
    enough of the template's spacing tabs so "Nsight, Inc." stays where the template has it.
    """
    from docx.shared import Inches
    from docx.image.image import Image as DocxImage
    from docx.oxml.ns import qn

    hdr_p = doc.sections[0].header.paragraphs[0]
    runs = hdr_p._p.findall(qn("w:r"))
    logo_run = next((r for r in runs if r.find(qn("w:drawing")) is not None), None)
    if logo_run is None:
        return False

    img = DocxImage.from_file(logo_path)
    height = Inches(0.4375)                                  # same height as the Nsight logo in the template
    width = int(height * img.px_width / img.px_height)
    pic_run = hdr_p.add_run()
    pic_run.add_picture(logo_path, width=width, height=height)
    gap_run = hdr_p.add_run("   ")
    logo_run.addnext(gap_run._r)                             # [Nsight logo][gap][practice logo] ...
    gap_run._r.addnext(pic_run._r)

    # Template spaces "Nsight, Inc." with 8 tab characters (0.5" stops, text at 5.0"); keep it at 5.0".
    tab_runs = [r for r in hdr_p._p.findall(qn("w:r"))
                if r.find(qn("w:tab")) is not None and r.find(qn("w:t")) is None]
    used_in = 1.3125 + width / 914400.0 + 0.3
    first_stop = -(-used_in // 0.5) * 0.5
    keep = max(1, int(round((5.0 - first_stop) / 0.5)))      # tabs between the last stop and 5.0" (+1 in text run)
    for r in tab_runs[:max(0, len(tab_runs) - keep)]:
        r.getparent().remove(r)
    return True


def _find_bullet_num_id(doc):
    """numId of a bullet list defined in the template (the one its own bullets use), or None."""
    from docx.oxml.ns import qn
    try:
        numbering = doc.part.numbering_part.element
    except Exception:
        return None
    bullet_abs = set()
    for an in numbering.findall(qn("w:abstractNum")):
        lvl = an.find(qn("w:lvl"))
        fmt = lvl.find(qn("w:numFmt")) if lvl is not None else None
        if fmt is not None and fmt.get(qn("w:val")) == "bullet":
            bullet_abs.add(an.get(qn("w:abstractNumId")))
    bullet_nums = []
    for n in numbering.findall(qn("w:num")):
        a = n.find(qn("w:abstractNumId"))
        if a is not None and a.get(qn("w:val")) in bullet_abs:
            bullet_nums.append(int(n.get(qn("w:numId"))))
    for p in doc.paragraphs:
        pPr = p._p.pPr
        if pPr is not None and pPr.numPr is not None and pPr.numPr.numId is not None \
                and pPr.numPr.numId.val in bullet_nums:
            return pPr.numPr.numId.val
    return bullet_nums[0] if bullet_nums else None


def generate_nsight_docx(data, practice=None):
    data = normalize_resume(data)   # guarantees strings/lists everywhere

    from docx import Document
    from docx.shared import Pt, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    if not os.path.exists(TEMPLATE_PATH):
        raise FileNotFoundError(f"Nsight template not found: {TEMPLATE_PATH}")

    data, _notes = enforce_approved_sections(data)      # allowlist again, right before rendering
    FONT, SIZE = "Calibri", 11            # guidelines: Calibri 11 pt for headings and bullet content
    LEFT, CENTER, JUSTIFY = WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.JUSTIFY

    # Open the template itself: header, footer, page setup, styles and bullet numbering all come from it.
    doc = Document(TEMPLATE_PATH)
    bullet_num_id = _find_bullet_num_id(doc)

    # Don't leak the template author's personal metadata into every candidate resume
    props = doc.core_properties
    props.author, props.last_modified_by, props.title = "Nsight", "Nsight", data.get("name", "")
    props.comments = props.subject = props.keywords = ""

    practice_logo = find_practice_logo(practice or data.get("practice"))
    if practice_logo:
        add_practice_logo_to_header(doc, practice_logo)
    elif (practice or data.get("practice")):
        print(f"[WARN] No logo found in {PRACTICE_LOGO_DIR} for practice '{practice or data.get('practice')}'")

    # Remove the template's sample text, keep its page setup (sectPr)
    body = doc.element.body
    for el in list(body):
        if el.tag != qn("w:sectPr"):
            body.remove(el)

    # ─────────────────────────────────────────
    # HELPERS  (paragraph spacing before/after 0 pt, single line spacing, as the guidelines require)
    # ─────────────────────────────────────────
    state = {"last_blank": True}

    def new_para(style=None, align=None, keep_next=False):
        p = doc.add_paragraph(style=style) if style else doc.add_paragraph()
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.line_spacing = 1.0
        if align is not None:
            p.alignment = align
        if keep_next:
            pf.keep_with_next = True
        state["last_blank"] = False
        return p

    def run(p, text, bold=False):
        r = p.add_run(text)
        r.bold = bold
        r.font.name = FONT
        r.font.size = Pt(SIZE)
        return r

    def blank(keep_next=False):
        if state["last_blank"]:
            return
        new_para(keep_next=keep_next)
        state["last_blank"] = True

    def heading(title):
        blank(keep_next=True)
        run(new_para(keep_next=True), title, bold=True)

    def bullet(parts, justify=False, keep_next=False):
        """parts = text or [(text, bold), ...]"""
        if isinstance(parts, str):
            parts = [(parts, False)]
        p = new_para(style="List Paragraph", align=JUSTIFY if justify else None, keep_next=keep_next)
        if bullet_num_id is not None:
            numPr = p._p.get_or_add_pPr().get_or_add_numPr()
            numPr.get_or_add_ilvl().val = 0
            numPr.get_or_add_numId().val = bullet_num_id
        else:                                             # template without a bullet list: typed bullet
            p.paragraph_format.left_indent = Inches(0.5)
            p.paragraph_format.first_line_indent = Inches(-0.25)
            run(p, "\u2022\t")
        for text, bold in parts:
            run(p, text, bold=bold)
        return p

    def underline_border(p):
        pBdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        for k, v in (("val", "single"), ("sz", "4"), ("space", "1"), ("color", "auto")):
            bottom.set(qn(f"w:{k}"), v)
        pBdr.append(bottom)
        p._p.get_or_add_pPr().insert_element_before(
            pBdr, "w:shd", "w:tabs", "w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap", "w:overflowPunct",
            "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN", "w:bidi", "w:adjustRightInd", "w:snapToGrid",
            "w:spacing", "w:ind", "w:contextualSpacing", "w:mirrorIndents", "w:suppressOverlap", "w:jc",
            "w:textDirection", "w:textAlignment", "w:textboxTightWrap", "w:outlineLvl", "w:divId", "w:cnfStyle",
            "w:rPr", "w:sectPr", "w:pPrChange")

    # ─────────────────────────────────────────
    # CANDIDATE NAME / DESIGNATION  (bold, centred, rule underneath - as in the template)
    # ─────────────────────────────────────────
    p_name = new_para(align=CENTER)
    run(p_name, data.get("name", ""), bold=True)
    underline_border(p_name)
    if data.get("title"):
        p_title = new_para(align=CENTER)
        run(p_title, data["title"], bold=True)
        underline_border(p_title)

    # ─────────────────────────────────────────
    # PROFESSIONAL SUMMARY
    # ─────────────────────────────────────────
    if data.get("summary"):
        heading("Professional Summary:")
        for line in data["summary"]:
            bullet(line, justify=True)

    def key_skill_groups():
        """The candidate's own Key Skills block: every heading and item exactly as written (heading + bullets)."""
        for group in data["key_skills"]:
            if group.get("heading"):
                run(new_para(keep_next=True), group["heading"], bold=True)
            for item in group.get("items", []):
                bullet(item)

    # ─────────────────────────────────────────
    # TECHNICAL SKILLS  (bold category, then details)
    # ─────────────────────────────────────────
    key_skills_in_tech = bool(data.get("key_skills"))      # printed inside Technical Skills, never as its own section
    if data.get("technical_skills") or key_skills_in_tech:
        generic = {"technical skills", "technical skill", "skills", "skill"}
        rows = []
        for skill in data["technical_skills"]:
            detail, cat = skill.get("detail", ""), skill.get("category", "")
            if not cat or cat.lower() in generic:
                if detail:
                    rows.append([(detail, False)])
            else:
                rows.append([(cat, True), ((": " + detail) if detail else "", False)])
        if rows or key_skills_in_tech:
            heading("Technical Skills:")
            for parts in rows:
                bullet(parts)
            if key_skills_in_tech:                       # candidate's Key Skills block, wording unchanged
                key_skill_groups()

    # ─────────────────────────────────────────
    # CERTIFICATION
    # ─────────────────────────────────────────
    if data.get("certifications"):
        heading("Certification:")
        for c in data["certifications"]:
            bullet(c)

    # ─────────────────────────────────────────
    # PROFESSIONAL EXPERIENCE  (reverse chronological; Project Title / Client Name / Designation blocks)
    # ─────────────────────────────────────────
    def experience_block(item):
        lines = []                      # (label, value): label None = print the source line as it is
        for label, key in (("Project Title", "project"), ("Company Name", "company"), ("Client Name", "client"),
                           ("Location", "location"), ("Designation", "role"), ("Platform", "technologies")):
            if item.get(key):
                lines.append((label, item[key]))
        for hl in item.get("header_lines", []):
            lines.append((None, hl))
        duration = item.get("duration", "")
        about = item.get("about_client", "")
        extras = item.get("extra_lines", [])
        resps = item.get("responsibilities", [])
        if not (lines or duration or about or extras or resps):
            return

        blank(keep_next=True)
        inline_duration = ""
        if not lines:
            lines = [("Duration", duration)]
        elif duration:
            if len(lines[0][0] or "") + len(lines[0][1]) + len(duration) <= 80:
                inline_duration = duration                     # right margin of the first line, as in the template
            else:
                lines.insert(1, ("Duration", duration))        # too long for one line: its own line
        for i, (label, value) in enumerate(lines):
            p = new_para(keep_next=True)
            run(p, f"{label}: {value}" if label else value, bold=True)
            if i == 0 and inline_duration:
                p.paragraph_format.tab_stops.add_tab_stop(Inches(6.5), WD_TAB_ALIGNMENT.RIGHT)
                run(p, "\t" + inline_duration, bold=True)
        if about:
            blank(keep_next=True)
            run(new_para(keep_next=True), "About Client:", bold=True)
            for about_line in about.split("\n"):
                if about_line.strip():
                    run(new_para(align=JUSTIFY), about_line)
        if extras:
            blank(keep_next=True)
            for extra_line in extras:
                run(new_para(align=JUSTIFY), extra_line)
        if resps:
            blank(keep_next=True)
            run(new_para(keep_next=True), "Responsibilities:", bold=True)
            for r in resps:
                bullet(r, justify=True)
        blank()
        for sub in item.get("sub_entries", []):          # project blocks stay inside their employer's entry
            experience_block(sub)

    experience = sort_reverse_chronological(data.get("professional_experience", []))
    if experience:
        heading("Professional Experience:")
        for item in experience:
            experience_block(item)

    # ─────────────────────────────────────────
    # EDUCATION  (last, as in the template)
    # ─────────────────────────────────────────
    education = []
    for edu in data.get("education", []):
        text = ", ".join(x for x in (edu.get("institution", ""), edu.get("location", ""),
                                     edu.get("year", ""), edu.get("degree", "")) if x)
        if text:
            education.append(text)
    if education:
        heading("Education:")
        for text in education:
            bullet(text)

    # A body must not end on an empty paragraph we added; drop a trailing blank
    last = doc.paragraphs[-1] if doc.paragraphs else None
    if last is not None and not last.text.strip() and last._p.find(qn("w:drawing")) is None and len(doc.paragraphs) > 1:
        last._p.getparent().remove(last._p)

    # ── Save ──
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


# ════════════════════════════════════════════════════
# DOCX → PDF
# ════════════════════════════════════════════════════

def convert_docx_to_pdf(docx_path, pdf_path):
    """
    Windows/macOS  → Microsoft Word via docx2pdf (needs Word installed)
    Linux/other    → LibreOffice (soffice) fallback
    """
    if sys.platform.startswith("win") or sys.platform == "darwin":
        com_ready = False
        if sys.platform.startswith("win"):
            import pythoncom            # pip install pywin32
            pythoncom.CoInitialize()    # REQUIRED inside Flask request threads
            com_ready = True
        try:
            from docx2pdf import convert
            convert(docx_path, pdf_path)   # pass BOTH paths
        finally:
            if com_ready:
                pythoncom.CoUninitialize()
    else:
        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if not soffice:
            raise RuntimeError("LibreOffice not found. Install it: sudo apt install libreoffice")
        out_dir = os.path.dirname(pdf_path)
        subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", out_dir, docx_path],
            check=True, timeout=120
        )
        produced = os.path.splitext(docx_path)[0] + ".pdf"
        if produced != pdf_path and os.path.exists(produced):
            os.replace(produced, pdf_path)

    if not os.path.exists(pdf_path):
        raise RuntimeError("PDF was not generated")



def _convert_doc_with_libreoffice(file_bytes):
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RuntimeError("LibreOffice not found.")
    with tempfile.TemporaryDirectory() as tmp_dir:
        src = os.path.join(tmp_dir, "input.doc")
        with open(src, "wb") as f:
            f.write(file_bytes)
        subprocess.run([soffice, "--headless", "--convert-to", "docx", "--outdir", tmp_dir, src],
                       check=True, timeout=120)
        out = os.path.join(tmp_dir, "input.docx")
        if not os.path.exists(out):
            raise RuntimeError("DOCX conversion failed.")
        with open(out, "rb") as f:
            return f.read()


def convert_doc_to_docx(file_bytes):
    """Convert legacy .doc to .docx: Microsoft Word on Windows, LibreOffice elsewhere / as fallback."""
    if sys.platform.startswith("win"):
        try:
            return _convert_doc_with_word(file_bytes)
        except Exception as e:
            print(f"[DOC] Word conversion failed ({e}); trying LibreOffice")
    return _convert_doc_with_libreoffice(file_bytes)


def _convert_doc_with_word(file_bytes):
    """Convert legacy .doc files to .docx using Microsoft Word."""

    import pythoncom
    import win32com.client

    with tempfile.TemporaryDirectory() as tmp_dir:
        source_path = os.path.join(tmp_dir, "input.doc")
        output_path = os.path.join(tmp_dir, "converted.docx")

        with open(source_path, "wb") as f:
            f.write(file_bytes)

        pythoncom.CoInitialize()
        word = None
        document = None

        try:
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0

            document = word.Documents.Open(
                os.path.abspath(source_path),
                ReadOnly=True,
                AddToRecentFiles=False
            )

            # 16 = Word Document (.docx)
            document.SaveAs2(
                os.path.abspath(output_path),
                FileFormat=16
            )

            document.Close(False)
            document = None

            if not os.path.exists(output_path):
                raise RuntimeError("DOCX conversion failed.")

            with open(output_path, "rb") as f:
                return f.read()

        finally:
            if document is not None:
                document.Close(False)

            if word is not None:
                word.Quit()

            pythoncom.CoUninitialize()



# ════════════════════════════════════════════════════
# SHARED HELPERS
# ════════════════════════════════════════════════════

class IntegrityError(Exception):
    """The data to be printed differs from the original resume content. Carries the validation report."""
    def __init__(self, report):
        super().__init__("Content integrity check failed")
        self.report = report


def process_resume(filename, file_bytes):
    """
    Hybrid pipeline: extraction -> AI classification (source references) -> Python resolver -> AI spelling/grammar
    proposals + Python safety guard -> integrity validation. Facts are never generated by the AI.
    Returns (data, error_message, http_status).
    """
    lower = filename.lower()

    # Convert legacy Word DOC to DOCX first
    if lower.endswith(".doc"):
        try:
            file_bytes = convert_doc_to_docx(file_bytes)
            filename = os.path.splitext(filename)[0] + ".docx"
            lower = filename.lower()
            print(f"[INFO] Legacy DOC converted: {filename}")
        except Exception as e:
            print(f"[DOC CONVERSION ERROR] {e}")
            traceback.print_exc()
            return None, ("Could not convert the DOC file. Install Microsoft Word (Windows) or LibreOffice, "
                          "or save the resume as DOCX."), 400

    key_skills, key_skills_cells = [], set()
    if lower.endswith(".docx"):
        key_skills, key_skills_cells = extract_key_skills_from_docx(file_bytes)   # existing Key Skills extraction
    elif not lower.endswith(".pdf"):
        return None, "Unsupported file type.", 400

    try:
        data = build_source_model(filename, file_bytes, key_skills, key_skills_cells, ai=AI,
                                  allow_rules_fallback=ALLOW_RULES_FALLBACK)
    except AIUnavailable as e:
        # AI failure is never hidden: no resume is generated and the user sees why
        return None, f"AI processing failed - no resume was generated. {e} Please try again or contact support.", 503
    except ExtractionIncomplete as e:
        # Extraction incomplete -> stop; never continue with partial text
        return None, f"Extraction incomplete - processing stopped: {e}", 422

    return normalize_resume(data), None, 200


def _override_is_valid(override):
    expected = os.getenv("NSIGHT_OVERRIDE_TOKEN", "")
    if not expected or not isinstance(override, dict):
        return False
    return hmac.compare_digest(str(override.get("token", "")), expected)


def check_integrity(resume_data, override=None):
    """
    Re-validates the data about to be printed against the original source items it carries (_source).
    Raises IntegrityError when text was added, changed or omitted, unless an authorised reviewer overrides.
    """
    src = (resume_data or {}).get("_source") or {}
    if not src.get("items"):
        print("[INTEGRITY] No source items were sent with this resume - content check skipped.")
        return {"ok": None, "skipped": True}
    report = validate_integrity(resume_data, src["items"])
    if (resume_data.get("_ai") or {}).get("engine") == "rules-recovery":      # AI was not used: needs a reviewer
        report["errors"].append({"code": "AI_NOT_USED", "source_ids": [], "text": None,
                                 "message": "AI classification was not used for this resume (rule-based recovery)."})
        report["ok"] = False
    if report["ok"]:
        return report
    if _override_is_valid(override):
        print("[INTEGRITY] Override by %s for: %s" % (
            override.get("reviewer", "unknown"), ", ".join(sorted({e["code"] for e in report["errors"]}))))
        report["overridden"] = True
        return report
    raise IntegrityError(report)


def build_output(resume_data, filename, file_format, region=None, practice=None, override=None):
    """
    Returns (bytes, mimetype, output_filename).
    File name follows the Nsight convention  Nsight_CandidateName_JobTitle_Region.(docx|pdf)  - the Word and
    PDF versions get the same base name. region = Onsite / Offshore; practice = SAP / Oracle / Salesforce ...
    The PDF is converted from the final DOCX and verified against it.
    """
    check_integrity(resume_data, override)                      # blocks the download when content differs
    base_name = build_download_name(resume_data, fallback=filename.rsplit(".", 1)[0], region=region)
    docx_buf = generate_nsight_docx(resume_data, practice=practice)

    # Final document checks: only approved headings, and the official template's header/footer/page setup intact
    sec_audit = audit_sections(docx_buf.getvalue())
    for w in sec_audit["warnings"]:
        print(f"[DOCX CHECK] warning: {w}")
    problems = sec_audit["errors"] + verify_template_preserved(TEMPLATE_PATH, docx_buf.getvalue())
    if problems:
        raise RuntimeError("Generated document failed final checks: " + " | ".join(problems))

    if file_format == "docx":
        return (docx_buf.getvalue(),
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                base_name + ".docx")

    if file_format == "pdf":
        tmp_dir = tempfile.mkdtemp()
        try:
            docx_path = os.path.join(tmp_dir, "resume.docx")
            pdf_path  = os.path.join(tmp_dir, "resume.pdf")
            with open(docx_path, "wb") as f:
                f.write(docx_buf.getvalue())
            convert_docx_to_pdf(docx_path, pdf_path)
            with open(pdf_path, "rb") as f:
                pdf_bytes = f.read()
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)
        check = verify_pdf_matches_docx(docx_buf.getvalue(), pdf_bytes)
        for w in check["warnings"]:
            print(f"[PDF CHECK] warning: {w}")
        if check["errors"]:
            raise RuntimeError("PDF does not match the DOCX: " + " | ".join(check["errors"]))
        print(f"[PDF CHECK] OK - {check['pages']} page(s)")
        return pdf_bytes, "application/pdf", base_name + ".pdf"

    raise ValueError("Unsupported format")


# ════════════════════════════════════════════════════
# ROUTES
# ════════════════════════════════════════════════════

def _integrity_response(e):
    return jsonify({"error": "Content integrity check failed: the resume to be printed differs from the "
                             "original content. Review the listed items.",
                    "validation": e.report}), 422


@app.route("/api/format-resume", methods=["POST"])
def format_resume():
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded"}), 400
    f = request.files["file"]
    file_bytes = f.read()
    filename = f.filename

    # Archive the raw local upload into SharePoint (best-effort, doesn't block formatting)
    try:
        sharepoint.upload_raw_file(file_bytes, filename)
    except Exception as e:
        print(f"SharePoint raw-upload skipped: {e}")

    data, err, status = process_resume(filename, file_bytes)
    if err:
        return jsonify({"error": err}), status
    for k in ("region", "practice"):                       # optional, chosen by the TA team
        if request.form.get(k):
            data[k] = request.form[k].strip()

    # Append summary row to the shared candidate database (best-effort)
    try:
        sharepoint.append_to_database(build_db_row(data))
    except Exception as e:
        print(f"SharePoint database append skipped: {e}")

    return jsonify({"filename": filename, "data": data, "validation": data.get("_validation")})


@app.route("/api/apply-corrections", methods=["POST"])
def apply_corrections_route():
    """A reviewer approves proposed spelling/grammar corrections that were flagged for review.
    Body: {"data": <data from format-resume>, "approve": [indexes into data._corrections], "reviewer": "name"}.
    Returns the rebuilt data + validation in the same shape as /api/format-resume."""
    try:
        body = request.get_json() or {}
        data = apply_approved_corrections(body.get("data") or {}, body.get("approve") or [],
                                          reviewer=str(body.get("reviewer") or "reviewer"))
        return jsonify({"filename": body.get("filename", ""), "data": normalize_resume(data),
                        "validation": data.get("_validation")})
    except ValueError as e:
        return jsonify({"error": str(e)}), 400
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


@app.route("/api/download-file", methods=["POST"])
def download_file():
    try:
        body = request.get_json()
        content, mimetype, out_name = build_output(
            body.get("data", {}), body.get("filename", "resume"), body.get("format", "docx"),
            region=body.get("region"), practice=body.get("practice"), override=body.get("review_override"))
        return send_file(io.BytesIO(content), mimetype=mimetype,
                         as_attachment=True, download_name=out_name)
    except IntegrityError as e:
        return _integrity_response(e)
    except ValueError as e:
        return jsonify({"error": str(e)}), 400
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500


# ── SharePoint ──
@app.route("/api/sharepoint/files", methods=["GET"])
def sp_files():
    try:
        return jsonify({"files": sharepoint.list_resumes()})
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": f"SharePoint: {e}"}), 500


@app.route("/api/sharepoint/format", methods=["POST"])
def sp_format():
    try:
        body = request.get_json()
        item_id, name = body["item_id"], body["name"]
        file_bytes = sharepoint.download_file(item_id)
        data, err, status = process_resume(name, file_bytes)
        if err:
            return jsonify({"error": err}), status
        for k in ("region", "practice"):                   # optional, chosen by the TA team
            if body.get(k):
                data[k] = str(body[k]).strip()

        try:
            sharepoint.append_to_database(build_db_row(data))
        except Exception as e:
            print(f"SharePoint database append skipped: {e}")

        return jsonify({"filename": name, "data": data, "validation": data.get("_validation")})
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": f"SharePoint: {e}"}), 500


@app.route("/api/sharepoint/upload", methods=["POST"])
def sp_upload():
    try:
        body = request.get_json()
        content, _, out_name = build_output(
            body.get("data", {}), body.get("filename", "resume"), body.get("format", "docx"),
            region=body.get("region"), practice=body.get("practice"), override=body.get("review_override"))
        result = sharepoint.upload_file(content, out_name)
        return jsonify(result)
    except IntegrityError as e:
        return _integrity_response(e)
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": f"SharePoint: {e}"}), 500


@app.route("/api/health", methods=["GET"])
def health():
    return jsonify({"status": "ok"})


if __name__ == "__main__":
    # use_reloader=False avoids Flask restarting mid-conversion when temp files are created
    app.run(debug=True, port=5000, use_reloader=False)

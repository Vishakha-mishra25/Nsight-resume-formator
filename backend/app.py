from flask import Flask, request, jsonify, send_file
from flask_cors import CORS
from docx.enum.text import WD_ALIGN_PARAGRAPH
from openai import OpenAI

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass
import os, io, sys, shutil, subprocess, tempfile, json, traceback, difflib
import sharepoint
from visual_extraction import extract_visual_context, VisualExtractionError

app = Flask(__name__)
CORS(app)


client = OpenAI(api_key=os.getenv("OPENAI_API_KEY")) if os.getenv("OPENAI_API_KEY") else None
BASE_DIR      = os.path.dirname(os.path.abspath(__file__))
# The official Nsight resume template. Every resume is built ON this file, so the header (logo, "Nsight, Inc.",
# email), footer (head-office address, website), page setup, fonts and bullet styles are always exactly the
# template's. To adopt a new version of the template, just replace this file.
TEMPLATE_PATH      = os.path.join(BASE_DIR, "Nsight__Sample_Resume_Template.docx")
if not os.path.exists(TEMPLATE_PATH):
    alt_template = os.path.join(BASE_DIR, "Nsight_ Sample Resume Template.docx")
    if os.path.exists(alt_template):
        TEMPLATE_PATH = alt_template
# Optional practice logos (SAP, Oracle, Salesforce ...): drop files named sap.png / oracle.jpg / salesforce.png ...
PRACTICE_LOGO_DIR  = os.path.join(BASE_DIR, "practice_logos")

# Render only the approved resume sections, including Career Timeline when source data exists.
RENDER_EXTRA_SECTIONS = False


# ── Startup check ──
print(f"[STARTUP] BASE_DIR  : {BASE_DIR}")
print(f"[STARTUP] Template  : {TEMPLATE_PATH} → exists={os.path.exists(TEMPLATE_PATH)}")
print(f"[STARTUP] Practice logos: {PRACTICE_LOGO_DIR} → exists={os.path.isdir(PRACTICE_LOGO_DIR)}")


# ════════════════════════════════════════════════════
# DATA NORMALIZER  (fixes: 'list' object has no attribute 'strip')
# ════════════════════════════════════════════════════

def to_text(v):
    """Always return a clean string, whatever the AI gave us."""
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
    d = d or {}
    out = {k: to_text(d.get(k)) for k in ["name", "title", "email", "phone", "location"]}
    # Optional, set by the TA team (not by the AI): used for the file name and the header practice logo
    out["region"]   = to_text(d.get("region"))
    out["practice"] = to_text(d.get("practice"))
    summary_value = d.get("summary")
    if summary_value in (None, "", []):
        summary_value = next((d.get(k) for k in (
            "professional_summary", "career_objective", "objective", "profile",
            "professional_profile", "executive_profile", "about_me"
        ) if d.get(k) not in (None, "", [])), [])
    out["summary"] = to_list(summary_value)

    raw_key_points = d.get("key_points") or []
    if isinstance(raw_key_points, dict):
        raw_key_points = [raw_key_points]
    key_point_lines, key_point_groups = [], []
    for item in raw_key_points if isinstance(raw_key_points, (list, tuple)) else []:
        if isinstance(item, dict) and ("heading" in item or "items" in item):
            heading_text = to_text(item.get("heading"))
            group_items = to_list(item.get("items"))
            if heading_text or group_items:
                key_point_groups.append({"heading": heading_text, "items": group_items})
        elif to_text(item):
            key_point_lines.append(to_text(item))
    out["key_points"] = key_point_lines
    out["accomplishments"] = to_list(
        d.get("accomplishments") or d.get("awards") or d.get("achievements") or d.get("recognition")
    )

    career = []
    for c in d.get("career_timeline") or []:
        if isinstance(c, dict):
            career.append({
                "company": to_text(c.get("company")),
                "duration": to_text(c.get("duration")),
                "role": to_text(c.get("role") or c.get("designation")),
                "technologies": to_text(c.get("technologies") or c.get("technology")),
            })
        elif to_text(c):
            career.append({"company": to_text(c), "duration": ""})
    out["career_timeline"] = career
    out["certifications"] = to_list(
        d.get("certifications") or d.get("certification") or
        d.get("training") or d.get("courses") or d.get("professional_development")
    )

    skills = []
    raw_technical = (
        d.get("technical_skills") or d.get("core_competencies") or
        d.get("domain_expertise") or d.get("areas_of_expertise") or
        d.get("skills") or []
    )
    if isinstance(raw_technical, dict):
        raw_technical = [{"category": k, "detail": v} for k, v in raw_technical.items()]
    elif isinstance(raw_technical, str):
        raw_technical = to_list(raw_technical)
    elif not isinstance(raw_technical, (list, tuple)):
        raw_technical = [raw_technical]
    for s in raw_technical:
        if isinstance(s, dict):
            skills.append({"category": to_text(s.get("category")), "detail": to_text(s.get("detail"))})
        else:
            skills.append({"category": "", "detail": to_text(s)})
    out["technical_skills"] = skills
    
    # Key Skills: an ordered list of {"heading", "items"} groups, keeping EVERY heading found in the
    # candidate's resume (no predefined heading list). A legacy {heading: [items]} dict is also accepted.
    key_skills = (
        d.get("key_skills") or d.get("competencies") or
        d.get("areas_of_expertise_groups") or []
    )
    key_skills = list(key_skills) if isinstance(key_skills, (list, tuple)) else key_skills
    key_skills = key_point_groups + (key_skills if isinstance(key_skills, list) else [])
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
    raw_education = d.get("education") or d.get("academic_qualifications") or d.get("academic_background") or []
    for e in raw_education:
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
                      "client", "technologies", "about_client"]}
            entry["responsibilities"] = to_list(it.get("responsibilities"))
            res.append(entry)
        return res

    out["professional_experience"] = norm_entries(d.get("professional_experience"))
    out["projects"]                = norm_entries(d.get("projects"))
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
    # For the structured Nsight source resume, the original four-column Key Skills
    # table is the candidate's Technical Skills section. Preserve its categories/items.
    groups = data.get("key_skills", [])
    if groups:
        skills_text = "; ".join(
            f"{g.get('heading', '')}: {', '.join(g.get('items', []))}"
            for g in groups if g.get('heading') or g.get('items')
        )
    else:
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
# TEXT EXTRACTION
# ════════════════════════════════════════════════════

def iter_unique_cells(table):
    """
    Yield (row_index, first_grid_col, cell) once per DISTINCT cell of a table.

    python-docx's row.cells returns a merged cell once for every grid column (and again for every
    row of a vertical merge). Iterating it blindly repeats the same text many times, which inflates
    the text sent to the AI and then gets cut off by MAX_CHARS - losing real content.
    """
    seen = set()
    for ri, row in enumerate(table.rows):
        for ci, cell in enumerate(row.cells):
            if cell._tc in seen:
                continue
            seen.add(cell._tc)
            yield ri, ci, cell


def extract_from_docx(file_bytes, skip_cells=None):
    """Extract DOCX paragraphs, nested tables, headers, footers and text boxes.

    The extractor preserves document order and marks table boundaries so the
    classifier can distinguish parallel columns and employment records.
    """
    from docx import Document
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    skip_cells = skip_cells or set()
    doc = Document(io.BytesIO(file_bytes))
    output = []
    table_counter = {"value": 0}

    def paragraph_text(paragraph):
        value = paragraph.text.strip()
        if value:
            output.append(value)

        # python-docx does not expose text-box paragraphs through Paragraph.text.
        # Read them from the underlying WordprocessingML without altering content.
        try:
            text_box_paragraphs = paragraph._p.xpath(".//w:txbxContent//w:p")
        except Exception:
            text_box_paragraphs = []
        for textbox_para in text_box_paragraphs:
            pieces = textbox_para.xpath(".//w:t/text()")
            textbox_text = "".join(pieces).strip()
            if textbox_text:
                output.append("[TEXT BOX] " + textbox_text)

    def emit_table(table, label="TABLE", depth=0):
        table_index = table_counter["value"]
        table_counter["value"] += 1
        output.append(f"[{label} {table_index} START]")
        for row_index, row in enumerate(table.rows):
            cells, seen = [], set()
            for col_index, cell in enumerate(row.cells):
                identity = cell._tc
                if identity in seen or (table_index, row_index, col_index) in skip_cells:
                    continue
                seen.add(identity)

                cell_parts = []
                for child in cell._tc.iterchildren():
                    if child.tag.endswith("}p"):
                        para = Paragraph(child, cell)
                        if para.text.strip():
                            cell_parts.append(para.text.strip())
                        # Include text-box content inside table cells.
                        try:
                            for textbox_para in child.xpath(".//w:txbxContent//w:p"):
                                text = "".join(textbox_para.xpath(".//w:t/text()")).strip()
                                if text:
                                    cell_parts.append("[TEXT BOX] " + text)
                        except Exception:
                            pass
                    elif child.tag.endswith("}tbl"):
                        nested = Table(child, cell)
                        nested_text = []
                        # Serialize nested table content recursively into a temporary
                        # buffer while retaining its explicit structure.
                        before = len(output)
                        emit_table(nested, label="NESTED TABLE", depth=depth + 1)
                        nested_text.extend(output[before:])
                        del output[before:]
                        if nested_text:
                            cell_parts.extend(nested_text)
                cell_value = "\\n".join(cell_parts).strip()
                if cell_value:
                    cells.append(cell_value)
            if cells:
                output.append("[TABLE ROW] " + " || ".join(cells))
        output.append(f"[{label} {table_index} END]")

    # Include header/footer content because candidate contact details often live there.
    for section_index, section in enumerate(doc.sections, 1):
        for area_name, area in (("HEADER", section.header), ("FOOTER", section.footer)):
            area_has_content = False
            for paragraph in area.paragraphs:
                if paragraph.text.strip():
                    if not area_has_content:
                        output.append(f"[{area_name} SECTION {section_index}]")
                        area_has_content = True
                    paragraph_text(paragraph)
            for table in area.tables:
                if not area_has_content:
                    output.append(f"[{area_name} SECTION {section_index}]")
                    area_has_content = True
                emit_table(table, label=f"{area_name} TABLE")

    # Body blocks in their original order, including nested table content.
    body = doc.element.body
    for child in body.iterchildren():
        if child.tag.endswith("}p"):
            paragraph_text(Paragraph(child, doc))
        elif child.tag.endswith("}tbl"):
            emit_table(Table(child, doc))

    return "\\n".join(output)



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



def extract_from_pdf(file_bytes):
    text = ""
    try:
        import pdfplumber
        with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
            for page in pdf.pages:
                t = page.extract_text(layout=True) or page.extract_text()
                if t:
                    text += t + "\n"
        if text.strip():
            return text
    except Exception as e:
        print(f"pdfplumber failed: {e}")
    try:
        import fitz
        doc = fitz.open(stream=file_bytes, filetype="pdf")
        for page in doc:
            text += page.get_text() + "\n"
        doc.close()
        if text.strip():
            return text
    except Exception as e:
        print(f"PyMuPDF failed: {e}")
    try:
        import PyPDF2
        reader = PyPDF2.PdfReader(io.BytesIO(file_bytes))
        for page in reader.pages:
            t = page.extract_text()
            if t:
                text += t + "\n"
        if text.strip():
            return text
    except Exception as e:
        print(f"PyPDF2 failed: {e}")
    return text


# ════════════════════════════════════════════════════
# AI — SOURCE-LOCKED CLASSIFICATION, FULL CONTENT PRESERVED
# ════════════════════════════════════════════════════

SYSTEM_PROMPT = """You are a strict source-preserving resume formatter and section classifier for the official Nsight resume template.
Your task is ONLY to classify and format the candidate's existing content into the Nsight section structure.
You are NOT a resume writer. Never create, rewrite, summarize, polish, correct, expand, shorten, or infer candidate content.

NON-NEGOTIABLE SOURCE RULES:
1. Every candidate-facing value must be copied from the source resume verbatim, apart from trimming surrounding whitespace.
2. Preserve every meaningful source sentence, bullet, list item, date, employer, designation, project, client, technology, qualification, certification, award, and training. Do not omit content merely because its original heading differs from the Nsight heading.
3. Never invent a heading's contents, responsibilities, employer, company, job title, date, skill, certification, award, project, or achievement.
4. If a value or section is not present in the source, return an empty string/list for it. The Nsight template's existence is NOT permission to create content.
5. Map an existing source section to the closest matching Nsight section by meaning, while preserving its original wording:
   - Career Objective, Objective, Profile, Professional Profile, Executive Profile, About Me, or Summary -> summary (Professional Summary in the output).
   - Core Competencies, Key Skills, Competencies, Domain Expertise, Areas of Expertise, Skill Set, Technical Skills, Technologies, Tools, or similar existing skills sections -> technical_skills and/or key_skills (Technical Skills in the output). Preserve every source item exactly, including business/leadership competencies if that is what the source calls them. Do not relabel or rewrite the items themselves.
   - Certifications, Certification, Training, Courses, Professional Development, or equivalent existing training/certification sections -> certifications (Professional Certifications in the output).
   - Employment History, Work Experience, Professional Experience, Career History, or Executive Career -> professional_experience / career_timeline.
   - Academic Background, Academic Qualifications, Education, or equivalent -> education.
   - Awards, Achievements, or Recognition -> accomplishments.
6. Section-name mapping is allowed; changing candidate content is not. Do not copy a source heading as candidate content unless it is itself meaningful source content.
7. Keep every responsibility as its own original bullet. Do not combine bullets or split a sentence into newly worded fragments.
8. Every row/segment of a Career Summary / Career Timeline / Employment History table or graphic is a separate employment record. Map Position/Designation -> role, Company/Employer -> company, Duration -> duration, Technology -> technologies. Never map a designation into company or vice versa. Do not combine multiple employers, roles, or date ranges into one record. If visual alignment is uncertain, keep the text in an unassigned source-backed field or leave the relationship blank; never guess.
9. Do not move content between unrelated employers or projects. Text under a Responsibilities heading belongs only to its immediately associated role/project until the next clear boundary.
10. Complex resumes may use columns, nested tables, sidebars, headers, footers, text boxes, icons, images, charts, SmartArt, infographics, and graphical career timelines. Visual transcriptions are marked [VISUAL ...]. Treat each source region separately. Preserve row/column grouping and the spatially aligned company, role, date, and technology fields. Do not merge unrelated columns or repeat content.
11. If a relationship is unclear, leave that field empty rather than guessing. Preserve the source text in the closest safe section when possible.
12. Do not duplicate the same sentence across sections.
13. Never output explanatory placeholder text such as "Not mentioned", "N/A", "No certifications", or generic descriptions.

OUTPUT:
Return only valid JSON with these keys:
name, title, email, phone, location, summary, technical_skills, certifications, education, professional_experience, projects, career_timeline, key_points, accomplishments, key_skills.

All candidate content must be exact source wording. Use empty strings/lists when absent.
professional_experience items: company, location, role, duration, responsibilities.
projects items: company, location, role, duration, project, client, technologies, about_client, responsibilities.
technical_skills: [{"category": exact source heading or "", "detail": exact source item}].
key_skills: [{"heading": exact source subsection heading, "items": [exact source items]}].
education: [{"institution": exact source text, "location": exact source text, "year": exact source text, "degree": exact source text}].
career_timeline: [{"company": exact source employer, "role": exact source designation, "duration": exact source duration, "technologies": exact source technology text}].
summary, key_points, accomplishments, certifications: arrays of exact source lines.

If Objective and Profile are separate source sections, preserve their exact text as separate summary items in source order.
If the source has Core Competencies or Domain Expertise, preserve those exact items under the Technical Skills output section; do not invent actual software/tool skills from them.
If a source section has no content, leave its corresponding output field empty.
Do not include Markdown fences or explanations. Return JSON only."""


def _source_norm(value):
    """Normalize layout punctuation so wrapped DOCX bullets/table fragments compare fairly."""
    text = str(value or "").casefold()
    # DOCX extraction can insert colons, bullets, dashes, or line-break punctuation
    # between a short label and its source sentence. Compare the words, not layout marks.
    text = re.sub(r"[^\w]+", " ", text, flags=re.UNICODE)
    return " ".join(text.split())


def separate_nontechnical_skills(data):
    """
    Move clearly non-technical skill rows out of technical_skills and into Key Skills.
    This is a classification safeguard, not a rewriting step: source wording is preserved.
    """
    heading_map = {
        "business development": "Business development",
        "project program manag": "Project/ Program Manag.",
        "project/program manag": "Project/ Program Manag.",
        "project/ program manag": "Project/ Program Manag.",
        "industry sectors": "Industry sectors",
        "competencies": "Competencies",
    }
    nontechnical_terms = (
        "pre-sales", "rfi", "rfp", "poc lifecycle", "customer relationship",
        "vendor management", "msa", "client compliance", "project management",
        "program management", "scope, schedule", "risk, issue", "stakeholder",
        "executive status reporting", "testing, uat", "post-go-live",
        "end-to-end project", "end-end project", "industry sectors",
        "information technology and services", "private equity", "cross-functional leadership",
        "business stakeholder", "customer focus", "brand champion", "flexible and adaptable",
        "cio award", "business vp recognition", "it senior vp recognition",
        "accredited advisory pm", "sap transformation projects",
    )
    groups = list(data.get("key_skills") or [])
    active_group = None
    seen_items = {
        re.sub(r"\s+", " ", str(item).casefold()).strip()
        for group in groups for item in (group.get("items") or [])
    }

    def add_item(group_name, item):
        nonlocal active_group
        if not item:
            return
        item_key = re.sub(r"\s+", " ", item.casefold()).strip()
        if item_key in seen_items:
            return
        if active_group != group_name:
            groups.append({"heading": group_name, "items": []})
            active_group = group_name
        groups[-1]["items"].append(item)
        seen_items.add(item_key)

    kept = []
    for skill in data.get("technical_skills") or []:
        cat = (skill.get("category") or "").strip()
        detail = (skill.get("detail") or "").strip()
        if not detail:
            continue
        key = re.sub(r"[^a-z0-9/ ]+", " ", detail.casefold()).strip()
        mapped_heading = heading_map.get(key)
        if mapped_heading:
            active_group = mapped_heading
            groups.append({"heading": mapped_heading, "items": []})
            continue
        if any(term in detail.casefold() for term in nontechnical_terms) or active_group in {
            "Business development", "Project/ Program Manag.", "Industry sectors", "Competencies"
        }:
            # Once a Key Skills subsection starts, retain its following source lines in that group
            # until the next recognized subsection heading.
            if key in heading_map:
                active_group = heading_map[key]
                groups.append({"heading": active_group, "items": []})
            else:
                add_item(active_group or "Key Skills", detail)
        else:
            kept.append({"category": cat, "detail": detail})

    # Merge consecutive generic Key Skills rows into one group, preserving order.
    merged = []
    for group in groups:
        if group.get("heading") == "Key Skills" and merged and merged[-1].get("heading") == "Key Skills":
            merged[-1]["items"].extend(group.get("items", []))
        else:
            merged.append(group)
    data["technical_skills"] = kept
    data["key_skills"] = merged
    return data


def validate_ai_content_against_source(data, source_text):
    """Remove unsupported AI-created values while preserving every source-backed value."""
    source = _source_norm(source_text)
    removed = []

    def supported(value, field_name=None):
        candidate = _source_norm(value)
        if not candidate or candidate in source:
            return True
        if field_name == "technologies":
            parts = [part.strip() for part in re.split(r"[,;|\n]+", value) if part.strip()]
            if len(parts) > 1:
                return all(_source_norm(part) in source for part in parts)
        return False

    def clean(value, path="data", field_name=None):
        if isinstance(value, dict):
            result = {}
            for key, child in value.items():
                if key in {"region", "practice"}:
                    result[key] = child
                    continue
                result[key] = clean(child, f"{path}.{key}", key)
            # Drop a malformed employment/project record when every candidate-facing
            # field was unsupported. Keep the root object and partially valid records.
            if path != "data" and all(v in (None, "", [], {}) for v in result.values()):
                return {}
            return result
        if isinstance(value, list):
            result = []
            for index, child in enumerate(value):
                cleaned = clean(child, f"{path}[{index}]", field_name)
                if cleaned not in (None, "", [], {}):
                    result.append(cleaned)
            return result
        if isinstance(value, str) and value.strip() and not supported(value, field_name):
            removed.append((path, value[:120]))
            return ""
        return value

    cleaned = clean(data)
    # A frequent extraction error is placing a designation in the employer/company slot.
    # Do not retain that as an employer. If the role slot is empty, preserve it as the role;
    # otherwise skip only the mismapped company value.
    role_like_company_values = {
        "software engineer", "senior software engineer", "software developer",
        "senior software developer", "technology lead", "technical lead",
        "project manager", "program manager", "business analyst", "data analyst",
        "data engineer", "solution architect", "technical architect", "consultant",
        "senior consultant", "sap consultant", "sap architect", "delivery manager",
        "engineering manager", "team lead", "developer"
    }
    for collection_name in ("career_timeline", "professional_experience", "projects"):
        records = cleaned.get(collection_name, []) if isinstance(cleaned, dict) else []
        for record in records if isinstance(records, list) else []:
            if not isinstance(record, dict):
                continue
            company_key = _source_norm(record.get("company", ""))
            if company_key in role_like_company_values:
                if not record.get("role"):
                    record["role"] = record.get("company", "")
                record["company"] = ""
    if isinstance(data, dict):
        data.clear()
        data.update(cleaned)
    if removed:
        preview = "; ".join(f"{path}: {value!r}" for path, value in removed[:10])
        print(f"[SOURCE LOCK] Skipped {len(removed)} unsupported AI value(s): {preview}")
    return True


def restore_source_wording(data, source_text):
    """
    Restore a responsibility to its closest verbatim source line only when
    similarity is very high. Candidate comparisons are shortlisted by token
    overlap first so large/complex resumes do not cause quadratic timeouts.
    """
    source_lines = [
        line.strip(" \\t•-*")
        for line in str(source_text or "").splitlines()
        if len(_source_norm(line).split()) >= 8
    ]
    source_lines = list(dict.fromkeys(source_lines))

    # Cache normalized strings and token sets once per request.
    normalized_sources = []
    for line in source_lines:
        normalized = _source_norm(line)
        tokens = set(normalized.split())
        if normalized and tokens:
            normalized_sources.append((line, normalized, tokens))

    def closest_source(value):
        candidate = _source_norm(value)
        if not candidate:
            return None, 0.0

        candidate_tokens = set(candidate.split())
        if not candidate_tokens:
            return None, 0.0

        # Similar wording must share meaningful tokens. Rank candidates by
        # overlap and length, then run the expensive ratio on a small shortlist.
        ranked = []
        for line, normalized_line, source_tokens in normalized_sources:
            shared = len(candidate_tokens & source_tokens)
            if not shared:
                continue
            union = len(candidate_tokens | source_tokens)
            jaccard = shared / union if union else 0.0
            length_delta = abs(len(normalized_line) - len(candidate))
            max_delta = max(45, int(len(candidate) * 0.45))
            if length_delta > max_delta:
                continue
            ranked.append((jaccard, -length_delta, line, normalized_line))

        if not ranked:
            return None, 0.0

        ranked.sort(reverse=True)
        best_line, best_score = None, 0.0
        for _, _, line, normalized_line in ranked[:20]:
            matcher = difflib.SequenceMatcher(None, candidate, normalized_line)
            if matcher.real_quick_ratio() < best_score:
                continue
            if matcher.quick_ratio() < best_score:
                continue
            score = matcher.ratio()
            if score > best_score:
                best_line, best_score = line, score
                if best_score >= 0.999:
                    break

        return best_line, best_score

    def walk(value, key=None):
        if isinstance(value, dict):
            for child_key, child in value.items():
                value[child_key] = walk(child, child_key)
            return value
        if isinstance(value, list):
            return [walk(item, key) for item in value]
        if key == "responsibilities" and isinstance(value, str):
            source_line, score = closest_source(value)
            if source_line and score >= 0.90:
                if _source_norm(value) != _source_norm(source_line):
                    print(
                        f"[SOURCE WORDING RESTORED] responsibility matched source "
                        f"(similarity={score:.3f})"
                    )
                return source_line
        return value

    return walk(data)



def correct_and_structure_resume(raw_text):
    MAX_CHARS = 100000
    if len(raw_text) > MAX_CHARS:
        raise ValueError(f"Resume text is {len(raw_text)} characters; refusing to truncate source content. Split the document or use a smaller file.")
    if not os.getenv("OPENAI_API_KEY") or client is None:
        raise RuntimeError("OPENAI_API_KEY is missing. Add it to backend/.env.")

    try:
        response = client.chat.completions.create(
            model=os.getenv("NSIGHT_OPENAI_MODEL", "gpt-5.4-mini"),
            messages=[
                {"role": "system", "content": SYSTEM_PROMPT},
                {
                    "role": "user",
                    "content": ("Classify the following resume content into the requested JSON structure. "
                               "Copy content verbatim. Preserve table row boundaries, nested-table boundaries, column order, header/footer content and text-box content. Keep every employment row separate. Do not merge sidebars or parallel columns, and do not duplicate repeated header/footer text. "
                               "Never create or rewrite content. Return ONLY JSON.\n\nSOURCE RESUME:\n" + raw_text)
                }
            ],
            max_completion_tokens=16000,
            reasoning_effort="low"
        )

        raw = (response.choices[0].message.content or "").strip()
        print(f"AI response: {len(raw)} chars")

        if "```" in raw:
            for part in raw.split("```"):
                part = part.strip()
                if part.startswith("json"):
                    part = part[4:].strip()
                if part.startswith("{"):
                    raw = part
                    break

        start = raw.find("{")
        end   = raw.rfind("}") + 1
        if start != -1 and end > start:
            raw = raw[start:end]

        return json.loads(raw)

    except json.JSONDecodeError as e:
        print(f"JSON error: {e}")
        return None          # let the route return a proper error instead of an empty resume
    except Exception as e:
        print(f"AI Error: {e}")
        traceback.print_exc()
        return None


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

    # Source material from Key Points is retained under the existing Professional Summary heading.
    for kp in data.get("key_points", []):
        if kp and kp not in data.get("summary", []):
            if not data.get("summary"):
                heading("Professional Summary:")
            bullet(kp, justify=True)

    # ─────────────────────────────────────────
    # TECHNICAL SKILLS — render source Key Skills categories as headings + bullets.
    # The source is a table, but the output must NOT be tabular.
    # ─────────────────────────────────────────
    skill_groups = [g for g in (data.get("key_skills") or [])
                    if g.get("heading") or g.get("items")]
    if skill_groups:
        heading("Technical Skills:")
        rendered_skill_items = set()
        for group in skill_groups:
            group_heading = to_text(group.get("heading"))
            if group_heading:
                p_group = new_para(keep_next=True)
                run(p_group, group_heading, bold=True)
            for item in group.get("items") or []:
                item_text = to_text(item)
                if item_text:
                    bullet(item_text, justify=False)
                    rendered_skill_items.add(_source_norm(item_text))
            blank()
        # Some resumes contain both a categorized Core Competencies/Key Skills section
        # and a separate Technical Skills section. Keep both; never let one suppress the other.
        for skill in data.get("technical_skills", []) or []:
            detail, cat = to_text(skill.get("detail")), to_text(skill.get("category"))
            if not detail or _source_norm(detail) in rendered_skill_items:
                continue
            if cat and cat.casefold() not in {"technical skills", "technical skill", "skills", "skill"}:
                p_skill = new_para(keep_next=True)
                run(p_skill, cat, bold=True)
            bullet(detail, justify=False)
            rendered_skill_items.add(_source_norm(detail))
    elif data.get("technical_skills"):
        generic = {"technical skills", "technical skill", "skills", "skill"}
        heading("Technical Skills:")
        for skill in data["technical_skills"]:
            detail, cat = to_text(skill.get("detail")), to_text(skill.get("category"))
            if not detail:
                continue
            if cat and cat.casefold() not in generic:
                p_skill = new_para(keep_next=True)
                run(p_skill, cat, bold=True)
            bullet(detail, justify=False)

    # ─────────────────────────────────────────
    # CERTIFICATION
    # ─────────────────────────────────────────
    if data.get("certifications"):
        heading("Certification:")
        for c in data["certifications"]:
            bullet(c)

    # Preserve explicitly extracted accomplishments instead of silently dropping them.
    if data.get("accomplishments"):
        heading("Key Accomplishments:")
        for accomplishment in data["accomplishments"]:
            bullet(accomplishment, justify=True)

    # ─────────────────────────────────────────
    # CAREER TIMELINE — bullet format, immediately before Professional Experience.
    # The original source may store this information in a table; output is deliberately non-tabular.
    # ─────────────────────────────────────────
    # Keep partially mapped timeline rows visible. Missing relationships must not cause
    # the entire source row (e.g. its date or designation) to disappear.
    timeline = [
        c for c in data.get("career_timeline", [])
        if any(to_text(c.get(field)) for field in ("company", "duration", "role", "technologies"))
    ]
    timeline = sort_reverse_chronological(timeline)

    # Avoid printing the same employer/tenure twice when a detailed Professional
    # Experience block already represents that career-summary row. Keep any technology
    # details from the timeline by attaching them to the matching detailed entry.
    detailed_entries = (
        list(data.get("professional_experience", []) or [])
        + list(data.get("projects", []) or [])
    )
    detailed_pairs = set()
    for record in timeline:
        company_key = _source_norm(record.get("company"))
        duration_key = _source_norm(record.get("duration"))
        if not company_key or not duration_key:
            continue
        for item in detailed_entries:
            if (
                _source_norm(item.get("company")) == company_key
                and _source_norm(item.get("duration")) == duration_key
            ):
                if to_text(record.get("technologies")) and not to_text(item.get("technologies")):
                    item["technologies"] = to_text(record.get("technologies"))
                detailed_pairs.add((company_key, duration_key))
    timeline = [
        record for record in timeline
        if (_source_norm(record.get("company")), _source_norm(record.get("duration")))
        not in detailed_pairs
    ]
    if timeline:
        heading("Career Timeline:")
        for record in timeline:
            parts = []
            if to_text(record.get("company")):
                parts.append(("Company Name: ", to_text(record.get("company"))))
            if to_text(record.get("duration")):
                parts.append(("Duration: ", to_text(record.get("duration"))))
            if to_text(record.get("role")):
                parts.append(("Designation: ", to_text(record.get("role"))))
            p_line = new_para()
            p_line.paragraph_format.left_indent = Inches(0.22)
            p_line.paragraph_format.first_line_indent = Inches(-0.16)
            run(p_line, "•  ")
            for i, (label, value) in enumerate(parts):
                if i:
                    run(p_line, "   |   ")
                run(p_line, label, bold=True)
                run(p_line, value)
            tech = to_text(record.get("technologies"))
            if tech:
                p_tech = new_para()
                p_tech.paragraph_format.left_indent = Inches(0.52)
                p_tech.paragraph_format.first_line_indent = Inches(-0.16)
                run(p_tech, "–  ")
                run(p_tech, "Technology: ", bold=True)
                run(p_tech, tech)
        blank()

    # ─────────────────────────────────────────
    # PROFESSIONAL EXPERIENCE — only roles with source responsibilities are included.
    # ─────────────────────────────────────────
    experience = data.get("professional_experience", []) + data.get("projects", [])
    experience = sort_reverse_chronological(experience)

    def _dedupe_responsibilities(items):
        out, seen = [], set()
        for value in items or []:
            value = to_text(value)
            key = _source_norm(value)
            if value and key and key not in seen:
                seen.add(key)
                out.append(value)
        return out

    # Career-summary-only rows belong exclusively in Career Timeline. Professional Experience
    # requires BOTH a designation/role and at least one responsibility explicitly present in source.
    experience = [item for item in experience
                  if to_text(item.get("role")) and _dedupe_responsibilities(item.get("responsibilities", []))]

    # Preserve source order (the source employment/project table is already reverse chronological).
    # Group consecutive entries for the same employer; never sort project blocks independently.
    employer_groups = []
    for item in experience:
        company = to_text(item.get("company"))
        group_key = _source_norm(company)
        if employer_groups and employer_groups[-1]["key"] == group_key:
            employer_groups[-1]["items"].append(item)
        else:
            employer_groups.append({"key": group_key, "company": company, "items": [item]})

    if employer_groups:
        heading("Professional Experience:")
        for group in employer_groups:
            company = group["company"]
            if company:
                p_company = new_para(keep_next=True)
                run(p_company, f"Company Name: {company}", bold=True)
            for item in group["items"]:
                project = to_text(item.get("project"))
                client_name = to_text(item.get("client"))
                role = to_text(item.get("role"))
                location = to_text(item.get("location"))
                duration = to_text(item.get("duration"))
                about = to_text(item.get("about_client"))
                responsibilities = _dedupe_responsibilities(item.get("responsibilities", []))

                # Match the requested Nsight layout: date is left-aligned on its own line.
                # Do not add a Location field; only show Client Name when explicitly present in source.
                if duration:
                    p_duration = new_para(keep_next=True)
                    run(p_duration, duration, bold=True)

                # A named project is always represented as a project; no synthetic title is created.
                if project:
                    p_project = new_para(keep_next=True)
                    run(p_project, f"Project Title: {project}", bold=True)

                if client_name:
                    p_client = new_para(keep_next=True)
                    run(p_client, f"Client Name: {client_name}", bold=True)
                if role:
                    p_role = new_para(keep_next=True)
                    run(p_role, f"Designation: {role}", bold=True)
                technologies = to_text(item.get("technologies"))
                if technologies:
                    p_tech = new_para(keep_next=True)
                    run(p_tech, "Technology: ", bold=True)
                    run(p_tech, technologies)
                if about:
                    p_about = new_para(keep_next=True)
                    run(p_about, "About Client:", bold=True)
                    run(new_para(align=JUSTIFY), about)
                if responsibilities:
                    p_resp = new_para(keep_next=True)
                    run(p_resp, "Responsibilities:", bold=True)
                    for responsibility in responsibilities:
                        bullet(responsibility, justify=True)
                blank()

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



def convert_doc_to_docx(file_bytes):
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



def parse_structured_nsight_docx(file_bytes):
    """Deterministically parse the structured source resume tables without asking AI to invent mappings.

    Supports the source layout used by the uploaded candidate resume: Objective/Profile/Key Skills/
    Career Summary/Education in the first table and role/project/responsibility content plus a
    certification sidebar in the second table. Returns None when that structure is not present.
    """
    from docx import Document
    doc = Document(io.BytesIO(file_bytes))
    if len(doc.tables) < 2:
        return None

    def unique_cells(row):
        result, seen = [], set()
        for cell in row.cells:
            if cell._tc in seen:
                continue
            seen.add(cell._tc)
            text = "\n".join(x.strip() for x in cell.text.splitlines() if x.strip())
            result.append(text)
        return result

    t0, t1 = doc.tables[0], doc.tables[1]
    rows0 = [unique_cells(r) for r in t0.rows]
    flat0 = "\n".join("\n".join(r) for r in rows0).casefold()
    if not all(label in flat0 for label in ("objective", "profile", "career summary", "education")):
        return None

    def row_text(row):
        return next((x for x in row if x.strip()), "").strip()

    def find_row(label):
        for i, row in enumerate(rows0):
            if row_text(row).strip().rstrip(":").casefold() == label.casefold():
                return i
        return None

    def next_nonempty_row(index):
        for j in range(index + 1, len(rows0)):
            txt = row_text(rows0[j])
            if txt:
                return txt
        return ""

    objective_i, profile_i = find_row("Objective"), find_row("Profile")
    summary = []
    if objective_i is not None:
        value = next_nonempty_row(objective_i)
        if value and value.casefold() != "profile": summary.append(value)
    if profile_i is not None:
        value = next_nonempty_row(profile_i)
        if value and value.casefold() not in ("key skills", "career summary"): summary.append(value)

    # Candidate identity/contact from first table header cell.
    header = row_text(rows0[0]) if rows0 else ""
    header_lines = [x.strip() for x in header.splitlines() if x.strip()]
    name = header_lines[0] if header_lines else ""
    email = next((x for x in header_lines if "@" in x), "")
    phone = next((x for x in header_lines if re.search(r"(?:cell|phone|mobile)\s*:", x, re.I)), "")
    location = next((x for x in header_lines if re.search(r"\b(TX|CA|NY|USA|India)\b", x, re.I)), "")
    phone = re.sub(r"^(?:Cell|Phone|Mobile)\s*:\s*", "", phone, flags=re.I)

    # The source resume's four-column Key Skills table is the Technical Skills section.
    # Keep its exact category headings and items; do not create a second skills list from
    # the Career Summary table's Technology column.
    key_skill_groups, _key_skill_cells = extract_key_skills_from_docx(file_bytes)

    # Career Summary table is used only to establish employer / role / duration history.
    career_i = find_row("Career Summary")
    career_records = []
    tech_markers = (
        "sap", "successfactors", "tibco", "finastra", "atlas", "jira", "alm", "sharepoint",
        "microsoft project", "oracle", "peoplesoft", "excel", "powerpoint", "power point",
        "ms word", "microsoft word", "idoc", "swift", "cds views", "interfactura", "onesquare",
        "paperless", "equate", "cte tax engine", "sfdc", "xi", "pi/po", "pipo"
    )
    if career_i is not None and career_i + 1 < len(rows0):
        headers = [x.casefold().strip() for x in rows0[career_i + 1]]
        def col_for(terms, default):
            for i, h in enumerate(headers):
                if any(term in h for term in terms): return i
            return default
        pos_col = col_for(("position",), 0)
        company_col = col_for(("company",), 1)
        duration_col = col_for(("duration",), 2)
        tech_col = col_for(("technology",), 3)
        for row in rows0[career_i + 2:]:
            if not any(row): break
            if row_text(row).casefold() == "education": break
            def at(i): return row[i].strip() if i < len(row) else ""
            position, company, duration, tech_text = at(pos_col), at(company_col), at(duration_col), at(tech_col)
            if company and duration:
                career_records.append({
                    "role": position,
                    "company": company,
                    "duration": duration,
                    "technologies": tech_text,
                })

    # Education text after the Education label, preserve each source line.
    education = []
    edu_i = find_row("Education")
    if edu_i is not None:
        edu_text = next_nonempty_row(edu_i)
        education = [x.strip() for x in re.split(r"\n+", edu_text) if x.strip()]

    # Certifications live in a repeated merged sidebar; take them once from the first occurrence.
    certifications = []
    for row in t1.rows:
        cells = unique_cells(row)
        side = next((x for x in cells if re.search(r"(?im)^Certifications\s*$", x)), "")
        if side:
            lines = [x.strip() for x in side.splitlines() if x.strip()]
            active = False
            for line in lines:
                if line.casefold().rstrip(":") == "certifications":
                    active = True; continue
                if line.casefold().rstrip(":") in {"accomplishments", "training"}:
                    break
                if active and line and _source_norm(line) not in {_source_norm(x) for x in certifications}:
                    certifications.append(line)
            break

    # Parse the main experience column in source order. Employer rows establish context;
    # explicitly named Project rows start distinct project blocks underneath that employer.
    companies = [r["company"] for r in career_records]
    company_patterns = sorted(companies, key=len, reverse=True)
    # Employer names often differ slightly between the career table and detailed experience header.
    company_aliases = {
        "hewlett packard inc": ("Hewlett Packard Inc.", "HP Inc.", "HP"),
        "hewlett packard": ("Hewlett Packard", "HP Inc.", "HP"),
    }
    for canonical, aliases in company_aliases.items():
        if any(canonical in _source_norm(x) for x in companies):
            company_patterns.extend(a for a in aliases if a not in company_patterns)
    company_patterns = sorted(set(company_patterns), key=len, reverse=True)
    experience = []
    current_employer = {"company": "", "role": "", "duration": "", "location": ""}
    active_project = None

    def finish_project():
        nonlocal active_project
        if active_project:
            # Deduplicate exact repeated paragraphs caused by merged cells/table extraction.
            seen, clean = set(), []
            for item in active_project.get("responsibilities", []):
                key = _source_norm(item)
                if key and key not in seen:
                    seen.add(key); clean.append(item)
            active_project["responsibilities"] = clean
            # Resolve client from an explicit label or a client name stated in this project's
            # own title/description. Generic references to "the Client" are not sufficient.
            if not active_project.get("client"):
                active_project["client"] = explicit_client_from_project_text(
                    active_project.get("project", ""), clean
                )
            experience.append(active_project)
            active_project = None

    def explicit_client_from_project_text(title, description_lines):
        """Return a client only when the source explicitly names one in this project context."""
        source = "\n".join([title or ""] + list(description_lines or []))
        # Explicit client labels always take priority.
        labelled = re.search(r"(?im)^\s*client(?:\s+name)?\s*:\s*(.+?)\s*$", source)
        if labelled:
            return labelled.group(1).strip().rstrip(".;")

        # These names are explicitly tied to the relevant project in the source text.
        # Do not infer a client from the employer name or from generic wording such as "the Client".
        explicit_patterns = [
            (r"HP\s+Trading\s*\(Kunshan\)\s*Co\.,?\s*Ltd\.?", "HP Trading (Kunshan) Co., Ltd."),
            (r"\bPPL\b(?=\s+Enterprise\s+Role\s+Mapping)", "PPL"),
            (r"\bAmtrak\b", "Amtrak"),
            (r"\bPSEG\s*LI\b", "PSEG LI"),
            (r"\bVanguard\b", "Vanguard"),
            (r"\bJohnson\s*&\s*Johnson\b", "Johnson & Johnson"),
        ]
        for pattern, display in explicit_patterns:
            if re.search(pattern, source, re.I):
                return display
        return ""

    def start_project(title=""):
        nonlocal active_project
        finish_project()
        active_project = {
            "company": current_employer.get("company", ""),
            "role": current_employer.get("role", ""),
            "duration": current_employer.get("duration", ""),
            "location": current_employer.get("location", ""),
            "project": title.strip(), "client": "", "technologies": "",
            "about_client": "", "responsibilities": []
        }

    def detect_employer(line, extra_cells=""):
        clean = line.strip()
        # Project titles can mention a client/employer name (e.g. HP Trading); never treat them as job headers.
        if re.match(r"^Project\b", clean, re.I):
            return None
        for company in company_patterns:
            if company.casefold() in clean.casefold():
                before, after = clean.split(company, 1)
                role = before.rstrip(" ,–-").strip()
                if role and len(role) < 100:
                    duration_match = re.search(r"\b\d{1,2}/\d{4}\s*[–-]\s*(?:Present|\d{1,2}/\d{4})\b|\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{4}\s*[–-]\s*(?:Present|(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{4})", clean, re.I)
                    duration = duration_match.group(0).strip(" ,") if duration_match else ""
                    location_match = re.search(r"\b(?:Houston|Spring|Cypress|TX|CA|NY)\b.*$", clean + " " + extra_cells, re.I)
                    loc = location_match.group(0).strip(" ,") if location_match else ""
                    # Prefer the exact role/duration record from Career Summary when available.
                    match = next((r for r in career_records if _source_norm(r["company"]) == _source_norm(company)
                                  and (_source_norm(r["role"]) in _source_norm(role) or _source_norm(role) in _source_norm(r["role"]))), None)
                    if match:
                        duration = duration or (match["duration"] if match else "")
                    # Keep the employer spelling used by the detailed Professional Experience section.
                    display_company = "HP Inc." if company.casefold() == "hp" else company
                    return {"company": display_company, "role": role, "duration": duration, "location": loc}
        return None

    for ri, row in enumerate(t1.rows):
        cells = unique_cells(row)
        if not cells: continue
        main = cells[0]
        # Ignore the section heading row but retain its remaining content.
        lines = [x.strip() for x in main.splitlines() if x.strip()]
        if lines and lines[0].casefold().rstrip(":") == "professional experience":
            lines = lines[1:]
        extras = " | ".join(cells[1:])
        # A date/location can be in a separate table cell.
        for line in lines:
            if line.casefold().startswith(("certifications", "accomplishments", "training")):
                continue
            employer = detect_employer(line, extras)
            if employer:
                finish_project()
                current_employer = employer
                # The employment row often stores duration/location in adjacent table cells.
                for extra in cells[1:]:
                    date_match = re.search(r"\b\d{1,2}/\d{4}\s*[–-]\s*(?:Present|\d{1,2}/\d{4})\b|\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{4}\s*[–-]\s*(?:Present|(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{4})", extra, re.I)
                    if date_match:
                        current_employer["duration"] = date_match.group(0).strip()
                    location_match = re.search(r"\b(?:Houston|Spring|Cypress|TX|CA|NY)\b.*$", extra, re.I)
                    if location_match:
                        current_employer["location"] = location_match.group(0).strip(" ,")
                # Role header itself is employment metadata, not a responsibility.
                continue
            if re.match(r"^Project\s+Workshops?[-:]", line, re.I):
                # This is a workstream/responsibility heading inside the current PSEG project,
                # not a new client project record.
                if active_project is not None:
                    active_project["responsibilities"].append(line)
                continue
            if re.match(r"^Project\s*:?\s*", line, re.I):
                title = re.sub(r"^Project\s*:?\s*", "", line, flags=re.I).strip()
                start_project(title)
                continue
            if active_project is None:
                # Responsibilities with no explicit project title remain under the current role;
                # no project name or client is invented.
                if current_employer.get("company"):
                    start_project("")
                else:
                    continue
            if active_project is not None:
                # A short title immediately after a project heading is the project designation.
                if (not active_project.get("role") or active_project.get("role") == current_employer.get("role")) and len(line) < 80 and not re.search(r"[.!?]$", line) and not line.casefold().startswith(("client", "about client", "designation", "role")) and len(active_project.get("responsibilities", [])) == 0 and active_project.get("project"):
                    active_project["role"] = line
                # Client/designation labels are metadata, not responsibility bullets.
                elif line.casefold().startswith(("client:", "client name:")):
                    active_project["client"] = line.split(":", 1)[1].strip()
                elif line.casefold().startswith(("designation:", "role:")):
                    active_project["role"] = line.split(":", 1)[1].strip()
                elif line.casefold().startswith("about client:"):
                    active_project["about_client"] = line.split(":", 1)[1].strip()
                else:
                    active_project["responsibilities"].append(line)
        # If duration/location are in separate cells, enrich current and active records.
        if active_project:
            for extra in cells[1:]:
                if re.search(r"\b(?:\d{1,2}/\d{4}|\d{4}\s*[–-])", extra):
                    active_project["duration"] = active_project["duration"] or extra.strip()
                elif re.search(r"\b(?:Houston|Spring|Cypress|TX|CA|NY)\b", extra, re.I):
                    active_project["location"] = active_project["location"] or extra.strip()
    finish_project()

    # Drop empty placeholder records; retain genuine role-only experience where duties exist.
    experience = [x for x in experience if x.get("company") and (x.get("project") or x.get("responsibilities"))]


    return {
        "name": name, "title": "", "email": email, "phone": phone, "location": location,
        "summary": summary, "technical_skills": [],
        "certifications": certifications, "education": [{"institution": x} for x in education],
        "professional_experience": [], "projects": experience,
        "career_timeline": career_records, "key_points": [], "accomplishments": [],
        "key_skills": key_skill_groups
    }

def process_resume(filename, file_bytes):
    """Extract source text and visual evidence, then classify without rewriting candidate content."""
    filename_lower = filename.lower()
    if filename_lower.endswith(".doc"):
        try:
            file_bytes = convert_doc_to_docx(file_bytes)
            filename = os.path.splitext(filename)[0] + ".docx"
            filename_lower = filename.lower()
        except Exception as e:
            print(f"[DOC CONVERSION ERROR] {e}")
            traceback.print_exc()
            return None, "Could not convert DOC file. Please upload DOCX or PDF, or convert the DOC file to DOCX first.", 400

    if filename_lower not in (".docx", ".pdf") and not filename_lower.endswith((".docx", ".pdf")):
        return None, "Unsupported file type. Please upload DOCX or PDF.", 400

    try:
        if filename_lower.endswith(".docx"):
            raw_text = extract_from_docx(file_bytes)
        else:
            raw_text = extract_from_pdf(file_bytes)

        # Inspect embedded images, charts, SmartArt and visually complex PDF pages. This is
        # independent of Tesseract and works in Render's native Python runtime through the
        # already-configured OpenAI API. Do not silently omit visual source content on failure.
        visual_text = extract_visual_context(filename, file_bytes, client)
        if visual_text:
            raw_text = (raw_text + "\\n\\n" if raw_text.strip() else "") + visual_text
            print(f"[VISUAL EXTRACTION] Added {len(visual_text)} characters of visual source evidence.")

        if not raw_text.strip():
            return None, "Could not extract readable text from this resume.", 400

        # Keep the deterministic parser for its known table layout only when there is no
        # additional visual content. For mixed/graphic layouts, the AI sees both text and
        # visual transcription so the timeline/column associations are not discarded.
        if filename_lower.endswith(".docx") and not visual_text:
            try:
                parsed = parse_structured_nsight_docx(file_bytes)
                if parsed is not None:
                    print("[PARSER] Structured DOCX layout detected; using source-table mapping (AI bypassed).")
                    return normalize_resume(parsed), None, 200
            except Exception as e:
                print(f"[STRUCTURED DOCX PARSER] {e}")
                traceback.print_exc()
                return None, "Could not safely map the source resume tables. No output was generated; please review the original document structure.", 422

        structured = correct_and_structure_resume(raw_text)
        if not structured:
            return None, "AI parsing failed. Try again.", 500
        normalized = normalize_resume(structured)
        normalized = restore_source_wording(normalized, raw_text)
        validate_ai_content_against_source(normalized, raw_text)
        return normalized, None, 200
    except VisualExtractionError as e:
        print(f"[VISUAL EXTRACTION ERROR] {e}")
        return None, (
            "This resume contains images or visual layouts that could not be inspected. "
            "No content was omitted intentionally. Please retry or provide a text-readable PDF/DOCX. "
            f"Details: {e}"
        ), 422
    except ValueError as e:
        print(f"[CONTENT VALIDATION] {e}")
        return None, str(e), 422
    except Exception as e:
        print(f"[AI PROCESSING ERROR] {e}")
        traceback.print_exc()
        return None, "AI processing failed. Check the backend log and try again.", 500




def validate_generated_docx(docx_bytes, resume_data):
    """Fail safely if the generated DOCX lost required candidate content or template branding."""
    from docx import Document

    doc = Document(io.BytesIO(docx_bytes))
    if not doc.sections:
        raise RuntimeError("Generated resume has no page section.")

    section = doc.sections[0]
    header_images = section.header._element.xpath(".//wp:docPr")
    footer_text = " ".join(p.text for p in section.footer.paragraphs)
    if not header_images:
        raise RuntimeError("Nsight logo is missing from the generated resume header.")
    if "4655" not in footer_text or "Old Ironsides Drive" not in footer_text:
        raise RuntimeError("The generated resume does not contain the current Nsight headquarters footer.")

    body_parts = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            body_parts.extend(cell.text for cell in row.cells)
    body_text = _source_norm(" ".join(body_parts))

    required = []
    def add(value, label):
        value = to_text(value)
        if value:
            required.append((label, value))

    add(resume_data.get("name"), "candidate name")
    add(resume_data.get("title"), "candidate designation")
    for field in ("summary", "key_points", "accomplishments", "certifications"):
        for value in resume_data.get(field, []) or []:
            add(value, field.replace("_", " "))
    for group in resume_data.get("key_skills", []) or []:
        add(group.get("heading"), "key skills heading")
        for value in group.get("items", []) or []:
            add(value, "key skills item")
    for skill in resume_data.get("technical_skills", []) or []:
        add(skill.get("category"), "technical skills category")
        add(skill.get("detail"), "technical skill")
    for record in resume_data.get("career_timeline", []) or []:
        for field in ("company", "duration", "role", "technologies"):
            add(record.get(field), "career timeline " + field)
    for item in (resume_data.get("professional_experience", []) or []) + (resume_data.get("projects", []) or []):
        # Match the renderer's intentional rule: an experience block needs a role
        # and at least one responsibility to be printed as Professional Experience.
        responsibilities = [to_text(x) for x in item.get("responsibilities", []) or [] if to_text(x)]
        if not to_text(item.get("role")) or not responsibilities:
            continue
        for field in ("company", "duration", "role", "project", "client", "technologies", "about_client"):
            add(item.get(field), "professional experience " + field)
        for value in responsibilities:
            add(value, "professional experience responsibility")
    for edu in resume_data.get("education", []) or []:
        value = ", ".join(x for x in (
            to_text(edu.get("institution")), to_text(edu.get("location")),
            to_text(edu.get("year")), to_text(edu.get("degree"))
        ) if x)
        add(value, "education")

    missing = [(label, value) for label, value in required if _source_norm(value) not in body_text]
    if missing:
        preview = "; ".join(f"{label}: {value[:100]!r}" for label, value in missing[:8])
        raise RuntimeError("Generated resume failed content-integrity verification. Missing from DOCX: " + preview)
    return True


def build_output(resume_data, filename, file_format, region=None, practice=None):
    """
    Returns (bytes, mimetype, output_filename).
    File name follows the Nsight convention  Nsight_CandidateName_JobTitle_Region.(docx|pdf)  - the Word and
    PDF versions get the same base name. region = Onsite / Offshore; practice = SAP / Oracle / Salesforce ...
    (both optional; they can also be sent inside resume_data as "region" / "practice").
    """
    base_name = build_download_name(resume_data, fallback=filename.rsplit(".", 1)[0], region=region)
    docx_buf = generate_nsight_docx(resume_data, practice=practice)
    validate_generated_docx(docx_buf.getvalue(), normalize_resume(resume_data))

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
        return pdf_bytes, "application/pdf", base_name + ".pdf"

    raise ValueError("Unsupported format")


# ════════════════════════════════════════════════════
# ROUTES
# ════════════════════════════════════════════════════

'''@app.route("/api/format-resume", methods=["POST"])
def format_resume():
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded"}), 400
    f = request.files["file"]
    data, err, status = process_resume(f.filename, f.read())
    if err:
        return jsonify({"error": err}), status
    return jsonify({"filename": f.filename, "data": data})'''



#New updated lines @app.route("/api/format-resume", methods=["POST"])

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

    return jsonify({"filename": filename, "data": data})


@app.route("/api/download-file", methods=["POST"])
def download_file():
    try:
        body = request.get_json()
        content, mimetype, out_name = build_output(
            body.get("data", {}), body.get("filename", "resume"), body.get("format", "docx"),
            region=body.get("region"), practice=body.get("practice"))
        return send_file(io.BytesIO(content), mimetype=mimetype,
                         as_attachment=True, download_name=out_name)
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


'''@app.route("/api/sharepoint/format", methods=["POST"])
def sp_format():
    try:
        body = request.get_json()
        item_id, name = body["item_id"], body["name"]
        file_bytes = sharepoint.download_file(item_id)
        data, err, status = process_resume(name, file_bytes)
        if err:
            return jsonify({"error": err}), status
        return jsonify({"filename": name, "data": data})
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": f"SharePoint: {e}"}), 500'''


# New updated line for @app.route("/api/sharepoint/format", methods=["POST"])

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

        return jsonify({"filename": name, "data": data})
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": f"SharePoint: {e}"}), 500
    

@app.route("/api/sharepoint/upload", methods=["POST"])
def sp_upload():
    try:
        body = request.get_json()
        content, _, out_name = build_output(
            body.get("data", {}), body.get("filename", "resume"), body.get("format", "docx"),
            region=body.get("region"), practice=body.get("practice"))
        result = sharepoint.upload_file(content, out_name)
        return jsonify(result)
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": f"SharePoint: {e}"}), 500


@app.route("/api/health", methods=["GET"])
def health():
    return jsonify({"status": "ok"})


if __name__ == "__main__":
    # use_reloader=False avoids Flask restarting mid-conversion when temp files are created
    app.run(debug=True, port=5000, use_reloader=False)
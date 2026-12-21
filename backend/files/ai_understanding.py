"""
ai_understanding.py - OpenAI part of the hybrid pipeline.

The AI reads the extracted source items (each has an id) and returns
  1. a PLAN: which item ids / exact fragments belong to which Nsight section and field, and
  2. CORRECTION PROPOSALS: spelling / grammar fixes as {id, find, replace, risk}.
It never returns resume sentences of its own. Python (source_content.py) builds the document text from the
source, rejects references that are not in the source, and decides which corrections may be applied.

Configuration (environment / .env):
  OPENAI_API_KEY        required for AI mode (never hard-coded, never logged)
  NSIGHT_OPENAI_MODEL   default gpt-5.4-mini
  NSIGHT_AI_MAX_CHARS   default 400000 - larger resumes are NOT truncated; AI mode refuses and the app falls back
"""
import json
import os
import re

PLAN_SYSTEM = """You classify the content of a candidate's resume for a document-formatting tool.
You receive source items, one per line:  ID | flags | text      (flags: bullet, bold, table cell location)

You DO NOT write resume content. You return ONLY references to the items, as JSON. Python builds the document from
the original text, so anything you invent is discarded.

A reference is an item id ("S0012"), a range of ids ("S0020-S0034", inclusive), or {"id":"S0012","text":"..."} where
text is an EXACT, verbatim fragment of that item (use this when one item holds several fields, e.g.
"ABC Corp | Senior Consultant | Jan 2019 - Present", or "Databases: Oracle, SQL Server").

Return this JSON object:
{
 "name": ref, "title": ref|null, "contact_ids": [ids], "location": ref|null,
 "summary_ids": [ids],                       // ONLY an existing professional summary / profile; [] if none
 "skills": [ {"category": ref | {"label":"<=4 word neutral heading"} | null, "items": [ref,...]} ],
 "certification_ids": [ids], "education_ids": [ids],
 "experience": [ {"kind":"employment"|"project",
                  "company":ref|null,"client":ref|null,"role":ref|null,"duration":ref|null,"project":ref|null,
                  "location":ref|null,"technologies":ref|null,
                  "belongs_to": <index (0-based) of the "employment" entry in this list that a project block
                                 belongs to, else null>,
                  "about_ids":[ids],"header_ids":[ids],"extra_ids":[ids],"responsibility_ids":[ids]} ],
 "heading_ids": [ids of pure section headings / labels such as "Responsibilities:" ],
 "unmapped": [ {"id":"S0099","reason":"..."} ]
}

Rules
- Every item must appear exactly once somewhere (or in heading_ids / unmapped). Never drop an item.
- Never invent a skill, certification, achievement, company, client, role, date or sentence.
- Never turn responsibilities into a summary; never move technologies from responsibilities into skills.
- Skills: group the candidate's own listed skills under a sensible category. Use the category line from the resume
  when there is one; otherwise a short neutral label such as "Databases" is allowed. Skill text stays verbatim.
- APPROVED SECTIONS ONLY: the final resume has exactly Name, Designation, Professional Summary, Technical Skills,
  Certification, Professional Experience, Education. There is no Key Points, Achievements, Accomplishments,
  Highlights, Career Timeline, Key Skills or Projects section. Never invent one.
- Items under headings such as Key Points / Achievements / Accomplishments / Highlights: put each item where it
  belongs - in responsibility_ids of the employment/project entry it clearly belongs to, otherwise in summary_ids.
  Each item id may be used ONCE only. Never list the same item in two places. Career-timeline lines repeat the
  experience section: put them in "unmapped" with reason "career timeline".
- "kind":"project" for separately listed project blocks, with "belongs_to" pointing at its employer entry;
  "employment" for jobs. Projects are not a separate section.
- Keep each employer / project block separate. Do not merge blocks. Do not assume missing values: use null.
- Items that fit no field (awards, languages, declarations, hobbies...) go to "unmapped".
- Items flagged as Key Skills table cells are not included; ignore them.
Return JSON only."""

CORR_SYSTEM = """You are a proofreader for resume sentences. You receive items: {"id","text"}.
Propose ONLY genuine spelling mistakes, grammatical errors and punctuation errors.
Return JSON: {"corrections":[{"id","find","replace","type":"spelling|grammar|punctuation","meaning_risk":"low|high","reason"}]}
- "find" must be an exact fragment of the item text; keep it as short as possible (a word or short phrase).
- Never change names, company or client names, designations, dates, numbers, certifications, acronyms,
  product or technology names, or technical terminology. Do not rephrase, improve, shorten or expand.
- Do not add facts, skills or claims. Do not make sentences sound more impressive.
- If a fix could change the meaning or a technical fact, set meaning_risk to "high".
- If nothing needs fixing return {"corrections":[]}. Return JSON only."""


def _flags(it):
    f = []
    if it.get("is_bullet"):
        f.append("bullet")
    if it.get("bold"):
        f.append("bold")
    if it.get("table_pos") is not None:
        f.append(it["location"])
    return ",".join(f)


def _parse_json(text):
    text = (text or "").strip()
    text = re.sub(r"^```(?:json)?\s*|\s*```$", "", text)
    try:
        return json.loads(text)
    except Exception:
        m = re.search(r"\{.*\}", text, re.S)
        if not m:
            raise ValueError("AI response was not JSON")
        return json.loads(m.group(0))


class OpenAIProvider:
    def __init__(self, client, model):
        self.client, self.model = client, model

    @classmethod
    def from_env(cls):
        key = os.getenv("OPENAI_API_KEY", "").strip()
        if not key:
            return None
        try:
            from openai import OpenAI
        except ImportError:
            print("[AI] The 'openai' package is not installed; AI mode disabled.")
            return None
        return cls(OpenAI(api_key=key), os.getenv("NSIGHT_OPENAI_MODEL", "gpt-5.4-mini"))

    def _json(self, system, user):
        resp = self.client.chat.completions.create(
            model=self.model,
            messages=[{"role": "system", "content": system}, {"role": "user", "content": user}],
            max_completion_tokens=16000, reasoning_effort="low")
        return _parse_json(resp.choices[0].message.content)

    def plan(self, items):
        lines = ["%s | %s | %s" % (i["id"], _flags(i), i["text"]) for i in items]
        body = "\n".join(lines)
        if len(body) > int(os.getenv("NSIGHT_AI_MAX_CHARS", "400000")):
            raise ValueError("resume too long for one AI call (not truncated)")
        return self._json(PLAN_SYSTEM, body)

    def corrections(self, batch):
        out = self._json(CORR_SYSTEM, json.dumps(batch, ensure_ascii=False))
        return out.get("corrections", []) if isinstance(out, dict) else []

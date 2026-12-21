# Nsight Resume Formatter - hybrid AI + Python (final integration)

## Files
| File | Status |
|---|---|
| app.py | MODIFIED - your working app.py with the hybrid integrated (all routes, SharePoint, DB row, logos, naming, PDF conversion kept) |
| ai_understanding.py | NEW/UPDATED - OpenAI calls: classification plan (ids only) + correction proposals |
| source_content.py | NEW/UPDATED - extraction, plan resolver, section policy, duplicate rules, correction guard, validator |
| output_verification.py | NEW/UPDATED - PDF-vs-DOCX check, heading audit, template-preserved check |
| requirements.txt | UPDATED (openai added) |
| tests/ | fake AI, synthetic fixtures, two test scripts |
| ../frontend/ValidationPanel.jsx, INTEGRATION.md | NEW - drop-in UI panel + exact steps |
Not touched by me: sharepoint.py, your template .docx, practice_logos/, the React app.

## Behaviour
- Only these sections are ever printed: Name, Designation, Professional Summary, Technical Skills, Certification, Professional Experience, Education. `RENDER_EXTRA_SECTIONS` is gone. `enforce_approved_sections()` runs before rendering and strips anything else; a heading audit on the finished DOCX rejects Key Points / Accomplishments / Achievements / Career Timeline / Highlights / Key Skills / Projects.
- Content from Key Points / Achievements / Highlights is kept: the AI places it in the experience block it belongs to or in Professional Summary; anything left over goes to Professional Summary (flagged). Career Timeline repeats experience and is listed for review. Candidate "Key Skills" tables are printed inside Technical Skills (their own headings, wording unchanged).
- Each source id is printed once. Repeats under those unapproved headings of text that is already printed are suppressed (listed in `_review_items`). Repetitions that exist inside the approved sections of the original are preserved.
- Projects: no "Projects:" heading. Project blocks are nested inside their employer's entry (or are ordinary experience entries). I could not check your template to see whether it has such a heading, so none is printed.
- AI is required (`NSIGHT_AI_REQUIRED` defaults to 1). If OpenAI fails or is not configured, `/api/format-resume` and `/api/sharepoint/format` return HTTP 503 with the reason and nothing is generated. There is no silent rule-based substitute. `NSIGHT_ALLOW_RULES_FALLBACK=1` (only with `NSIGHT_AI_REQUIRED=0`) enables a clearly flagged recovery mode whose output cannot be downloaded without an authorised override.
- Grammar: AI proposes, Python decides. Auto-applied only if the AI rated it low-risk and a guard passes (protected names/numbers/acronyms/product terms untouched; words that appear in skills, certifications, company, client, role, project or technologies are untouched; only near-spelling or function-word edits). Company, client, role, dates, technologies, skills, certifications and education lines are never auto-corrected. Everything else is `needs_review`; a reviewer can approve via `POST /api/apply-corrections`.
- Template: the output is built on `Nsight__Sample_Resume_Template.docx`; a missing template is an error. After generation `verify_template_preserved()` compares header text, footer text, page size and margins with the template file.

## Install and run (Windows PowerShell, from backend/)
    python -m venv venv
    .\venv\Scripts\Activate.ps1
    pip install -r requirements.txt
    $env:OPENAI_API_KEY = "<your key>"          # or put OPENAI_API_KEY=... in .env
    $env:NSIGHT_AI_REQUIRED = "1"
    $env:NSIGHT_OVERRIDE_TOKEN = "<long random value>"     # optional, authorised reviewers only
    python app.py
Tests (fake AI, stand-in template, never your SharePoint):
    python tests\make_fixtures.py
    python tests\test_pipeline.py
    python tests\test_ai_hybrid.py

## API additions (non-breaking)
`validation` next to `data` in format responses; `data._source/_plan/_corrections/_review_items/_warnings/_validation/_ai`; 422 + `validation` on blocked download/upload; 503 on AI failure; `POST /api/apply-corrections`; optional `review_override: {token, reviewer}` on download/upload.

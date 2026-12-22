# Phase 2 — complex visual resume extraction

## Why this phase exists

Phase 1 expanded text extraction for DOCX structures. The production failure showed that a resume can also carry essential career history in images, infographic timelines, charts, SmartArt, and visually arranged PDF pages. A text-only extraction path cannot reliably reconstruct those relationships.

## Runtime design

- `backend/app.py` remains the active Flask backend.
- `backend/visual_extraction.py` inspects embedded DOCX images and PDF pages containing images or vector drawings.
- OpenAI vision transcription uses `NSIGHT_VISION_MODEL` (default: `gpt-4o-mini`) and the existing `OPENAI_API_KEY`.
- DOCX chart/SmartArt XML text is extracted directly where available.
- Visual transcription is appended as source evidence before the existing AI classification step.
- Existing source-lock and final DOCX integrity checks remain enabled. They have not been bypassed or weakened.
- A visual asset that cannot be inspected results in an explicit 422 response instead of silently disappearing.

## Render settings

Keep the existing native Python service.

- Root Directory: `backend/`
- Build Command: `pip install -r requirements.txt`
- Start Command: keep the current working command unchanged.
- Do not use `apt-get`, Docker, `apt.txt`, or `pytesseract`.

Optional Render environment variables:

| Variable | Default | Purpose |
|---|---|---|
| `OPENAI_API_KEY` | required by existing AI workflow | Existing API credential |
| `NSIGHT_OPENAI_MODEL` | `gpt-5.4-mini` | Existing resume classification model |
| `NSIGHT_VISION_MODEL` | `gpt-4o-mini` | Vision model for embedded images and visual PDF pages |
| `NSIGHT_MAX_VISUAL_IMAGES` | `30` | Maximum DOCX images inspected; exceeding the limit fails explicitly |
| `NSIGHT_MAX_VISUAL_PAGES` | `30` | Maximum visually complex PDF pages inspected; exceeding the limit fails explicitly |

The visual extraction sends resume images/pages to the configured OpenAI API, just as the existing workflow sends extracted resume text. Confirm that this processing is permitted under the organisation's data-handling policy before production use.

## Current validation

The four synthetic visual-extraction unit tests pass. Syntax compilation passes. Live OpenAI calls, full Render end-to-end tests, and real-world complex-resume coverage have not yet been verified. This phase improves extraction coverage but does not establish a guarantee that every possible resume design is parsed perfectly. Human review remains necessary when the source layout does not make a relationship clear.

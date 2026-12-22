# Nsight Resume Formatter – targeted fixes

This update preserves the existing React frontend, Flask API routes, SharePoint integration, and JSON response shape.

## Fixes
- Replaced the backend and public sample template with the official Nsight template supplied for this project (current Santa Clara headquarters footer and official header branding).
- Improved DOCX extraction to include nested tables, table-based header/footer content, and text boxes while retaining explicit structural markers.
- Optimized source-wording restoration by narrowing candidates with token overlap before similarity scoring. The existing 0.90 acceptance threshold remains unchanged.
- Added explicit complex-layout instructions to the AI classifier to prevent merging parallel columns/sidebars or duplicating repeated header/footer content.
- Preserved extracted accomplishments in the generated output.
- Applied reverse-chronological ordering only when all experience dates can be parsed reliably; otherwise source order is retained.
- Added post-generation integrity checks for required candidate content and Nsight header/footer branding. Invalid output is rejected rather than silently returned.
- Corrected whitespace deduplication regexes in non-technical skill classification.

## Deliberately unchanged
- React UI and styling.
- Existing API endpoint names and payload structure.
- SharePoint operations and environment variable names.
- Existing resume normalization and source-verification threshold.
- Official Nsight template output approach: uploaded resumes are mapped into the Nsight standard template, not copied in their original visual design.

## Security
- Local `.env` files, virtual environments, Git internals, node_modules, and build artifacts are excluded from this package. Configure secrets through local environment variables or Render Environment settings.


## Phase 2 — visual-layout extraction (no Docker / no Tesseract)

- Added `backend/visual_extraction.py` to inspect embedded DOCX images and visually complex PDF pages using the already-configured OpenAI API.
- Extracts text from DOCX chart/SmartArt XML where available.
- Vision transcription explicitly preserves separate career-timeline segments and refuses to guess company/role/date relationships when alignment is unclear.
- Visual evidence is appended to the source text before AI classification, so the existing source-lock and generated-DOCX integrity validation still apply.
- A resume containing visual assets is rejected with a clear error if visual inspection cannot run; visual content is not silently skipped.
- The timeline renderer now retains partially mapped timeline rows instead of dropping a row solely because its company field is empty.
- No Docker, Tesseract binary, `apt-get`, frontend redesign, API route changes, SharePoint changes, or template changes are required.
- Render Build Command remains `pip install -r requirements.txt`.

## Phase 2 verification

- `app.py` and `visual_extraction.py`: Python syntax compilation passed.
- `backend/tests/test_visual_extraction.py`: 4/4 synthetic tests passed (embedded DOCX image, vector PDF page, plain DOCX with no visual assets, and explicit failure when visual inspection is unavailable).
- Full Flask/API integration and live OpenAI vision calls were not run in this environment; they require the project's runtime dependencies and configured API credentials.

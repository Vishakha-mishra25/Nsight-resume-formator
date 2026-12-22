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

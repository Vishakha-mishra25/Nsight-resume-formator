# Phase 1 – Universal document extraction

## What changed
- DOCX extraction now reads body paragraphs and tables in document order, including nested tables.
- Header/footer paragraphs and tables are included.
- Text boxes are read from WordprocessingML text-box nodes.
- Text stored in chart and SmartArt package XML is included.
- Embedded raster images are OCR-processed when Tesseract is available.
- PDF pages retain page markers; OCR runs on pages with sparse text and pages containing images/vector graphics.
- Unsupported AI-generated field values are pruned individually and recorded in `_warnings`; an otherwise valid resume is not rejected because one AI field was unsupported.
- Source-wording matching uses token-overlap narrowing before SequenceMatcher to reduce timeout risk.

## Deployment
The Render service uses `backend/` as its root directory. `backend/apt.txt` installs the Tesseract OCR binary, while `backend/requirements.txt` installs the Python wrapper.

If OCR is unavailable in another environment, ordinary DOCX/PDF text extraction still works; OCR-specific content may be absent.

## Verification
`backend/tests/test_universal_extraction.py`: 5/5 passed in the active runtime.
Live OpenAI output quality and real complex-resume end-to-end behavior still require testing.

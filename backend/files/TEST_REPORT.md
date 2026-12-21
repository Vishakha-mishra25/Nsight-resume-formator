# Test report

## Actually performed (synthetic fixtures, STAND-IN template, FAKE AI, stubbed SharePoint, LibreOffice PDF)
- tests/test_pipeline.py: RESULT: 32/32 passed  (content preservation, no new words, no omission, section order, duplicates, DOC/DOCX/PDF upload, downloads + file naming, blocked/override download, long resume, incomplete extraction)
- tests/test_ai_hybrid.py: RESULT: 28/28  (no Key Points / Notable Accomplishments / other unapproved headings, no duplicated bullets from the reproduced Key Points + Accomplishments case, allowlist, heading audit, footer/template check mechanics, missing template error, nested projects without "Projects:" heading, AI failure = 503 with no output, rules recovery blocked, grammar guard + product-name protection, reviewer approval, bad/forgetful AI)

## NOT performed - files unavailable, so these are UNVERIFIED
- Your official Nsight sample DOCX: logo, header, footer address, margins, fonts/spacing, page layout, practice-logo placement.
- Your Nsight guidelines PDF.
- The Sameer Vaid original and previously formatted resumes (the real Key Points / Notable Accomplishments case, real experience structure, real content-loss check).
- Live OpenAI calls (model output quality, token limits, the exact gpt-5.4-mini parameters).
- Real SharePoint, the React frontend, Microsoft Word PDF conversion.

# Nsight Resume Formatter — Source Preservation Rules

## Required behavior

1. The uploaded resume is the only source of candidate content.
2. The formatter changes layout and section placement only. It does not rewrite, paraphrase, shorten, expand, correct, or invent candidate wording.
3. A source section may be mapped to the closest Nsight template section when the heading differs:
   - Career Objective / Objective / Profile / Summary → Professional Summary
   - Core Competencies / Key Skills / Domain Expertise / Areas of Expertise / Skill Set → Technical Skills
   - Certifications / Training / Courses / Professional Development → Professional Certifications
   - Employment History / Work Experience / Career History / Executive Career → Professional Experience
   - Academic Background / Academic Qualifications → Education
   - Awards / Achievements / Recognition → Accomplishments
4. Mapping a heading does not authorize changing the items underneath it.
5. If the candidate did not provide content for a template section, that section is omitted. No placeholders or generic content are added.
6. Unsupported AI-generated values are skipped individually instead of causing the entire resume to fail. The source-backed content remains.
7. Employment company, designation, and duration must not be mixed. Ambiguous relationships remain blank rather than guessed.
8. The existing frontend, API routes, SharePoint integration, and document-generation layout are not intentionally redesigned by this change.

## Targeted code changes

- Strengthened the AI classifier prompt with explicit synonym-to-template mappings and source-only instructions.
- Normalized alternate section names such as `career_objective`, `profile`, `core_competencies`, `domain_expertise`, `training`, and `academic_qualifications`.
- Corrected grouped `key_points` objects so they are mapped into the Technical Skills section rather than stringified into malformed text.
- Replaced all-or-nothing content validation with source-lock pruning: unsupported AI values are omitted and logged, while valid source-backed values remain.
- Removed the old heuristic that reclassified non-technical competency items away from the user's requested Technical Skills output section.

## Verification

- `backend/app.py` passes Python syntax compilation.
- Targeted normalization/source-lock tests cover grouped Core Competencies, source-backed certification content, and an unsupported/mismapped company value.
- A full live OpenAI run against the uploaded resume was not performed as part of this patch.

---
name: brd-reviewer
description: Review Business Requirements Documents in `.docx` or `.pdf` format by extracting paragraph-level context, drafting clarification questions for unclear statements, and producing a final Word review artifact. Use when the user wants a BRD reviewed, challenged for ambiguity, or redlined with proposed wording improvements while preserving Word-native review features for DOCX sources and a structured review memo for PDF sources.
---

# BRD Reviewer

## Overview
Review a BRD paragraph by paragraph, capture clarification questions for ambiguous or incomplete requirements, and generate a Word review artifact.

Prefer the bundled pipeline so the final deliverable is a file-based review artifact instead of chat-only notes.

## Workflow
1. Confirm the source BRD `.docx` or `.pdf` path.
2. Initialize the paragraph review JSON:
   ```bash
   python scripts/brd_review_pipeline.py init-review \
     --input <brd.docx-or-pdf> \
     --output <brd.review.json>
   ```
3. Read the BRD and fill the review JSON.
   - For every `paragraphs[]` item, keep `paragraph_index`, `style_id`, `heading_path`, `page_number`, and `source_text` unchanged.
   - Set `needs_comment` to `true` when the paragraph is unclear, incomplete, internally inconsistent, or missing acceptance criteria, data definitions, ownership, dependencies, assumptions, or edge cases.
   - Write `comment_question` as a concise reviewer question suitable for a Word comment.
   - Set `needs_revision` to `true` when the paragraph should be rewritten for precision, completeness, grammar, or testability.
   - Write `proposed_replacement` as full replacement language, not fragments.
   - Use `issue_tags` to make the reason explicit. Prefer tags such as `ambiguity`, `scope`, `actor`, `data`, `workflow`, `exception`, `dependency`, `acceptance-criteria`, `nonfunctional`, `term-definition`, or `conflict`.
4. Materialize the final reviewed DOCX in the same folder as the source BRD:
   ```bash
   python scripts/brd_review_pipeline.py materialize \
     --input <brd.docx-or-pdf> \
     --review-json <brd.review.json> \
     --output <brd.reviewed.docx> \
     --author "Codex BRD Reviewer"
   ```
5. Verify output quality.
   - Confirm the reviewed file exists beside the source BRD.
   - For `.docx` input, confirm Word comments appear on paragraphs with `needs_comment=true` and tracked changes are visible for paragraphs with `needs_revision=true`.
   - For `.pdf` input, confirm the output is a standalone review `.docx` that includes the review summary and paragraph-level findings.
   - If the BRD relies heavily on tables or special layout, use the `$doc` skill workflow to render and visually inspect the result before delivery.

## Review standard
- Question every paragraph that leaves implementation choices unresolved.
- Favor reviewer comments for missing information and tracked changes for proposed wording.
- Rewrite requirements into concrete, testable statements.
- Flag undefined actors, systems, interfaces, calculations, timing, permissions, and exception handling.
- Do not silently invent business rules. If the BRD lacks a critical detail, ask for it in the comment instead of guessing.
- Keep comments short and specific enough to be actionable in a comment balloon.
- Keep proposed replacements professional and directly usable in the document.

## Output contract
- Always produce:
  - `<name>.review.json`
  - `<name>.reviewed.docx`
- Place both outputs in the same folder as the source BRD unless the user explicitly requests another path.
- For `.docx` sources, the primary deliverable is a reviewed copy of the source document with comments and tracked changes.
- For `.pdf` sources, the primary deliverable is a standalone review `.docx` generated from the review JSON because comments and tracked changes cannot be written back into the PDF.
- Treat chat analysis as supplemental only. The `.docx` deliverable remains primary.

## Resources
- Paragraph review schema: `references/review-json-schema.md`
- Main tool: `scripts/brd_review_pipeline.py`

## Dependencies
Install once if missing:
```bash
python -m pip install python-docx lxml pypdf
```

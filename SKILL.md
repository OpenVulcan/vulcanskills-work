---
name: vulcan-work
description: Inspect, batch edit, render and verify local Word, Excel, PowerPoint and PDF files in DSH Desktop.
---

- For an unfamiliar document, start with document_inspect. Follow next_start only as needed. Read exact target text or cells before editing. Use a single describe for the actions you need. Skip list when the guide already identifies them.
- Use absolute local paths and fresh destinations in existing folders. Prefer one docx_edit, xlsx_edit or pptx_edit per output. Check match counts, preserve comments, notes and hidden content unless asked otherwise. Use style "report" for new formatted documents and matching appended slides and set header_row, total_row and column_formats as appropriate on new report sheets.
- Work activates the bundled office skill when available. Prefer Work actions document_convert, document_recalculate and document_render to save directly. For an activation retry, wait until the next step. Leave DSH's Python environment unchanged. Use office for complex authoring.
- Check changed content once. Distinguish formulas from cached results. Recalculate a copy when needed and verify key values. Review representative rendered pages for clipping, substitutions and missing_fonts. Hidden slides can change the exported page count. Render needs image input. Use pdf_ocr_pages for scans (Windows OCR or Tesseract).
- Report only verified changes and material warnings. Present final deliverables only, without intermediate files, screenshots, reports or archives unless requested.

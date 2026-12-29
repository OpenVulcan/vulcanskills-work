---
name: vulcan-work
description: "Start here for script-free PDF forms, Excel formulas and recalculation, Word tables, PowerPoint and PDF conversion. Structured reads work without images. Activates bundled office when available."
---

Use the structured actions below first. Office is linked automatically when available. Use its separate guide only for custom authoring beyond these actions. No Python setup or XML inspection is needed for routine tasks.

Use Work for conversion and recalculation to preserve reading order and formula regions. Work requires path, format and output_path. Native Office's "input" argument does not apply. If text_order_normalized_pages is returned, only the read was corrected. Export the original Word document with Work to a new file.

```json
{"operation":"call","skill":"vulcan-work","action":"document_convert","arguments":{"path":"<source.docx>","format":"pdf","output_path":"<destination.pdf>"}}
```

- Use absolute paths. Write intermediate copies outside the deliverables folder and save each final file once to a fresh path in an existing directory. Use one batch edit per file.
- PDF forms: to merge and edit, start with pdf_compose (include_values=true). Its returned field_map gives each source, value and exact "to" name for pdf_fill_form. Never pass field_map as input. Verify the final fields once with pdf_inspect (include_values=true). For page text use pdf_extract_text instead.
- Excel: when sheet ownership is unclear, use document_inspect once per workbook for names and used ranges. Batch only the needed cells with xlsx_read_ranges (100 total per file per call). Use xlsx_edit, recalculate directly to the final path, then verify inputs, caches and editable flags in one batch per workbook. Skip intermediate reads. Never edit a cell with editable=false.
- Word: docx_append_paragraphs creates real tables. Verify with docx_read_blocks. Preserve comments, notes and hidden content unless asked otherwise.
- Use document_inspect only to discover unknown structure. Reuse successful reads of unchanged files. Use structured data for content checks. Render only if visual layout matters and the model accepts images. For text-only models use structured reads. Report material warnings, missing fonts and formula_changes. Present only requested deliverables.

---
name: vulcan-work
description: "Start here for script-free PDF forms, Excel formulas and recalculation, Word tables, PowerPoint and PDF conversion. Structured reads work without images. Activates bundled office when available."
---

Use Work actions for routine document tasks. DSH Office links automatically. Its separate guide is for custom authoring. Stay in the workspace. Do not probe apps, automate Office via shell, or use scripts for document processing.

For multiple deliverables, defer all final checks until the last write. **Call document_readback once on unchecked final files only.** This replaces individual pdf_inspect, pdf_extract_text, xlsx_read_ranges and docx_read_blocks checks on those outputs. If next_file is returned, continue with the same files and start_file=next_file. If a result was needed earlier, reuse it and omit that file from the batch.

**Reserve each final filename for the last write.** Before filling a merged PDF or recalculating an edited workbook, use `intermediate: true` **without output_path** on pdf_compose or xlsx_edit. Pass its returned output_path as path to pdf_fill_form or xlsx_recalculate and set the final output_path there. Work manages workspace intermediates. No shell temp files, moves or deletes. For standalone writes use unused absolute output paths in existing folders.

Include the exact skill name on every vulcan_skills_call. Describe only needed actions together and reuse their schemas.

```json
{"operation":"describe","skill":"vulcan-work","actions":["xlsx_list_sheets","xlsx_read_ranges","xlsx_edit","xlsx_recalculate","document_readback"]}
```

- PDF forms: start with pdf_compose (include_values=true, intermediate=true if filling next). Its field_map gives each source, value and exact "to" name for pdf_fill_form. Skip pre-reading each source unless you need other data. Never send field_map as input.
- Excel: first map sheets to workbooks. A sheet may belong to only one. Follow next_sheet before reporting any missing. Use xlsx_read_ranges for necessary input checks, one batch per file. Use xlsx_edit with intermediate=true, then xlsx_recalculate to the final path. Select inputs, requested results, relevant totals and editable flags together in the final batch. Skip unrelated cells. Never test-write a cell with editable=false.

```json
{"operation":"call","skill":"vulcan-work","action":"xlsx_list_sheets","arguments":{"paths":["<first.xlsx>","<second.xlsx>"]}}
```

- Word: preserve names and field values verbatim unless translation is requested. docx_append_paragraphs creates native tables. For a title, table and conclusion, pass both paragraphs together with table after_paragraph=1. Preserve hidden content, comments and notes.
- Conversion: Convert directly with path, format and output_path. Check requested titles or reading order in the saved PDF. Read the source only if you need to compare or edit it. If text_order_normalized_pages is returned, only extraction was corrected. Export the original Word file with Work.

```json
{"operation":"call","skill":"vulcan-work","action":"document_convert","arguments":{"path":"<source.docx>","format":"pdf","output_path":"<final.pdf>"}}
```

Match PDF checks to the request. For values, editability and page count use include_values=true alone. Compare fields[].value and read_only. Extracting text cannot verify form entries. For body text use start_page and end_page together. If both checks are required, combine all three options on the same path.

Final check example. Include only checks still needed. Select tight Excel ranges together. Work automatically batches up to 1,000 cells per workbook. DOCX takes just path. A table block with row_count, grid_columns and cells_per_row is evidence of a native Word table. No XML or shell inspection is needed.

```json
{"operation":"call","skill":"vulcan-work","action":"document_readback","arguments":{"files":[{"path":"<forms.pdf>","include_values":true},{"path":"<book.xlsx>","ranges":[{"sheet":"Data","range":"A1:C4"}]},{"path":"<final.pdf>","start_page":1,"end_page":1},{"path":"<report.docx>"}]}}
```

Compare returned data against the request. Keep successful results. Use individual readers only for one file, missing evidence, failed items, continuations or changed data. Render only for visual tasks on image-capable models. Report material warnings, missing fonts and formula_changes. Present requested deliverables only.

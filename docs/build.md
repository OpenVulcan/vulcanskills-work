# Vulcan Work · DSH

This repository builds the DSH edition only. The package contains the action schemas, Python modules, Windows OCR helper, the skill guide and licenses. It does not include an interpreter, a converter, a model or a second copy of the desktop dependency set.

## Build and test

Use Node.js 24 or later, npm and the primary runtime directory from a DSH Desktop installation. The directory must contain `runtime.json` and `dependencies/python`. Run from the repository root.

```powershell
$env:DSH_PRIMARY_RUNTIME = 'D:\developer\DeepSeek Harness\resources\runtime\primary-runtime'
npm test
npm run build
```

The English `README.md` mirrors `README.en.md`. Update the Simplified Chinese source and translations together. For npm the build stages only the English homepage at the package root, rewrites its links and logo URL, and places the translations in `docs/readme/`. Multiple root READMEs can cause npm to select a translation as the package page. Use the resulting archive for publication so GitHub keeps the original relative links.

The build produces `dist/vulcanskills-work-<version>.tgz` and `dist/openvulcan.work.json`. Keep these files together for OpenVulcan's offline installation test. The pin binds the npm identity, version, host and SHA-512 digest to this archive. Changing any packaged file requires a rebuild. Never replace the contents of a published version.

## Host contract

- `package.json` identifies the official script package. `vulcan-skill.json` declares its actions, runtime and dependency ranges. Script protocol 1.1 introduces `dependencies: "host"`. This version is independent of the skill and runtime npm versions.
- DSH supplies its local Python and the distribution versions returned by `load_workspace_dependencies`. The package uses openpyxl, pypdf, python-pptx and Pillow. It vendors defusedxml for XML parsing under [its license](../licenses/defusedxml-LICENSE.txt). The document handlers are adapted from [Vulcan Work](../licenses/vulcan-work-LICENSE.txt).
- All actions default to implicit registration under `/vulcan-work`. OpenVulcan sends approved native operations through the active session's tool pipeline. Recalculation uses `document_recalculate`, PDF preview uses `document_convert`, and OCR uses `document_render`. Work cannot select a renderer executable or inject its own host result.
- Rendering for OCR requires an image-capable route. Windows uses system OCR and its installed languages. Other platforms need Tesseract on PATH and language data. The helper sends page images through a pipe. DSH still manages its own attachments and native conversion outputs.
- Input and output paths must be absolute local paths. Choose an unused destination in an existing directory. Verify conversions, fonts and calculated cells before delivering a document.

## Action selection

Use `describe` with an `actions` array for the few unknown schemas, or a group such as `document`. All calls are still individually scoped to the session. The compact `document_inspect` result has a one-based `next_start` for additional blocks, sheets, slides or pages. Only the selected items are summarized. A PDF page with no extractable text can be blank or scanned.

For multi-file delivery, write the last edit or conversion directly to its final path. `document_readback` opens each saved file using its normal bounded reader. Each result contains its path and either data or an error. Check the data against the request. Retry only missing or failed selections with the individual reader. A subsequent call always reopens the files.

| Action | Behavior |
| --- | --- |
| `document_readback` | One to eight distinct final paths. DOCX returns body blocks. Native tables report direct row_count, grid_columns if declared and cells_per_row when all direct rows have the same physical width. A varying cell count does not imply a corrupted table. XLSX requires ranges. PDF returns document-wide field metadata by default. Use `include_values: true` for field values and check `read_only` for editability. Paired `start_page` and `end_page` alone return only body text. With the pair, add `include_values` to read fields from the same snapshot (false for metadata, true for values). Page bounds restrict text only. Check conversion results on the saved output and read the source only when comparison is needed. When a batch is paged, repeat the same files with the one-based start_file from next_file. Follow individual pagination and truncation markers. |
| `docx_edit`, `docx_append_paragraphs` | Edit original blocks by exact text and count or create a document with the append action. Supply `tables` with rectangular text `rows`, optional `header_row` and `after_paragraph` (number of new paragraphs preceding the table). |
| `pdf_compose`, `xlsx_edit` | Choose either a new final `output_path` or `intermediate: true`. For an intermediate, pass the exact returned path to `pdf_fill_form` or `xlsx_recalculate`. The current DSH agent tracks the file in the workspace root and the skill removes it only after a successful write, if its identity and contents are unchanged. A failed write can be retried. A change in grouped formulas keeps the edited workbook. Inspect recovery_path if cleanup cannot safely finish. Interrupted or abandoned calls may leave an intermediate. |
| `xlsx_edit` | Group cells by sheet. Supply a source to edit existing sheets, or omit it to create a workbook. Editing clears cached results across sheets, including array and data table ranges. Recalculate before using the results. |
| `xlsx_list_sheets` | Use `paths` alone for up to 10 workbooks. Each entry of `workbooks` includes its own path, sheet names, visibility and page cursor. The batch divides a 100-sheet response budget among the files. Follow each `next_sheet` with `path` and `start_sheet` for that file. Single-file calls keep their original response. |
| `xlsx_read_ranges` | Pass one workbook path and an ordered array of up to 10 `{sheet, range}` selections. Single, multi-range and final reads stream selections in batches of up to 100 cells, with a 1,000-cell total per workbook including overlaps and blanks. Order, coordinates and annotations span batch boundaries. Fully covered selections reuse cells from the same snapshot. Later calls reopen the file. Use `xlsx_read_range` for a single selection or a text continuation. |
| `pdf_compose` | Pass `include_values: true` only when matching form values. Use `field_map` entries (`source` starts at 1, `from` and `to` are exact names) to address merged fields. If truncated, page through `pdf_inspect`. |
| `pptx_edit` | Use original slide positions, including hidden slides. Apply replacements before removals and additions. Keep at least one original slide. |
| `document_convert`, `document_recalculate` | Supply an absolute source `path`, an allowed `format` and a fresh `output_path` with the matching suffix. DSH owns supported conversions. |
| `document_render` | Return images in the session. Optionally provide one PNG `output_path` or an existing `output_dir` for numbered PNGs. Page numbers, worksheet selections and missing fonts are returned when available. |

Each edit batch writes one new file after validation. A multi-image export stages all pages before publishing each PNG exclusively. Native PNGs retain their bytes, while normalized JPEG or WebP attachments are transcoded to PNG. No diagram or screenshot needs to be copied out of the attachment store by shell.

Use `editable` from `xlsx_read_range`. Grouped formula cells include `anchor` and `ref`, even if the anchor is outside the query. A blank cell may contain only its address, null value and editability. Native XLSX recalculation compares grouped ranges and input references. Work restores a split one-input data table only when every cached cell and TABLE reference matches. Check `formula_changes` and `warnings` before reusing a recalculated workbook. Standalone TABLE formulas are protected even without their original range.

For Office's horizontal Chinese headings split across fallback fonts, Work can reorder interleaved glyphs with unambiguous widths, positions and Unicode mappings in Word PDF exports and PDF reads. A read-time repair sets `text_order_normalized_pages` with a warning and leaves the file unchanged. For a corrected Word export, use Work `document_convert` on the source and check for `text_order_corrected_pages` on conversion. Ambiguous candidates set `text_order_uncertain_pages` on read. Unsupported layouts retain their native order. Review missing fonts and any page warnings. Numbered render files use the native page number when supplied.

Use `style: "report"` on new DOCX, PPTX or XLSX files and on appended slides. On new report worksheets, set `header_row`, `total_row` and optional `column_formats` such as `{"B":"integer","C":"decimal","D":"percent"}`. Treat visual review, recalculation and structural inspection as separate checks.

## Integration

Use a local OpenVulcan build with the matching VulcanSkills library and the Work pin. The host test uses an isolated DSH profile and synthetic files. See [OpenVulcan verification](https://github.com/OpenVulcan/dsh-openvulcan/blob/main/docs/skills-work.md) for the commands. A registry-only build needs a released host-aware library and Work package before online installation can be verified.

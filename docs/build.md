# Vulcan Work · DSH

This repository builds the DSH edition only. The package contains the action schemas, Python modules, Windows OCR helper, the skill guide and licenses. It does not include an interpreter, a converter, a model or a second copy of the desktop dependency set.

## Build and test

Use Node.js 24 or later, npm and the primary runtime directory from a DSH Desktop installation. The directory must contain `runtime.json` and `dependencies/python`. Run from the repository root.

```powershell
$env:DSH_PRIMARY_RUNTIME = 'D:\developer\DeepSeek Harness\resources\runtime\primary-runtime'
npm test
npm run build
```

The build produces `dist/vulcanskills-work-<version>.tgz` and `dist/openvulcan.work.json`. Keep these files together for OpenVulcan's offline installation test. The pin binds the npm identity, version, host and SHA-512 digest to this archive. Changing any packaged file requires a rebuild. Never replace the contents of a published version.

## Host contract

- `package.json` identifies the official script package. `vulcan-skill.json` declares its actions, runtime and dependency ranges. Script protocol 1.1 introduces `dependencies: "host"`. This version is independent of the skill and runtime npm versions.
- DSH supplies its local Python and the distribution versions returned by `load_workspace_dependencies`. The package uses openpyxl, pypdf, python-pptx and Pillow. It vendors defusedxml for XML parsing under [its license](../licenses/defusedxml-LICENSE.txt). The document handlers are adapted from [Vulcan Work](../licenses/vulcan-work-LICENSE.txt).
- All actions default to implicit registration under `/vulcan-work`. OpenVulcan sends approved native operations through the active session's tool pipeline. Recalculation uses `document_recalculate`, PDF preview uses `document_convert`, and OCR uses `document_render`. Work cannot select a renderer executable or inject its own host result.
- Rendering for OCR requires an image-capable route. Windows uses system OCR and its installed languages. Other platforms need Tesseract on PATH and language data. The helper sends page images through a pipe. DSH still manages its own attachments and native conversion outputs.
- Input and output paths must be absolute local paths. Choose an unused destination in an existing directory. Verify conversions, fonts and calculated cells before delivering a document.

## Action selection

Use `describe` with an `actions` array for the few unknown schemas, or a group such as `document`. All calls are still individually scoped to the session. The compact `document_inspect` result has a one-based `next_start` for additional blocks, sheets, slides or pages. Only the selected items are summarized. A PDF page with no extractable text can be blank or scanned.

| Action | Behavior |
| --- | --- |
| `docx_edit`, `docx_append_paragraphs` | Edit original blocks by exact text and count or create a document with the append action. Supply `tables` with rectangular text `rows`, optional `header_row` and `after_paragraph` (number of new paragraphs preceding the table). |
| `xlsx_edit` | Group cells by sheet. Supply a source to edit existing sheets, or omit it to create a workbook. Editing clears cached results across sheets, including array and data table ranges. Recalculate before using the results. |
| `xlsx_read_ranges` | Pass one workbook path and an ordered array of up to 10 `{sheet, range}` selections. The shared limit is 100 cells. Use `xlsx_read_range` for a single selection or a text continuation. |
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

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
| `docx_edit` | Apply exact replacements in order using original block numbers, then append paragraphs. Each replacement requires an expected count. |
| `xlsx_edit` | Group cells by sheet. Supply a source to edit existing sheets, or omit it to create a workbook. Editing clears cached results across sheets, including array and data table ranges. Recalculate before using the results. |
| `pdf_compose` | Forms with conflicting field names are grouped by source. Use `pdf_inspect` on the merged copy and pass its exact field names to `pdf_fill_form`. |
| `pptx_edit` | Use original slide positions, including hidden slides. Apply replacements before removals and additions. Keep at least one original slide. |
| `document_convert`, `document_recalculate` | Supply an absolute source `path`, an allowed `format` and a fresh `output_path` with the matching suffix. DSH owns supported conversions. |
| `document_render` | Return images in the session. Optionally provide one PNG `output_path` or an existing `output_dir` for numbered PNGs. Page numbers, worksheet selections and missing fonts are returned when available. |

Each edit batch writes one new file after validation. A multi-image export stages all pages before publishing each PNG exclusively. Native PNGs retain their bytes, while normalized JPEG or WebP attachments are transcoded to PNG. No diagram or screenshot needs to be copied out of the attachment store by shell.

Use `style: "report"` on new DOCX, PPTX or XLSX files and on appended slides. On new report worksheets, set `header_row`, `total_row` and optional `column_formats` such as `{"B":"integer","C":"decimal","D":"percent"}`. Treat visual review, recalculation and structural inspection as separate checks.

## Integration

Use a local OpenVulcan build with the matching VulcanSkills library and the Work pin. The host test uses an isolated DSH profile and synthetic files. See [OpenVulcan verification](https://github.com/OpenVulcan/dsh-openvulcan/blob/main/docs/skills-work.md) for the commands. A registry-only build needs a released host-aware library and Work package before online installation can be verified.

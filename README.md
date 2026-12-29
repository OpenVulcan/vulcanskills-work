<div align="center">

<img src="assets/vulcan-logo.png" alt="OpenVulcan" width="120" />

# VulcanSkills Work

**Read, edit and verify Office documents and PDFs in DeepSeek Harness**

[VulcanSkills](https://github.com/OpenVulcan/vulcan-skills) · [OpenVulcan](https://github.com/OpenVulcan/dsh-openvulcan) · DeepSeek Harness · Python

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Issues](https://img.shields.io/github/issues/OpenVulcan/vulcanskills-work)](https://github.com/OpenVulcan/vulcanskills-work/issues)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://github.com/OpenVulcan/vulcanskills-work/pulls)

**English** | [简体中文](README.zh-CN.md) | [繁體中文](README.zh-TW.md) | [日本語](README.ja.md) | [한국어](README.ko.md) | [Español](README.es.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Русский](README.ru.md) | [Português](README.pt-BR.md)

</div>

> The [Simplified Chinese README](README.zh-CN.md) is authoritative. Translation fixes are welcome.

---

## About

Vulcan Work is an optional script skill for DeepSeek Harness (DSH) Desktop. OpenVulcan manages it through VulcanSkills. Its 28 actions let you work on local files, save changes as new copies and check the results before sharing them.

## Highlights

- **Word · DOCX** — Read paragraphs, tables and comments. Replace matching text or create a report with native Word tables.
- **Excel · XLSX** — Read multiple ranges together, distinguish formulas from cached values and recalculate a copy.
- **PowerPoint · PPTX** — Create a deck, add or remove slides, edit text and export a PDF preview.
- **PDF** — Merge forms while keeping same-named fields independent. Check field values and editability alongside selected pages of text.
- **`document_readback`** — Check up to eight saved DOCX, XLSX and PDF files in one call. Each file has its own result, so you can retry just the items that failed.

## Getting started

1. Enable VulcanSkills in a compatible OpenVulcan build. Go to **Settings → VulcanSkills → Official skills** and install and enable **Vulcan Work**.
2. Start with `/vulcan-work` or describe the document task. The model can discover implicit actions through `vulcan_skills_call`.

> Merge the three department forms in filename order. Change only Engineering to Human Resources. Save a new PDF and verify that all three fields still hold the expected values and remain editable.

## Compatibility

One package serves all supported DSH platforms. It uses the host’s Python and libraries. Basic reads and edits work with Office read-only preview turned off.

Conversion, recalculation and rendering use DSH Office tools in Standard or PTC mode. OCR also needs an image-capable model and either Windows OCR language packs or Tesseract with language data on other systems.

- npm · [`vulcanskills-work`](https://www.npmjs.com/package/vulcanskills-work)
- [VulcanSkills](vulcan-skill.json) · Script protocol `>=1.1.0 <2.0.0` · `dsh`
- Windows x64 / ARM64 · macOS x64 / ARM64 · Linux x64 / ARM64

## Development

Use Node.js 24+ and set `DSH_PRIMARY_RUNTIME` to the desktop runtime directory. Run `npm test` and `npm run build` to check the skill and produce the archive and its integrity file.

[Build guide](docs/build.md) · [SKILL.md](SKILL.md) · [vulcan-skill.json](vulcan-skill.json)

## Contributing

Report issues with the platform, host version and a minimal example. Pull requests with tests are welcome. Please remove private data from sample documents.

[Issues](https://github.com/OpenVulcan/vulcanskills-work/issues) · [Pull Requests](https://github.com/OpenVulcan/vulcanskills-work/pulls)

## Acknowledgments and license

Adapted from [Vulcan Work](licenses/vulcan-work-LICENSE.txt). Includes [defusedxml](licenses/defusedxml-LICENSE.txt). Released under the [MIT license](LICENSE).

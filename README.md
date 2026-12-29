<div align="center">

<img src="assets/vulcan-logo.png" alt="OpenVulcan" width="120" />

# VulcanSkills Work

**Read, edit and verify Office documents in DeepSeek Harness**

[VulcanSkills](https://github.com/OpenVulcan/vulcan-skills) · [OpenVulcan](https://github.com/OpenVulcan/dsh-openvulcan) · DeepSeek Harness

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Issues](https://img.shields.io/github/issues/OpenVulcan/vulcanskills-work)](https://github.com/OpenVulcan/vulcanskills-work/issues)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://github.com/OpenVulcan/vulcanskills-work/pulls)

**English** | [简体中文](README.zh-CN.md) | [繁體中文](README.zh-TW.md) | [日本語](README.ja.md) | [한국어](README.ko.md) | [Español](README.es.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Русский](README.ru.md) | [Português](README.pt-BR.md)

</div>

> This DSH edition is available for local testing. There is no standalone edition.

---

## Overview

Work is an optional VulcanSkills package for DSH Desktop. Its 26 actions save changes to new files and keep the originals intact.

## Document tools

- **Word · DOCX** — Read paragraphs, tables and comments. Append paragraphs or replace matching text.
- **Excel · XLSX** — Inspect formulas and cached results. Write cells and recalculate a copy.
- **PowerPoint · PPTX** — Build a deck, edit slides and export a PDF preview.
- **PDF** — Extract text, fill forms, combine pages and recognize scans.

## Getting started

1. In an OpenVulcan test build that includes Work, enable VulcanSkills. Go to **Settings → VulcanSkills → Official skills**, install **Vulcan Work** and make sure it is enabled.
2. Start with `/vulcan-work` or describe the document task. The model can discover implicit actions through `vulcan_skills_call`.

> Check the formulas on the Data sheet, recalculate a copy and compare the totals. Keep the original file.

## Requirements

Basic operations use DSH Desktop’s Python and bundled libraries. You can leave Office read-only preview off. No separate Python setup is needed.

PDF previews, recalculation and OCR use the built-in Office tools in Standard or PTC mode. OCR requires image input and a Windows OCR language pack or Tesseract on other systems.

## Development

`npm test` · `npm run build` · [Development](docs/build.md)

[SKILL.md](SKILL.md) · [vulcan-skill.json](vulcan-skill.json) · [MIT](LICENSE) · [Vulcan Work](licenses/vulcan-work-LICENSE.txt) · [defusedxml](licenses/defusedxml-LICENSE.txt)

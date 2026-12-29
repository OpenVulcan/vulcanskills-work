<div align="center">

<img src="assets/vulcan-logo.png" alt="OpenVulcan" width="120" />

# VulcanSkills Work

**在 DeepSeek Harness 中讀寫、核對 Office 文件與 PDF**

[VulcanSkills](https://github.com/OpenVulcan/vulcan-skills) · [OpenVulcan](https://github.com/OpenVulcan/dsh-openvulcan) · DeepSeek Harness

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Issues](https://img.shields.io/github/issues/OpenVulcan/vulcanskills-work)](https://github.com/OpenVulcan/vulcanskills-work/issues)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://github.com/OpenVulcan/vulcanskills-work/pulls)

[English](README.md) | [简体中文](README.zh-CN.md) | **繁體中文** | [日本語](README.ja.md) | [한국어](README.ko.md) | [Español](README.es.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Русский](README.ru.md) | [Português](README.pt-BR.md)

</div>

> 目前僅提供 DSH 版本供本機測試，沒有獨立執行版。

---

## 簡介

Vulcan Work 是 DSH 桌面版的選用 VulcanSkills 技能套件。26 個動作按需呼叫，修改後另存新檔，保留原件。

## 文件功能

- **Word · DOCX** — 讀取段落、表格與註解，新增段落或取代符合條件的文字。
- **Excel · XLSX** — 檢視公式與快取值，寫入儲存格，在副本重新計算公式。
- **PowerPoint · PPTX** — 建立簡報、編輯投影片，匯出 PDF 預覽。
- **PDF** — 擷取文字、填寫表單、合併頁面，辨識掃描檔。

## 開始使用

1. 在含 Work 離線套件的 OpenVulcan 測試版中開啟 VulcanSkills。到**設定 → VulcanSkills → 官方技能**，安裝並啟用 **Vulcan Work**。
2. 在對話中輸入 `/vulcan-work` 或描述工作。模型可用 `vulcan_skills_call` 查詢與呼叫隱式動作。

> 請核對 Data 工作表的公式，另存副本並重新計算，比較前後的合計，保留原件。

## 執行條件

基本讀寫使用 DSH 桌面版的 Python 與套件，不需另裝 Python。「Office 唯讀預覽」可維持關閉。

PDF 預覽、重新計算與掃描辨識會在標準或 PTC 模式下呼叫內建 Office 工具。OCR 需支援圖片輸入，Windows 使用系統辨識語言套件，其他系統需有 Tesseract。

## 開發與驗證

`npm test` · `npm run build` · [開發與驗證](docs/build.md)

[SKILL.md](SKILL.md) · [vulcan-skill.json](vulcan-skill.json) · [MIT](LICENSE) · [Vulcan Work](licenses/vulcan-work-LICENSE.txt) · [defusedxml](licenses/defusedxml-LICENSE.txt)

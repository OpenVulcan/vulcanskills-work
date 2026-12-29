<div align="center">

<img src="assets/vulcan-logo.png" alt="OpenVulcan" width="120" />

# VulcanSkills Work

**在 DeepSeek Harness 中讀寫、核對 Office 文件與 PDF**

[VulcanSkills](https://github.com/OpenVulcan/vulcan-skills) · [OpenVulcan](https://github.com/OpenVulcan/dsh-openvulcan) · DeepSeek Harness · Python

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Issues](https://img.shields.io/github/issues/OpenVulcan/vulcanskills-work)](https://github.com/OpenVulcan/vulcanskills-work/issues)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://github.com/OpenVulcan/vulcanskills-work/pulls)

[English](README.en.md) | [简体中文](README.zh-CN.md) | **繁體中文** | [日本語](README.ja.md) | [한국어](README.ko.md) | [Español](README.es.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Русский](README.ru.md) | [Português](README.pt-BR.md)

</div>

> 本文以[簡體中文版](README.zh-CN.md)為準。歡迎提交翻譯修正。

---

## 專案介紹

Vulcan Work 是 DeepSeek Harness（DSH）桌面版的選用指令碼技能，由 OpenVulcan 的 VulcanSkills 管理。你可以用自然語言呼叫 28 項操作來處理本機文件。修改後會另存新檔，保留原件，交付前還能讀回檔案核對。

## 主要功能

- **Word · DOCX** — 讀取段落、表格和註解，取代符合條件的文字，製作含原生 Word 表格的報告。
- **Excel · XLSX** — 一次讀取多個儲存格範圍，區分公式與快取值，修改後在副本中重新計算。
- **PowerPoint · PPTX** — 建立簡報、新增或刪除投影片、編輯文字並匯出 PDF 預覽。
- **PDF** — 合併表單時保留同名欄位的獨立性。一次讀取即可核對欄位值、能否編輯及指定頁面的內文。
- **`document_readback`** — 一次讀回最多八份 DOCX、XLSX 和 PDF 成品。每份檔案都有個別結果，只需重試失敗的項目。

## 快速開始

1. 在支援 Work 的 OpenVulcan 版本中啟用 VulcanSkills，前往 **設定 → VulcanSkills → 官方技能**，安裝並啟用 **Vulcan Work**。
2. 在對話中輸入 `/vulcan-work` 或描述工作。模型可用 `vulcan_skills_call` 查詢與呼叫隱式動作。

> 請依檔名順序合併三份部門表單，只將 Engineering 改成 Human Resources。另存為新的 PDF，核對三個欄位的值，並確認仍可編輯。

## 相容性

各平台共用同一個技能套件，直接使用 DSH 桌面版的 Python 和相依套件。基本讀寫可在關閉「Office 唯讀預覽」時使用。

轉換、重新計算和算繪會在標準或 PTC 模式下呼叫 DSH 內建的 Office 工具。掃描文件辨識還需要支援圖片輸入的模型。Windows 使用系統 OCR 語言套件，其他系統需安裝 Tesseract 和相應的語言資料。

- npm · [`vulcanskills-work`](https://www.npmjs.com/package/vulcanskills-work)
- [VulcanSkills](vulcan-skill.json) · 指令碼協定 `>=1.1.0 <2.0.0` · `dsh`
- Windows x64 / ARM64 · macOS x64 / ARM64 · Linux x64 / ARM64

## 開發與建置

使用 Node.js 24 以上版本，將 `DSH_PRIMARY_RUNTIME` 指向桌面版執行環境的目錄。執行 `npm test` 驗證技能，再執行 `npm run build` 產生封裝檔和校驗清單。

[建置指南](docs/build.md) · [SKILL.md](SKILL.md) · [vulcan-skill.json](vulcan-skill.json)

## 參與貢獻

回報問題時請提供平台、主程式版本和最小重現範例。歡迎提交附有測試的 Pull Request。提供範例文件前，請先移除敏感資訊。

[Issues](https://github.com/OpenVulcan/vulcanskills-work/issues) · [Pull Requests](https://github.com/OpenVulcan/vulcanskills-work/pulls)

## 致謝與授權

文件處理功能改編自 [Vulcan Work](licenses/vulcan-work-LICENSE.txt)，套件包含 [defusedxml](licenses/defusedxml-LICENSE.txt)。本專案採用 [MIT 授權條款](LICENSE)。

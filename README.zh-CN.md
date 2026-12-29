<div align="center">

<img src="assets/vulcan-logo.png" alt="OpenVulcan" width="120" />

# VulcanSkills Work

**在 DeepSeek Harness 中读写、核对 Office 文档和 PDF**

[VulcanSkills](https://github.com/OpenVulcan/vulcan-skills) · [OpenVulcan](https://github.com/OpenVulcan/dsh-openvulcan) · DeepSeek Harness · Python

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Issues](https://img.shields.io/github/issues/OpenVulcan/vulcanskills-work)](https://github.com/OpenVulcan/vulcanskills-work/issues)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://github.com/OpenVulcan/vulcanskills-work/pulls)

[English](README.en.md) | **简体中文** | [繁體中文](README.zh-TW.md) | [日本語](README.ja.md) | [한국어](README.ko.md) | [Español](README.es.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Русский](README.ru.md) | [Português](README.pt-BR.md)

</div>

> 简体中文是本文档的基准版本。欢迎提交 Pull Request 改进翻译。

---

## 项目介绍

Vulcan Work 是 DeepSeek Harness（DSH）桌面端的可选脚本技能，由 OpenVulcan 中的 VulcanSkills 管理。你可以用自然语言调用 28 个文档动作，处理本地文件。修改会另存为新文件，保留原件，交付前还可以回读核对。

## 主要功能

- **Word · DOCX** — 读取段落、表格和批注，按匹配结果替换文字，生成带原生 Word 表格的报告。
- **Excel · XLSX** — 一次读取多个选区，区分公式和缓存值，修改后在副本中重算。
- **PowerPoint · PPTX** — 新建演示文稿，增删幻灯片、修改文字并导出 PDF 预览。
- **PDF** — 合并表单时保留同名字段的独立性。可以在一次读取中核对字段值、可编辑状态和指定页正文。
- **`document_readback`** — 一次回读最多八份 DOCX、XLSX 和 PDF 成品。每份文件单独返回结果，某一份失败时只需补查该文件。

## 快速开始

1. 在支持 Work 的 OpenVulcan 版本中启用 VulcanSkills，进入 **设置 → VulcanSkills → 官方技能**，安装并启用 **Vulcan Work**。
2. 在会话中输入 `/vulcan-work`，也可直接描述任务。默认以隐式方式注册动作，模型按需通过 `vulcan_skills_call` 查询和调用。

> 请按文件名顺序合并三份部门表单，只把 Engineering 改为 Human Resources。另存为新 PDF，核对三个字段的值，并确认它们仍可编辑。

## 兼容性

各平台共用一个技能包，直接使用 DSH 桌面端提供的 Python 和依赖库。基础读写无需开启「Office 只读预览」。

转换、重算和渲染在标准或 PTC 模式下调用 DSH 原生 Office 工具。扫描件识别还需要支持图片输入的模型。Windows 使用系统 OCR 语言包，其他系统需要 Tesseract 和对应语言数据。

- npm · [`vulcanskills-work`](https://www.npmjs.com/package/vulcanskills-work)
- [VulcanSkills](vulcan-skill.json) · 脚本协议 `>=1.1.0 <2.0.0` · `dsh`
- Windows x64 / ARM64 · macOS x64 / ARM64 · Linux x64 / ARM64

## 开发与构建

使用 Node.js 24 或更高版本，将 `DSH_PRIMARY_RUNTIME` 指向桌面端运行时目录。运行 `npm test` 验证技能，再运行 `npm run build` 生成归档和校验清单。

[构建指南](docs/build.md) · [SKILL.md](SKILL.md) · [vulcan-skill.json](vulcan-skill.json)

## 参与贡献

反馈问题时请提供平台、宿主版本和最小复现示例。欢迎提交带测试的 Pull Request。提交示例文档前请先移除敏感信息。

[Issues](https://github.com/OpenVulcan/vulcanskills-work/issues) · [Pull Requests](https://github.com/OpenVulcan/vulcanskills-work/pulls)

## 致谢与许可

文档处理能力改编自 [Vulcan Work](licenses/vulcan-work-LICENSE.txt)，随包包含 [defusedxml](licenses/defusedxml-LICENSE.txt)。本项目采用 [MIT 许可证](LICENSE)。

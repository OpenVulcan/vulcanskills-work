<div align="center">

<img src="assets/vulcan-logo.png" alt="OpenVulcan" width="120" />

# VulcanSkills Work

**在 DeepSeek Harness 中读写、核对 Office 文档和 PDF**

[VulcanSkills](https://github.com/OpenVulcan/vulcan-skills) · [OpenVulcan](https://github.com/OpenVulcan/dsh-openvulcan) · DeepSeek Harness

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Issues](https://img.shields.io/github/issues/OpenVulcan/vulcanskills-work)](https://github.com/OpenVulcan/vulcanskills-work/issues)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://github.com/OpenVulcan/vulcanskills-work/pulls)

[English](README.md) | **简体中文** | [繁體中文](README.zh-TW.md) | [日本語](README.ja.md) | [한국어](README.ko.md) | [Español](README.es.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Русский](README.ru.md) | [Português](README.pt-BR.md)

</div>

> 当前仅提供 DSH 适配版，供本地验证。暂无独立运行版。

---

## 简介

Vulcan Work 是 DSH 桌面端的可选 VulcanSkills 技能包。26 个动作按需调用，所有修改都会另存为新文件，保留原件。

## 文档能力

- **Word · DOCX** — 读取段落、表格和批注，追加段落或按匹配次数替换文字。
- **Excel · XLSX** — 区分公式与缓存值，写入单元格，在副本上重算公式。
- **PowerPoint · PPTX** — 新建演示文稿，增删幻灯片、替换文字并导出 PDF 预览。
- **PDF** — 提取文本、填写表单、组合页面，识别扫描件。

## 开始使用

1. 使用带有 Work 离线包的 OpenVulcan 验证版，开启 VulcanSkills。进入**设置 → VulcanSkills → 官方技能**，安装 **Vulcan Work** 并确认已启用。
2. 在会话中输入 `/vulcan-work`，也可直接描述任务。默认以隐式方式注册动作，模型按需通过 `vulcan_skills_call` 查询和调用。

> 请核对 Data 表的公式，另存副本并重新计算，对比前后的合计，保留原件。

## 运行条件

基础读写复用 DSH 桌面端提供的 Python 和依赖库，无需另装 Python。「Office 只读预览」可以保持关闭。

导出 PDF 预览、工作簿重算和扫描件识别会在标准或 PTC 模式下联动原生 Office 工具。OCR 还需要图片输入能力，Windows 使用系统识别语言包，其他系统需提供 Tesseract。

## 开发与验证

`npm test` · `npm run build` · [开发与验证](docs/build.md)

[SKILL.md](SKILL.md) · [vulcan-skill.json](vulcan-skill.json) · [MIT](LICENSE) · [Vulcan Work](licenses/vulcan-work-LICENSE.txt) · [defusedxml](licenses/defusedxml-LICENSE.txt)

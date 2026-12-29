<div align="center">

<img src="assets/vulcan-logo.png" alt="OpenVulcan" width="120" />

# VulcanSkills Work

**DeepSeek Harness で Office 文書と PDF を読み書きし、内容を確認**

[VulcanSkills](https://github.com/OpenVulcan/vulcan-skills) · [OpenVulcan](https://github.com/OpenVulcan/dsh-openvulcan) · DeepSeek Harness

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Issues](https://img.shields.io/github/issues/OpenVulcan/vulcanskills-work)](https://github.com/OpenVulcan/vulcanskills-work/issues)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://github.com/OpenVulcan/vulcanskills-work/pulls)

[English](README.md) | [简体中文](README.zh-CN.md) | [繁體中文](README.zh-TW.md) | **日本語** | [한국어](README.ko.md) | [Español](README.es.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Русский](README.ru.md) | [Português](README.pt-BR.md)

</div>

> 現在はローカル検証用の DSH 版のみです。単体版はありません。

---

## 概要

Vulcan Work は DSH デスクトップ版向けのオプションの VulcanSkills パッケージです。26 の操作を用意し、編集結果は原本を残して別ファイルに保存します。

## 文書の操作

- **Word · DOCX** — 段落、表、コメントを読み取り、段落の追加や文字列の置換を行います。
- **Excel · XLSX** — 数式とキャッシュ値を確認し、セルを書き換えてコピーを再計算します。
- **PowerPoint · PPTX** — スライドの作成、編集、PDF プレビューの出力ができます。
- **PDF** — テキストの抽出、フォームの入力、ページの結合、スキャンの文字認識ができます。

## 使い方

1. Work を同梱した OpenVulcan テスト版で VulcanSkills を有効にし、**設定 → VulcanSkills → 公式スキル** から **Vulcan Work** をインストールして有効にします。
2. チャットで `/vulcan-work` を入力するか、作業を依頼します。モデルは `vulcan_skills_call` で必要な操作を呼び出せます。

> Data シートの数式を確認し、コピーを再計算して合計を比較してください。元のファイルは残してください。

## 動作条件

基本操作には DSH デスクトップ版の Python とライブラリを使います。Office の読み取り専用プレビューは無効のままで構いません。

PDF プレビュー、再計算、OCR は標準または PTC モードの内蔵 Office ツールを使用します。OCR には画像入力と、Windows の OCR 言語パックまたは他の OS では Tesseract が必要です。

## 開発

`npm test` · `npm run build` · [開発](docs/build.md)

[SKILL.md](SKILL.md) · [vulcan-skill.json](vulcan-skill.json) · [MIT](LICENSE) · [Vulcan Work](licenses/vulcan-work-LICENSE.txt) · [defusedxml](licenses/defusedxml-LICENSE.txt)

<div align="center">

<img src="assets/vulcan-logo.png" alt="OpenVulcan" width="120" />

# VulcanSkills Work

**DeepSeek Harness で Office 文書と PDF を読み書きし、内容を確認**

[VulcanSkills](https://github.com/OpenVulcan/vulcan-skills) · [OpenVulcan](https://github.com/OpenVulcan/dsh-openvulcan) · DeepSeek Harness · Python

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Issues](https://img.shields.io/github/issues/OpenVulcan/vulcanskills-work)](https://github.com/OpenVulcan/vulcanskills-work/issues)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://github.com/OpenVulcan/vulcanskills-work/pulls)

[English](README.en.md) | [简体中文](README.zh-CN.md) | [繁體中文](README.zh-TW.md) | **日本語** | [한국어](README.ko.md) | [Español](README.es.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Русский](README.ru.md) | [Português](README.pt-BR.md)

</div>

> 内容に相違がある場合は[簡体字中国語版](README.zh-CN.md)が優先されます。翻訳の修正も歓迎します。

---

## 概要

Vulcan Work は DeepSeek Harness（DSH）デスクトップ版向けのスクリプトスキルです。OpenVulcan の VulcanSkills で必要に応じてインストールできます。28 種類の操作でローカル文書を処理し、原本を残したまま別のファイルに保存して結果を確認できます。

## 主な機能

- **Word · DOCX** — 段落、表、コメントを読み取り、指定した文字列を置換したり、Word の表を使ったレポートを作成したりできます。
- **Excel · XLSX** — 複数のセル範囲をまとめて読み取り、数式とキャッシュ値を区別して、編集したコピーを再計算できます。
- **PowerPoint · PPTX** — プレゼンテーションを作成し、スライドの追加や削除、テキストの編集、PDF プレビューの出力ができます。
- **PDF** — 同名のフィールドを独立させたままフォームを結合し、各フィールドの値と編集可否を指定ページの本文と一緒に確認できます。
- **`document_readback`** — 保存済みの DOCX、XLSX、PDF を一度に最大 8 ファイル読み取ります。結果はファイルごとに返るため、失敗したものだけ再試行できます。

## 使い始める

1. Work に対応した OpenVulcan で VulcanSkills を有効にし、**設定 → VulcanSkills → 公式スキル** から **Vulcan Work** をインストールして有効にします。
2. チャットで `/vulcan-work` を入力するか、作業を依頼します。モデルは `vulcan_skills_call` で必要な操作を呼び出せます。

> 部署別のフォーム 3 件をファイル名順に結合し、Engineering だけを Human Resources に変更してください。別の PDF として保存し、3 つのフィールドの値が正しく、引き続き編集できることを確認してください。

## 互換性

全プラットフォームで共通のパッケージを使い、DSH の Python とライブラリを利用します。Office の読み取り専用プレビューをオフにしても、基本的な読み書きは可能です。

変換、再計算、レンダリングには標準または PTC モードで DSH の Office ツールを使います。OCR には画像入力対応モデルと、Windows ではシステムの OCR 言語パック、それ以外では Tesseract と言語データが必要です。

- npm · [`vulcanskills-work`](https://www.npmjs.com/package/vulcanskills-work)
- [VulcanSkills](vulcan-skill.json) · スクリプトプロトコル `>=1.1.0 <2.0.0` · `dsh`
- Windows x64 / ARM64 · macOS x64 / ARM64 · Linux x64 / ARM64

## 開発

Node.js 24 以降で `DSH_PRIMARY_RUNTIME` にデスクトップ版ランタイムのディレクトリを指定します。`npm test` でテストし、`npm run build` でアーカイブと整合性確認用ファイルを生成します。

[ビルドガイド](docs/build.md) · [SKILL.md](SKILL.md) · [vulcan-skill.json](vulcan-skill.json)

## 貢献

不具合の報告には環境、ホストのバージョン、最小の再現例を添えてください。テスト付きのプルリクエストを歓迎します。サンプル文書から機密情報を削除してください。

[Issues](https://github.com/OpenVulcan/vulcanskills-work/issues) · [Pull Requests](https://github.com/OpenVulcan/vulcanskills-work/pulls)

## 謝辞とライセンス

[Vulcan Work](licenses/vulcan-work-LICENSE.txt) をベースにし、[defusedxml](licenses/defusedxml-LICENSE.txt) を同梱しています。本プロジェクトは [MIT ライセンス](LICENSE) で公開しています。

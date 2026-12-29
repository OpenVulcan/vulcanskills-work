<div align="center">

<img src="assets/vulcan-logo.png" alt="OpenVulcan" width="120" />

# VulcanSkills Work

**Leia, edite e confira documentos do Office e PDFs no DeepSeek Harness**

[VulcanSkills](https://github.com/OpenVulcan/vulcan-skills) · [OpenVulcan](https://github.com/OpenVulcan/dsh-openvulcan) · DeepSeek Harness

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Issues](https://img.shields.io/github/issues/OpenVulcan/vulcanskills-work)](https://github.com/OpenVulcan/vulcanskills-work/issues)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://github.com/OpenVulcan/vulcanskills-work/pulls)

[English](README.md) | [简体中文](README.zh-CN.md) | [繁體中文](README.zh-TW.md) | [日本語](README.ja.md) | [한국어](README.ko.md) | [Español](README.es.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Русский](README.ru.md) | **Português**

</div>

> Esta edição para DSH está em testes locais. Não há versão independente.

---

## Visão geral

O Vulcan Work é um pacote opcional do VulcanSkills para o DSH Desktop. Suas 26 ações salvam as alterações em novos arquivos e preservam os originais.

## Ferramentas

- **Word · DOCX** — Leia parágrafos, tabelas e comentários. Adicione parágrafos ou substitua texto.
- **Excel · XLSX** — Confira fórmulas e valores em cache, edite células e recalcule uma cópia.
- **PowerPoint · PPTX** — Crie e edite slides e exporte uma prévia em PDF.
- **PDF** — Extraia texto, preencha formulários, combine páginas e reconheça digitalizações.

## Primeiros passos

1. Ative o VulcanSkills em uma versão de teste do OpenVulcan que inclua o Work. Em **Configurações → VulcanSkills → Habilidades oficiais**, instale e ative o **Vulcan Work**.
2. Digite `/vulcan-work` ou descreva a tarefa. O modelo pode consultar e executar ações implícitas por meio de `vulcan_skills_call`.

> Confira as fórmulas da planilha Data, recalcule uma cópia e compare os totais. Preserve o original.

## Requisitos

As operações básicas usam o Python e as bibliotecas do DSH Desktop. A prévia somente leitura do Office pode ficar desativada.

A prévia em PDF, o recálculo e o OCR usam as ferramentas integradas do Office no modo padrão ou PTC. O OCR exige entrada de imagens e um pacote de idioma do Windows ou Tesseract nos demais sistemas.

## Desenvolvimento

`npm test` · `npm run build` · [Desenvolvimento](docs/build.md)

[SKILL.md](SKILL.md) · [vulcan-skill.json](vulcan-skill.json) · [MIT](LICENSE) · [Vulcan Work](licenses/vulcan-work-LICENSE.txt) · [defusedxml](licenses/defusedxml-LICENSE.txt)

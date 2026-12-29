<div align="center">

<img src="assets/vulcan-logo.png" alt="OpenVulcan" width="120" />

# VulcanSkills Work

**Office-Dokumente und PDFs in DeepSeek Harness lesen, bearbeiten und prüfen**

[VulcanSkills](https://github.com/OpenVulcan/vulcan-skills) · [OpenVulcan](https://github.com/OpenVulcan/dsh-openvulcan) · DeepSeek Harness

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Issues](https://img.shields.io/github/issues/OpenVulcan/vulcanskills-work)](https://github.com/OpenVulcan/vulcanskills-work/issues)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://github.com/OpenVulcan/vulcanskills-work/pulls)

[English](README.md) | [简体中文](README.zh-CN.md) | [繁體中文](README.zh-TW.md) | [日本語](README.ja.md) | [한국어](README.ko.md) | [Español](README.es.md) | [Français](README.fr.md) | **Deutsch** | [Русский](README.ru.md) | [Português](README.pt-BR.md)

</div>

> Diese DSH-Ausgabe dient lokalen Tests. Eine eigenständige Version gibt es nicht.

---

## Überblick

Vulcan Work ist ein optionales VulcanSkills-Paket für DSH Desktop. Die 26 Aktionen speichern Änderungen in neuen Dateien und lassen die Originale unverändert.

## Werkzeuge

- **Word · DOCX** — Absätze, Tabellen und Kommentare lesen, Absätze anfügen und Text ersetzen.
- **Excel · XLSX** — Formeln und zwischengespeicherte Werte prüfen, Zellen bearbeiten und eine Kopie neu berechnen.
- **PowerPoint · PPTX** — Folien erstellen und bearbeiten sowie eine PDF-Vorschau exportieren.
- **PDF** — Text extrahieren, Formulare ausfüllen, Seiten zusammenfügen und Scans erkennen.

## Einstieg

1. Aktiviere VulcanSkills in einem OpenVulcan-Testbuild mit Work. Installiere und aktiviere **Vulcan Work** unter **Einstellungen → VulcanSkills → Offizielle Skills**.
2. Gib `/vulcan-work` ein oder beschreibe die Aufgabe. Das Modell findet und startet implizite Aktionen über `vulcan_skills_call`.

> Prüfe die Formeln im Blatt Data, berechne eine Kopie neu und vergleiche die Summen. Behalte das Original.

## Voraussetzungen

Grundfunktionen nutzen Python und die Bibliotheken von DSH Desktop. Die schreibgeschützte Office-Vorschau kann deaktiviert bleiben.

PDF-Vorschau, Neuberechnung und OCR nutzen die integrierten Office-Werkzeuge im Standard- oder PTC-Modus. OCR benötigt Bildeingabe und unter Windows ein OCR-Sprachpaket, auf anderen Systemen Tesseract.

## Entwicklung

`npm test` · `npm run build` · [Entwicklung](docs/build.md)

[SKILL.md](SKILL.md) · [vulcan-skill.json](vulcan-skill.json) · [MIT](LICENSE) · [Vulcan Work](licenses/vulcan-work-LICENSE.txt) · [defusedxml](licenses/defusedxml-LICENSE.txt)

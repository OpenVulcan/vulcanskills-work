<div align="center">

<img src="assets/vulcan-logo.png" alt="OpenVulcan" width="120" />

# VulcanSkills Work

**Office-Dokumente und PDFs in DeepSeek Harness lesen, bearbeiten und prüfen**

[VulcanSkills](https://github.com/OpenVulcan/vulcan-skills) · [OpenVulcan](https://github.com/OpenVulcan/dsh-openvulcan) · DeepSeek Harness · Python

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Issues](https://img.shields.io/github/issues/OpenVulcan/vulcanskills-work)](https://github.com/OpenVulcan/vulcanskills-work/issues)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://github.com/OpenVulcan/vulcanskills-work/pulls)

[English](README.en.md) | [简体中文](README.zh-CN.md) | [繁體中文](README.zh-TW.md) | [日本語](README.ja.md) | [한국어](README.ko.md) | [Español](README.es.md) | [Français](README.fr.md) | **Deutsch** | [Русский](README.ru.md) | [Português](README.pt-BR.md)

</div>

> Im Zweifel gilt das [Original in vereinfachtem Chinesisch](README.zh-CN.md). Übersetzungskorrekturen sind willkommen.

---

## Über Work

Vulcan Work ist ein optionaler Skript-Skill für die Desktopversion von DeepSeek Harness (DSH). Du verwaltest ihn in OpenVulcan über VulcanSkills. Mit 28 Aktionen kannst du lokale Dokumente bearbeiten, als neue Dateien speichern und das Ergebnis prüfen. Die Originale bleiben erhalten.

## Funktionen

- **Word · DOCX** — Lies Absätze, Tabellen und Kommentare. Ersetze Text oder erstelle Berichte mit echten Word-Tabellen.
- **Excel · XLSX** — Lies mehrere Zellbereiche auf einmal, unterscheide Formeln von zwischengespeicherten Werten und berechne eine Kopie neu.
- **PowerPoint · PPTX** — Erstelle Präsentationen, füge Folien hinzu oder entferne sie, bearbeite Text und exportiere eine PDF-Vorschau.
- **PDF** — Führe Formulare zusammen, ohne gleichnamige Felder zu verknüpfen. Prüfe Feldwerte und Bearbeitbarkeit gemeinsam mit dem Text ausgewählter Seiten.
- **`document_readback`** — Lies bis zu acht gespeicherte DOCX-, XLSX- und PDF-Dateien in einem Aufruf. Jede Datei hat ein eigenes Ergebnis. So musst du nur fehlgeschlagene Prüfungen wiederholen.

## Erste Schritte

1. Aktiviere VulcanSkills in einer kompatiblen OpenVulcan-Version. Installiere und aktiviere **Vulcan Work** unter **Einstellungen → VulcanSkills → Offizielle Skills**.
2. Gib `/vulcan-work` ein oder beschreibe die Aufgabe. Das Modell findet und startet implizite Aktionen über `vulcan_skills_call`.

> Führe die drei Abteilungsformulare in der Reihenfolge ihrer Dateinamen zusammen. Ersetze nur Engineering durch Human Resources. Speichere eine neue PDF-Datei und prüfe die Werte aller drei Felder und ob sie weiterhin bearbeitbar sind.

## Kompatibilität

Ein Paket deckt alle unterstützten Plattformen ab. Es verwendet Python und die Bibliotheken von DSH. Für grundlegende Lese- und Schreibvorgänge kann die schreibgeschützte Office-Vorschau deaktiviert bleiben.

Konvertierung, Neuberechnung und Rendering verwenden die Office-Werkzeuge von DSH im Standard- oder PTC-Modus. OCR benötigt zusätzlich ein Modell mit Bildeingabe und die OCR-Sprachpakete von Windows bzw. auf anderen Systemen Tesseract mit den passenden Sprachdaten.

- npm · [`vulcanskills-work`](https://www.npmjs.com/package/vulcanskills-work)
- [VulcanSkills](vulcan-skill.json) · Skriptprotokoll `>=1.1.0 <2.0.0` · `dsh`
- Windows x64 / ARM64 · macOS x64 / ARM64 · Linux x64 / ARM64

## Entwicklung

Verwende Node.js ab Version 24 und setze `DSH_PRIMARY_RUNTIME` auf das Verzeichnis der Desktop-Laufzeit. Starte die Tests mit `npm test` und erzeuge mit `npm run build` das Archiv und die zugehörige Prüfsummendatei.

[Build-Anleitung](docs/build.md) · [SKILL.md](SKILL.md) · [vulcan-skill.json](vulcan-skill.json)

## Mitwirken

Gib bei Fehlerberichten die Plattform, die Hostversion und ein minimales Beispiel an. Pull Requests mit Tests sind willkommen. Entferne vertrauliche Daten aus Beispieldokumenten.

[Issues](https://github.com/OpenVulcan/vulcanskills-work/issues) · [Pull Requests](https://github.com/OpenVulcan/vulcanskills-work/pulls)

## Danksagung und Lizenz

Das Projekt basiert auf [Vulcan Work](licenses/vulcan-work-LICENSE.txt) und enthält [defusedxml](licenses/defusedxml-LICENSE.txt). Es steht unter der [MIT-Lizenz](LICENSE).

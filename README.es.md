<div align="center">

<img src="assets/vulcan-logo.png" alt="OpenVulcan" width="120" />

# VulcanSkills Work

**Lee, edita y verifica documentos de Office y PDF en DeepSeek Harness**

[VulcanSkills](https://github.com/OpenVulcan/vulcan-skills) · [OpenVulcan](https://github.com/OpenVulcan/dsh-openvulcan) · DeepSeek Harness

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Issues](https://img.shields.io/github/issues/OpenVulcan/vulcanskills-work)](https://github.com/OpenVulcan/vulcanskills-work/issues)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://github.com/OpenVulcan/vulcanskills-work/pulls)

[English](README.md) | [简体中文](README.zh-CN.md) | [繁體中文](README.zh-TW.md) | [日本語](README.ja.md) | [한국어](README.ko.md) | **Español** | [Français](README.fr.md) | [Deutsch](README.de.md) | [Русский](README.ru.md) | [Português](README.pt-BR.md)

</div>

> Esta edición para DSH es para pruebas locales. No hay versión independiente.

---

## Descripción

Vulcan Work es un paquete opcional de VulcanSkills para DSH de escritorio. Sus 26 acciones guardan los cambios en archivos nuevos y conservan los originales.

## Herramientas

- **Word · DOCX** — Lee párrafos, tablas y comentarios. Añade párrafos o sustituye texto.
- **Excel · XLSX** — Comprueba fórmulas y valores en caché, edita celdas y recalcula una copia.
- **PowerPoint · PPTX** — Crea y modifica diapositivas y exporta una vista previa en PDF.
- **PDF** — Extrae texto, rellena formularios, combina páginas y reconoce documentos escaneados.

## Primeros pasos

1. Activa VulcanSkills en una versión de prueba de OpenVulcan que incluya Work. En **Ajustes → VulcanSkills → Habilidades oficiales**, instala y activa **Vulcan Work**.
2. Escribe `/vulcan-work` o describe la tarea. El modelo puede consultar y ejecutar acciones implícitas con `vulcan_skills_call`.

> Comprueba las fórmulas de la hoja Data, recalcula una copia y compara los totales. Conserva el original.

## Requisitos

Las operaciones básicas utilizan Python y las bibliotecas de DSH de escritorio. Puedes dejar desactivada la vista previa de solo lectura de Office.

La vista previa en PDF, el recálculo y el OCR usan las herramientas de Office en modo estándar o PTC. El OCR requiere entrada de imágenes y un paquete de idioma de Windows o Tesseract en otros sistemas.

## Desarrollo

`npm test` · `npm run build` · [Desarrollo](docs/build.md)

[SKILL.md](SKILL.md) · [vulcan-skill.json](vulcan-skill.json) · [MIT](LICENSE) · [Vulcan Work](licenses/vulcan-work-LICENSE.txt) · [defusedxml](licenses/defusedxml-LICENSE.txt)

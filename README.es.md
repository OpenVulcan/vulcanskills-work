<div align="center">

<img src="assets/vulcan-logo.png" alt="OpenVulcan" width="120" />

# VulcanSkills Work

**Lee, edita y verifica documentos de Office y PDF en DeepSeek Harness**

[VulcanSkills](https://github.com/OpenVulcan/vulcan-skills) · [OpenVulcan](https://github.com/OpenVulcan/dsh-openvulcan) · DeepSeek Harness · Python

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Issues](https://img.shields.io/github/issues/OpenVulcan/vulcanskills-work)](https://github.com/OpenVulcan/vulcanskills-work/issues)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://github.com/OpenVulcan/vulcanskills-work/pulls)

[English](README.en.md) | [简体中文](README.zh-CN.md) | [繁體中文](README.zh-TW.md) | [日本語](README.ja.md) | [한국어](README.ko.md) | **Español** | [Français](README.fr.md) | [Deutsch](README.de.md) | [Русский](README.ru.md) | [Português](README.pt-BR.md)

</div>

> En caso de discrepancia prevalece el [original en chino simplificado](README.zh-CN.md). Agradecemos las correcciones de traducción.

---

## Acerca de Work

Vulcan Work es una habilidad opcional para DeepSeek Harness (DSH) de escritorio. Se gestiona desde VulcanSkills en OpenVulcan. Sus 28 acciones permiten trabajar con documentos locales, guardar los cambios en archivos nuevos y comprobar los resultados sin alterar los originales.

## Funciones principales

- **Word · DOCX** — Lee párrafos, tablas y comentarios. Sustituye texto y crea informes con tablas nativas de Word.
- **Excel · XLSX** — Consulta varios rangos a la vez, distingue las fórmulas de los valores en caché y vuelve a calcular una copia.
- **PowerPoint · PPTX** — Crea presentaciones, añade o elimina diapositivas, edita el texto y exporta una vista previa en PDF.
- **PDF** — Combina formularios manteniendo independientes los campos con el mismo nombre. Comprueba sus valores y si se pueden editar junto con el texto de las páginas elegidas.
- **`document_readback`** — Vuelve a leer hasta ocho archivos DOCX, XLSX y PDF en una sola llamada. Cada archivo tiene su propio resultado, así que puedes repetir solo las comprobaciones fallidas.

## Primeros pasos

1. Activa VulcanSkills en una versión compatible de OpenVulcan. En **Ajustes → VulcanSkills → Habilidades oficiales**, instala y activa **Vulcan Work**.
2. Escribe `/vulcan-work` o describe la tarea. El modelo puede consultar y ejecutar acciones implícitas con `vulcan_skills_call`.

> Combina los tres formularios por orden de nombre de archivo. Cambia solo Engineering por Human Resources. Guarda un PDF nuevo y comprueba los valores de los tres campos y que sigan siendo editables.

## Compatibilidad

Un solo paquete funciona en todas las plataformas compatibles con DSH. Usa Python y las bibliotecas de DSH. Puedes leer y editar documentos con la vista previa de solo lectura de Office desactivada.

La conversión, el recálculo y el renderizado usan las herramientas de Office de DSH en modo estándar o PTC. El OCR requiere un modelo que acepte imágenes y los paquetes de idioma de Windows OCR o, en otros sistemas, Tesseract con sus datos de idioma.

- npm · [`vulcanskills-work`](https://www.npmjs.com/package/vulcanskills-work)
- [VulcanSkills](vulcan-skill.json) · Protocolo de scripts `>=1.1.0 <2.0.0` · `dsh`
- Windows x64 / ARM64 · macOS x64 / ARM64 · Linux x64 / ARM64

## Desarrollo

Usa Node.js 24 o posterior y apunta `DSH_PRIMARY_RUNTIME` al directorio del entorno de escritorio. Ejecuta `npm test` para las pruebas y `npm run build` para generar el paquete y su archivo de integridad.

[Guía de compilación](docs/build.md) · [SKILL.md](SKILL.md) · [vulcan-skill.json](vulcan-skill.json)

## Contribuciones

Al comunicar un problema, indica la plataforma, la versión del anfitrión y un ejemplo mínimo. Agradecemos las propuestas con pruebas. Elimina los datos privados de los documentos de ejemplo.

[Issues](https://github.com/OpenVulcan/vulcanskills-work/issues) · [Pull Requests](https://github.com/OpenVulcan/vulcanskills-work/pulls)

## Agradecimientos y licencia

Basado en [Vulcan Work](licenses/vulcan-work-LICENSE.txt). Incluye [defusedxml](licenses/defusedxml-LICENSE.txt). Se distribuye con la [licencia MIT](LICENSE).

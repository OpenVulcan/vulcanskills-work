<div align="center">

<img src="assets/vulcan-logo.png" alt="OpenVulcan" width="120" />

# VulcanSkills Work

**Чтение, редактирование и проверка документов Office и PDF в DeepSeek Harness**

[VulcanSkills](https://github.com/OpenVulcan/vulcan-skills) · [OpenVulcan](https://github.com/OpenVulcan/dsh-openvulcan) · DeepSeek Harness

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Issues](https://img.shields.io/github/issues/OpenVulcan/vulcanskills-work)](https://github.com/OpenVulcan/vulcanskills-work/issues)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://github.com/OpenVulcan/vulcanskills-work/pulls)

[English](README.md) | [简体中文](README.zh-CN.md) | [繁體中文](README.zh-TW.md) | [日本語](README.ja.md) | [한국어](README.ko.md) | [Español](README.es.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | **Русский** | [Português](README.pt-BR.md)

</div>

> Версия для DSH предназначена для локальной проверки. Автономной версии нет.

---

## Обзор

Vulcan Work — дополнительный пакет VulcanSkills для настольной версии DSH. Он поддерживает 26 операций и сохраняет изменения в новых файлах, оставляя оригиналы нетронутыми.

## Инструменты

- **Word · DOCX** — Чтение абзацев, таблиц и комментариев, добавление абзацев и замена текста.
- **Excel · XLSX** — Проверка формул и сохранённых значений, запись в ячейки и пересчёт копии книги.
- **PowerPoint · PPTX** — Создание и редактирование слайдов, экспорт в PDF для просмотра.
- **PDF** — Извлечение текста, заполнение форм, объединение страниц и распознавание сканов.

## Начало работы

1. Включите VulcanSkills в тестовой сборке OpenVulcan с пакетом Work. Откройте **Настройки → VulcanSkills → Официальные навыки**, установите и включите **Vulcan Work**.
2. Введите `/vulcan-work` или опишите задачу. Модель находит и вызывает неявные действия через `vulcan_skills_call`.

> Проверь формулы на листе Data, пересчитай копию книги и сравни итоги. Сохрани оригинал.

## Требования

Базовые операции используют Python и библиотеки настольной версии DSH. Предпросмотр Office в режиме чтения можно оставить выключенным.

Для предпросмотра PDF, пересчёта и OCR используются встроенные инструменты Office в стандартном режиме или PTC. Для OCR нужны ввод изображений и языковой пакет Windows либо Tesseract в других системах.

## Разработка

`npm test` · `npm run build` · [Разработка](docs/build.md)

[SKILL.md](SKILL.md) · [vulcan-skill.json](vulcan-skill.json) · [MIT](LICENSE) · [Vulcan Work](licenses/vulcan-work-LICENSE.txt) · [defusedxml](licenses/defusedxml-LICENSE.txt)

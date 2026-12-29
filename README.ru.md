<div align="center">

<img src="assets/vulcan-logo.png" alt="OpenVulcan" width="120" />

# VulcanSkills Work

**Чтение, редактирование и проверка документов Office и PDF в DeepSeek Harness**

[VulcanSkills](https://github.com/OpenVulcan/vulcan-skills) · [OpenVulcan](https://github.com/OpenVulcan/dsh-openvulcan) · DeepSeek Harness · Python

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Issues](https://img.shields.io/github/issues/OpenVulcan/vulcanskills-work)](https://github.com/OpenVulcan/vulcanskills-work/issues)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://github.com/OpenVulcan/vulcanskills-work/pulls)

[English](README.en.md) | [简体中文](README.zh-CN.md) | [繁體中文](README.zh-TW.md) | [日本語](README.ja.md) | [한국어](README.ko.md) | [Español](README.es.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | **Русский** | [Português](README.pt-BR.md)

</div>

> При расхождениях приоритет имеет [оригинал на упрощённом китайском](README.zh-CN.md). Исправления перевода приветствуются.

---

## О проекте

Vulcan Work — дополнительный набор скриптов для настольной версии DeepSeek Harness (DSH). Им управляет VulcanSkills в составе OpenVulcan. Доступны 28 операций с локальными документами. Изменения сохраняются в новых файлах, поэтому можно проверить результат и сохранить оригиналы.

## Возможности

- **Word · DOCX** — Читайте абзацы, таблицы и комментарии, заменяйте текст и создавайте отчёты с таблицами Word.
- **Excel · XLSX** — Читайте несколько диапазонов за один раз, отличайте формулы от сохранённых значений и пересчитывайте копию книги.
- **PowerPoint · PPTX** — Создавайте презентации, добавляйте и удаляйте слайды, редактируйте текст и экспортируйте PDF для просмотра.
- **PDF** — Объединяйте формы, сохраняя независимость одноимённых полей. За один запрос можно проверить значения и доступность полей для редактирования, а также прочитать текст выбранных страниц.
- **`document_readback`** — Проверяйте до восьми сохранённых файлов DOCX, XLSX и PDF за один вызов. Результат возвращается отдельно для каждого файла, поэтому повторить нужно только неудачные проверки.

## Начало работы

1. Включите VulcanSkills в совместимой версии OpenVulcan. Откройте **Настройки → VulcanSkills → Официальные навыки**, установите и включите **Vulcan Work**.
2. Введите `/vulcan-work` или опишите задачу. Модель находит и вызывает неявные действия через `vulcan_skills_call`.

> Объедини три формы отделов в порядке имён файлов. Замени только Engineering на Human Resources. Сохрани новый PDF, проверь значения всех трёх полей и убедись, что их по-прежнему можно редактировать.

## Совместимость

Один пакет подходит для всех поддерживаемых платформ. Он использует Python и библиотеки из поставки DSH. Для базовых операций чтения и записи предварительный просмотр Office можно оставить выключенным.

Конвертация, пересчёт и отрисовка используют инструменты Office в стандартном режиме DSH или в режиме PTC. Для OCR также нужны модель с поддержкой изображений и языковые пакеты OCR в Windows либо Tesseract с языковыми данными в других системах.

- npm · [`vulcanskills-work`](https://www.npmjs.com/package/vulcanskills-work)
- [VulcanSkills](vulcan-skill.json) · Протокол скриптов `>=1.1.0 <2.0.0` · `dsh`
- Windows x64 / ARM64 · macOS x64 / ARM64 · Linux x64 / ARM64

## Разработка

Используйте Node.js 24 или новее. Укажите в `DSH_PRIMARY_RUNTIME` путь к каталогу среды выполнения DSH Desktop. Запустите тесты командой `npm test`, затем выполните `npm run build` для создания архива и файла контрольной суммы.

[Руководство по сборке](docs/build.md) · [SKILL.md](SKILL.md) · [vulcan-skill.json](vulcan-skill.json)

## Участие

При сообщении об ошибке укажите платформу, версию хоста и минимальный пример. Приветствуются изменения с тестами. Удалите конфиденциальные данные из примеров документов.

[Issues](https://github.com/OpenVulcan/vulcanskills-work/issues) · [Pull Requests](https://github.com/OpenVulcan/vulcanskills-work/pulls)

## Благодарности и лицензия

Проект основан на [Vulcan Work](licenses/vulcan-work-LICENSE.txt) и включает [defusedxml](licenses/defusedxml-LICENSE.txt). Распространяется по [лицензии MIT](LICENSE).

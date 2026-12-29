<div align="center">

<img src="assets/vulcan-logo.png" alt="OpenVulcan" width="120" />

# VulcanSkills Work

**Lire, modifier et vérifier des documents Office et PDF dans DeepSeek Harness**

[VulcanSkills](https://github.com/OpenVulcan/vulcan-skills) · [OpenVulcan](https://github.com/OpenVulcan/dsh-openvulcan) · DeepSeek Harness

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Issues](https://img.shields.io/github/issues/OpenVulcan/vulcanskills-work)](https://github.com/OpenVulcan/vulcanskills-work/issues)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://github.com/OpenVulcan/vulcanskills-work/pulls)

[English](README.md) | [简体中文](README.zh-CN.md) | [繁體中文](README.zh-TW.md) | [日本語](README.ja.md) | [한국어](README.ko.md) | [Español](README.es.md) | **Français** | [Deutsch](README.de.md) | [Русский](README.ru.md) | [Português](README.pt-BR.md)

</div>

> Cette édition pour DSH sert aux tests locaux. Il n’existe pas de version autonome.

---

## Présentation

Vulcan Work est un module facultatif de VulcanSkills pour DSH sur ordinateur. Ses 26 actions enregistrent les modifications dans de nouveaux fichiers et préservent les originaux.

## Outils

- **Word · DOCX** — Lire les paragraphes, tableaux et commentaires. Ajouter des paragraphes ou remplacer du texte.
- **Excel · XLSX** — Vérifier les formules et les valeurs en cache, modifier des cellules et recalculer une copie.
- **PowerPoint · PPTX** — Créer et modifier des diapositives et exporter un aperçu PDF.
- **PDF** — Extraire du texte, remplir des formulaires, assembler des pages et reconnaître des documents numérisés.

## Prise en main

1. Activez VulcanSkills dans une version de test d’OpenVulcan incluant Work. Dans **Paramètres → VulcanSkills → Compétences officielles**, installez et activez **Vulcan Work**.
2. Saisissez `/vulcan-work` ou décrivez la tâche. Le modèle peut rechercher et appeler les actions implicites avec `vulcan_skills_call`.

> Vérifie les formules de la feuille Data, recalcule une copie et compare les totaux. Conserve l’original.

## Prérequis

Les opérations courantes utilisent Python et les bibliothèques de DSH sur ordinateur. L’aperçu Office en lecture seule peut rester désactivé.

L’aperçu PDF, le recalcul et l’OCR utilisent les outils Office intégrés en mode standard ou PTC. L’OCR nécessite la prise en charge des images et un module linguistique Windows ou Tesseract sur les autres systèmes.

## Développement

`npm test` · `npm run build` · [Développement](docs/build.md)

[SKILL.md](SKILL.md) · [vulcan-skill.json](vulcan-skill.json) · [MIT](LICENSE) · [Vulcan Work](licenses/vulcan-work-LICENSE.txt) · [defusedxml](licenses/defusedxml-LICENSE.txt)

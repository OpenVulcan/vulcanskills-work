<div align="center">

<img src="assets/vulcan-logo.png" alt="OpenVulcan" width="120" />

# VulcanSkills Work

**Lire, modifier et vérifier des documents Office et PDF dans DeepSeek Harness**

[VulcanSkills](https://github.com/OpenVulcan/vulcan-skills) · [OpenVulcan](https://github.com/OpenVulcan/dsh-openvulcan) · DeepSeek Harness · Python

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Issues](https://img.shields.io/github/issues/OpenVulcan/vulcanskills-work)](https://github.com/OpenVulcan/vulcanskills-work/issues)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://github.com/OpenVulcan/vulcanskills-work/pulls)

[English](README.en.md) | [简体中文](README.zh-CN.md) | [繁體中文](README.zh-TW.md) | [日本語](README.ja.md) | [한국어](README.ko.md) | [Español](README.es.md) | **Français** | [Deutsch](README.de.md) | [Русский](README.ru.md) | [Português](README.pt-BR.md)

</div>

> En cas de divergence, la [version chinoise simplifiée](README.zh-CN.md) fait foi. Les corrections de traduction sont les bienvenues.

---

## Présentation

Vulcan Work est un module de scripts facultatif pour la version de bureau de DeepSeek Harness (DSH). VulcanSkills en assure la gestion dans OpenVulcan. Ses 28 actions permettent de travailler sur des documents locaux, d’enregistrer les modifications dans de nouveaux fichiers et de vérifier le résultat en conservant les originaux.

## Fonctionnalités

- **Word · DOCX** — Lisez les paragraphes, les tableaux et les commentaires. Remplacez du texte ou créez un rapport avec de vrais tableaux Word.
- **Excel · XLSX** — Consultez plusieurs plages à la fois, distinguez les formules des valeurs en cache et recalculez une copie du classeur.
- **PowerPoint · PPTX** — Créez une présentation, ajoutez ou supprimez des diapositives, modifiez le texte et exportez un aperçu en PDF.
- **PDF** — Fusionnez des formulaires en préservant l’indépendance des champs de même nom. Vérifiez leurs valeurs et leur caractère modifiable en même temps que le texte des pages choisies.
- **`document_readback`** — Relisez jusqu’à huit fichiers DOCX, XLSX et PDF en un seul appel. Chaque fichier a son propre résultat. Vous pouvez ainsi relancer uniquement les vérifications qui ont échoué.

## Prise en main

1. Activez VulcanSkills dans une version compatible d’OpenVulcan. Dans **Paramètres → VulcanSkills → Compétences officielles**, installez et activez **Vulcan Work**.
2. Saisissez `/vulcan-work` ou décrivez la tâche. Le modèle peut rechercher et appeler les actions implicites avec `vulcan_skills_call`.

> Fusionne les trois formulaires par ordre alphabétique des noms de fichiers. Remplace uniquement Engineering par Human Resources. Enregistre un nouveau PDF, vérifie les valeurs des trois champs et confirme qu’ils restent modifiables.

## Compatibilité

Un même paquet convient à toutes les plateformes prises en charge. Il utilise Python et les bibliothèques fournies par DSH. La lecture et l’édition de base fonctionnent même si l’aperçu Office en lecture seule est désactivé.

La conversion, le recalcul et le rendu utilisent les outils Office de DSH en mode standard ou PTC. L’OCR exige aussi un modèle acceptant les images et les modules linguistiques OCR de Windows ou, sur les autres systèmes, Tesseract et ses données linguistiques.

- npm · [`vulcanskills-work`](https://www.npmjs.com/package/vulcanskills-work)
- [VulcanSkills](vulcan-skill.json) · Protocole de script `>=1.1.0 <2.0.0` · `dsh`
- Windows x64 / ARM64 · macOS x64 / ARM64 · Linux x64 / ARM64

## Développement

Utilisez Node.js 24 ou une version ultérieure. Faites pointer `DSH_PRIMARY_RUNTIME` vers le répertoire de l’environnement de bureau. Lancez `npm test` pour les tests puis `npm run build` pour produire l’archive et son fichier de contrôle d’intégrité.

[Guide de compilation](docs/build.md) · [SKILL.md](SKILL.md) · [vulcan-skill.json](vulcan-skill.json)

## Contribuer

Pour signaler un problème, précisez la plateforme, la version de l’hôte et un exemple minimal. Les contributions avec tests sont les bienvenues. Retirez les données confidentielles des documents d’exemple.

[Issues](https://github.com/OpenVulcan/vulcanskills-work/issues) · [Pull Requests](https://github.com/OpenVulcan/vulcanskills-work/pulls)

## Remerciements et licence

Ce projet est adapté de [Vulcan Work](licenses/vulcan-work-LICENSE.txt) et inclut [defusedxml](licenses/defusedxml-LICENSE.txt). Il est distribué sous [licence MIT](LICENSE).

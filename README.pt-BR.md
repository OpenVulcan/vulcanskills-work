<div align="center">

<img src="assets/vulcan-logo.png" alt="OpenVulcan" width="120" />

# VulcanSkills Work

**Leia, edite e confira documentos do Office e PDFs no DeepSeek Harness**

[VulcanSkills](https://github.com/OpenVulcan/vulcan-skills) · [OpenVulcan](https://github.com/OpenVulcan/dsh-openvulcan) · DeepSeek Harness · Python

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Issues](https://img.shields.io/github/issues/OpenVulcan/vulcanskills-work)](https://github.com/OpenVulcan/vulcanskills-work/issues)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://github.com/OpenVulcan/vulcanskills-work/pulls)

[English](README.en.md) | [简体中文](README.zh-CN.md) | [繁體中文](README.zh-TW.md) | [日本語](README.ja.md) | [한국어](README.ko.md) | [Español](README.es.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Русский](README.ru.md) | **Português**

</div>

> Em caso de divergência, prevalece o [original em chinês simplificado](README.zh-CN.md). Correções de tradução são bem-vindas.

---

## Sobre o Work

O Vulcan Work é uma habilidade opcional para o DeepSeek Harness (DSH) para desktop. O VulcanSkills gerencia a instalação no OpenVulcan. As 28 ações permitem trabalhar com documentos locais, salvar as alterações em novos arquivos e conferir os resultados sem alterar os originais.

## Recursos

- **Word · DOCX** — Leia parágrafos, tabelas e comentários. Substitua trechos de texto ou crie relatórios com tabelas nativas do Word.
- **Excel · XLSX** — Leia vários intervalos de uma vez, diferencie fórmulas de valores em cache e recalcule uma cópia da pasta de trabalho.
- **PowerPoint · PPTX** — Crie apresentações, adicione ou remova slides, edite o texto e exporte uma prévia em PDF.
- **PDF** — Combine formulários mantendo independentes os campos de mesmo nome. Confira os valores e a possibilidade de edição junto com o texto das páginas selecionadas.
- **`document_readback`** — Confira até oito arquivos DOCX, XLSX e PDF salvos em uma única chamada. Cada arquivo tem seu próprio resultado, o que permite repetir apenas as verificações que falharam.

## Primeiros passos

1. Ative o VulcanSkills em uma versão compatível do OpenVulcan. Em **Configurações → VulcanSkills → Habilidades oficiais**, instale e ative o **Vulcan Work**.
2. Digite `/vulcan-work` ou descreva a tarefa. O modelo pode consultar e executar ações implícitas por meio de `vulcan_skills_call`.

> Combine os três formulários de departamento na ordem dos nomes dos arquivos. Troque apenas Engineering por Human Resources. Salve um novo PDF, confira os valores dos três campos e confirme que todos continuam editáveis.

## Compatibilidade

O mesmo pacote atende a todas as plataformas compatíveis. Ele usa o Python e as bibliotecas do DSH. A leitura e a edição básicas funcionam com a prévia do Office em modo somente leitura desativada.

A conversão, o recálculo e a renderização usam as ferramentas do Office do DSH no modo padrão ou PTC. O OCR também exige um modelo que aceite imagens e os pacotes de idioma do Windows OCR ou, em outros sistemas, o Tesseract com os dados de idioma.

- npm · [`vulcanskills-work`](https://www.npmjs.com/package/vulcanskills-work)
- [VulcanSkills](vulcan-skill.json) · Protocolo de scripts `>=1.1.0 <2.0.0` · `dsh`
- Windows x64 / ARM64 · macOS x64 / ARM64 · Linux x64 / ARM64

## Desenvolvimento

Use o Node.js 24 ou posterior e defina `DSH_PRIMARY_RUNTIME` como o diretório do ambiente de execução do DSH para desktop. Execute `npm test` para testar e `npm run build` para gerar o pacote e o arquivo de verificação de integridade.

[Guia de compilação](docs/build.md) · [SKILL.md](SKILL.md) · [vulcan-skill.json](vulcan-skill.json)

## Como contribuir

Ao relatar um problema, informe a plataforma, a versão do host e um exemplo mínimo. Pull requests com testes são bem-vindos. Remova dados confidenciais dos documentos de exemplo.

[Issues](https://github.com/OpenVulcan/vulcanskills-work/issues) · [Pull Requests](https://github.com/OpenVulcan/vulcanskills-work/pulls)

## Agradecimentos e licença

Adaptado de [Vulcan Work](licenses/vulcan-work-LICENSE.txt). Inclui [defusedxml](licenses/defusedxml-LICENSE.txt). Distribuído sob a [licença MIT](LICENSE).

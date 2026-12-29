<div align="center">

<img src="assets/vulcan-logo.png" alt="OpenVulcan" width="120" />

# VulcanSkills Work

**DeepSeek Harness에서 Office 문서와 PDF 읽기, 편집 및 검증**

[VulcanSkills](https://github.com/OpenVulcan/vulcan-skills) · [OpenVulcan](https://github.com/OpenVulcan/dsh-openvulcan) · DeepSeek Harness

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Issues](https://img.shields.io/github/issues/OpenVulcan/vulcanskills-work)](https://github.com/OpenVulcan/vulcanskills-work/issues)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://github.com/OpenVulcan/vulcanskills-work/pulls)

[English](README.md) | [简体中文](README.zh-CN.md) | [繁體中文](README.zh-TW.md) | [日本語](README.ja.md) | **한국어** | [Español](README.es.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Русский](README.ru.md) | [Português](README.pt-BR.md)

</div>

> 현재 로컬 테스트용 DSH 버전만 제공하며 독립 실행형 버전은 없습니다.

---

## 소개

Vulcan Work는 DSH 데스크톱용 선택형 VulcanSkills 패키지입니다. 26가지 작업을 지원하며 변경 사항을 새 파일에 저장해 원본을 유지합니다.

## 문서 작업

- **Word · DOCX** — 단락, 표, 메모를 읽고 단락을 추가하거나 일치하는 텍스트를 바꿉니다.
- **Excel · XLSX** — 수식과 캐시된 값을 확인하고 셀을 편집한 뒤 복사본을 다시 계산합니다.
- **PowerPoint · PPTX** — 슬라이드를 만들고 편집한 뒤 PDF 미리 보기를 내보냅니다.
- **PDF** — 텍스트 추출, 양식 작성, 페이지 병합, 스캔 문서 인식을 지원합니다.

## 시작하기

1. Work가 포함된 OpenVulcan 테스트 빌드에서 VulcanSkills를 켭니다. **설정 → VulcanSkills → 공식 스킬**에서 **Vulcan Work**를 설치하고 활성화합니다.
2. 채팅에서 `/vulcan-work`를 입력하거나 작업을 설명하세요. 모델은 `vulcan_skills_call`로 필요한 작업을 조회하고 호출합니다.

> Data 시트의 수식을 확인하고 복사본을 다시 계산한 뒤 합계를 비교해 주세요. 원본은 그대로 두세요.

## 실행 조건

기본 작업은 DSH 데스크톱의 Python과 라이브러리를 사용합니다. Office 읽기 전용 미리 보기는 꺼 두어도 됩니다.

PDF 미리 보기, 다시 계산, OCR은 표준 또는 PTC 모드의 내장 Office 도구를 사용합니다. OCR에는 이미지 입력과 Windows OCR 언어 팩 또는 다른 운영 체제의 Tesseract가 필요합니다.

## 개발

`npm test` · `npm run build` · [개발](docs/build.md)

[SKILL.md](SKILL.md) · [vulcan-skill.json](vulcan-skill.json) · [MIT](LICENSE) · [Vulcan Work](licenses/vulcan-work-LICENSE.txt) · [defusedxml](licenses/defusedxml-LICENSE.txt)

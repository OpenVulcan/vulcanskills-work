<div align="center">

<img src="assets/vulcan-logo.png" alt="OpenVulcan" width="120" />

# VulcanSkills Work

**DeepSeek Harness에서 Office 문서와 PDF 읽기, 편집 및 검증**

[VulcanSkills](https://github.com/OpenVulcan/vulcan-skills) · [OpenVulcan](https://github.com/OpenVulcan/dsh-openvulcan) · DeepSeek Harness · Python

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Issues](https://img.shields.io/github/issues/OpenVulcan/vulcanskills-work)](https://github.com/OpenVulcan/vulcanskills-work/issues)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen.svg)](https://github.com/OpenVulcan/vulcanskills-work/pulls)

[English](README.en.md) | [简体中文](README.zh-CN.md) | [繁體中文](README.zh-TW.md) | [日本語](README.ja.md) | **한국어** | [Español](README.es.md) | [Français](README.fr.md) | [Deutsch](README.de.md) | [Русский](README.ru.md) | [Português](README.pt-BR.md)

</div>

> 내용이 다를 경우 [중국어 간체 원문](README.zh-CN.md)을 우선합니다. 번역 수정도 환영합니다.

---

## 소개

Vulcan Work는 DeepSeek Harness(DSH) 데스크톱용 스크립트 스킬입니다. OpenVulcan의 VulcanSkills에서 선택해 설치할 수 있습니다. 28가지 작업으로 로컬 문서를 처리하고 원본을 유지한 채 새 파일에 저장한 뒤 결과를 확인할 수 있습니다.

## 주요 기능

- **Word · DOCX** — 단락과 표, 메모를 읽고 일치하는 텍스트를 바꾸거나 Word 표가 포함된 보고서를 만듭니다.
- **Excel · XLSX** — 여러 셀 범위를 한 번에 읽고 수식과 캐시된 값을 구분합니다. 편집한 복사본에서 수식을 다시 계산합니다.
- **PowerPoint · PPTX** — 프레젠테이션을 만들고 슬라이드를 추가하거나 삭제합니다. 텍스트를 수정하고 PDF 미리보기를 내보냅니다.
- **PDF** — 이름이 같은 필드를 독립적으로 유지하면서 양식을 병합합니다. 필드 값과 편집 가능 여부를 지정한 페이지의 본문과 함께 확인할 수 있습니다.
- **`document_readback`** — 저장한 DOCX, XLSX, PDF 파일을 한 번에 최대 8개까지 다시 읽습니다. 파일별로 결과가 나오므로 실패한 파일만 다시 확인할 수 있습니다.

## 시작하기

1. Work를 지원하는 OpenVulcan에서 VulcanSkills를 켭니다. **설정 → VulcanSkills → 공식 스킬**에서 **Vulcan Work**를 설치하고 활성화합니다.
2. 채팅에서 `/vulcan-work`를 입력하거나 작업을 설명하세요. 모델은 `vulcan_skills_call`로 필요한 작업을 조회하고 호출합니다.

> 부서 양식 세 개를 파일 이름순으로 병합하고 Engineering만 Human Resources로 바꿔 주세요. 새 PDF로 저장한 뒤 세 필드의 값이 정확한지, 모두 편집할 수 있는지 확인해 주세요.

## 호환성

모든 지원 플랫폼에 같은 패키지를 사용합니다. DSH에 포함된 Python과 라이브러리를 사용하므로 Office 읽기 전용 미리보기를 꺼도 기본 읽기와 편집이 가능합니다.

변환, 재계산, 렌더링은 표준 또는 PTC 모드에서 DSH의 Office 도구를 사용합니다. OCR에는 이미지 입력을 지원하는 모델과 Windows의 시스템 OCR 언어 팩 또는 다른 운영 체제의 Tesseract와 언어 데이터가 필요합니다.

- npm · [`vulcanskills-work`](https://www.npmjs.com/package/vulcanskills-work)
- [VulcanSkills](vulcan-skill.json) · 스크립트 프로토콜 `>=1.1.0 <2.0.0` · `dsh`
- Windows x64 / ARM64 · macOS x64 / ARM64 · Linux x64 / ARM64

## 개발

Node.js 24 이상에서 `DSH_PRIMARY_RUNTIME`을 데스크톱 런타임 디렉터리로 지정합니다. `npm test`로 테스트하고 `npm run build`로 패키지와 무결성 확인 파일을 생성합니다.

[빌드 안내](docs/build.md) · [SKILL.md](SKILL.md) · [vulcan-skill.json](vulcan-skill.json)

## 기여

오류를 보고할 때 플랫폼, 호스트 버전과 최소 재현 예시를 알려 주세요. 테스트를 포함한 풀 리퀘스트를 환영합니다. 예제 문서를 첨부하기 전에 민감한 정보를 삭제해 주세요.

[Issues](https://github.com/OpenVulcan/vulcanskills-work/issues) · [Pull Requests](https://github.com/OpenVulcan/vulcanskills-work/pulls)

## 감사의 말 및 라이선스

[Vulcan Work](licenses/vulcan-work-LICENSE.txt)를 기반으로 개발했으며 [defusedxml](licenses/defusedxml-LICENSE.txt)을 포함합니다. [MIT 라이선스](LICENSE)로 배포합니다.

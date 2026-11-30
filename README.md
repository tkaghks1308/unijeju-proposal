# 유앤아이제주 제안서 자동 작성

㈜유앤아이제주(DAILISH) 공급 제안서를 회사 기초 자료로 자동 작성하는 내부용 사이트와 Claude Code 에이전트입니다.

- 사용법: [제안서에이전트/README.md](제안서에이전트/README.md)
- 구조·변경 기록: [제안서에이전트/dev/개발노트.md](제안서에이전트/dev/개발노트.md)
- 에이전트 정의: [.claude/agents/proposal-builder.md](.claude/agents/proposal-builder.md)

`기초자료박스.xlsx`와 `원본자료/`(처음 받은 엑셀)는 회사 내부 자료라 이 저장소에 없습니다. 사이트를 실행하려면 담당자에게 `기초자료박스.xlsx`를 받아 프로젝트 폴더 맨 위에 넣으세요.

## 빠른 시작 (macOS)
1. LibreOffice와 Google Chrome 설치
2. `사이트실행.command` 더블클릭 → http://127.0.0.1:5055

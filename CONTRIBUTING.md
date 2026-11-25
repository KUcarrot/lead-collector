# Git 컨벤션

GitHub Actions가 **main 브랜치 코드로 실제 영업 시트를 수정**합니다.
그래서 main은 항상 "지금 돌려도 되는 코드" 상태로 유지합니다.

## 1. 커밋 메시지

형식: `타입: 무엇을 했는지` (한국어, 끝에 마침표 없음)

| 타입 | 언제 | 예시 |
|---|---|---|
| `feat` | 새 기능 | `feat: 신규 리드 자동 추가` |
| `fix` | 버그 수정 | `fix: 새 열 추가 시 배경색 상속 방지` |
| `refactor` | 동작은 그대로, 코드 구조만 변경 | `refactor: 시트 열 찾기 함수 분리` |
| `docs` | README 등 문서 | `docs: Actions 실행 방법 추가` |
| `chore` | 설정·의존성·워크플로 | `chore: requirements에 pillow 추가` |

- 한 커밋에는 한 가지 일만 담습니다. 기능과 수정이 섞이면 커밋을 나눕니다.
- 설명이 길어지면 제목 아래 한 줄을 띄우고 본문에 씁니다.

## 2. 브랜치

작업 하나에 브랜치 하나를 만듭니다. 매일 새로 만들지 않습니다.

- 이름: `타입/작업내용`
  - 예: `feat/website-evidence`, `fix/collect-target-dedup`
- 1~3일 안에 PR까지 올리는 것을 목표로 합니다. 작업이 커지면 쪼갭니다.
- 브랜치는 항상 최신 main에서 만듭니다.

```bash
git switch main && git pull && git switch -c feat/작업이름
```

## 3. PR · main 규칙

- main에 직접 push하지 않습니다. 모든 변경은 PR로 올립니다.
- 머지는 관리자(레포 담당자)가 확인 후 진행합니다.
- 시트 반영 로직(`sync_sheet.py` 등)을 바꾼 PR에는 미리보기(`--apply` 없이 실행) 결과를 PR 본문에 첨부합니다.
- 머지는 **Squash merge**로 합니다.
- PR 제목도 커밋 규칙(`feat: …`, `fix: …`)을 따릅니다.
- 머지한 브랜치는 삭제합니다.

## 4. 시트 반영(`--apply`)

- 실제 시트 반영은 **main에 머지된 코드로만** 합니다.
- 로컬에서 수정한 코드로 반영하면 누가 무엇을 바꿨는지 추적할 수 없습니다. 서비스 계정 이름으로만 기록이 남기 때문입니다.
- 문제가 생기면 시트의 백업 탭으로 되돌립니다.

## 5. 절대 커밋하지 않는 것

- `.env`, `service_account.json` 같은 키·인증 파일
- 이메일·개인 연락처가 들어간 결과 파일 (`output/`, `*.xlsx`, 테스트용 json·csv)
- 키는 채팅, 스크린샷, 메신저로도 공유하지 않습니다. 유출이 의심되면 즉시 재발급합니다.

## 6. 저장소 설정 (관리자)

GitHub → Settings → Branches → `main` 보호 규칙:

- Require a pull request before merging (승인 인원 0명)
- 직접 push 금지

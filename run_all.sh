#!/usr/bin/env bash
# 가맹본부 리드 전체 갱신 (3개월마다 GitHub Actions가 실행, 직접 실행도 가능)
#
#   ./run_all.sh                # 전체: 수집 → 시트 정리(신규 브랜드 포함) → 담당자 탐색 → 담당자 반영
#   ./run_all.sh --no-contacts  # 담당자 탐색 생략 (약 10분이면 끝)
#   ./run_all.sh --no-new       # 신규 브랜드 추가 생략
#
# 필요: .env(또는 환경변수) DATA_GO_KR_KEY·NAVER_CLIENT_ID·NAVER_CLIENT_SECRET, service_account.json
set -euo pipefail
cd "$(dirname "$0")"

CONTACTS=1
SYNC_OPTS=()
for a in "$@"; do
  case "$a" in
    --no-contacts) CONTACTS=0 ;;
    --no-new) SYNC_OPTS+=(--no-new) ;;
    *) echo "알 수 없는 옵션: $a"; exit 1 ;;
  esac
done

PY=${PYTHON:-python}
step() { echo; echo "===== [$(date '+%H:%M:%S')] $* ====="; }

step "1/4 공정위 데이터 수집 (기준년도 자동 선택)"
$PY collect.py run --no-homepage --year auto

step "2/4 영업 시트 정리: 빈칸 채움·값 수정·이름 통일·중복 표시·신규 브랜드"
$PY sync_sheet.py --apply ${SYNC_OPTS[@]+"${SYNC_OPTS[@]}"}

if [ "$CONTACTS" = 1 ]; then
  step "3/4 담당자 탐색 (담당자 칸이 빈 행, 이메일 주소는 저장하지 않음)"
  $PY sync_sheet.py --export-contact-targets output/contact_targets.csv
  $PY find_contacts.py output/contact_targets.csv --no-email --workers "${WORKERS:-8}"

  step "4/4 담당자 반영 (빈 칸만, 보라색)"
  $PY sync_sheet.py --contacts output/summary.csv --only-contacts --no-fill --no-new --no-naver --apply
else
  step "3/4·4/4 담당자 탐색 생략 (--no-contacts)"
fi

step "완료"

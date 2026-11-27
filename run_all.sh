#!/usr/bin/env bash
# 가맹본부 리드 전체 갱신 (3개월마다 GitHub Actions가 실행, 직접 실행도 가능)
#
#   ./run_all.sh                # 전체: 수집 → 시트 정리(신규 브랜드 포함) → 담당자 탐색 → 담당자 반영 → 마이프차·통합 탭
#   ./run_all.sh --no-contacts  # 담당자 탐색 생략 (약 10분이면 끝)
#   ./run_all.sh --no-new       # 신규 브랜드 추가 생략
#   ./run_all.sh --no-myfranchise  # 마이프차 수집·마이프차/통합 탭 생략
#
# 필요: .env(또는 환경변수) DATA_GO_KR_KEY·NAVER_CLIENT_ID·NAVER_CLIENT_SECRET, service_account.json
set -euo pipefail
cd "$(dirname "$0")"

CONTACTS=1
MYFRANCHISE=1
SYNC_OPTS=()
for a in "$@"; do
  case "$a" in
    --no-contacts) CONTACTS=0 ;;
    --no-new) SYNC_OPTS+=(--no-new) ;;
    --no-myfranchise) MYFRANCHISE=0 ;;
    *) echo "알 수 없는 옵션: $a"; exit 1 ;;
  esac
done

PY=${PYTHON:-python}
step() { echo; echo "===== [$(date '+%H:%M:%S')] $* ====="; }

step "1/6 공정위 데이터 수집 (기준년도 자동 선택)"
$PY collect.py run --no-homepage --year auto

if [ "$MYFRANCHISE" = 1 ]; then
  step "2/6 마이프차 브랜드 탐색 수집"
  $PY collect_myfranchise.py
fi

step "3/6 영업 시트 정리: 빈칸 채움·값 수정·이름 통일·중복 표시·신규 브랜드"
# 주소는 빈 칸만 공정위로 채움: 바뀐 주소는 6단계에서 홈페이지 하단 주소(사업자번호 일치)로 확인해 고친다
$PY sync_sheet.py --apply --addr-fill-only ${SYNC_OPTS[@]+"${SYNC_OPTS[@]}"}

if [ "$CONTACTS" = 1 ]; then
  step "4/6 담당자 탐색 (담당자 칸이 빈 행, 이메일 주소는 저장하지 않음)"
  $PY sync_sheet.py --export-contact-targets output/contact_targets.csv
  $PY find_contacts.py output/contact_targets.csv --no-email --workers "${WORKERS:-8}"

  step "5/6 담당자 반영 (빈 칸만, 보라색)"
  $PY sync_sheet.py --contacts output/summary.csv --only-contacts --no-fill --no-new --no-naver --apply
else
  step "4/6·5/6 담당자 탐색 생략 (--no-contacts)"
fi

if [ "$MYFRANCHISE" = 1 ]; then
  step "6/6 마이프차·통합 탭 갱신 (공정위 탭은 그대로)"
  if [ "$CONTACTS" = 1 ]; then
    # 0-1 탭 담당자 칸: 영업 시트 값으로 못 채운 브랜드(표시매장수 20~100)만 홈페이지 탐색
    $PY sync_myfranchise.py --export-contact-targets output/mf_contact_targets.csv --homepage-check
    if [ "$(wc -l < output/mf_contact_targets.csv)" -gt 1 ]; then
      [ -f output/summary.csv ] && cp output/summary.csv output/summary_ftc.csv   # 공정위 탐색 결과 보존
      $PY find_contacts.py output/mf_contact_targets.csv --no-email --workers "${WORKERS:-8}"
      mv output/summary.csv output/mf_summary.csv
      [ -f output/summary_ftc.csv ] && mv output/summary_ftc.csv output/summary.csv
      $PY sync_myfranchise.py --contacts output/mf_summary.csv --apply --fill-sales --homepage-check
    else
      $PY sync_myfranchise.py --apply --fill-sales --homepage-check
    fi
  else
    $PY sync_myfranchise.py --apply --fill-sales --homepage-check
  fi
fi

step "완료"

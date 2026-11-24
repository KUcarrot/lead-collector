"""
가맹본부 리드 자동 수집기

사용법
  python collect.py probe                              # API 응답 필드 확인 (config.py 채우기용)
  python collect.py run --from-sheet 영업시트.xlsx --limit 30   # PoC: 기존 시트 브랜드 30개 검증
  python collect.py run                                # 전체 수집 (3개월 주기 실행용)
  python collect.py run ... --gsheet                   # 결과를 구글 시트 '리드DB(자동)' 탭에 업로드
"""

import argparse
import datetime as dt
import json
import os
import sys

import pandas as pd
from dotenv import load_dotenv

import config
import sources
import transform as T
import website_text as W
from existing_sheet import read_sales_sheet

OUT_COLS = [
    "가맹본부(회사)", "브랜드", "홈페이지", "주소", "주소(대분류)", "업종", "브랜드수",
    "매장수 (개)", "직영점수", "가맹점수",
    # 본부·브랜드 변경 (작년 정보공개서 대비, 바뀐 경우만 채움)
    "이전 가맹본부", "이전 브랜드",
    # 관리용 컬럼 (사업자번호·브랜드관리번호 = 판별 키, 시트에서는 숨겨도 됨)
    "사업자번호", "브랜드관리번호", "기준년도", "홈페이지_상태", "매칭방식",
    "변경내역", "최종확인일", "출처",
] + W.EVIDENCE_COLUMNS


def log(msg):
    print(msg, flush=True)


# ---------------------------------------------------------------------------
# probe: 각 API를 한 번씩 호출해 응답 필드를 보여준다
# ---------------------------------------------------------------------------

def cmd_probe(args):
    year = args.year

    def show(title, fn):
        log(f"\n===== {title} =====")
        try:
            rows = fn()
            if not rows:
                log("결과 0건 (파라미터/기준년도 확인)")
                return None
            log(f"필드 목록: {list(rows[0].keys())}")
            log("첫 번째 행:\n" + json.dumps(rows[0], ensure_ascii=False, indent=2))
            return rows
        except Exception as e:  # noqa: BLE001
            log(f"[실패] {e}")
            return None

    api = config.BRAND_MASTER_API
    master_raw = show("브랜드 마스터 API (원본 필드)", lambda: sources.data_go_kr_get(
        api["url"], {api["year_param"]: year, **api["extra_params"]}, max_pages=1))

    for hq_api in config.HQ_INFO_APIS:
        show(f"가맹본부 API {hq_api['url'].split('/')[-2]} (원본 필드)",
             lambda hq_api=hq_api: sources.data_go_kr_get(
                 hq_api["url"], {hq_api["year_param"]: year, **hq_api["extra_params"]}, max_pages=1))

    api2 = config.STORE_COUNT_API
    brand_no = args.brand_no
    if not brand_no and master_raw:
        f = api["fields"].get("brand_no")
        brand_no = master_raw[0].get(f) if f and not f.startswith("TODO") else None
    if brand_no:
        show(f"가맹점·직영점 API (브랜드관리번호={brand_no})", lambda: sources.data_go_kr_get(
            api2["url"], {api2["year_param"]: year, api2["brand_param"]: brand_no,
                          **api2["extra_params"]}))
    else:
        log("\n가맹점·직영점 API: --brand-no 를 지정하거나 마스터 API 필드를 먼저 채우세요")

    q = args.query or "두찜"
    show(f"NAVER 지역 검색 ('{q}')", lambda: sources.naver_local(q))
    show(f"NAVER 웹문서 검색 ('{q} 공식 홈페이지')", lambda: sources.naver_webkr(f"{q} 공식 홈페이지"))


# ---------------------------------------------------------------------------
# run
# ---------------------------------------------------------------------------

def collect_one(brand, hq_hint, master_row, match_how, year, store_rows=None, homepage=True, prev_row=None,
                keep_homepage_path=False):
    rec = {c: None for c in OUT_COLS}
    rec.update({"브랜드": brand, "기준년도": year, "매칭방식": match_how,
                "최종확인일": dt.date.today().isoformat()})
    src = []

    if master_row:
        rec["브랜드"] = master_row.get("brand_name") or brand
        rec["가맹본부(회사)"] = master_row.get("hq_name")
        rec["주소"] = master_row.get("address")
        rec["브랜드수"] = master_row.get("brand_cnt")
        rec["브랜드관리번호"] = master_row.get("brand_no")
        rec["사업자번호"] = T.fmt_brno(master_row.get("brno"))
        rec.update(T.detect_changes(master_row, prev_row))
        if rec["이전 브랜드"] and T.norm_brand(brand) == T.norm_brand(rec["이전 브랜드"]):
            match_how = rec["매칭방식"] = f"{match_how}(이전 브랜드명)"
        src.append("공정위-마스터")
        if master_row.get("brand_no"):
            try:
                rows = (store_rows.get(str(master_row["brand_no"]), []) if store_rows is not None
                        else sources.fetch_store_counts(year, master_row["brand_no"]))
                agg = T.aggregate_store_counts(rows)
                for k in ("가맹점수", "직영점수", "매장수 (개)", "업종"):
                    rec[k] = agg.get(k)
                if not rec["업종"]:
                    ind = [x for x in (master_row.get("industry_l"), master_row.get("industry_m")) if x]
                    rec["업종"] = " > ".join(ind) or None
                rec["가맹본부(회사)"] = rec["가맹본부(회사)"] or agg.get("_hq_name")
                if agg:
                    src.append("공정위-가맹점")
            except sources.ApiError as e:
                log(f"  [가맹점수 실패] {brand}: {e}")
    rec["주소(대분류)"] = T.address_to_region(rec["주소"])

    # 정보공개서에 본부가 등록한 홈페이지가 있으면 그걸 쓰고 네이버 호출을 아낀다 (하루 25,000회 한도)
    ftc_hp = (master_row or {}).get("homepage")
    if ftc_hp and not T.is_blocked(str(ftc_hp).strip()):
        rec["홈페이지"] = (W.normalize_url(ftc_hp) if keep_homepage_path
                        else T.root_url(str(ftc_hp).strip()))
        rec["홈페이지_상태"] = "공정위등록(본부)"
        rec["출처"] = ", ".join(src + ["공정위-본부홈페이지"])
        return rec
    if not homepage:
        rec["출처"] = ", ".join(src)
        return rec

    try:
        hq = rec["가맹본부(회사)"] or hq_hint or ""
        local = sources.naver_local(rec["브랜드"])
        web = sources.naver_webkr(f"{rec['브랜드']} 공식 홈페이지")
        url, status = T.pick_homepage(rec["브랜드"], hq, local, web, keep_path=keep_homepage_path)
        rec["홈페이지"], rec["홈페이지_상태"] = url, status
        src.append("네이버")
        if not rec["주소"]:  # 마스터에 주소가 없을 때만 지역검색 주소로 보완 (매장 주소일 수 있음)
            for it in local:
                if T.norm_brand(rec["브랜드"]) in T.norm_brand(it.get("title")):
                    rec["주소"] = it.get("roadAddress") or it.get("address")
                    rec["주소(대분류)"] = T.address_to_region(rec["주소"])
                    src.append("네이버지역(주소-확인필요)")
                    break
    except sources.ApiError as e:
        log(f"  [홈페이지 실패] {brand}: {e}")

    rec["출처"] = ", ".join(src)
    return rec


def build_targets(args, master):
    """수집 대상 목록: [(브랜드, 본부명 힌트, 기존시트행 or None)]"""
    if args.from_sheet:
        sheet = read_sales_sheet(args.from_sheet, args.sheet_name)
        targets = []
        for r in sheet:
            for b in T.split_brands(r.get("브랜드")) or [r.get("가맹본부(회사)")]:
                targets.append((b, r.get("가맹본부(회사)"), r))
        # 브랜드명 기준 중복 제거
        seen, uniq = set(), []
        for t in targets:
            k = T.norm_brand(t[0])
            if k and k not in seen:
                seen.add(k)
                uniq.append(t)
        return uniq[: args.limit] if args.limit else uniq
    rows = master[: args.limit] if args.limit else master
    return [(r.get("brand_name"), r.get("hq_name"), None) for r in rows]


def load_previous(from_gsheet=False):
    """직전 수집 결과 (변경 감지용). --gsheet면 시트 탭에서, 아니면 output/latest.csv에서."""
    if from_gsheet:
        try:
            import gspread
            sh = gspread.service_account(filename=os.environ["GOOGLE_SA_JSON"]) \
                .open_by_key(config.GSHEET_SPREADSHEET_ID)
            df = pd.DataFrame(sh.worksheet(config.GSHEET_TAB_NAME).get_all_records()).astype(str)
        except Exception as e:  # noqa: BLE001  (첫 실행이면 탭이 없음)
            log(f"  (이전 시트 데이터 없음: {e})")
            return {}
        if df.empty or "브랜드" not in df:
            return {}
    else:
        path = os.path.join(config.OUTPUT_DIR, "latest.csv")
        if not os.path.exists(path):
            return {}
        df = pd.read_csv(path, dtype=str)
    key = df["브랜드관리번호"].fillna("") + "|" + df["브랜드"].map(T.norm_brand)
    return dict(zip(key, df.to_dict("records")))


def poc_report(results, targets):
    """기존 시트 값 vs 자동 수집 값 비교 리포트 (마크다운)."""
    cols = ["가맹본부(회사)", "홈페이지", "주소", "주소(대분류)", "업종",
            "매장수 (개)", "직영점수", "가맹점수"]
    n = len(results)
    lines = [f"# PoC 결과 리포트 ({dt.date.today()})", "",
             f"- 대상 브랜드: {n}개",
             f"- 공정위 데이터 매칭 성공: {sum(1 for r in results if r['브랜드관리번호'])}개", "",
             "| 컬럼 | 기존 시트 채움률 | 자동 수집 채움률 | 둘 다 있을 때 일치율 |",
             "|---|---|---|---|"]

    def filled(v, col=None):
        if v is None or v == "" or (isinstance(v, float) and v != v):
            return False
        return col == "직영점수" or v != 0  # 직영점 0개는 정상값, 그 외 0은 미입력으로 간주

    def same(col, a, b):
        if col in ("매장수 (개)", "직영점수", "가맹점수"):
            a, b = T._num(a), T._num(b)
            if a is None or b is None:
                return False
            return abs(a - b) <= max(3, 0.1 * max(a, b))  # ±10% (정보공개서는 전년도 기준)
        if col == "홈페이지":
            return T.domain_of(str(a)) == T.domain_of(str(b))
        if col == "가맹본부(회사)":
            return T.norm_company(a) == T.norm_company(b)
        return str(a).strip() == str(b).strip()

    for col in cols:
        before = sum(1 for _, _, s in targets if s and filled(s.get(col), col))
        after = sum(1 for r in results if filled(r.get(col), col))
        both = [(s.get(col), r.get(col)) for r, (_, _, s) in zip(results, targets)
                if s and filled(s.get(col), col) and filled(r.get(col), col)]
        agree = sum(1 for a, b in both if same(col, a, b))
        rate = f"{agree}/{len(both)} ({agree / len(both):.0%})" if both and col != "업종" else "-"
        lines.append(f"| {col} | {before}/{n} ({before / n:.0%}) | {after}/{n} ({after / n:.0%}) | {rate} |")

    hp = pd.Series([r["홈페이지_상태"] for r in results]).value_counts().to_dict()
    mt = pd.Series([r["매칭방식"] for r in results]).value_counts().to_dict()
    lines += ["", f"- 홈페이지 상태: {hp}", f"- 매칭 방식: {mt}", "",
              "※ 업종은 기존 시트와 분류 체계가 달라 일치율을 계산하지 않음",
              "※ 매장수는 정보공개서 기준년도 값이라 기존 시트와 시차가 있을 수 있음 (±10% 허용)"]
    return "\n".join(lines)


def upload_gsheet(df):
    import gspread  # 선택 기능이라 필요할 때만 import

    sa = os.environ.get("GOOGLE_SA_JSON")
    if not (sa and config.GSHEET_SPREADSHEET_ID):
        raise SystemExit(".env의 GOOGLE_SA_JSON과 config.GSHEET_SPREADSHEET_ID를 설정하세요")
    sh = gspread.service_account(filename=sa).open_by_key(config.GSHEET_SPREADSHEET_ID)
    try:
        ws = sh.worksheet(config.GSHEET_TAB_NAME)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(config.GSHEET_TAB_NAME, rows=len(df) + 10, cols=len(df.columns))
    if ws.col_count < len(df.columns) or ws.row_count < len(df) + 1:
        ws.resize(rows=max(ws.row_count, len(df) + 1), cols=max(ws.col_count, len(df.columns)))
    values = [list(df.columns)] + df.astype(object).where(df.notna(), "").values.tolist()
    ws.clear()
    ws.update(values, "A1")
    log(f"구글 시트 '{config.GSHEET_TAB_NAME}' 탭에 {len(df)}행 업로드 완료")


def add_website_evidence(records):
    from concurrent.futures import ThreadPoolExecutor

    verified = {"검증됨", "공정위등록(본부)", "Excel 지정"}
    urls = [W.normalize_url(r.get("홈페이지")) if r.get("홈페이지_상태") in verified
            else None for r in records]
    unique = list(dict.fromkeys(url for url in urls if url))
    with ThreadPoolExecutor(max_workers=4) as pool:
        by_url = dict(zip(unique, pool.map(W.crawl_evidence, unique)))
    for record, url in zip(records, urls):
        if url:
            record.update(by_url[url])
        else:
            status = "검증 URL 없음" if record.get("홈페이지_상태") not in verified else "수집 불가"
            record.update(W.empty_evidence(status))


def cmd_website_evidence(args):
    from pathlib import Path

    output = Path(args.output)
    if output.suffix.lower() != ".xlsx" or output.resolve() == Path(args.workbook).resolve():
        raise SystemExit("--output에는 원본과 다른 .xlsx 경로를 지정하세요")
    records = [row for row in read_sales_sheet(args.workbook, args.sheet_name)
               if row.get("홈페이지")]
    records = records[:args.limit]
    if not records:
        raise SystemExit("Excel에서 홈페이지가 있는 영업 행을 찾지 못했습니다")
    for row in records:
        row.update({"홈페이지_상태": "Excel 지정", "출처": "영업 Excel"})
    add_website_evidence(records)
    output.parent.mkdir(parents=True, exist_ok=True)
    pd.DataFrame(records, columns=[*OUT_COLS, "_row"]).rename(
        columns={"_row": "원본 Excel 행"}
    ).to_excel(output, index=False, sheet_name="홈페이지 근거")
    log(f"Excel 홈페이지 {len(records)}건 검증 → {output}")


def cmd_run(args):
    year = args.year
    website_evidence = getattr(args, "website_evidence", False)
    log(f"[1/4] 공정위 브랜드 마스터 수집 (기준년도 {year})")
    master = sources.fetch_brand_master(year)
    log(f"  → {len(master)}개 브랜드")
    try:  # 작년 브랜드 목록: 사명 변경·본부 이관·브랜드명 변경 감지용
        prev_list = sources.fetch_brand_list(year - 1)
    except sources.ApiError as e:
        log(f"  (작년 {year - 1} 브랜드 목록을 못 받아 변경 감지 생략: {e})")
        prev_list = []
    prev_by_no = {str(r["brand_no"]): r for r in prev_list if r.get("brand_no")}
    log(f"  → 작년({year - 1}) {len(prev_by_no)}개 브랜드와 비교")
    index = T.add_previous_names(T.build_brand_index(master), master, prev_by_no)

    targets = build_targets(args, master)
    log(f"[2/4] 수집 대상 {len(targets)}개")
    prev = load_previous(args.gsheet)

    store_rows = None
    if len(targets) > 50:  # 대상이 많으면 매장수를 브랜드별로 부르지 않고 한 번에 받는다
        log("  매장수 일괄 수집 중 (약 3분)…")
        store_rows = sources.fetch_all_store_counts(year)
        log(f"  → {len(store_rows):,}개 브랜드 매장수")

    def work(item):
        i, (brand, hq_hint, _sheet_row) = item
        m, how = T.match_brand(brand, hq_hint, index)
        rec = collect_one(brand, hq_hint, m, how, year, store_rows, homepage=not getattr(args, "no_homepage", False),
                          prev_row=prev_by_no.get(str((m or {}).get("brand_no"))),
                          keep_homepage_path=website_evidence)
        key = f"{rec['브랜드관리번호'] or ''}|{T.norm_brand(rec['브랜드'])}"
        rec["변경내역"] = T.diff_rows(rec, prev.get(key))
        if i % 100 == 0 or i == len(targets) or len(targets) <= 100:
            log(f"  ({i}/{len(targets)}) {brand} … 매칭: {how}")
        return rec

    from concurrent.futures import ThreadPoolExecutor
    with ThreadPoolExecutor(max_workers=config.NAVER_WORKERS) as ex:
        results = list(ex.map(work, enumerate(targets, 1)))  # 입력 순서 유지

    if website_evidence:
        log("검증된 홈페이지에서 교육·운영 지원 근거 수집")
        add_website_evidence(results)

    log("[3/4] 저장")
    os.makedirs(config.OUTPUT_DIR, exist_ok=True)
    df = pd.DataFrame(results, columns=OUT_COLS)
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M")
    out_csv = os.path.join(config.OUTPUT_DIR, f"leads_{stamp}.csv")
    df.to_csv(out_csv, index=False, encoding="utf-8-sig")
    df.to_csv(os.path.join(config.OUTPUT_DIR, "latest.csv"), index=False, encoding="utf-8-sig")
    df.to_excel(out_csv.replace(".csv", ".xlsx"), index=False)
    log(f"  → {out_csv}")

    if args.from_sheet:
        rep = poc_report(results, targets)
        rp = os.path.join(config.OUTPUT_DIR, f"poc_report_{stamp}.md")
        with open(rp, "w", encoding="utf-8") as f:
            f.write(rep)
        log("\n" + rep + f"\n  → {rp}")

    log("[4/4] 구글 시트 업로드" if args.gsheet else "[4/4] 구글 시트 업로드 생략 (--gsheet 미지정)")
    if args.gsheet:
        upload_gsheet(df)


def main():
    load_dotenv()
    p = argparse.ArgumentParser(description="가맹본부 리드 자동 수집기")
    sub = p.add_subparsers(dest="cmd", required=True)

    pr = sub.add_parser("probe", help="API 응답 필드 확인")
    pr.add_argument("--year", type=int, default=config.BASE_YEAR)
    pr.add_argument("--brand-no", help="가맹점·직영점 API 테스트용 브랜드관리번호")
    pr.add_argument("--query", help="네이버 검색 테스트 키워드")

    rn = sub.add_parser("run", help="수집 실행")
    rn.add_argument("--year", type=int, default=config.BASE_YEAR)
    rn.add_argument("--from-sheet", help="기존 영업 시트 .xlsx (PoC 비교용)")
    rn.add_argument("--sheet-name", help="탭 이름 (기본: 첫 번째 탭)")
    rn.add_argument("--limit", type=int, help="최대 대상 수 (PoC: 30)")
    rn.add_argument("--gsheet", action="store_true", help="구글 시트에 업로드")
    rn.add_argument("--no-homepage", action="store_true",
                    help="네이버 홈페이지 검색 생략 (공정위 데이터만, 가장 빠름)")

    rn.add_argument("--website-evidence", action="store_true",
                    help="검증된 홈페이지와 같은 사이트의 1단계 링크에서 영업 근거 수집")

    ev = sub.add_parser("website-evidence", help="기존 영업 Excel의 홈페이지로 근거 수집 검증")
    ev.add_argument("workbook")
    ev.add_argument("--sheet-name")
    ev.add_argument("--output", required=True)
    ev.add_argument("--limit", type=int)

    args = p.parse_args()
    if getattr(args, "limit", None) is not None and args.limit < 1:
        p.error("--limit은 1 이상이어야 합니다")
    try:
        {"probe": cmd_probe, "run": cmd_run, "website-evidence": cmd_website_evidence}[args.cmd](args)
    except sources.ApiError as e:
        sys.exit(f"[중단] {e}")


if __name__ == "__main__":
    main()

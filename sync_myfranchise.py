"""마이프차 탭(0-1) + 공정위+마이프차 탭(0-2) 만들기. 영업 시트(0. 탭)는 읽기만 하고 바꾸지 않는다.

    python sync_myfranchise.py            # 미리보기: output/통합_미리보기.xlsx 만 만듦 (시트는 그대로)
    python sync_myfranchise.py --apply    # 영업 시트 오른쪽에 '0-1. 마이프차 영업시트'·'0-2. 공정위+마이프차' 탭을 통째로 새로 씀

    담당자 탐색까지 (run_all.sh 6단계와 같음):
    python sync_myfranchise.py --export-contact-targets output/mf_contact_targets.csv   # 담당자가 빈 브랜드 (홈페이지 있는 곳 전부)
    python find_contacts.py output/mf_contact_targets.csv --no-email --workers 8 && mv output/summary.csv output/mf_summary.csv
    python sync_myfranchise.py --contacts output/mf_summary.csv --apply

- 0-1. 마이프차 영업시트: 행 = 마이프차 '브랜드 탐색' 브랜드 (매번 새로 수집, 받은 엑셀과 같은 목록).
  마이프차 정보 + 담당자 칸 (표시매장수 오른쪽)
- 0-2. 공정위+마이프차: 행 = 영업 시트(0. 탭) 브랜드 + 영업 시트에 없는 마이프차 브랜드. '기준' 칸 = 공통 / 기존 / 마이프차
    · 공통: 영업 시트에도 마이프차에도 있는 브랜드 → 영업 시트 값 그대로 + 마이프차 정보(표시매장수·창업비용·마이프차 URL 등)
    · 기존: 영업 시트에만 있는 브랜드 → 마이프차 정보 칸은 '-' 
    · 마이프차: 공정위 정보(본사·사업자번호·주소·홈페이지·업종·매장수)는 그 브랜드가 들어 있는 **가장 최신 연도**
      공정위 자료에서 (올해+1 → 올해 → 이전 3년 순서). 예: 홍미마라&떡볶이 2026년, 3분마트 2024년 → '공정위 기준년도' 칸
    · 연결 기준: 공정위 브랜드관리번호(BRD_20210000552) ↔ 마이프차 사이트등록번호(20210552) — 연도와 일련번호가 같음
    · 번호는 같은데 브랜드명이 많이 다르면 '비고' 칸에 다른 쪽 브랜드명을 적음 (사람이 확인)
    · 공정위 자료가 어느 해에도 없으면 공정위 칸은 비고 매장수만 마이프차 값
    · 영업 시트 행 중 공정위(최근 5년)·마이프차 어디에도 없는 행은 실제 브랜드인지 확인할 수 없어 가져오지 않는다

담당자 칸 (두 탭 공통): 칸마다 빈 칸만 이 순서로 채운다
    ① 0-1 탭에 이미 적혀 있던 값 (지난 갱신 결과·사람이 고친 값 유지)
    ② 영업 시트(0. 탭)에 같은 브랜드관리번호로 적힌 값
    ③ find_contacts.py 홈페이지 탐색 결과 (영업 시트와 같은 규칙: 이메일 주소는 적지 않고 이메일 확인 페이지만)

두 탭은 매번 통째로 다시 쓴다. 0-1 탭의 담당자 칸은 다음 갱신 때도 유지되지만, 그 밖의 칸을 고친 내용은 사라진다.
"""
import argparse
import difflib
import datetime as dt
import glob
import html
import os
import re

import pandas as pd

import config

MF_TAB = getattr(config, "GSHEET_MF_TAB", "0-1. 마이프차 영업시트")
MERGED_TAB = getattr(config, "GSHEET_MERGED_TAB", "0-2. 공정위+마이프차")
CONTACT_LABELS = ["담당자", "직책", "부서", "담당자연락처", "담당자이메일", "이메일 확인 페이지"]
CONTACT_SRC = "담당자 출처"
FTC_FIELDS = ["가맹본부(회사)", "사업자번호", "브랜드관리번호", "업종", "주소", "홈페이지", "매장수 (개)", "가맹점수", "직영점수"]
MF_COLS = [
    "마이프차 브랜드ID", "브랜드", "가맹본부(회사)", "마이프차 본사ID", "업종(마이프차)", "세부업종(마이프차)",
    "가맹점수(마이프차)", "직영점수(마이프차)", "표시매장수(마이프차)", *CONTACT_LABELS, CONTACT_SRC, "홈페이지",
    "창업비용(만원)", "창업비용 구간", "사이트등록번호", "브랜드관리번호", "정보공개서 갱신일", "가맹사업 시작일",
    "마이프차 URL", "수집일", "_strike",
]
MERGED_COLS = [
    "기준", "가맹본부(회사)", "사업자번호", "브랜드", "브랜드관리번호", "홈페이지", "주소", "변경이전주소", "주소(대분류)", "업종",
    "매장수 (개)", "가맹점수", "직영점수", "표시매장수(마이프차)", "창업비용(만원)", "창업비용 구간",
    "정보공개서 갱신일", "가맹사업 시작일", *CONTACT_LABELS, CONTACT_SRC,
    "마이프차 URL", "공정위 기준년도", "비고", "갱신일", "_strike",
]
# _strike: 취소선을 그을 칸 이름(쉼표로). 시트에 쓸 때 값에서는 빼고 서식으로만 반영한다.
SALES_COLS = ["가맹본부(회사)", "사업자번호", "브랜드", "브랜드관리번호", "홈페이지", "주소", "변경이전주소", "주소(대분류)", "업종",
              "매장수 (개)", "가맹점수", "직영점수", *CONTACT_LABELS]
MF_INFO = ["표시매장수(마이프차)", "창업비용(만원)", "창업비용 구간", "정보공개서 갱신일", "가맹사업 시작일", "마이프차 URL"]
NO_VALUE = "-"   # 0-2 탭: 마이프차 정보가 없는 칸 (기존 브랜드 중 마이프차에 없는 브랜드 등)
STORE_RANGE = (0, 10**9)   # 담당자 탐색 대상 표시매장수 범위: 영업 시트처럼 제한 없음 (홈페이지가 있으면 모두 탐색)


# ---------------------------------------------------------------------------
# 공통
# ---------------------------------------------------------------------------

def ftc_key(brand_no):
    d = re.sub(r"\D", "", str(brand_no or ""))
    return f"{d[:4]}-{int(d[4:])}" if len(d) > 4 else ""


def _n(x):
    return re.sub(r"[^0-9a-z가-힣]", "", str(x).lower())


def same_name(a, b):
    """번호로 연결된 두 브랜드명이 같은 브랜드로 볼 만한지 (한쪽이 다른 쪽을 포함하거나 60% 이상 비슷)."""
    a, b = _n(a), _n(b)
    if not a or not b:
        return True
    return a in b or b in a or difflib.SequenceMatcher(None, a, b).ratio() >= 0.6


def latest(pattern):
    files = sorted(glob.glob(os.path.join(config.OUTPUT_DIR, pattern)))
    if not files:
        raise SystemExit(f"{config.OUTPUT_DIR}/{pattern} 파일이 없습니다. 먼저 수집을 실행하세요.")
    return files[-1]


def load_ftc(path=None):
    path = path or (os.path.join(config.OUTPUT_DIR, "latest.csv")
                    if os.path.exists(os.path.join(config.OUTPUT_DIR, "latest.csv")) else latest("leads_*.csv"))
    df = pd.read_csv(path, dtype=str, encoding="utf-8-sig").fillna("")
    df["_key"] = df["브랜드관리번호"].map(ftc_key)
    return df, path


def load_mf(path=None):
    path = path or (os.path.join(config.OUTPUT_DIR, "myfranchise_latest.csv")
                    if os.path.exists(os.path.join(config.OUTPUT_DIR, "myfranchise_latest.csv")) else latest("myfranchise_*.csv"))
    return pd.read_csv(path, dtype=str, encoding="utf-8-sig").fillna(""), path


def _brno(v):
    d = re.sub(r"\D", "", str(v or ""))
    return f"{d[:3]}-{d[3:5]}-{d[5:]}" if len(d) == 10 else str(v or "")


def _home(v):
    import transform
    v = str(v or "").strip()
    if not v or transform.is_blocked(v):
        return ""
    return v if "://" in v else "http://" + v


def _s(v):
    return "" if v is None else str(v)


def _int(v):
    """'34.0' → '34' (수집 결과 csv의 매장수가 소수로 읽히는 것 정리)."""
    v = _s(v).strip()
    return v[:-2] if re.fullmatch(r"\d+\.0", v) else v


# ---------------------------------------------------------------------------
# 공정위: 브랜드마다 가장 최신 연도 자료
# ---------------------------------------------------------------------------

def ftc_year_all(year):
    """year년 공정위 자료 전체 → {key: 공정위 칸}. 매장수도 같은 연도 자료.
    한 연도 자료를 받는 데 몇 분 걸리므로, 같은 날 받은 결과는 output/ftc_year_{year}_{날짜}.json 을 다시 쓴다."""
    import json
    cache = os.path.join(config.OUTPUT_DIR, f"ftc_year_{year}_{dt.date.today():%Y%m%d}.json")
    if os.path.exists(cache):
        with open(cache, encoding="utf-8") as fh:
            allmap = json.load(fh)
    else:
        import sources
        import transform
        rows = sources.fetch_brand_master(year)
        stores = sources.fetch_all_store_counts(year) if rows else {}   # 약 200회 호출
        allmap = {}
        for r in rows:
            k = ftc_key(r.get("brand_no"))
            if not k or k in allmap:
                continue
            sc = transform.aggregate_store_counts(stores.get(str(r.get("brand_no") or ""), []))
            allmap[k] = {
                "가맹본부(회사)": html.unescape(_s(r.get("hq_name"))), "사업자번호": _brno(r.get("brno")),
                "브랜드관리번호": _s(r.get("brand_no")), "_브랜드": html.unescape(_s(r.get("brand_name"))),
                "업종": " > ".join(x for x in (r.get("industry_l"), r.get("industry_m")) if x),
                "주소": html.unescape(_s(r.get("address"))), "홈페이지": _home(r.get("homepage")),
                "매장수 (개)": _s(sc.get("매장수 (개)")), "가맹점수": _s(sc.get("가맹점수")), "직영점수": _s(sc.get("직영점수")),
                "공정위 기준년도": str(year),
            }
        os.makedirs(config.OUTPUT_DIR, exist_ok=True)
        with open(cache, "w", encoding="utf-8") as fh:
            json.dump(allmap, fh, ensure_ascii=False)
    return allmap


def ftc_years(ftc, years_before=3, newer=True):
    """공정위 자료를 최신 연도부터: [(연도, {key: 공정위 칸})]. 올해는 영업 시트용 수집 결과(leads) 그대로."""
    base = int(pd.to_numeric(ftc["기준년도"], errors="coerce").max())
    base_map = {r["_key"]: {**{f: (_int(r.get(f, "")) if f in ("매장수 (개)", "가맹점수", "직영점수") else r.get(f, ""))
                               for f in FTC_FIELDS}, "_브랜드": r.get("브랜드", ""),
                            "공정위 기준년도": r.get("기준년도", "") or str(base)}
                for r in ftc.to_dict("records") if r["_key"]}
    out = []
    for y in ([base + 1] if newer else []) + [base] + list(range(base - 1, base - 1 - years_before, -1)):
        if y == base:
            out.append((y, base_map))
            continue
        try:
            got = ftc_year_all(y)
        except Exception as e:  # noqa: BLE001  (그 해 자료가 아직 없거나 API 오류 → 건너뜀)
            print(f"  {y}년 자료 건너뜀: {type(e).__name__} {e}", flush=True)
            continue
        if got:
            out.append((y, got))
        print(f"  {y}년 자료 {len(got):,}개 브랜드", flush=True)
    return out


def ftc_latest(keys, years):
    """브랜드(key)마다 가장 최신 연도 공정위 자료 → {key: 공정위 칸}."""
    found = {}
    for _, m in years:
        for k in keys - set(found):
            if k in m:
                found[k] = m[k]
    return found


def _hq(x):
    return _n(re.sub(r"\(주\)|㈜|주식회사|\(유\)|유한회사", "", str(x or "")))


def _variants(x):
    """'SPC(파리크라상)' → ['SPC(파리크라상)', 'SPC', '파리크라상'] (괄호 안팎을 따로도 비교)."""
    x = str(x or "").strip()
    out = [x] + [p.strip() for p in re.split(r"[()（）]", x) if p.strip()]
    return list(dict.fromkeys(out))


HQ_FIELDS = ["가맹본부(회사)", "사업자번호", "홈페이지", "주소"]   # 본사 단위 정보 (브랜드가 여러 개인 본사도 같음)


def name_index(years, mf):
    """정규화한 브랜드명 → 공정위 key 목록 (최신 연도 우선) / 마이프차 레코드 목록. 번호 없는 영업 시트 행을 이름으로 잇는 데 쓴다."""
    ftc_names = {}
    for _, m in years:
        for k, v in m.items():
            ks = ftc_names.setdefault(_n(v.get("_브랜드")), [])
            if k not in ks:
                ks.append(k)
    mf_names = {}
    for r in mf.to_dict("records"):
        mf_names.setdefault(_n(r["브랜드"]), []).append(r)
    hq_names = {}
    for _, m in years:
        for k, v in m.items():
            ks = hq_names.setdefault(_hq(v.get("가맹본부(회사)")), [])
            if k not in ks:
                ks.append(k)
    return ftc_names, mf_names, hq_names


def resolve_sales(sales, ftc_names, mf_names, hq_names, ftc_map_all):
    """영업 시트 행마다 연결 key:
    ① 브랜드관리번호가 있으면 그것 (_match='번호')
    ② 없으면 브랜드명(없으면 가맹본부 칸 글자)이 공정위·마이프차 브랜드명과 정확히 같고 후보가 하나일 때 (_match='이름')
    ③ 그래도 없으면 가맹본부 이름이 공정위 본사명과 정확히 같을 때 (_match='본사'):
       그 본사 브랜드가 하나뿐이거나 브랜드명이 비슷한 브랜드가 하나면 그 브랜드로, 아니면 본사 정보(사업자번호·주소·홈페이지)만"""
    n_name = 0
    for r in sales:
        r["_keys"] = [ftc_key(x) for x in r["브랜드관리번호"].split(",") if ftc_key(x)]
        r["_mfid"], r["_match"], r["_name"] = "", "번호" if r["_keys"] else "", ""
        if r["_keys"]:
            continue
        for name in [v for x in (r["브랜드"], r["가맹본부(회사)"]) for v in _variants(x)]:
            nn = _n(name)
            if len(nn) < 2:
                continue
            ks = ftc_names.get(nn, [])
            ms = mf_names.get(nn, [])
            if len(ks) == 1:
                r["_keys"], r["_match"], r["_name"] = ks, "이름", name
            elif not ks and len(ms) == 1:
                m = ms[0]
                r["_keys"] = [m["공정위 연결키"]] if m["공정위 연결키"] else []
                r["_mfid"], r["_match"], r["_name"] = m["마이프차 브랜드ID"], "이름", name
            if r["_match"]:
                n_name += 1
                break
        if not r["_match"]:
            ks = next((hq_names[_hq(v)] for v in _variants(r["가맹본부(회사)"]) if len(_hq(v)) >= 2 and _hq(v) in hq_names), [])
            if ks:
                same = [k for k in ks if r["브랜드"] and same_name(r["브랜드"], ftc_map_all.get(k, {}).get("_브랜드", ""))]
                if len(ks) == 1 or len(same) == 1:
                    r["_keys"] = same or ks
                    r["_hq_only"] = False
                else:
                    r["_keys"] = ks[:1]   # 본사 정보만 쓸 대표 브랜드
                    r["_hq_only"] = True
                r["_match"], r["_name"] = "본사", r["가맹본부(회사)"]
    cnt = {k: sum(r["_match"] == k for r in sales) for k in ("번호", "이름", "본사")}
    print(f"영업 시트 {len(sales):,}행: 브랜드관리번호로 연결 {cnt['번호']:,} / 번호가 없어 브랜드명으로 연결 {cnt['이름']:,} / "
          f"본사명으로 연결 {cnt['본사']:,} / 공정위·마이프차에서 못 찾음 {sum(not r['_match'] for r in sales):,}")
    return sales


# ---------------------------------------------------------------------------
# 담당자
# ---------------------------------------------------------------------------

def sales_rows(values):
    """영업 시트(머리글 2~4행) 데이터 행 → [{칸: 값}] (브랜드나 본부가 적힌 행만, 시트 순서대로)."""
    cols = {}
    for row in values[:4]:
        for i, v in enumerate(row):
            k = re.sub(r"\s+", "", v)
            if k and k not in cols:
                cols[k] = i
    want = {c: cols.get(re.sub(r"\s+", "", c)) for c in SALES_COLS}
    out = []
    for n, row in enumerate(values[4:], 5):
        rec = {c: (row[i].strip() if i is not None and i < len(row) else "") for c, i in want.items()}
        if rec["브랜드"] or rec["가맹본부(회사)"]:
            si = cols.get("영업단계")
            rec["_stage"] = row[si].strip() if si is not None and si < len(row) else ""
            rec["_row"], rec["_cols"] = n, want   # 시트 행 번호(1부터)·칸 위치(0부터) — 0. 탭에 되쓰기용
            out.append(rec)
    return out


SHEET_FILL = ["가맹본부(회사)", "사업자번호", "브랜드", "브랜드관리번호", "홈페이지", "주소", "변경이전주소", "주소(대분류)", "업종",
              "매장수 (개)", "가맹점수", "직영점수"]   # 0. 탭에 되쓰는 칸 (담당자 칸은 sync_sheet.py가 관리)


def sales_sheet_changes(sales, merged_rows):
    """0-2 탭에서 채운 값 중 0. 탭에 아직 없는 것 → [(행, 열, 값)] (빈 칸만. 브랜드를 본부 칸에 적은 행은 본부 칸도)."""
    changes = []
    for r, row in merged_rows:
        for c in SHEET_FILL:
            ci = r["_cols"].get(c)
            new = str(row.get(c, "") or "")
            if ci is None or not new or new == r.get(c, ""):
                continue
            override = (c == "가맹본부(회사)" and not r["브랜드"] and row.get("브랜드") and same_name(r[c], row["브랜드"])) \
                or (c in ("주소", "변경이전주소", "주소(대분류)") and row.get("_addr_changed")) \
                or (c == "홈페이지" and row.get("_hp_set"))
            if r.get(c) and not override:
                continue   # 사람이 적어 둔 값은 그대로 (본부 칸의 브랜드명·홈페이지 하단 주소 변경·'홈페이지 미확보'만 예외)
            changes.append((r["_row"], ci + 1, new, c))
    return changes


def apply_homepage_check(ftc_map, sales, workers=16, known=None):
    """홈페이지 확보·검증 + 하단 주소 확인 결과를 공정위 칸(ftc_map)에 반영 (homepage_check.py).
    검증됨(하단 사업자번호 = 공정위 사업자번호)일 때만 홈페이지를 채우고, 하단 주소가 다르면 주소를 바꾼다.
    known = 지난번 통합 탭에서 읽은 {키: {homepage, status}}. 여기 있는 브랜드는 네이버로 다시 찾지 않고
    그 주소를 열어 확인만 한다 (네이버 검색은 홈페이지를 못 찾은 브랜드만)."""
    import homepage_check as H
    from sync_sheet import blank
    sales_home = {}
    for r in sales:
        if not blank(r.get("홈페이지")):
            for k in r["_keys"]:
                sales_home.setdefault(k, r["홈페이지"])
    known = known or {}
    items, reused = [], set()
    for k, f in ftc_map.items():
        if not f.get("사업자번호"):
            continue   # 사업자번호가 없으면 검증할 수 없음
        homepage = f.get("홈페이지") or sales_home.get(k, "")
        if not homepage and (known.get(k) or {}).get("homepage"):
            homepage = known[k]["homepage"]
            reused.add(k)
        items.append({"key": k, "brand": f.get("_브랜드", ""), "hq": f.get("가맹본부(회사)", ""), "brno": f["사업자번호"],
                      "homepage": homepage, "address": f.get("주소", "")})
    print(f"홈페이지: 지난번 통합 탭 값으로 네이버 검색을 건너뛴 브랜드 {len(reused):,}개 / "
          f"네이버로 찾을 브랜드 {sum(1 for it in items if not it['homepage']):,}개")
    res = H.run(items, workers=workers)
    n_home = n_addr = n_cand = 0
    for k, r in res.items():
        f = ftc_map[k] = dict(ftc_map[k])
        if r["status"] == H.VERIFIED:
            f["_hp_verified"] = True
            if not f.get("홈페이지"):
                f["홈페이지"], f["_hp_new"] = r["homepage"], True
                n_home += 1
            if r.get("address_changed"):
                f["_prev_addr"], f["주소"], f["_addr_src"] = f.get("주소", ""), r["footer_address"], "홈페이지"
                n_addr += 1
        elif r.get("homepage") and (r.get("searched") or k in reused):
            f["_hp_candidate"] = r["homepage"]
            n_cand += 1
    print(f"홈페이지: 새로 확보(검증됨) {n_home:,} / 후보(확인필요) {n_cand:,} · 주소: 홈페이지 하단 주소로 변경 {n_addr:,}")
    return ftc_map


def sales_strikes(sh, ws):
    """0. 영업 시트에서 취소선이 그어진 칸 → {행 번호(1부터): {열 번호(0부터)}} (칸 전체 또는 글자 일부라도)."""
    res = sh.fetch_sheet_metadata(params={
        "ranges": f"'{ws.title}'", "includeGridData": "true",
        "fields": "sheets(data(rowData(values(userEnteredFormat(textFormat(strikethrough)),textFormatRuns(format(strikethrough))))))"})
    out = {}
    for ri, row in enumerate(res["sheets"][0]["data"][0].get("rowData", []), 1):
        for ci, cell in enumerate(row.get("values", [])):
            if cell.get("userEnteredFormat", {}).get("textFormat", {}).get("strikethrough") or \
                    any(r.get("format", {}).get("strikethrough") for r in cell.get("textFormatRuns", [])):
                out.setdefault(ri, set()).add(ci)
    return out


def mark_strikes(sales, strikes):
    """영업 시트 행마다 취소선이 그어진 칸 이름 (r['_strike'])."""
    for r in sales:
        cells = strikes.get(r["_row"], set())
        r["_strike"] = {label for label, ci in r["_cols"].items() if ci is not None and ci in cells}
    return sales


def contacts_by_key(sales):
    """영업 시트 행의 담당자 칸 → 연결 key별 (번호·이름으로 연결된 행)."""
    out = {}
    for r in sales:
        rec = {k: r.get(k, "") for k in CONTACT_LABELS}
        if any(rec.values()):
            rec["_strike"] = r.get("_strike", set()) & set(CONTACT_LABELS)
            for k in r["_keys"]:
                out.setdefault(k, rec)
    return out


def tab_contacts(sh):
    """지금 0-1 탭에 적힌 담당자 칸 (마이프차 브랜드ID별). 탭이 없으면 빈 값."""
    import gspread
    try:
        values = sh.worksheet(MF_TAB).get_all_values()
    except gspread.WorksheetNotFound:
        return {}
    if not values or "마이프차 브랜드ID" not in values[0]:
        return {}
    h = {v: i for i, v in enumerate(values[0])}
    out = {}
    for row in values[1:]:
        rec = {k: row[h[k]].strip() for k in CONTACT_LABELS + [CONTACT_SRC] if k in h and h[k] < len(row)}
        if any(rec.get(k) for k in CONTACT_LABELS):
            out[row[h["마이프차 브랜드ID"]]] = rec
    return out


def found_contacts(path):
    """find_contacts.py 결과 → 마이프차 브랜드ID별 담당자 칸 (영업 시트 plan_contacts와 같은 정리 규칙)."""
    from sync_sheet import valid_name, valid_title, normalize_phone, empty
    df = pd.read_csv(path, dtype=str, encoding="utf-8-sig").fillna("")
    out = {}
    for r in df.to_dict("records"):
        mid = r.get("마이프차 브랜드ID", "").strip()
        if not mid:
            continue
        officer = re.sub(r"\s+", " ", r.get("자동화_책임자", "")).strip()   # 줄바꿈이 섞인 값도
        m = re.match(r"^(.*?)\s*(?:\((.*)\))?$", officer, re.S)
        name, title = (m.group(1).strip(), (m.group(2) or "").strip()) if officer and m else ("", "")
        if not valid_name(name):
            name, title = "", ""
        title = valid_title(title) or ""
        phone = next((x for x in (normalize_phone(p) for p in r.get("자동화_전화", "").split(";")) if x), "")
        pages = [u.strip() for u in r.get("자동화_이메일페이지", "").split(";") if u.strip().startswith("http")]
        rec = {"담당자": name, "직책": title, "부서": r.get("자동화_부서", "").strip(), "담당자연락처": phone,
               "이메일 확인 페이지": " | ".join(dict.fromkeys(pages[:2]))}
        rec = {k: v for k, v in rec.items() if not empty(v) and "@" not in v}   # 이메일 주소는 절대 적지 않음
        if rec:
            out[mid] = rec
    return out


# ---------------------------------------------------------------------------
# 탭 만들기
# ---------------------------------------------------------------------------

def mf_table(mf, ftc_map, sales, old, found):
    """0-1 탭: 마이프차 + (최신 공정위) 본사명·홈페이지·브랜드관리번호 + 담당자 칸."""
    rows = []
    for m in mf.to_dict("records"):
        f = ftc_map.get(m["공정위 연결키"], {})
        row = {k: m.get(k, "") for k in MF_COLS}
        row.update({"가맹본부(회사)": f.get("가맹본부(회사)", ""), "홈페이지": f.get("홈페이지", ""),
                    "브랜드관리번호": f.get("브랜드관리번호", "")})
        for k in CONTACT_LABELS:
            row[k] = ""
        srcs = []
        for label_src, rec in (("기존", old.get(m["마이프차 브랜드ID"], {})),
                               ("영업 시트", sales.get(m["공정위 연결키"], {}) if m["공정위 연결키"] else {}),
                               ("홈페이지 자동 탐색(확인 전)", found.get(m["마이프차 브랜드ID"], {}))):
            filled = False
            for k in CONTACT_LABELS:
                v = str(rec.get(k, "") or "").strip()
                if v and not row[k]:
                    if k == "이메일 확인 페이지" and row["담당자이메일"]:
                        continue   # 이메일을 이미 적었으면 확인 페이지는 필요 없음
                    row[k] = v
                    filled = True
            if filled:
                srcs.append((rec.get(CONTACT_SRC) or "") if label_src == "기존" else label_src)
        row[CONTACT_SRC] = " + ".join(dict.fromkeys(s for s in srcs if s))
        srec = sales.get(m["공정위 연결키"], {}) if m["공정위 연결키"] else {}
        row["_strike"] = ",".join(k for k in CONTACT_LABELS   # 영업 시트에서 취소선이 그어진 담당자 값이면 여기도
                                  if k in srec.get("_strike", ()) and row[k] and row[k] == srec.get(k))
        rows.append(row)
    return pd.DataFrame(rows, columns=MF_COLS).fillna("")


def merged_table(sales, mf, ftc_map, mf_tab):
    """0-2 탭: 영업 시트 행(기준=기존) + 영업 시트에 없는 마이프차 브랜드(기준=마이프차)."""
    import transform
    mf_by_key = {k: r for k, r in zip(mf["공정위 연결키"], mf.to_dict("records")) if k}
    contacts = {r["마이프차 브랜드ID"]: r for r in mf_tab.to_dict("records")}
    today = dt.date.today().isoformat()
    mf_by_id = {r["마이프차 브랜드ID"]: r for r in mf.to_dict("records")}
    rows, used, used_ids = [], set(), set()
    merged_table.sales_pairs = []   # (영업 시트 행, 0-2에 쓴 값) — 0. 탭 되쓰기용
    for r in sales:
        if not r["_match"]:
            continue   # 공정위(최근 5년)·마이프차 어디에도 없는 행은 실제 브랜드인지 확인할 수 없어 가져오지 않음
        keys = r["_keys"]
        m = mf_by_id.get(r["_mfid"]) or next((mf_by_key[k] for k in keys if k in mf_by_key), None)
        f = next((ftc_map[k] for k in keys if k in ftc_map), {})
        used.update(keys)
        if m and not r.get("_hq_only"):
            used_ids.add(m["마이프차 브랜드ID"])
        if r.get("_hq_only"):
            used.difference_update(keys)   # 본사 정보만 빌린 대표 브랜드는 '마이프차' 행에서 빼지 않음
        row = {c: r.get(c, "") for c in SALES_COLS}
        notes = []
        hq_only = r.get("_hq_only")
        if r["_match"] == "이름":
            notes.append(f"브랜드관리번호가 없어 이름('{r['_name']}')으로 연결")
            if not row["브랜드"]:   # 브랜드를 가맹본부 칸에 적은 행 → 브랜드 칸으로, 본부는 공정위 값 (아래에서 채움)
                row["브랜드"] = f.get("_브랜드") or (m or {}).get("브랜드", "") or r["_name"]
                if _n(row["가맹본부(회사)"]) == _n(r["_name"]):
                    row["가맹본부(회사)"] = ""
        elif r["_match"] == "본사":
            notes.append("본사명으로 연결" + (" (본사 브랜드가 여러 개라 본사 정보만)" if hq_only else ""))
        if hq_only:
            m = None
        if not row["브랜드"] and not hq_only and (f.get("_브랜드") or m):
            # 브랜드 칸이 비고 가맹본부 칸에 브랜드명이 적힌 행 → 브랜드 칸으로, 본부는 공정위 값
            brand = f.get("_브랜드") or m["브랜드"]
            if _n(row["가맹본부(회사)"]) in (_n(brand), _n(r.get("_name"))) or same_name(row["가맹본부(회사)"], brand):
                row["가맹본부(회사)"] = ""
            row["브랜드"] = brand
        filled = [c for c in (HQ_FIELDS if hq_only else FTC_FIELDS) if not row.get(c) and f.get(c)]
        for c in filled:   # 영업 시트 빈 칸만 최신 공정위 값으로
            row[c] = f[c]
        if row["브랜드"] != r["브랜드"]:
            filled.insert(0, "브랜드")
        from sync_sheet import blank as _blank, addr_key as _ak
        if f.get("_hp_verified") and f.get("홈페이지") and _blank(row.get("홈페이지")) and row.get("홈페이지") != f["홈페이지"]:
            row["홈페이지"], row["_hp_set"] = f["홈페이지"], True   # '홈페이지 미확보'였던 칸도
            notes.append("홈페이지 확보(하단 사업자번호 일치)")
        if f.get("_addr_src") and not hq_only and row.get("주소") and _ak(row["주소"]) != _ak(f["주소"]):
            row["변경이전주소"], row["주소"], row["_addr_changed"] = row["주소"], f["주소"], True
            row["주소(대분류)"] = transform.address_to_region(row["주소"]) or row.get("주소(대분류)", "")
            notes.append("주소를 홈페이지 하단 주소로 변경 (이전 주소는 변경이전주소)")
        if not row["주소(대분류)"] and row["주소"]:
            row["주소(대분류)"] = transform.address_to_region(row["주소"]) or ""
        if filled:
            notes.append(f"빈 칸을 공정위 {f.get('공정위 기준년도')}년 자료로 채움: {', '.join(filled)}")
        if m and row["브랜드"] and not same_name(row["브랜드"], m["브랜드"]):
            notes.append(f"마이프차 브랜드명 '{m['브랜드']}' (이름이 다름, 확인 필요)")
        merged_table.sales_pairs.append((r, row))
        rows.append({"기준": "공통" if m else "기존", **row, **{k: (m or {}).get(k, "") for k in MF_INFO},
                     CONTACT_SRC: "영업 시트" if any(r.get(k) for k in CONTACT_LABELS) else "",
                     "공정위 기준년도": f.get("공정위 기준년도", "") if f and (filled or r["_match"] != "본사") else "",
                     "비고": " / ".join(notes), "갱신일": today,
                     "_strike": ",".join(c for c in SALES_COLS if c in r.get("_strike", ()) and row.get(c) == r.get(c))})
    for m in mf.to_dict("records"):
        if m["마이프차 브랜드ID"] in used_ids or (m["공정위 연결키"] and m["공정위 연결키"] in used):
            continue   # 영업 시트에 이미 있는 브랜드
        f = ftc_map.get(m["공정위 연결키"], {})
        c = contacts.get(m["마이프차 브랜드ID"], {})
        note = ""
        if f and not same_name(m["브랜드"], f.get("_브랜드", "")):
            note = f"공정위 브랜드명 '{f['_브랜드']}' (번호는 같고 이름이 다름, 확인 필요)"
        rows.append({
            "기준": "마이프차", "브랜드": m["브랜드"], **{k: f.get(k, "") for k in FTC_FIELDS},
            "변경이전주소": f.get("_prev_addr", ""),
            # 업종은 한 칸으로: 공정위 업종(대분류 > 중분류), 공정위 자료가 없으면 마이프차 업종
            "업종": f.get("업종") or m.get("업종(마이프차)", ""),
            "주소(대분류)": transform.address_to_region(f.get("주소")) or "" if f.get("주소") else "",
            # 공정위 매장수가 없으면(공정위 자료 없음) 마이프차 값
            "매장수 (개)": f.get("매장수 (개)") or m.get("표시매장수(마이프차)", ""),
            "가맹점수": f.get("가맹점수") or m.get("가맹점수(마이프차)", ""),
            "직영점수": f.get("직영점수") or m.get("직영점수(마이프차)", ""),
            **{k: m.get(k, "") for k in MF_INFO},
            **{k: c.get(k, "") for k in CONTACT_LABELS + [CONTACT_SRC]},
            "공정위 기준년도": f.get("공정위 기준년도", ""), "갱신일": today,
            "비고": " / ".join(x for x in (note,
                                           "주소를 홈페이지 하단 주소로 변경 (공정위 주소는 변경이전주소)" if f.get("_addr_src") else "",
                                           "홈페이지 확보(하단 사업자번호 일치)" if f.get("_hp_new") else "") if x),
            "_strike": c.get("_strike", ""),
        })
    df = pd.DataFrame(rows, columns=MERGED_COLS).fillna("")
    for c in MF_INFO:   # 마이프차 정보가 없으면 '-'
        df[c] = df[c].map(lambda v: v if str(v).strip() else NO_VALUE)
    return df


def contact_targets(mf_tab, lo, hi):
    """담당자 칸이 모두 비었고 홈페이지가 있으며 표시매장수가 lo~hi인 브랜드 → find_contacts.py 입력."""
    from sync_sheet import blank
    n = pd.to_numeric(mf_tab["표시매장수(마이프차)"], errors="coerce")
    empty_c = mf_tab[CONTACT_LABELS].apply(lambda r: all(not str(x).strip() for x in r), axis=1)
    has_home = mf_tab["홈페이지"].map(lambda h: not blank(h))
    t = mf_tab[empty_c & has_home & n.between(lo, hi)]
    return t[["홈페이지", "가맹본부(회사)", "브랜드", "마이프차 브랜드ID"]]


def write_tab(sh, title, df, index):
    """탭을 통째로 새 내용으로 (없으면 만듦). index = 탭 위치(0부터). 첫 행 머리글 고정·굵게."""
    import gspread
    strike = df["_strike"] if "_strike" in df.columns else None
    df = df.drop(columns=["_strike"], errors="ignore")
    rows, cols = len(df) + 1, len(df.columns)
    try:
        ws = sh.worksheet(title)
        ws.clear()
        ws.resize(rows=max(rows, 2), cols=cols)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=title, rows=max(rows, 2), cols=cols)
    values = [list(df.columns)] + df.astype(str).values.tolist()
    for i in range(0, len(values), 5000):
        ws.update(values[i:i + 5000], f"A{i + 1}", value_input_option="RAW")
        print(f"    {title}: {min(i + 5000, len(values)) - 1:,}/{len(df):,}행", flush=True)
    sh.batch_update({"requests": [
        {"updateSheetProperties": {"properties": {"sheetId": ws.id, "index": index, "gridProperties": {"frozenRowCount": 1}},
                                   "fields": "index,gridProperties.frozenRowCount"}},
        {"repeatCell": {"range": {"sheetId": ws.id, "startRowIndex": 0, "endRowIndex": 1},
                        "cell": {"userEnteredFormat": {"textFormat": {"bold": True},
                                                       "backgroundColor": {"red": 0.87, "green": 0.91, "blue": 1}}},
                        "fields": "userEnteredFormat(textFormat,backgroundColor)"}},
    ]})
    # 취소선: 먼저 전부 지우고(지난번 위치가 남지 않게) 영업 시트에서 그어진 칸만 다시 긋는다
    col_of = {c: i for i, c in enumerate(df.columns)}
    reqs = [{"repeatCell": {"range": {"sheetId": ws.id, "startRowIndex": 1, "endRowIndex": rows},
                            "cell": {"userEnteredFormat": {"textFormat": {"strikethrough": False}}},
                            "fields": "userEnteredFormat.textFormat.strikethrough"}}]
    if strike is not None:
        for i, labels in enumerate(strike.tolist()):
            for lab in filter(None, str(labels).split(",")):
                if lab in col_of:
                    reqs.append({"repeatCell": {
                        "range": {"sheetId": ws.id, "startRowIndex": i + 1, "endRowIndex": i + 2,
                                  "startColumnIndex": col_of[lab], "endColumnIndex": col_of[lab] + 1},
                        "cell": {"userEnteredFormat": {"textFormat": {"strikethrough": True}}},
                        "fields": "userEnteredFormat.textFormat.strikethrough"}})
    sh.batch_update({"requests": reqs})
    if len(reqs) > 1:
        print(f"    {title}: 취소선 {len(reqs) - 1:,}칸 (영업 시트와 같게)", flush=True)


def main():
    from dotenv import load_dotenv
    load_dotenv()
    ap = argparse.ArgumentParser(description="0-1 마이프차 탭 + 0-2 공정위+마이프차 탭")
    ap.add_argument("--url", default=getattr(config, "GSHEET_SALES_URL", ""), help="영업 구글 시트 URL (gid = 영업 시트 0. 탭)")
    ap.add_argument("--leads", help="공정위 수집 결과 csv (기본: output/latest.csv 또는 가장 최근 leads_*.csv)")
    ap.add_argument("--mf", help="마이프차 수집 결과 csv (기본: output/myfranchise_latest.csv)")
    ap.add_argument("--no-sheet", action="store_true", help="구글 시트를 열지 않음 (담당자 정보 없이 미리보기)")
    ap.add_argument("--contacts", help="find_contacts.py 결과 csv (마이프차 대상으로 돌린 것, 예: output/mf_summary.csv)")
    ap.add_argument("--export-contact-targets", metavar="CSV", help="담당자 탐색 대상(담당자 칸이 빈 브랜드)을 CSV로 내보내고 끝냄")
    ap.add_argument("--stores", default=f"{STORE_RANGE[0]}-{STORE_RANGE[1]}",
                    help="담당자 탐색 대상 표시매장수 범위 (기본: 제한 없음. 예: 20-100)")
    ap.add_argument("--prev-years", type=int, default=3, help="공정위 자료를 거슬러 찾을 이전 연도 수 (기본 3)")
    ap.add_argument("--no-newer", action="store_true", help="올해+1년(진행 중인 연도) 공정위 자료는 보지 않음")
    ap.add_argument("--apply", action="store_true", help="구글 시트에 두 탭을 실제로 씀")
    ap.add_argument("--homepage-check", action="store_true",
                    help="홈페이지 없는 브랜드는 네이버로 찾고, 홈페이지 하단 사업자번호로 검증 + 하단 주소로 주소 확인 (homepage_check.py)")
    ap.add_argument("--homepage-workers", type=int, default=16, help="홈페이지 확인 동시 방문 수")
    ap.add_argument("--fill-sales", action="store_true",
                    help="0-2에서 채운 공정위 값을 0. 영업 시트의 빈 칸에도 씀 (--apply 와 함께, 쓰기 전 백업 탭)")
    ap.add_argument("--prune-sales", action="store_true",
                    help="0. 영업 시트에서 공정위(최근 5년)·마이프차 어디에도 없고 영업 진행 전(영업단계 빈칸·리드확보)인 행을 삭제 "
                         "(--apply 와 함께, 쓰기 전 백업 탭). 컨택·협의 등 진행 중인 행은 남김")
    args = ap.parse_args()

    ftc, fp = load_ftc(args.leads)
    mf, mp = load_mf(args.mf)
    print(f"마이프차 브랜드 {len(mf):,}개 ({mp}) / 공정위 수집 결과 {len(ftc):,}개 ({fp})")
    print("공정위 자료 (최신 연도부터)")
    years = ftc_years(ftc, args.prev_years, newer=not args.no_newer)
    ftc_names, mf_names, hq_names = name_index(years, mf)
    ftc_map_all = ftc_latest({k for _, m in years for k in m}, years)

    sh = ws = contacts = None
    old, sales = {}, []
    if not args.no_sheet:
        from sync_sheet import open_gsheet
        sh, ws = open_gsheet(args.url)
        if ws.title in (MF_TAB, MERGED_TAB):
            raise SystemExit(f"--url의 gid가 '{ws.title}' 탭입니다. 영업 시트(0. 탭)를 연 상태의 URL을 넣어 주세요.")
        values = ws.get_all_values()
        sales = resolve_sales(sales_rows(values), ftc_names, mf_names, hq_names, ftc_map_all)
        sales = mark_strikes(sales, sales_strikes(sh, ws))
        print(f"영업 시트 취소선 칸 {sum(len(r['_strike']) for r in sales):,}개 (0-1·0-2에도 같게 표시)")
        contacts = contacts_by_key(sales)
        old = tab_contacts(sh)
        print(f"영업 시트 '{ws.title}'에서 담당자 정보가 있는 브랜드 {len(contacts):,}개 / 0-1 탭 기존 담당자 {len(old):,}개")
    keys = (set(mf["공정위 연결키"]) | {k for r in sales for k in r["_keys"]}) - {""}
    ftc_map = {k: ftc_map_all[k] for k in keys if k in ftc_map_all}
    if args.homepage_check:
        from export_integrated import previous_homepages
        ftc_map = apply_homepage_check(ftc_map, sales, args.homepage_workers, known=previous_homepages(args.url))
    print(f"마이프차 브랜드 중 공정위 자료와 연결 {sum(1 for k in mf['공정위 연결키'] if k in ftc_map):,}/{len(mf):,}개")
    found = found_contacts(args.contacts) if args.contacts else {}
    if args.contacts:
        print(f"홈페이지 탐색 결과에서 담당자 정보를 찾은 브랜드 {len(found):,}개 ({args.contacts})")
    mf_tab = mf_table(mf, ftc_map, contacts or {}, old, found)
    filled = mf_tab[CONTACT_LABELS].apply(lambda r: any(str(x).strip() for x in r), axis=1).sum()
    print(f"담당자 칸이 하나라도 있는 브랜드 {filled:,}/{len(mf_tab):,}개")

    if args.export_contact_targets:
        lo, hi = (int(x) for x in args.stores.split("-"))
        t = contact_targets(mf_tab, lo, hi)
        t.to_csv(args.export_contact_targets, index=False, encoding="utf-8-sig")
        print(f"담당자 탐색 대상 {len(t):,}개 (담당자 칸 비었고 홈페이지 있고 표시매장수 {lo}~{hi}) → {args.export_contact_targets}")
        return

    merged = merged_table(sales, mf, ftc_map, mf_tab)
    changes = sales_sheet_changes(sales, merged_table.sales_pairs) if sales else []
    # 삭제 대상: 공정위·마이프차에 없고 영업이 진행 중이지 않은 행 (영업단계가 비었거나 '리드확보')
    prune = [r for r in sales if not r["_match"] and r.get("_stage", "") in ("", "리드확보")]
    keep_active = sum(1 for r in sales if not r["_match"]) - len(prune)
    if sales:
        from collections import Counter
        by = Counter(c for *_, c in changes)
        print(f"0. 영업 시트에 채울 빈 칸 {len(changes):,}개 ({len({x[0] for x in changes}):,}행): "
              + ", ".join(f"{k} {v}" for k, v in by.most_common()))
        print(f"0. 영업 시트에서 공정위·마이프차 어디에도 없는 행 중 영업 진행 전 {len(prune):,}개"
              + (" → --prune-sales 로 삭제" if not args.prune_sales else " → 삭제 예정")
              + (f" (영업 진행 중 {keep_active:,}개는 남김)" if keep_active else ""))
    base = merged[merged["기준"].isin(["공통", "기존"])]
    new = merged[merged["기준"] == "마이프차"]
    years = new["공정위 기준년도"].replace("", "없음").value_counts().sort_index(ascending=False)
    cnt = merged["기준"].value_counts()
    print(f"0-2 탭: 공통 {cnt.get('공통', 0):,} / 기존 {cnt.get('기존', 0):,} / 마이프차 {cnt.get('마이프차', 0):,} = {len(merged):,}행")
    print("  마이프차 행 공정위 기준년도: " + " / ".join(f"{k} {v:,}" for k, v in years.items())
          + f" · 이름 확인 필요 {merged['비고'].str.contains('확인 필요').sum():,}개")

    os.makedirs(config.OUTPUT_DIR, exist_ok=True)
    prev = os.path.join(config.OUTPUT_DIR, "통합_미리보기.xlsx")
    with pd.ExcelWriter(prev) as w:
        mf_tab.drop(columns=["_strike"]).to_excel(w, sheet_name="0-1 마이프차", index=False)
        merged.drop(columns=["_strike"]).to_excel(w, sheet_name="0-2 공정위+마이프차", index=False)
    print(f"미리보기 → {prev}")

    if not args.apply:
        print("시트는 바꾸지 않았습니다. 확인 후 --apply 로 반영하세요.")
        return
    if sh is None:
        raise SystemExit("--apply 는 --no-sheet 와 같이 쓸 수 없습니다.")
    print(f"구글 시트에 쓰는 중: '{MF_TAB}', '{MERGED_TAB}' (영업 시트 0. 탭은 그대로)")
    write_tab(sh, MF_TAB, mf_tab, ws.index + 1)   # 영업 시트(0.) 바로 오른쪽에 0-1, 0-2 순서로
    write_tab(sh, MERGED_TAB, merged, ws.index + 2)
    if args.fill_sales or args.prune_sales:
        update_sales_sheet(sh, ws, changes if args.fill_sales else [], prune if args.prune_sales else [])
    print("완료")


def update_sales_sheet(sh, ws, changes, prune):
    """0. 영업 시트: 빈 칸 채우기 + 확인 안 되는 행 삭제. 바꾸기 전에 탭 전체를 숨김 백업."""
    from gspread.utils import rowcol_to_a1
    if not changes and not prune:
        print("0. 영업 시트: 바꿀 것 없음")
        return
    stamp = dt.datetime.now().strftime("%m%d_%H%M")
    prefix = f"{ws.title[:45]}_마이프차반영전_"
    bk = sh.duplicate_sheet(ws.id, new_sheet_name=f"{prefix}{stamp}")
    sh.batch_update({"requests": [{"updateSheetProperties": {"properties": {"sheetId": bk.id, "hidden": True}, "fields": "hidden"}}]})
    print(f"  0. 영업 시트 백업 탭(숨김): {bk.title}")
    from sync_sheet import keep_latest_backup
    keep_latest_backup(sh, prefix, bk.id)   # 이 도구가 만든 백업 탭은 가장 최근 1개만 남긴다
    if changes:
        data = [{"range": rowcol_to_a1(r, c), "values": [[v]]} for r, c, v, _ in changes]
        for i in range(0, len(data), 5000):
            ws.batch_update(data[i:i + 5000], value_input_option="RAW")
        print(f"  0. 영업 시트 빈 칸 {len(changes):,}개 채움")
    if prune:   # 아래 행부터 지워야 위 행 번호가 안 바뀜 (채우기 다음에 지움)
        sh.batch_update({"requests": [{"deleteDimension": {"range": {"sheetId": ws.id, "dimension": "ROWS",
                                                                     "startIndex": r["_row"] - 1, "endIndex": r["_row"]}}}
                                      for r in sorted(prune, key=lambda x: -x["_row"])]})
        # 지운 뒤 '번호' 칸을 1부터 다시 매김 (가맹본부·브랜드 등 내용이 있는 줄만)
        cur = ws.get_all_values()
        ni = prune[0]["_cols"].get("번호") if prune and "번호" in prune[0]["_cols"] else None
        if ni is None:
            hdr = {re.sub(r"\s+", "", x): i for row in cur[:4] for i, x in enumerate(row) if x.strip()}
            ni = hdr.get("번호")
        if ni is not None:
            nums, k = [], 0
            for n, row in enumerate(cur[4:], 5):
                if any(x.strip() for x in row[2:6]):
                    k += 1
                    nums.append({"range": rowcol_to_a1(n, ni + 1), "values": [[k]]})
            ws.batch_update(nums, value_input_option="USER_ENTERED")
            print(f"  0. 영업 시트 번호 다시 매김: 1 ~ {k:,}")
        print(f"  0. 영업 시트에서 {len(prune):,}행 삭제: " + ", ".join(r["가맹본부(회사)"] or r["브랜드"] for r in prune[:15])
              + (" …" if len(prune) > 15 else ""))


if __name__ == "__main__":
    main()

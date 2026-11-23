"""
기존 영업 시트(구글 시트에서 내려받은 .xlsx) ↔ 자동 수집 결과(.csv) 비교 검증.

  python verify.py 영업시트.xlsx                       # 가장 최근 output/leads_*.csv와 비교
  python verify.py 영업시트.xlsx output/leads_XXXX.csv  # 특정 결과 파일과 비교

결과: output/verify_날짜_시간.xlsx
  - 요약: 컬럼별 일치/근접/불일치/한쪽만 있음 개수
  - 비교: 영업 시트 행마다 [시트값 | 수집값 | 판정]  (초록=일치, 노랑=근접·확인, 빨강=불일치, 보라=변경됨)
  - 미매칭: 비교 대상을 확정하지 못한 영업 시트 행과 사유
"""

import datetime as dt
import glob
import os
import re
import sys

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

import transform as T
from existing_sheet import read_sales_sheet

COLS = ["가맹본부(회사)", "브랜드", "홈페이지", "주소", "주소(대분류)", "업종",
        "매장수 (개)", "직영점수", "가맹점수"]

OK, NEAR, BAD, ONLY_SHEET, ONLY_NEW, EMPTY = "일치", "근접", "불일치", "시트에만", "수집에만", "-"
CHANGED = "변경됨"  # 시트 값이 공정위의 '이전 가맹본부'/'이전 브랜드'와 같음 → 오류가 아니라 사명 변경·본부 이관·브랜드명 변경
CONFIRMED, REVIEW, UNMATCHED = "확정", "확인필요", "미매칭"
NOT_FOUND = "못 찾음"


def changed_since(col, sheet_val, row):
    """시트 값이 작년 이름(이전 가맹본부/이전 브랜드)과 같으면 True."""
    if row is None or empty(sheet_val):
        return False
    if col == "가맹본부(회사)" and not empty(row.get("이전 가맹본부")):
        old = re.sub(r"\s*\([\d-]+\)$", "", str(row["이전 가맹본부"]))  # 끝의 (사업자번호) 제거
        a, b = T.norm_brand(sheet_val), T.norm_brand(old)
        return bool(a and b and (a == b or a in b or b in a))
    if col == "브랜드" and not empty(row.get("이전 브랜드")):
        return T.norm_brand(sheet_val) == T.norm_brand(row["이전 브랜드"])
    return False

SIDO = {
    "서울": "서울특별시", "부산": "부산광역시", "대구": "대구광역시", "인천": "인천광역시",
    "광주": "광주광역시", "대전": "대전광역시", "울산": "울산광역시", "세종": "세종특별자치시",
    "경기": "경기도", "강원": "강원도", "충북": "충청북도", "충남": "충청남도",
    "전북": "전라북도", "전남": "전라남도", "경북": "경상북도", "경남": "경상남도", "제주": "제주도",
}
REGION_ALIAS = {"충북": "충청", "충남": "충청", "천안": "충청", "전북": "전라", "전남": "전라",
                "경북": "경상", "경남": "경상", "김해": "경상", "창원": "경상"}


def empty(v):
    return v is None or (isinstance(v, float) and v != v) or str(v).strip() in ("", "-", "nan")


def addr_tokens(a):
    """주소 → [시도, 시군구, 도로명/동] (표기 차이 정규화)"""
    s = re.sub(r"\(.*?\)", " ", str(a))
    toks = s.split()
    if not toks:
        return []
    head = toks[0]
    for short, full in SIDO.items():
        if head.startswith(short):
            head = full.replace("강원도", "강원").replace("제주도", "제주").replace("전라북도", "전북")
            head = head[:2]  # 시도는 앞 두 글자로 비교 (서울시/서울특별시, 강원도/강원특별자치도)
            break
    return [head] + toks[1:3]


def judge(col, a, b):
    """a=시트값, b=수집값 → 판정"""
    if empty(a) and empty(b):
        return EMPTY
    if empty(a):
        return ONLY_NEW
    if empty(b):
        return ONLY_SHEET
    if col in ("매장수 (개)", "직영점수", "가맹점수"):
        x, y = T._num(a), T._num(b)
        if x is None or y is None:
            return BAD
        if x == y:
            return OK
        return NEAR if abs(x - y) <= max(3, 0.1 * max(x, y)) else BAD
    if col == "홈페이지":
        return OK if T.domain_of(str(a)) == T.domain_of(str(b)) else BAD
    if col == "가맹본부(회사)":
        x, y = T.norm_company(a), T.norm_company(b)
        return OK if x == y else (NEAR if x and y and (x in y or y in x) else BAD)
    if col == "브랜드":
        return OK if T.norm_brand(a) == T.norm_brand(b) else NEAR
    if col == "주소":
        x, y = addr_tokens(a), addr_tokens(b)
        if x[:3] == y[:3]:
            return OK
        return NEAR if x[:2] == y[:2] else BAD  # 같은 시·구면 근접
    if col == "주소(대분류)":
        x = REGION_ALIAS.get(str(a).strip(), str(a).strip())
        return OK if x == str(b).strip() else BAD
    if col == "업종":  # 분류 체계가 달라 포함 여부로만 판단
        x, y = re.sub(r"\s", "", str(a)), re.sub(r"\s", "", str(b))
        return OK if x in y or any(p and p in x for p in y.split(">")) else NEAR
    return OK if str(a).strip() == str(b).strip() else BAD


def company_names(row):
    """공정위 행의 본부 이름들: 올해 이름 + 작년 이름('이전 가맹본부', 끝의 (사업자번호) 제거)"""
    names = [row.get("가맹본부(회사)")]
    prev = row.get("이전 가맹본부")
    if not empty(prev):
        names.append(re.sub(r"\s*\([\d-]+\)$", "", str(prev)))
    return [n for n in names if not empty(n)]


def company_match(sheet_company, row):
    """시트 본부명이 공정위 행의 본부와 같은 회사인가 → (같음 여부, 작년 이름으로 맞았는지)
    - (주)·띄어쓰기·괄호 표기 차이는 무시: 케이비엠 = 케이비엠(KBM)
    - 한쪽이 다른 쪽을 포함하면 같은 회사로 봄: 프레시크레딧강남본점 ⊃ 프레시크레딧
    - 작년 이름과 같으면 사명 변경·본부 이관 → 비교는 하고 판정은 '변경됨'"""
    x = T.norm_brand(sheet_company)
    if not x:
        return False, False
    for i, name in enumerate(company_names(row)):
        y = T.norm_brand(name)
        if y and (x == y or (min(len(x), len(y)) >= 3 and (x in y or y in x))):
            return True, i > 0
    return False, False


def build_index(df):
    by_brand, by_hq = {}, {}
    for _, r in df.iterrows():
        for k in {T.norm_brand(r["브랜드"]), T.norm_brand(r["브랜드"], drop_paren=False)}:
            if k:
                by_brand.setdefault(k, []).append(r)
        for name in company_names(r):   # 작년 본부 이름으로도 찾을 수 있게
            if (k := T.norm_company(name)):
                ids = {id(x) for x in by_hq.get(k, [])}
                if id(r) not in ids:
                    by_hq.setdefault(k, []).append(r)
    return by_brand, by_hq


def find(sheet_row, brand, by_brand, by_hq):
    company = sheet_row.get("가맹본부(회사)")
    hq = "" if empty(company) else T.norm_company(company)
    if not empty(brand):
        keys = {T.norm_brand(brand), T.norm_brand(brand, drop_paren=False)}
        candidates = {id(row): row for key in keys for row in by_brand.get(key, ())}
        rows = list(candidates.values())
        if not rows:
            return None, NOT_FOUND
        if not hq:
            if len(rows) == 1:
                return rows[0], "브랜드명"
            return None, f"{REVIEW}: 동명 브랜드"

        hits = [(row, company_match(company, row)[1]) for row in rows if company_match(company, row)[0]]
        if len(hits) == 1:
            row, by_prev = hits[0]
            return row, "브랜드+본부명" + ("(작년 이름)" if by_prev else "")
        if not hits:
            return None, f"{REVIEW}: 본부 불일치"
        return None, f"{REVIEW}: 같은 본부에 동명 후보 여러 개"

    rows = by_hq.get(hq, [])
    if len(rows) == 1:
        return rows[0], "본부명"
    if rows:
        return None, f"{REVIEW}: 본부에 여러 브랜드"
    return None, NOT_FOUND


def main():
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    xlsx = sys.argv[1]
    csv = sys.argv[2] if len(sys.argv) > 2 else max(glob.glob("output/leads_*.csv"), key=os.path.getmtime)
    print(f"영업 시트: {xlsx}\n수집 결과: {csv}")

    sheet = read_sales_sheet(xlsx)
    new = pd.read_csv(csv, dtype=str)
    by_brand, by_hq = build_index(new)

    match_cols = ["시트 행", "시트 본부", "시트 브랜드", "매칭", "매칭 상태"]
    comparison_cols = match_cols + [f"{c} | {kind}" for c in COLS for kind in ("시트", "수집", "판정")]
    rows = []
    for s in sheet:
        brands = T.split_brands(s.get("브랜드")) or [None]
        for b in brands:
            m, how = find(s, b, by_brand, by_hq)
            status = CONFIRMED
            if m is None:
                status = UNMATCHED if how == NOT_FOUND else REVIEW
            rec = {"시트 행": s["_row"], "시트 본부": s.get("가맹본부(회사)"), "시트 브랜드": b,
                   "매칭": how, "매칭 상태": status}
            for c in COLS:
                a = b if c == "브랜드" else s.get(c)
                v = None if m is None else m.get(c)
                rec[f"{c} | 시트"] = None if empty(a) else a
                rec[f"{c} | 수집"] = None if empty(v) else v
                j = "-" if m is None else judge(c, a, v)
                if j in (NEAR, BAD) and changed_since(c, a, m):
                    j = CHANGED
                rec[f"{c} | 판정"] = j
            rows.append(rec)

    cmp_df = pd.DataFrame(rows, columns=comparison_cols)
    matched = cmp_df[cmp_df["매칭 상태"] == CONFIRMED]
    missing = cmp_df.loc[cmp_df["매칭 상태"] != CONFIRMED, match_cols]
    status_counts = cmp_df["매칭 상태"].value_counts()
    match_summary = " / ".join(
        f"{status} {status_counts.get(status, 0)}건" for status in (CONFIRMED, REVIEW, UNMATCHED)
    )
    summ = []
    for c in COLS:
        vc = matched[f"{c} | 판정"].value_counts()
        both = vc.get(OK, 0) + vc.get(NEAR, 0) + vc.get(BAD, 0) + vc.get(CHANGED, 0)
        summ.append({"컬럼": c, OK: vc.get(OK, 0), NEAR: vc.get(NEAR, 0), BAD: vc.get(BAD, 0), CHANGED: vc.get(CHANGED, 0),
                     ONLY_SHEET: vc.get(ONLY_SHEET, 0), ONLY_NEW: vc.get(ONLY_NEW, 0),
                     "일치율(둘 다 있을 때)": f"{vc.get(OK, 0) / both:.0%}" if both else "-",
                     "일치+변경됨": f"{(vc.get(OK, 0) + vc.get(CHANGED, 0)) / both:.0%}" if both else "-",
                     "일치+근접+변경됨": f"{(vc.get(OK, 0) + vc.get(NEAR, 0) + vc.get(CHANGED, 0)) / both:.0%}" if both else "-"})
    summ_df = pd.DataFrame(summ)

    head = pd.DataFrame([
        {"컬럼": f"영업 시트 비교 대상 {len(cmp_df)}건 (브랜드 여러 개인 행은 나눠서)"},
        {"컬럼": match_summary},
        {"컬럼": "변경됨 = 시트 값이 공정위의 작년 이름(이전 가맹본부·이전 브랜드)과 같음 → 시트를 새 이름으로 업데이트하면 됨"},
        {"컬럼": "판정 기준: 매장수 ±10% 이내=근접 / 홈페이지는 도메인 비교 / 주소는 시도·시군구·도로명 비교(시·구만 같으면 근접)"},
        {"컬럼": "업종은 분류 체계가 달라 포함 관계만 보고, 다르면 '근접'(확인용)으로 표시"},
        {"컬럼": ""},
    ])

    os.makedirs("output", exist_ok=True)
    out = os.path.join("output", f"verify_{dt.datetime.now():%Y%m%d_%H%M}.xlsx")
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        head.to_excel(w, sheet_name="요약", index=False, header=False)
        summ_df.to_excel(w, sheet_name="요약", index=False, startrow=len(head))
        cmp_df.to_excel(w, sheet_name="비교", index=False)
        missing.to_excel(w, sheet_name="미매칭", index=False)

        fills = {OK: "C6EFCE", NEAR: "FFEB9C", BAD: "FFC7CE", ONLY_SHEET: "F2F2F2", ONLY_NEW: "DDEBF7",
                 CHANGED: "E4DFEC"}
        ws = w.sheets["비교"]
        hdr = [c.value for c in ws[1]]
        for ci, name in enumerate(hdr, 1):
            ws.column_dimensions[get_column_letter(ci)].width = 10 if "판정" in name else 22
            ws.cell(1, ci).font = Font(bold=True)
            ws.cell(1, ci).alignment = Alignment(wrap_text=True)
            if "판정" in name:
                for r in range(2, ws.max_row + 1):
                    c = ws.cell(r, ci)
                    if c.value in fills:
                        fill = PatternFill("solid", fgColor=fills[c.value])
                        for k in (ci - 2, ci - 1, ci):  # 시트값·수집값·판정 셀을 같이 칠함
                            ws.cell(r, k).fill = fill
        ws.freeze_panes = "E2"
        w.sheets["요약"].column_dimensions["A"].width = 18

    print("\n" + summ_df.to_string(index=False))
    print(f"\n{match_summary}  →  {out}")


if __name__ == "__main__":
    main()

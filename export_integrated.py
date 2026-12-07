"""Merge the prepared FTC and MyFranchise CSVs into 통합.csv."""
import argparse
import datetime as dt
import json
import os
import re
import unicodedata
from pathlib import Path

import pandas as pd

import config


def clean(value):
    value = unicodedata.normalize("NFKC", str(value or "")).lower()
    value = re.sub(r"\(\s*주\s*\)|주식회사|㈜", "", value)
    return re.sub(r"[^0-9a-z가-힣]", "", value)


def biz(value):
    return re.sub(r"\D", "", str(value or ""))


def brand_key(value):
    value = str(value or "").strip()
    # collect_myfranchise.ftc_key emits e.g. 2024-1496; this is already canonical.
    match = re.fullmatch(r"(\d{4})-(\d+)", value)
    if match:
        return f"{match.group(1)}-{int(match.group(2))}"
    digits = re.sub(r"\D", "", value)
    return f"{digits[:4]}-{int(digits[4:])}" if len(digits) in (8, 11) else ""


def read_csv(path):
    if not os.path.exists(path):
        raise SystemExit(f"입력 파일이 없습니다: {path}")
    return pd.read_csv(path, dtype=str, encoding="utf-8-sig").fillna("")


def first(row, names):
    for name in names:
        value = str(row.get(name, "") or "").strip()
        if value:
            return value
    return ""


def company_brand_key(row):
    business_no = biz(first(row, ["사업자번호", "사업자등록번호", "brno"]))
    brand_name = clean(first(row, ["브랜드명", "브랜드", "brandNm", "name"]))
    return ("fallback", business_no, brand_name) if business_no and brand_name else None


def ftc_row_key(row, unique):
    brand_id = brand_key(first(row, ["브랜드관리번호", "brandMnno"]))
    business_no = biz(first(row, ["사업자번호", "사업자등록번호", "brno"]))
    if brand_id and business_no:
        return ("brand-business", brand_id, business_no)
    fallback = company_brand_key(row)
    return fallback or ("ftc-row", unique)


def my_brand_key(row, unique):
    # The colleague's BrandDB already provides the normalized FTC connection key.
    connection_key = brand_key(first(row, ["공정위 연결키"]))
    if connection_key:
        return ("brand", connection_key)
    fallback = company_brand_key(row)
    if fallback:
        return fallback
    internal_id = first(row, ["브랜드ID", "마이프차 브랜드ID", "id"])
    return ("myfranchise-id", internal_id) if internal_id else ("my-row", unique)


def deduplicate_ftc(df):
    groups = {}
    for i, row in enumerate(df.to_dict("records")):
        groups.setdefault(ftc_row_key(row, i), []).append(row)
    records = []
    for group in groups.values():
        merged = {}
        for col in df.columns:
            values = list(dict.fromkeys(str(r.get(col, "") or "").strip() for r in group if str(r.get(col, "") or "").strip()))
            if values:
                merged[col] = " / ".join(values) if col in ("사업자상태", "비고") else values[0]
        if len(group) > 1:
            identity_fields = ("브랜드명", "가맹본부관리번호", "사업자등록번호", "가맹본부상호명")
            identity_conflict = any(
                len({str(r.get(col, "") or "").strip() for r in group if str(r.get(col, "") or "").strip()}) > 1
                for col in identity_fields
            )
            if identity_conflict:
                note = str(merged.get("비고", "")).strip()
                if "본부 확인필요" not in note:
                    merged["비고"] = f"{note} / 본부 확인필요".strip(" /")
        records.append(merged)
    return pd.DataFrame(records).fillna("")


def deduplicate_myfranchise(df):
    groups = {}
    for i, row in enumerate(df.to_dict("records")):
        groups.setdefault(my_brand_key(row, i), []).append(row)
    return pd.DataFrame([
        {col: next((str(row.get(col, "") or "").strip() for row in group
                    if str(row.get(col, "") or "").strip()), "") for col in df.columns}
        for group in groups.values()
    ]).fillna("")


def read_myfranchise(path):
    if not os.path.exists(path):
        raise SystemExit(f"마이프차 입력 파일이 없습니다: {path}")
    if Path(path).suffix.lower() in (".xlsx", ".xlsm"):
        return pd.read_excel(path, sheet_name="브랜드DB", dtype=str, engine="openpyxl").fillna("")
    return pd.read_csv(path, dtype=str, encoding="utf-8-sig").fillna("")


def canonicalize_myfranchise_columns(df):
    if "탐색 상태" in df.columns:
        # 통합 탭에서는 마이프차의 '중단·종료 미표시'를 알아보기 쉽게 '진행중'으로 쓴다.
        df["탐색 상태"] = df["탐색 상태"].replace({"중단·종료 미표시": "진행중"})
    aliases = {
        "가맹점수(개)": "가맹점수",
        "직영점수(개)": "직영점수",
        "본사명": "가맹본부상호명",
    }
    for old, canonical in aliases.items():
        if old not in df.columns:
            continue
        if canonical not in df.columns:
            df = df.rename(columns={old: canonical})
        else:
            old_values = df[old].astype(str).str.strip()
            current = df[canonical].astype(str).str.strip()
            conflicts = (old_values != "") & (current != "") & (old_values != current)
            if conflicts.any():
                df.loc[conflicts, f"{canonical}(마이프차)"] = old_values[conflicts]
            df[canonical] = current.where(current != "", old_values)
            df = df.drop(columns=[old])
    return df


KEY_COLUMNS = ["공정위", "마이프차"]
# 마이프차 API 응답을 그대로 담은 칸. 업종·원천세부업종·창업비용 칸에 이미 풀어 둔 값이라 통합에서는 뺀다.
RAW_MF_COLUMNS = ["업종 분류 원본", "창업비용 원본"]
# '비고'는 본부가 2곳인 브랜드를 정리한 메모라서 이름으로 뜻이 보이게 바꾼다.
RENAMED = {"비고": "비고(본부 정리)"}
# (기준 칸, 그 바로 뒤에 붙일 칸들): 관련 있는 칸을 나란히 둔다.
PLACE_AFTER = [
    ("사업자등록번호", ["사업자상태"]),
    ("가맹본부상호명", ["가맹본부상호명(마이프차)", "이전 가맹본부", "비고(본부 정리)"]),
    ("브랜드명", ["브랜드명(마이프차)"]),
    ("가맹점수", ["가맹점수(마이프차)"]),
    ("홈페이지주소", ["홈페이지(후보·확인필요)"]),
    ("직영점수", ["직영점수(마이프차)"]),
]


def arrange_columns(cols):
    cols = list(cols)
    for anchor, names in PLACE_AFTER:
        if anchor not in cols:
            continue
        moving = [c for c in names if c in cols]
        cols = [c for c in cols if c not in moving]
        at = cols.index(anchor) + 1
        cols[at:at] = moving
    return cols


HOMEPAGE_VERIFIED = "검증됨(사업자번호 일치)"
HOMEPAGE_CANDIDATE = "후보(확인필요)"


def load_homepage_cache(path):
    """homepage_check.py 결과 {브랜드 연결키: {homepage, status, checked}}. 파일이 없으면 빈 dict."""
    if not path or not os.path.exists(path):
        return {}
    with open(path, encoding="utf-8") as file:
        return json.load(file)


def homepage_targets(result):
    """홈페이지를 찾아볼 줄: 공정위 홈페이지가 없는 공정위 줄 + 공정위에 없는 마이프차 '진행중' 줄."""
    items = []
    for _, row in result.iterrows():
        if str(row.get("홈페이지주소", "") or "").strip():
            continue
        if row.get("공정위") == "있음":
            key, brno = brand_key(row.get("브랜드관리번호")), row.get("사업자등록번호", "")
        elif row.get("마이프차") == "진행중":
            key, brno = f"mf:{row.get('브랜드ID', '')}", ""
        else:
            continue
        if key and key != "mf:":
            items.append({"key": key, "brand": row.get("브랜드명", ""), "hq": row.get("가맹본부상호명", ""),
                          "brno": brno, "homepage": "", "address": row.get("소재지주소", "")})
    return list({item["key"]: item for item in items}.values())


def previous_homepages(url):
    """지난번 통합 탭에 이미 적힌 홈페이지 {키: {homepage, status}} (읽기만 함). 탭이 없으면 빈 dict.
    홈페이지주소 = 공정위 등록이거나 사업자번호까지 검증된 값, 홈페이지(후보·확인필요) = 후보."""
    if not url:
        return {}
    from dotenv import load_dotenv
    load_dotenv()
    from sync_sheet import open_gsheet
    import gspread
    sh, _ = open_gsheet(url)
    try:
        values = sh.worksheet("통합").get_all_values()
    except gspread.WorksheetNotFound:
        return {}
    if not values:
        return {}
    header, found = values[0], {}
    col = {name: header.index(name) for name in
           ("공정위", "브랜드관리번호", "브랜드ID", "홈페이지주소", "홈페이지(후보·확인필요)") if name in header}
    get = lambda row, name: row[col[name]].strip() if name in col and col[name] < len(row) else ""
    for row in values[1:]:
        key = brand_key(get(row, "브랜드관리번호")) if get(row, "공정위") == "있음" else f"mf:{get(row, '브랜드ID')}"
        if not key or key == "mf:":
            continue
        if get(row, "홈페이지주소"):
            found[key] = {"homepage": get(row, "홈페이지주소"), "status": HOMEPAGE_VERIFIED}
        elif get(row, "홈페이지(후보·확인필요)"):
            found[key] = {"homepage": get(row, "홈페이지(후보·확인필요)"), "status": HOMEPAGE_CANDIDATE}
    return found


def check_homepages(result, url=None):
    """홈페이지가 없는 줄만 네이버로 찾는다. 지난번 통합 탭이나 확인 결과 파일에 이미 홈페이지(검증·후보)가
    있는 브랜드는 다시 찾지 않는다. 결과 {키: {homepage, status}}를 돌려준다. 네이버 검색 API 키가 필요하다."""
    import homepage_check
    known = previous_homepages(url)
    known.update({k: v for k, v in load_homepage_cache(homepage_check.CACHE).items() if v.get("homepage")})
    items = [item for item in homepage_targets(result) if item["key"] not in known]
    print(f"홈페이지: 이미 아는 브랜드 {len(known):,}개는 그대로 쓰고, 못 찾은 {len(items):,}개만 네이버로 찾음", flush=True)
    if items:
        homepage_check.run(items, workers=16)
    return {**load_homepage_cache(homepage_check.CACHE), **known}


def add_homepages(result, cache):
    """홈페이지 보강: 공정위 줄 전부 + 공정위에 없더라도 마이프차 '진행중' 줄.
    (공정위에 없고 마이프차에서도 중단·종료인 줄은 찾지 않는다.)
    마이프차만 있는 줄은 사업자번호가 없어 검증할 수 없으므로 후보로만 둔다.
    - 공정위 홈페이지가 있으면 그대로
    - 없고, 홈페이지 확인 결과가 '검증됨'이면 홈페이지주소에 채움
    - '후보'면 홈페이지(후보·확인필요) 칸에만 둠"""
    groups = result.attrs.get("column_groups", {})
    attrs = dict(result.attrs)
    status, candidate = [], []
    homepage = result.get("홈페이지주소", pd.Series([""] * len(result), index=result.index)).astype(str).copy()
    for i, row in result.iterrows():
        in_ftc = row.get("공정위") == "있음"
        active_mf = row.get("마이프차") == "진행중"
        key = brand_key(row.get("브랜드관리번호")) if in_ftc else f"mf:{row.get('브랜드ID', '')}"
        found = cache.get(key) if in_ftc or active_mf else None
        if not in_ftc and not active_mf:
            status.append("")
            candidate.append("")
        elif homepage[i].strip():
            status.append("공정위 등록")
            candidate.append("")
        elif in_ftc and found and found.get("status") == HOMEPAGE_VERIFIED and found.get("homepage"):
            homepage[i] = found["homepage"]
            status.append(HOMEPAGE_VERIFIED)
            candidate.append("")
        elif found and found.get("status") in (HOMEPAGE_VERIFIED, HOMEPAGE_CANDIDATE) and found.get("homepage"):
            status.append(HOMEPAGE_CANDIDATE)
            candidate.append(found["homepage"])
        else:
            status.append(found.get("status", "") if found else "")
            candidate.append("")
    # 어디서 온 값인지는 칸으로 두지 않고 실행 요약에만 출력한다 (후보는 이미 칸 이름에 표시됨).
    result = result.assign(**{"홈페이지주소": homepage, "홈페이지(후보·확인필요)": candidate})
    result = result[arrange_columns(result.columns)]
    attrs["column_groups"] = {**groups, "ftc": [*groups.get("ftc", []), "홈페이지(후보·확인필요)"]}
    attrs["homepage_summary"] = pd.Series(status).replace("", "(없음)").value_counts().to_dict()
    result.attrs.update(attrs)
    return result


def build(ftc, mf):
    ftc = ftc.fillna("").astype(str)
    mf = mf.fillna("").astype(str)
    # 본사DB에 추가된 이력값은 브랜드 행의 날짜보다 우선하고, 별도 중복 열은 만들지 않는다.
    for col in ("본사명", "최초수집일", "최종확인일"):
        hq_col = f"{col}(본사DB)"
        if hq_col in mf.columns:
            if col not in mf.columns:
                mf[col] = mf[hq_col]
            else:
                mf[col] = mf[hq_col].where(mf[hq_col].astype(str).str.strip() != "", mf[col])
            mf = mf.drop(columns=[hq_col])
    if "비고(본사DB)" in mf.columns:
        hq_note = mf.pop("비고(본사DB)").astype(str).str.strip()
        if "비고" not in mf.columns:
            mf["비고"] = hq_note
        else:
            mf["비고"] = [" / ".join(dict.fromkeys(x for x in (str(a).strip(), str(b).strip()) if x))
                           for a, b in zip(mf["비고"], hq_note)]
    # Canonicalize synonymous BrandDB columns before merging.
    mf = canonicalize_myfranchise_columns(mf)
    mf = mf.drop(columns=[c for c in RAW_MF_COLUMNS if c in mf.columns])
    if "브랜드명" not in ftc.columns and "brandNm" in ftc.columns:
        ftc = ftc.rename(columns={"brandNm": "브랜드명"})
    mf_brand = next((c for c in ("브랜드명", "브랜드", "name") if c in mf.columns), None)
    if mf_brand and mf_brand != "브랜드명":
        mf = mf.rename(columns={mf_brand: "브랜드명"})
    input_ftc_count = len(ftc)
    ftc = deduplicate_ftc(ftc)
    mf = deduplicate_myfranchise(mf)
    ftc_records, mf_records = ftc.to_dict("records"), mf.to_dict("records")

    mf_index = {}
    for i, row in enumerate(mf_records):
        connection_key = brand_key(first(row, ["공정위 연결키"]))
        key = ("brand", connection_key) if connection_key else company_brand_key(row)
        if key:
            mf_index.setdefault(key, []).append(i)
    matched_mf, pairs = set(), []
    for i, frow in enumerate(ftc_records):
        brand_id = brand_key(first(frow, ["브랜드관리번호", "brandMnno"]))
        key = ("brand", brand_id) if brand_id else None
        candidates = mf_index.get(key, []) if key else []
        if not candidates:
            fallback = company_brand_key(frow)
            candidates = mf_index.get(fallback, []) if fallback else []
        mi = candidates[0] if candidates else None
        if mi is not None:
            matched_mf.add(mi)
        pairs.append((frow, mf_records[mi] if mi is not None else None))
    pairs.extend((None, row) for i, row in enumerate(mf_records) if i not in matched_mf)

    rows = []
    for frow, mrow in pairs:
        row = dict(frow or {})
        if mrow:
            for col, mv in mrow.items():
                fv = str(row.get(col, "") or "").strip()
                mv = str(mv or "").strip()
                if not fv:
                    row[col] = mv
                elif mv and clean(fv) != clean(mv):
                    row[f"{col}(마이프차)"] = mv
        # 맨 앞 두 칸: 공정위 정보공개서에 있는지, 마이프차에서 어떤 상태인지
        state = str(row.pop("탐색 상태", "") or "").strip() if mrow else ""
        row["공정위"] = "있음" if frow else "없음"
        row["마이프차"] = (state or "있음") if mrow else "없음"
        rows.append(row)
    ftc_cols = [c for c in ftc.columns if c != "탐색 상태"]
    mf_cols = [c for c in mf.columns if c not in ftc_cols and c != "탐색 상태"]
    seen = set(KEY_COLUMNS) | set(ftc_cols) | set(mf_cols)
    extra = [c for row in rows for c in row if c not in seen and not seen.add(c)]
    rename = lambda names: [RENAMED.get(c, c) for c in names]
    groups = {"key": KEY_COLUMNS, "ftc": rename(ftc_cols), "mf": rename(mf_cols + extra)}
    result = pd.DataFrame(rows, columns=[*KEY_COLUMNS, *ftc_cols, *mf_cols, *extra]).fillna("")
    result = result.rename(columns=RENAMED)
    result = result[arrange_columns(result.columns)]
    result.attrs["column_groups"] = groups
    result.attrs["ftc_input_rows"] = input_ftc_count
    result.attrs["ftc_rows_retained"] = len(ftc)
    return result


def upload_sheet(df, url):
    from dotenv import load_dotenv
    load_dotenv()
    from sync_sheet import open_gsheet
    import gspread
    sh, _ = open_gsheet(url)
    title = "통합"
    try:
        ws = sh.worksheet(title)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=title, rows=max(2, len(df) + 1), cols=max(1, len(df.columns)))
    # 통합 탭은 이 도구만 쓰는 탭이라 매번 이번 결과의 칸 순서 그대로 다시 쓴다.
    cols = list(df.columns)
    ws.resize(rows=max(2, len(df) + 1), cols=max(1, len(cols)))
    ws.clear()
    values = [cols]
    for row in df.to_dict("records"):
        values.append([str(row.get(c, "") or "") for c in cols])
    for start in range(0, len(values), 5000):
        ws.update(values[start:start + 5000], f"A{start + 1}", value_input_option="RAW")
    closed = strike_rows(df)
    sh.batch_update({"requests": [*sheet_layout_requests(sh, ws.id, cols, df.attrs.get("column_groups")),
                                  *strike_requests(ws.id, len(df), len(cols), closed)]})
    print(f"폐업자 {len(closed):,}줄 가운데줄 표시")
    print(f"구글 시트 '{title}' 탭에 {len(df):,}행 기록 완료")


def strike_rows(df):
    """가운데줄을 그을 데이터 줄 번호(0부터): 국세청 사업자상태가 폐업자인 줄"""
    if "사업자상태" not in df.columns:
        return []
    return [i for i, v in enumerate(df["사업자상태"].astype(str).str.strip()) if v == "폐업자"]


def strike_requests(sheet_id, n_rows, width, rows):
    """데이터 줄 전체의 가운데줄을 먼저 지우고, 폐업자 줄(이어진 줄은 묶어서)에만 긋는다."""
    def strike(start, end, on):
        return {"repeatCell": {
            "range": {"sheetId": sheet_id, "startRowIndex": start, "endRowIndex": end,
                      "startColumnIndex": 0, "endColumnIndex": width},
            "cell": {"userEnteredFormat": {"textFormat": {"strikethrough": on}}},
            "fields": "userEnteredFormat.textFormat.strikethrough",
        }}
    requests = [strike(1, n_rows + 1, False)] if n_rows else []
    runs = []
    for i in rows:
        if runs and runs[-1][1] == i:
            runs[-1][1] = i + 1
        else:
            runs.append([i, i + 1])
    # 시트에서는 머리글 다음 줄이 데이터 0번 줄이라 +1
    return requests + [strike(start + 1, end + 1, True) for start, end in runs]


# 머리글 색: 맨 앞 두 칸은 진한 회색, 공정위 칸은 중간 회색, 마이프차 칸은 옅은 회색
HEADER_COLORS = {
    "key": {"red": 0.72, "green": 0.72, "blue": 0.72},
    "ftc": {"red": 0.85, "green": 0.85, "blue": 0.85},
    "mf": {"red": 0.95, "green": 0.95, "blue": 0.95},
}


def header_color_runs(cols, groups):
    """칸 순서대로 같은 색이 이어지는 구간 [(시작, 끝, 색)]"""
    group_of = {c: g for g, names in (groups or {}).items() for c in names}
    runs = []
    for i, col in enumerate(cols):
        color = HEADER_COLORS[group_of.get(col, "ftc")]
        if runs and runs[-1][2] == color and runs[-1][1] == i:
            runs[-1] = (runs[-1][0], i + 1, color)
        else:
            runs.append((i, i + 1, color))
    return runs


def sheet_layout_requests(sh, sheet_id, cols, groups=None):
    """머리글 고정·색 칠하기, 그리고 '0-2. 공정위+마이프차' 탭 바로 오른쪽으로 옮기기."""
    properties = {"sheetId": sheet_id, "gridProperties": {"frozenRowCount": 1}}
    fields = "gridProperties.frozenRowCount"
    merged_tab = getattr(config, "GSHEET_MERGED_TAB", "0-2. 공정위+마이프차")
    anchor = next((ws for ws in sh.worksheets() if ws.title == merged_tab), None)
    if anchor is not None:
        # 인덱스는 옮기기 전 기준이라, 앞에서 오든 뒤에서 오든 +1이면 바로 오른쪽에 놓인다.
        properties["index"] = anchor.index + 1
        fields += ",index"
    return [
        {"updateSheetProperties": {"properties": properties, "fields": fields}},
        *({"repeatCell": {
            "range": {"sheetId": sheet_id, "startRowIndex": 0, "endRowIndex": 1,
                      "startColumnIndex": start, "endColumnIndex": end},
            "cell": {"userEnteredFormat": {"backgroundColor": color, "textFormat": {"bold": True}}},
            "fields": "userEnteredFormat(backgroundColor,textFormat.bold)",
        }} for start, end, color in header_color_runs(cols, groups)),
    ]


def main():
    ap = argparse.ArgumentParser(description="ftc.csv와 마이프차 BrandDB 탭을 통합")
    ap.add_argument("--ftc", default=os.path.join(config.OUTPUT_DIR, "ftc.csv"), help="공정위 입력 CSV")
    ap.add_argument("--myfranchise", default=os.path.join(config.OUTPUT_DIR, "마이프차_전체갱신.xlsx"),
                    help="마이프차 입력 XLSX/CSV (XLSX는 브랜드DB 탭 사용)")
    ap.add_argument("--homepage-cache", default=os.path.join(config.OUTPUT_DIR, "homepage_check.json"),
                    help="homepage_check.py 결과 (검증된 홈페이지는 채우고 후보는 옆 칸에 둠)")
    ap.add_argument("--check-homepages", action="store_true",
                    help="홈페이지가 없는 공정위 줄·마이프차 진행중 줄을 네이버로 찾아 검증한 뒤 채움 (NAVER 키 필요)")
    ap.add_argument("--apply", action="store_true", help="구글 시트의 '통합' 탭만 갱신")
    ap.add_argument("--url", default=config.GSHEET_SALES_URL, help="통합 탭이 있는 스프레드시트 URL")
    args = ap.parse_args()
    os.makedirs(config.OUTPUT_DIR, exist_ok=True)
    ftc, mf_path = read_csv(args.ftc), args.myfranchise
    mf = read_myfranchise(mf_path)
    result = build(ftc, mf)
    if args.check_homepages:
        homepages = check_homepages(result, args.url)
    else:
        homepages = load_homepage_cache(args.homepage_cache)
    if homepages:
        result = add_homepages(result, homepages)
        print(f"홈페이지 결과: {result.attrs.get('homepage_summary', {})}")
    if result.attrs.get("ftc_rows_retained") != len(ftc):
        raise SystemExit(f"공정위 행 보존 오류: 입력 {len(ftc):,}행, 통합 {result.attrs.get('ftc_rows_retained', 0):,}행")
    stamp = dt.datetime.now()
    out = Path(config.OUTPUT_DIR)
    result.to_csv(out / "통합.csv", index=False, encoding="utf-8-sig")
    monthly = out / f"{stamp:%y}년 {stamp.month}월"
    monthly.mkdir(parents=True, exist_ok=True)
    result.to_excel(monthly / "통합.xlsx", index=False)
    print(f"공정위 입력 {len(ftc):,}행 → 통합에 {result.attrs['ftc_rows_retained']:,}행 보존; "
          f"마이프차 BrandDB {len(mf):,}행 ({mf_path}) → 전체 통합 {len(result):,}행")
    print(f"CSV: {out / '통합.csv'} / 월별 엑셀: {monthly / '통합.xlsx'}")
    if args.apply:
        upload_sheet(result, args.url)


if __name__ == "__main__":
    main()

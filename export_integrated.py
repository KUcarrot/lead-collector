"""Merge the prepared FTC and MyFranchise CSVs into 통합.csv."""
import argparse
import datetime as dt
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
        row["출처"] = "공정위만" if frow and not mrow else "마이프차만" if mrow and not frow else "공정위+마이프차"
        rows.append(row)
    result = pd.DataFrame(rows).fillna("")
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
        old = ws.get_all_values()
        old_cols = old[0] if old else []
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=title, rows=max(2, len(df) + 1), cols=max(1, len(df.columns)))
        old_cols = []
    cols = list(dict.fromkeys([*(c for c in old_cols if c), *df.columns]))
    ws.resize(rows=max(2, len(df) + 1), cols=max(1, len(cols)))
    ws.clear()
    values = [cols]
    for row in df.to_dict("records"):
        values.append([str(row.get(c, "") or "") for c in cols])
    for start in range(0, len(values), 5000):
        ws.update(values[start:start + 5000], f"A{start + 1}", value_input_option="RAW")
    sh.batch_update({"requests": sheet_layout_requests(sh, ws.id, len(cols))})
    print(f"구글 시트 '{title}' 탭에 {len(df):,}행 기록 완료")


HEADER_GRAY = {"red": 0.85, "green": 0.85, "blue": 0.85}


def sheet_layout_requests(sh, sheet_id, width):
    """머리글 고정·회색 칠하기, 그리고 '0-2. 공정위+마이프차' 탭 바로 오른쪽으로 옮기기."""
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
        {"repeatCell": {
            "range": {"sheetId": sheet_id, "startRowIndex": 0, "endRowIndex": 1,
                      "startColumnIndex": 0, "endColumnIndex": width},
            "cell": {"userEnteredFormat": {"backgroundColor": HEADER_GRAY, "textFormat": {"bold": True}}},
            "fields": "userEnteredFormat(backgroundColor,textFormat.bold)",
        }},
    ]


def main():
    ap = argparse.ArgumentParser(description="ftc.csv와 마이프차 BrandDB 탭을 통합")
    ap.add_argument("--ftc", default=os.path.join(config.OUTPUT_DIR, "ftc.csv"), help="공정위 입력 CSV")
    ap.add_argument("--myfranchise", default=os.path.join(config.OUTPUT_DIR, "마이프차_전체갱신.xlsx"),
                    help="마이프차 입력 XLSX/CSV (XLSX는 브랜드DB 탭 사용)")
    ap.add_argument("--apply", action="store_true", help="구글 시트의 '통합' 탭만 갱신")
    ap.add_argument("--url", default=config.GSHEET_SALES_URL, help="통합 탭이 있는 스프레드시트 URL")
    args = ap.parse_args()
    os.makedirs(config.OUTPUT_DIR, exist_ok=True)
    ftc, mf_path = read_csv(args.ftc), args.myfranchise
    mf = read_myfranchise(mf_path)
    result = build(ftc, mf)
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

"""기존 영업 시트(.xlsx) 읽기. 머리글이 여러 줄로 병합돼 있어 이름으로 열을 찾는다."""

import openpyxl

# 우리가 쓰는 컬럼명 → 영업 시트 머리글에서 찾을 텍스트 (줄바꿈·공백 무시)
WANTED = {
    "가맹본부(회사)": ["가맹본부(회사)"],
    "브랜드": ["브랜드"],
    "홈페이지": ["홈페이지"],
    "주소": ["주소"],
    "주소(대분류)": ["주소(대분류)"],
    "업종": ["업종"],
    "매장수 (개)": ["매장수(개)"],
    "직영점수": ["직영점수"],
    "가맹점수": ["가맹점수"],
}


def _clean(v):
    return "".join(str(v).split()) if v is not None else ""


def read_sales_sheet(path, sheet_name=None, header_rows=(2, 3, 4)):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb[sheet_name] if sheet_name else wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    first_data = max(header_rows)  # 0-based index = 마지막 머리글 다음 행

    col_of = {}
    for ours, labels in WANTED.items():
        targets = {_clean(x) for x in labels}
        for hr in header_rows:
            for ci, v in enumerate(rows[hr - 1]):
                if _clean(v) in targets and ours not in col_of:
                    col_of[ours] = ci
    missing = [k for k in WANTED if k not in col_of]
    if missing:
        print(f"[경고] 영업 시트에서 열을 못 찾음: {missing}")

    out = []
    for i, r in enumerate(rows[first_data:], start=first_data + 1):
        rec = {k: r[ci] if ci < len(r) else None for k, ci in col_of.items()}
        if not (rec.get("가맹본부(회사)") or rec.get("브랜드")):
            continue
        rec["_row"] = i  # 엑셀 행 번호 (나중에 사람이 찾아보기 쉽게)
        out.append(rec)
    return out

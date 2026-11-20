"""
영업 시트 ↔ 공정위 수집 결과 동기화

  - 공정위에 없는 브랜드인데 시트에 있으면 → '공정위 확인'에 표시 (--strike 를 주면 행에 취소선)
  - 브랜드 칸은 공정위 공식 브랜드명으로 통일, 가맹본부(회사)가 공정위와 다르면 업데이트 → 옛 값은 '이전 브랜드'·'이전 가맹본부'에
  - 시트 오른쪽 끝에 컬럼 5개를 만들어 채운다: 공정위 확인 / 사업자번호 / 브랜드관리번호 / 이전 가맹본부 / 이전 브랜드
  - 같은 브랜드가 2행 이상이면 → 그 행들의 가맹본부·브랜드 칸만 빨간 배경 (행은 그대로, 본부는 보지 않음)

안전장치
  - 기본은 '미리보기'만 (시트를 바꾸지 않음) → output/sync_preview_*.xlsx 에 바뀔 내용 목록
  - --apply 를 붙여야 실제로 쓴다. 쓰기 전에 탭을 통째로 복사해 백업한다.
  - 취소선은 이 도구가 그은 것만 관리한다 (사람이 그은 취소선은 건드리지 않음)

사용법
  python sync_sheet.py --xlsx 영업시트.xlsx          # 로컬 엑셀로 시험: 미리보기 + 적용된 사본(output/sync_test_*.xlsx)
  python sync_sheet.py                              # 구글 시트 미리보기 (config.GSHEET_SALES_URL)
  python sync_sheet.py --apply                      # 백업 후 구글 시트에 반영
  --leads output/leads_XXXX.csv                     # 비교할 수집 결과 (기본: 가장 최근 것)
"""

import argparse
import copy
import datetime as dt
import glob
import os
import re

import pandas as pd

import config
import transform as T

NEW_COLS = ["공정위 확인", "사업자번호", "브랜드관리번호", "이전 가맹본부", "이전 브랜드"]
HEADER_ROWS = (2, 3, 4)          # 시트 머리글이 있는 행 (1부터)
NAME_ROW = 3                     # 새 컬럼 이름을 적을 머리글 행 ('가맹본부(회사)'·'브랜드'와 같은 행, 3~4행 병합)
GROUP_ROW = 2                    # 새 컬럼 묶음 이름을 적을 행
GROUP_LABEL = "공정위 자동 확인"
WANT = {"가맹본부(회사)": "가맹본부(회사)", "브랜드": "브랜드"}

ST_OK, ST_UPD, ST_NONE, ST_CHECK = "일치", "업데이트", "공정위 없음", "확인필요"
DUP_COLOR = "EA9999"             # 중복 행의 가맹본부·브랜드 칸 배경 (연한 빨강)
MEMO = re.compile(r"^\(|컨택|예정|담당자|영업팀|소개|대기|미정")


def clean(v):
    return "".join(str(v).split()) if v is not None else ""


def empty(v):
    return v is None or (isinstance(v, float) and v != v) or str(v).strip() in ("", "nan", "-", "–", "x", "X")


# ---------------------------------------------------------------------------
# 수집 결과 색인 (현재 이름 + 작년 이름)
# ---------------------------------------------------------------------------

def strip_brno(s):
    return re.sub(r"\s*\([\d-]+\)$", "", str(s or ""))


def build_index(leads):
    by_brand, by_hq = {}, {}
    for r in leads.to_dict("records"):
        names = {r["브랜드"]} | ({r["이전 브랜드"]} if not empty(r.get("이전 브랜드")) else set())
        names |= {x.strip() for n in list(names) for x in str(n).split("/") if "/" in str(n) and x.strip()}  # 던킨/던킨도너츠
        for n in names:
            for k in {T.norm_brand(n), T.norm_brand(n, drop_paren=False)}:
                if k:
                    by_brand.setdefault(k, []).append(r)
        hqs = {r["가맹본부(회사)"]} | ({strip_brno(r["이전 가맹본부"])} if not empty(r.get("이전 가맹본부")) else set())
        for h in hqs:
            k = T.norm_brand(h)
            if k:
                by_hq.setdefault(k, []).append(r)
    return by_brand, by_hq


def _variants(name):
    """'비비큐(BBQ)' → {'비비큐', 'bbq', '비비큐bbq'} : 괄호 밖·괄호 안·전체"""
    n = str(name or "")
    out = {T.norm_brand(n), T.norm_brand(n, drop_paren=False)}
    out |= {T.norm_brand(x) for x in re.findall(r"\(([^)]*)\)", n)}
    out |= {T.norm_brand(x) for x in n.split("/")} if "/" in n else set()  # 던킨/던킨도너츠
    return {x for x in out if x}


def same_brand(a, b):
    """표기만 다른 같은 브랜드면 True. 예) BBQ = 비비큐(BBQ), 달콤.엔(Dal.Komm.N) = 달콤.엔"""
    return bool(_variants(a) & _variants(b))


def _edit_distance(a, b):
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb)))
        prev = cur
    return prev[-1]


def looks_like_typo(a, b):
    """한 글자만 다르면 공정위 등록 오타로 의심. 예) (주)위너더블유 ↔ (주)워너더블유"""
    x, y = T.norm_brand(a), T.norm_brand(b)
    return bool(x and y and x != y and _edit_distance(x, y) <= 1)


def same_hq(a, b):
    x, y = T.norm_brand(a), T.norm_brand(b)
    return bool(x and y and x == y)


def find_brand(brand, hq, by_brand):
    """→ (공정위 행 or None, 상태) 상태: 'ok' | 'ambiguous' | 'none'"""
    alias = {T.norm_brand(k): v for k, v in getattr(config, "BRAND_ALIASES", {}).items()}
    brand = alias.get(T.norm_brand(brand), brand)  # 시트 표기 → 공정위 표기 (config.BRAND_ALIASES)
    rows = by_brand.get(T.norm_brand(brand)) or by_brand.get(T.norm_brand(brand, drop_paren=False)) or []
    uniq = {r["브랜드관리번호"]: r for r in rows}.values()
    rows = list(uniq)
    if not rows:
        return None, "none"
    if len(rows) == 1:
        return rows[0], "ok"
    if hq:  # 같은 이름 브랜드가 여러 개 → 본부명(현재·이전)으로 구분
        hit = [r for r in rows if same_hq(hq, r["가맹본부(회사)"]) or same_hq(hq, strip_brno(r.get("이전 가맹본부")))]
        if len(hit) == 1:
            return hit[0], "ok"
    return None, "ambiguous"


# ---------------------------------------------------------------------------
# 행별 판단 → 할 일 목록
# ---------------------------------------------------------------------------

def plan(values, leads, strike_no_brand=False, prev_names=frozenset(), strike=False):
    """
    values: 시트 전체 값 (2차원 리스트, 1행 = values[0])
    반환: (actions, report, layout)
      actions: [("set", 행, 열, 값) | ("strike", 행, True/False) | ("header", 행, 열, 값)]  (행·열은 1부터)
    """
    col = {}
    for hr in HEADER_ROWS:
        for ci, v in enumerate(values[hr - 1] if hr - 1 < len(values) else []):
            for ours, label in WANT.items():
                if clean(v) == clean(label) and ours not in col:
                    col[ours] = ci + 1
            if clean(v) in [clean(n) for n in NEW_COLS]:
                col.setdefault("NEW:" + next(n for n in NEW_COLS if clean(n) == clean(v)), ci + 1)
    missing = [k for k in WANT if k not in col]
    if missing:
        raise SystemExit(f"시트 머리글에서 열을 못 찾음: {missing}")

    actions, report = [], []
    # 새 컬럼 위치: 이미 있으면 그 자리, 없으면 마지막으로 쓰인 열 다음
    last_used = max((ci + 1 for row in values for ci, v in enumerate(row) if not empty(v)), default=0)
    if not all(("NEW:" + n) in col for n in NEW_COLS):
        start = last_used + 1
        for i, n in enumerate(NEW_COLS):
            col["NEW:" + n] = start + i
            actions.append(("header", NAME_ROW, start + i, n))
        actions.append(("header", GROUP_ROW, start, GROUP_LABEL))
    c_brand, c_hq = col["브랜드"], col["가맹본부(회사)"]
    c = {n: col["NEW:" + n] for n in NEW_COLS}

    by_brand, by_hq = build_index(leads)
    strike_on = strike
    dup_groups = {}              # 브랜드(관리번호 또는 이름) → 그 브랜드가 적힌 행들
    get = lambda row, ci: row[ci - 1] if ci - 1 < len(row) else ""

    for ri in range(max(HEADER_ROWS) + 1, len(values) + 1):
        row = values[ri - 1]
        brand_cell, hq_cell = str(get(row, c_brand) or "").strip(), str(get(row, c_hq) or "").strip()
        brand_cell, hq_cell = ("" if empty(brand_cell) else brand_cell), ("" if empty(hq_cell) else hq_cell)
        if not brand_cell and not hq_cell:
            continue
        prev_status = str(get(row, c["공정위 확인"]) or "")
        brands = T.split_brands(brand_cell)
        out = {n: None for n in NEW_COLS}
        changes, strike = [], None
        row_keys = set()             # 중복 판정 키: 공정위에서 찾으면 브랜드관리번호, 못 찾으면 이름

        if not brands or MEMO.search(brand_cell):
            # 브랜드 미기재 / 메모 → 본부명으로만 확인, 취소선은 긋지 않음 (옵션 제외)
            hits = by_hq.get(T.norm_brand(hq_cell), []) if hq_cell else []
            if MEMO.search(brand_cell or "") and brands:
                out["공정위 확인"] = f"{ST_CHECK}(메모로 보임)"
            elif hits:
                out["공정위 확인"] = f"{ST_CHECK}(브랜드 미기재·본부는 공정위에 있음)"
                brnos = {h["사업자번호"] for h in hits if not empty(h["사업자번호"])}
                out["사업자번호"] = ", ".join(sorted(brnos)) or None
            else:
                out["공정위 확인"] = f"{ST_NONE}(브랜드 미기재)"
                strike = True if strike_no_brand else None
        else:
            found, none, ambiguous = [], [], []
            for b in brands:
                r, st = find_brand(b, hq_cell, by_brand)
                (found if st == "ok" else none if st == "none" else ambiguous).append((b, r))
                row_keys.add(f"ID:{r['브랜드관리번호']}" if st == "ok" else f"NM:{T.norm_brand(b)}")
            if not found and not ambiguous:
                if any(T.norm_brand(b) in prev_names for b in brands):  # 올해 정보공개서만 빠진 경우 (파리바게뜨 등)
                    out["공정위 확인"] = f"{ST_CHECK}(올해 정보공개서 없음·작년엔 있음)"
                    strike = False if prev_status.startswith(ST_NONE) else None
                else:
                    out["공정위 확인"] = ST_NONE
                    strike = True if strike_on else None
            elif ambiguous and not found:
                out["공정위 확인"] = f"{ST_CHECK}(같은 이름 브랜드 여러 개)"
            else:
                ftc = [r for _, r in found]
                hold = None
                # 브랜드: 공정위 공식명으로 통일 (한 칸에 여러 개면 하나씩, 공정위에 없는 건 그대로)
                official = {b: r["브랜드"] for b, r in found}
                new_cell = ", ".join(dict.fromkeys(official.get(b, b) for b in brands))  # 던킨/던킨도너츠가 두 번 안 들어가게
                if re.sub(r"\s", "", new_cell) != re.sub(r"\s", "", brand_cell):
                    changes.append(("set", ri, c_brand, new_cell))
                    out["이전 브랜드"] = brand_cell
                # 가맹본부: 찾은 브랜드들의 본부가 하나로 같을 때만
                hqs = {r["가맹본부(회사)"] for r in ftc}
                if len(hqs) == 1:
                    new_h = next(iter(hqs))
                    if not hq_cell:
                        changes.append(("set", ri, c_hq, new_h))
                    elif looks_like_typo(hq_cell, new_h):
                        hold = f"{ST_CHECK}(본부명 한 글자 차이·공정위 표기: {new_h})"
                    elif not same_hq(hq_cell, new_h):
                        changes.append(("set", ri, c_hq, new_h))
                        ftc_prev = ftc[0].get("이전 가맹본부")
                        # 시트의 옛 이름이 공정위 작년 이름과 같으면 사업자번호까지 붙여 기록
                        out["이전 가맹본부"] = ftc_prev if (not empty(ftc_prev) and
                                                       same_hq(hq_cell, strip_brno(ftc_prev))) else hq_cell
                out["사업자번호"] = ", ".join(dict.fromkeys(r["사업자번호"] for r in ftc if not empty(r["사업자번호"]))) or None
                out["브랜드관리번호"] = ", ".join(dict.fromkeys(r["브랜드관리번호"] for r in ftc)) or None
                st = ST_UPD if changes else (hold or ST_OK)
                if none:
                    st += f" (공정위 없음: {', '.join(b for b, _ in none)})"
                if ambiguous:
                    st += f" (확인필요: {', '.join(b for b, _ in ambiguous)})"
                out["공정위 확인"] = st
                strike = False if prev_status.startswith(ST_NONE) else None  # 이 도구가 그은 줄만 푼다

        for n in NEW_COLS:
            v = out[n]
            if n.startswith("이전") and v is None:
                continue  # 이전 값은 지우지 않는다 (다음 실행 때 사라지지 않게)
            if str(get(row, c[n]) or "") != str(v or ""):
                changes.append(("set", ri, c[n], v))
        if strike is not None:
            changes.append(("strike", ri, strike))
        actions += changes
        final_b = next((a[3] for a in changes if a[0] == "set" and a[2] == c_brand), brand_cell)
        final_h = next((a[3] for a in changes if a[0] == "set" and a[2] == c_hq), hq_cell)
        # 브랜드가 같으면 중복 (본부는 보지 않음). 같은 브랜드관리번호면 표기가 달라도 같은 브랜드
        # 예) 베스킨라빈스31 = 배스킨라빈스, 던킨도너츠 = 던킨/던킨도너츠
        for key in row_keys:
            if key != "NM:" and ri not in dup_groups.get(key, []):
                dup_groups.setdefault(key, []).append(ri)
        report.append({"행": ri, "시트 가맹본부": hq_cell, "시트 브랜드": brand_cell, "결과": out["공정위 확인"],
                       "브랜드 →": next((a[3] for a in changes if a[0] == "set" and a[2] == c_brand), None),
                       "가맹본부 →": next((a[3] for a in changes if a[0] == "set" and a[2] == c_hq), None),
                       "취소선": {True: "긋기", False: "풀기"}.get(strike), "이전 가맹본부": out["이전 가맹본부"],
                       "이전 브랜드": out["이전 브랜드"]})
    # 같은 브랜드가 2행 이상이면 그 행들의 가맹본부·브랜드 칸에 빨간 배경 (행은 그대로 둔다)
    dup_of = {}
    for rows_ in dup_groups.values():
        if len(rows_) > 1:
            for r in rows_:
                dup_of.setdefault(r, set()).update(x for x in rows_ if x != r)
    for r in sorted(dup_of):
        dup_of[r] = sorted(dup_of[r])
        actions += [("fill", r, c_hq, DUP_COLOR), ("fill", r, c_brand, DUP_COLOR)]
    report = pd.DataFrame(report)
    if len(report):
        report["중복 행"] = report["행"].map(lambda r: ", ".join(map(str, dup_of[r])) if r in dup_of else None)

    new_cols = [col["NEW:" + n] for n in NEW_COLS]
    layout = {"last_col": max([last_used] + new_cols), "ref_col": min(new_cols) - 1,
              "new_first": min(new_cols), "new_last": max(new_cols), "n_rows": len(values),
              "brand_col": c_brand}
    return actions, report, layout


# ---------------------------------------------------------------------------
# 적용: 로컬 엑셀 사본 / 구글 시트
# ---------------------------------------------------------------------------

def format_new_cols_xlsx(ws, layout):
    """새 컬럼에 기존 시트 서식을 그대로: 머리글은 '브랜드' 머리글 서식, 데이터 칸은 바로 왼쪽 열 서식, 열 너비 맞춤."""
    from openpyxl.utils import get_column_letter
    ref_head = layout["brand_col"]      # 회색 배경·굵은 글씨·테두리가 있는 머리글
    ref_data = layout["ref_col"]
    for c in range(layout["new_first"], layout["new_last"] + 1):
        for r in HEADER_ROWS:
            ws.cell(r, c)._style = copy.copy(ws.cell(r, ref_head)._style)
        for r in range(max(HEADER_ROWS) + 1, layout["n_rows"] + 1):
            ws.cell(r, c)._style = copy.copy(ws.cell(r, ref_data)._style)
        ws.column_dimensions[get_column_letter(c)].width = 24 if c > layout["new_first"] else 30
    # 묶음 이름(2행)은 새 컬럼 전체 너비로, 컬럼 이름은 3~4행을 세로로 병합 (기존 머리글과 같은 모양)
    ws.merge_cells(start_row=GROUP_ROW, start_column=layout["new_first"],
                   end_row=GROUP_ROW, end_column=layout["new_last"])
    for c in range(layout["new_first"], layout["new_last"] + 1):
        ws.merge_cells(start_row=NAME_ROW, start_column=c, end_row=max(HEADER_ROWS), end_column=c)


def apply_xlsx(src, sheet_name, actions, layout, out_path):
    import openpyxl
    wb = openpyxl.load_workbook(src)
    ws = wb[sheet_name] if sheet_name else wb.worksheets[0]
    if any(a[0] == "header" for a in actions):
        format_new_cols_xlsx(ws, layout)
    for a in actions:
        if a[0] in ("set", "header"):
            ws.cell(a[1], a[2]).value = a[3]
        elif a[0] == "fill":
            from openpyxl.styles import PatternFill
            ws.cell(a[1], a[2]).fill = PatternFill("solid", fgColor="FF" + a[3])
        elif a[0] == "strike":
            for ci in range(1, layout["last_col"] + 1):
                cell = ws.cell(a[1], ci)
                f = copy.copy(cell.font)
                f.strike = a[2]
                cell.font = f
    wb.save(out_path)


def open_gsheet(url):
    import gspread
    m = re.search(r"/d/([\w-]+)", url)
    gid = re.search(r"gid=(\d+)", url)
    if not m:
        raise SystemExit("구글 시트 URL에서 ID를 못 찾음")
    sa = os.environ.get("GOOGLE_SA_JSON")
    if not sa or not os.path.exists(sa):
        raise SystemExit(".env의 GOOGLE_SA_JSON(서비스 계정 키 파일)이 없습니다. README '구글 시트 연결'을 참고하세요.")
    sh = gspread.service_account(filename=sa).open_by_key(m.group(1))
    ws = sh.get_worksheet_by_id(int(gid.group(1))) if gid else sh.sheet1
    return sh, ws


def apply_gsheet(sh, ws, actions, layout):
    from gspread.utils import rowcol_to_a1
    stamp = dt.datetime.now().strftime("%m%d_%H%M")
    backup = f"{ws.title[:60]}_백업_{stamp}"
    sh.duplicate_sheet(ws.id, new_sheet_name=backup)
    print(f"  백업 탭 만듦: {backup}")
    if layout["last_col"] > ws.col_count:
        ws.add_cols(layout["last_col"] - ws.col_count)
    data = [{"range": rowcol_to_a1(a[1], a[2]), "values": [[a[3] if a[3] is not None else ""]]}
            for a in actions if a[0] in ("set", "header")]
    for i in range(0, len(data), 500):
        ws.batch_update(data[i:i + 500], value_input_option="RAW")
    if any(a[0] == "header" for a in actions):  # 새 컬럼 서식: 기존 머리글·데이터 칸 서식 복사 + 너비 + 병합
        sid, h0, h1 = ws.id, min(HEADER_ROWS) - 1, max(HEADER_ROWS)
        n0, n1 = layout["new_first"] - 1, layout["new_last"]
        fmt = [
            {"copyPaste": {"source": {"sheetId": sid, "startRowIndex": h0, "endRowIndex": h1,
                                      "startColumnIndex": layout["brand_col"] - 1, "endColumnIndex": layout["brand_col"]},
                           "destination": {"sheetId": sid, "startRowIndex": h0, "endRowIndex": h1,
                                           "startColumnIndex": n0, "endColumnIndex": n1},
                           "pasteType": "PASTE_FORMAT"}},
            {"copyPaste": {"source": {"sheetId": sid, "startRowIndex": h1, "endRowIndex": layout["n_rows"],
                                      "startColumnIndex": layout["ref_col"] - 1, "endColumnIndex": layout["ref_col"]},
                           "destination": {"sheetId": sid, "startRowIndex": h1, "endRowIndex": layout["n_rows"],
                                           "startColumnIndex": n0, "endColumnIndex": n1},
                           "pasteType": "PASTE_FORMAT"}},
            {"updateDimensionProperties": {"range": {"sheetId": sid, "dimension": "COLUMNS",
                                                     "startIndex": n0, "endIndex": n1},
                                           "properties": {"pixelSize": 170}, "fields": "pixelSize"}},
            {"mergeCells": {"range": {"sheetId": sid, "startRowIndex": GROUP_ROW - 1, "endRowIndex": GROUP_ROW,
                                      "startColumnIndex": n0, "endColumnIndex": n1}, "mergeType": "MERGE_ALL"}},
            {"mergeCells": {"range": {"sheetId": sid, "startRowIndex": NAME_ROW - 1, "endRowIndex": max(HEADER_ROWS),
                                      "startColumnIndex": n0, "endColumnIndex": n1}, "mergeType": "MERGE_COLUMNS"}},
        ]
        sh.batch_update({"requests": fmt})
    reqs = [{"repeatCell": {
        "range": {"sheetId": ws.id, "startRowIndex": a[1] - 1, "endRowIndex": a[1],
                  "startColumnIndex": 0, "endColumnIndex": layout["last_col"]},
        "cell": {"userEnteredFormat": {"textFormat": {"strikethrough": a[2]}}},
        "fields": "userEnteredFormat.textFormat.strikethrough"}} for a in actions if a[0] == "strike"]
    rgb = lambda h: {"red": int(h[0:2], 16) / 255, "green": int(h[2:4], 16) / 255, "blue": int(h[4:6], 16) / 255}
    reqs += [{"repeatCell": {
        "range": {"sheetId": ws.id, "startRowIndex": a[1] - 1, "endRowIndex": a[1],
                  "startColumnIndex": a[2] - 1, "endColumnIndex": a[2]},
        "cell": {"userEnteredFormat": {"backgroundColor": rgb(a[3])}},
        "fields": "userEnteredFormat.backgroundColor"}} for a in actions if a[0] == "fill"]
    for i in range(0, len(reqs), 200):
        sh.batch_update({"requests": reqs[i:i + 200]})


# ---------------------------------------------------------------------------

def main():
    from dotenv import load_dotenv
    load_dotenv()
    ap = argparse.ArgumentParser(description="영업 시트 ↔ 공정위 동기화")
    ap.add_argument("--xlsx", help="구글 시트 대신 로컬 엑셀로 시험 (원본은 그대로, 사본에 적용)")
    ap.add_argument("--sheet-name", help="엑셀 탭 이름 (기본: 첫 탭)")
    ap.add_argument("--url", default=getattr(config, "GSHEET_SALES_URL", ""), help="구글 시트 URL (gid로 탭 지정)")
    ap.add_argument("--leads", help="수집 결과 csv (기본: 가장 최근 output/leads_*.csv)")
    ap.add_argument("--apply", action="store_true", help="구글 시트에 실제로 반영 (백업 탭을 먼저 만듦)")
    ap.add_argument("--strike", action="store_true", help="공정위에 없는 브랜드 행에 취소선 (기본: 상태만 표시)")
    ap.add_argument("--strike-no-brand", action="store_true", help="--strike 와 함께: 브랜드 칸이 빈 행도 취소선")
    args = ap.parse_args()

    leads_path = args.leads or max(glob.glob(os.path.join(config.OUTPUT_DIR, "leads_*.csv")), key=os.path.getmtime)
    leads = pd.read_csv(leads_path, dtype=str)
    if "이전 가맹본부" not in leads.columns:
        raise SystemExit(f"{leads_path} 는 변경 감지 컬럼이 없는 옛 결과입니다. collect.py run 을 다시 돌려주세요.")
    print(f"공정위 수집 결과: {leads_path} ({len(leads):,}개 브랜드)")

    if args.xlsx:
        import openpyxl
        wb = openpyxl.load_workbook(args.xlsx, read_only=True, data_only=True)
        ws = wb[args.sheet_name] if args.sheet_name else wb.worksheets[0]
        values = [["" if v is None else v for v in r] for r in ws.iter_rows(values_only=True)]
        sheet_title = ws.title
    else:
        sh, ws = open_gsheet(args.url)
        values, sheet_title = ws.get_all_values(), ws.title
    print(f"영업 시트: {sheet_title} ({len(values):,}행)")

    prev_names = set()
    try:  # 작년 브랜드 목록 — 올해 정보공개서에만 빠진 브랜드는 취소선 대신 '확인필요'
        import sources
        year = int(pd.to_numeric(leads["기준년도"], errors="coerce").max())
        for r in sources.fetch_brand_list(year - 1):
            n = str(r.get("brand_name") or "")
            prev_names |= {T.norm_brand(n)} | {T.norm_brand(x) for x in n.split("/")}
        prev_names.discard("")
        print(f"작년({year - 1}) 브랜드 {len(prev_names):,}개 이름도 확인")
    except Exception as e:  # noqa: BLE001
        print(f"(작년 브랜드 목록을 못 받음 — 올해 기준으로만 판단: {e})")

    actions, report, layout = plan(values, leads, args.strike and args.strike_no_brand, frozenset(prev_names), args.strike)

    n_strike = sum(1 for a in actions if a[0] == "strike" and a[2])
    n_unstrike = sum(1 for a in actions if a[0] == "strike" and not a[2])
    print("\n처리 결과 (행 기준):")
    print(report["결과"].str.replace(r" \(.*", "", regex=True).value_counts().to_string())
    print(f"\n브랜드 업데이트 {report['브랜드 →'].notna().sum()}행 / 가맹본부 업데이트 {report['가맹본부 →'].notna().sum()}행 / "
          f"취소선 긋기 {n_strike}행 / 풀기 {n_unstrike}행 / 중복 표시(빨강) {report['중복 행'].notna().sum()}행 / "
          f"셀 쓰기 {sum(1 for a in actions if a[0] in ('set', 'header'))}개")

    os.makedirs(config.OUTPUT_DIR, exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M")
    prev_path = os.path.join(config.OUTPUT_DIR, f"sync_preview_{stamp}.xlsx")
    changed = report[report["브랜드 →"].notna() | report["가맹본부 →"].notna() | report["취소선"].notna()
                     | report["중복 행"].notna()]
    with pd.ExcelWriter(prev_path) as w:
        changed.to_excel(w, sheet_name="바뀌는 행", index=False)
        report.to_excel(w, sheet_name="전체", index=False)
    print(f"→ 미리보기: {prev_path}")

    if args.xlsx:
        out = os.path.join(config.OUTPUT_DIR, f"sync_test_{stamp}.xlsx")
        apply_xlsx(args.xlsx, args.sheet_name, actions, layout, out)
        print(f"→ 적용된 사본 (원본은 그대로): {out}")
    elif args.apply:
        print("\n구글 시트에 반영 중…")
        apply_gsheet(sh, ws, actions, layout)
        print("완료")
    else:
        print("\n(미리보기만 했습니다. 시트에 반영하려면 --apply 를 붙이세요)")


if __name__ == "__main__":
    main()

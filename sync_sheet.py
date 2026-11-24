"""
영업 시트 ↔ 공정위 수집 결과 동기화

  - 공정위에 없는 브랜드인데 시트에 있으면 → '공정위 확인'에 표시 (--strike 를 주면 행에 취소선)
  - 브랜드 칸은 공정위 공식 브랜드명으로 통일, 가맹본부(회사)가 공정위와 다르면 업데이트 → 옛 값은 '이전 브랜드'·'이전 가맹본부'에
  - 시트 오른쪽 끝에 컬럼 5개를 만들어 채운다: 공정위 확인 / 사업자번호 / 브랜드관리번호 / 이전 가맹본부 / 이전 브랜드
  - 같은 브랜드가 2행 이상이면 → 그 행들의 가맹본부·브랜드 칸만 빨간 배경 (행은 그대로, 본부는 보지 않음)
  - 홈페이지·주소·주소(대분류)·업종·브랜드수·매장수·직영점수·가맹점수: 빈 칸은 채우고 공정위와 다르면 수정
    (주소를 바꾸면 원래 주소는 주소 오른쪽 '변경이전주소' 열에. 홈페이지는 빈 칸만 채움)
  - 시트에 없는 브랜드 중 총 매장수(가맹+직영) 20~100개를 마지막 행 다음부터 추가 (--new-limit 로 개수 제한)
  - --contacts output/summary.csv: find_contacts.py 결과로 담당자·직책·부서·담당자연락처의 빈 칸만 채움 (보라 배경)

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

# 채우고 검증할 컬럼: (시트 머리글, 수집 결과 컬럼, 단위, 종류)
#   단위 hq = 본부 정보(여러 브랜드 칸이어도 같은 본부면 채움), brand = 브랜드가 하나인 행만
FIELDS = [
    ("홈페이지", "홈페이지", "hq", "url"),
    ("주소", "주소", "hq", "addr"),
    ("주소(대분류)", None, "hq", "region"),
    ("업종", "업종", "brand", "text"),
    ("브랜드수", "브랜드수", "hq", "int"),
    ("매장수 (개)", "매장수 (개)", "brand", "int"),
    ("직영점수", "직영점수", "brand", "int"),
    ("가맹점수", "가맹점수", "brand", "int"),
]
AUTO_COLOR = "B4A7D6"            # 담당자 정보를 자동으로 채운 칸 배경 (보라) — 사람이 확인 전
CONTACT_COLS = ["담당자", "직책", "부서", "담당자연락처"]   # find_contacts.py 결과로 '빈 칸만' 채움 (이메일은 자동 기입 안 함)
EMAIL_SRC = "이메일 확인 페이지"   # 담당자이메일 오른쪽: 이메일이 적힌 페이지 주소 (사람이 열어 보고 복사)
NO_HOME = "홈페이지 미확보"        # 공정위·네이버 모두에서 홈페이지를 못 찾은 브랜드
PREV_ADDR = "변경이전주소"        # 주소를 공정위 기준으로 바꿀 때 원래 주소를 남기는 컬럼 (주소 바로 오른쪽)

# 신규 브랜드 행에 넣는 고정값
NEW_ROW_FIXED = {"리드인입": "공정위", "구분": "공정위 신규", "영업단계": "리드확보"}
NEW_RANGE = (20, 100)            # 신규 브랜드 기준: 총 매장수(가맹점수 + 직영점수)가 이 범위
REGION_ALIAS = {"충북": "충청", "충남": "충청", "천안": "충청", "전북": "전라", "전남": "전라",
                "경북": "경상", "경남": "경상", "김해": "경상", "창원": "경상"}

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

def to_int(v):
    try:
        return int(float(str(v).replace(",", "").strip()))
    except (TypeError, ValueError):
        return None


def blank(v):
    return empty(v) or str(v).strip() in ("(없음)", "없음", NO_HOME)


def addr_key(a):
    """주소 비교용: 시도 앞 두 글자 + 시군구 + 도로명 (괄호·상세 제외)"""
    toks = re.sub(r"\(.*?\)", " ", str(a or "")).split()
    return [toks[0][:2]] + toks[1:3] if toks else []


def field_value(kind, ftc, home=None):
    """공정위 행 → 시트에 쓸 값"""
    if kind == "url":
        return home
    v = ftc
    if kind == "int":
        return to_int(v)
    return None if empty(v) else str(v)


def needs_update(kind, cur, new):
    """시트 현재 값 cur 를 new 로 바꿔야 하나. 빈 칸이면 항상 채운다."""
    if new is None or (kind != "int" and empty(new)):
        return False
    if blank(cur) and not (kind == "int" and str(cur).strip() == "0" and new == 0):
        return True
    if kind == "int":
        return to_int(cur) != new
    if kind == "addr":
        return addr_key(cur) != addr_key(new)
    if kind == "region":
        c = str(cur).strip()
        return REGION_ALIAS.get(c, c) != new
    if kind == "url":
        return T.domain_of(str(cur)) != T.domain_of(str(new))
    return re.sub(r"\s", "", str(cur)) != re.sub(r"\s", "", str(new))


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

def plan(values, leads, strike_no_brand=False, prev_names=frozenset(), strike=False, naver_home=None,
         addr_fill_only=False):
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
    fcol = {}                    # 채울 컬럼·신규 행 고정값 컬럼 위치
    for hr in HEADER_ROWS:
        for ci, v in enumerate(values[hr - 1] if hr - 1 < len(values) else []):
            for label in [f[0] for f in FIELDS] + ["번호", PREV_ADDR] + list(NEW_ROW_FIXED):
                if clean(v) == clean(label) and label not in fcol:
                    fcol[label] = ci + 1
    need_home = {}               # 네이버로 홈페이지를 찾아야 하는 브랜드 (브랜드관리번호 → (브랜드, 본부))
    present_ids = set()          # 시트에 이미 있는 브랜드관리번호
    field_counts = {}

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
    by_id = {}   # 공정위 목록에 같은 브랜드관리번호가 여러 행으로 오는 경우가 있어 목록으로 보관
    for r in leads.to_dict("records"):
        if not empty(r.get("브랜드관리번호")):
            by_id.setdefault(str(r["브랜드관리번호"]), []).append(r)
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
        field_notes = []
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
            # 이미 브랜드관리번호가 적힌 행은 이름이 아니라 번호로 찾는다
            # (쉼표가 든 브랜드명 '오늘,와인한잔', 같은 이름의 다른 브랜드 '점프셈교실(공부방)' 등을 잘못 쪼개거나 섞지 않게)
            ids = [x.strip() for x in str(get(row, c["브랜드관리번호"]) or "").split(",") if x.strip()]
            cands = by_id.get(ids[0], []) if len(ids) == 1 else []
            # 번호로 찾는 건 칸 전체가 그 브랜드 하나일 때만 (한 칸에 여러 브랜드면 이름으로)
            if cands and (len(brands) == 1 or any(T.norm_brand(x["브랜드"]) == T.norm_brand(brand_cell) for x in cands)):
                if len(cands) > 1:   # 같은 번호가 여러 본부에 → 시트 본부와 맞는 것, 없으면 확인필요
                    hit = [x for x in cands if same_hq(hq_cell, x["가맹본부(회사)"])]
                    cands = hit[:1] if hit else []
                if cands:
                    brands = [brand_cell]
                    found = [(brand_cell, cands[0])]
                    row_keys.add(f"ID:{ids[0]}")
            for b in ([] if found else brands):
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
                # 빈 칸 채우기 + 틀린 값 업데이트
                field_notes = []
                single = len(brands) == 1 and len(found) == 1
                if len(hqs) == 1:
                    f0 = ftc[0]
                    ftc_home = None if empty(f0.get("홈페이지")) else f0["홈페이지"]
                    # 공정위 홈페이지는 '본부' 사이트 → 브랜드가 여럿인 본부면 다른 브랜드 사이트일 수 있어 네이버를 먼저
                    if ftc_home and single and (to_int(f0.get("브랜드수")) or 1) > 1:
                        ftc_home = None
                    home, home_note = ftc_home, None
                    if not ftc_home and single and blank(get(row, fcol.get("홈페이지", 0))):
                        if naver_home is None:
                            need_home[f0["브랜드관리번호"]] = (f0["브랜드"], f0["가맹본부(회사)"])
                        else:
                            home, st_ = naver_home.get(f0["브랜드관리번호"], (None, None))
                            if not home and not empty(f0.get("홈페이지")):   # 네이버에도 없으면 본부 사이트라도
                                home, st_ = f0["홈페이지"], "본부사이트"
                            home_note = "홈페이지 확인필요" if home and st_ != "검증됨" else None
                    final_addr = None
                    # 매장수가 2배 넘게 차이 나면 브랜드 매칭이 틀렸거나 기준이 다를 수 있어 숫자는 건드리지 않는다
                    skip_counts = False
                    if single and fcol.get("매장수 (개)"):
                        a_, b_ = to_int(get(row, fcol["매장수 (개)"])), to_int(f0.get("매장수 (개)"))
                        if a_ and b_ is not None and (b_ == 0 or max(a_, b_) / max(1, min(a_, b_)) > 2):
                            skip_counts = True
                            hold = (hold + " · " if hold else "") + f"{ST_CHECK}(매장수 차이 큼: 시트 {a_} / 공정위 {b_})"
                    for label, lcol, level, kind in FIELDS:
                        ci = fcol.get(label)
                        if not ci or (level == "brand" and not single):
                            continue
                        cur = get(row, ci)
                        if kind == "int" and level == "brand" and skip_counts:
                            continue
                        if kind == "addr" and addr_fill_only and not blank(cur):
                            final_addr = cur
                            continue
                        if kind == "url":
                            new = home
                            if not blank(cur):
                                continue  # 기존 홈페이지는 덮어쓰지 않는다 (시트 쪽이 브랜드 전용 사이트인 경우가 많음)
                        elif kind == "region":
                            new = T.address_to_region(final_addr if final_addr is not None else cur)
                        else:
                            new = field_value(kind, f0.get(lcol))
                        if kind == "addr":
                            final_addr = new if needs_update(kind, cur, new) else cur
                        if needs_update(kind, cur, new):
                            changes.append(("set", ri, ci, new))
                            if kind == "addr" and not blank(cur) and fcol.get(PREV_ADDR):
                                changes.append(("set", ri, fcol[PREV_ADDR], cur))   # 원래 주소 보관
                            what = "채움" if blank(cur) else "수정"
                            field_counts[(label, what)] = field_counts.get((label, what), 0) + 1
                            field_notes.append(f"{label}: {cur if not blank(cur) else '(빈칸)'} → {new}")
                    if home_note and any(a[2] == fcol.get("홈페이지") for a in changes if a[0] == "set"):
                        hold = (hold + " · " if hold else "") + home_note
                present_ids.update(r["브랜드관리번호"] for r in ftc)
                st = ST_UPD if changes else (hold or ST_OK)
                if changes and hold:
                    st += " · " + hold
                if none:
                    st += f" (공정위 없음: {', '.join(b for b, _ in none)})"
                if ambiguous:
                    st += f" (확인필요: {', '.join(b for b, _ in ambiguous)})"
                if st == ST_OK and prev_status.startswith("신규 추가"):
                    st = prev_status   # 신규로 추가된 행은 바뀐 게 없으면 '신규 추가' 표시를 유지
                out["공정위 확인"] = st
                strike = False if prev_status.startswith(ST_NONE) else None  # 이 도구가 그은 줄만 푼다

        hp = fcol.get("홈페이지")
        if hp and brands and not MEMO.search(brand_cell) and naver_home is not None:
            filled_hp = any(a[0] == "set" and a[2] == hp for a in changes)
            if not filled_hp and blank(get(row, hp)) and str(get(row, hp)).strip() != NO_HOME:
                changes.append(("set", ri, hp, NO_HOME))   # 공정위·네이버 모두 못 찾음 (다음 실행 때 찾으면 실제 주소로 바뀜)
                field_notes.append(f"홈페이지: (빈칸) → {NO_HOME}")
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
                       "이전 브랜드": out["이전 브랜드"], "값 채움·수정": "; ".join(field_notes) or None})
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
              "brand_col": c_brand, "fcol": fcol, "col": col, "need_home": need_home,
              "present_ids": present_ids, "field_counts": field_counts,
              "last_data_row": max((ri for ri in range(max(HEADER_ROWS) + 1, len(values) + 1)
                                    if not empty(get(values[ri - 1], c_brand)) or not empty(get(values[ri - 1], c_hq))),
                                   default=max(HEADER_ROWS)),
              "max_no": max([n for n in (to_int(get(r, fcol.get("번호", 0))) for r in values[max(HEADER_ROWS):]) if n]
                            + [0])}
    return actions, report, layout


INSERT_COLS = [                        # (새 열 이름, 바로 왼쪽 열 이름)
    (PREV_ADDR, "주소"),
    (EMAIL_SRC, "담당자이메일"),
    ("교육 근거", EMAIL_SRC),
    ("현장지원 근거", "교육 근거"),
]
EVIDENCE_COLS = {"교육 근거": "자동화_교육근거", "현장지원 근거": "자동화_지원근거"}


def ensure_inserted_cols(values, headers=HEADER_ROWS, *, contacts=False, evidence=False):
    """INSERT_COLS 중 시트에 없는 열을, 기준 열 바로 오른쪽에 있다고 보고 values 를 민다 (미리보기용 가상 삽입).
    반환: (values, [(열 번호, 이름, 머리글 행)])  — 앞에서부터 차례로 끼워 넣은 뒤의 위치"""
    inserts = []
    for new_label, after in INSERT_COLS:
        if contacts and new_label == PREV_ADDR:
            continue
        if new_label in EVIDENCE_COLS and not (contacts or evidence):
            continue
        if headers == (1,) and new_label == "교육 근거":
            after = next((v for v in reversed(values[0]) if clean(v)), "출처")
        where, have = None, False
        for hr in headers:
            for ci, v in enumerate(values[hr - 1] if hr - 1 < len(values) else []):
                if clean(v) == clean(new_label):
                    have = True
                if clean(v) == clean(after) and where is None:
                    where = (ci + 1, hr)
        if have or where is None:
            continue
        at, hrow = where[0] + 1, where[1]
        values = [list(r[:at - 1]) + [""] + list(r[at - 1:]) for r in values]
        values[hrow - 1][at - 1] = new_label            # 기준 열 머리글과 같은 행
        inserts.append((at, new_label, hrow))
    return values, inserts


# ---- 담당자 값 검증 (탐색기가 잘못 잘라 온 값 걸러내기) -------------------------------
SURNAMES = set("김이박최정강조윤장임한오서신권황안송류전홍고문양손배백허유남심노하곽성차주우구민진나지엄채원천방공현함변염여추도소석선설마길연위표명기반왕금옥육인맹제모탁국어은편용예봉경사부가복태목형피두감음빈동온호좌")
NOT_NAMES = {"이메일", "담당자", "책임자", "개인정보", "전화번호", "연락처", "대표자", "관리자", "주소", "고객", "성명", "직위", "부서"}
TITLE_WORDS = ("대표", "이사", "상무", "전무", "부사장", "사장", "회장", "본부장", "실장", "팀장", "부장", "차장", "과장",
               "대리", "주임", "사원", "매니저", "책임", "선임", "수석", "원장", "센터장", "파트장", "그룹장", "담당",
               "CEO", "CTO", "CFO", "COO", "CPO", "CISO")


def valid_name(v):
    v = str(v or "").strip()
    return (bool(re.fullmatch(r"[가-힣]{2,4}", v)) and v[0] in SURNAMES and v not in NOT_NAMES
            and not re.search(r"(화면|진흥원|센터|정보|관리|서비스|보호|이메일|메일|번호|주소)$", v))


def valid_title(v):
    v = str(v or "").strip()
    if not v or "@" in v or len(v) > 15:
        return None
    if v == "대표자":
        return "대표"
    return v if any(w in v.upper() for w in TITLE_WORDS) else None


def normalize_phone(v):
    """한국 회사 전화번호만 하이픈 형식으로. 안심번호(050x)·휴대폰(010)·숫자 덩어리는 None."""
    d = re.sub(r"\D", "", str(v or ""))
    if re.fullmatch(r"(\d{2,4})\1{2,}", d):               # 181818181818 같은 반복
        return None
    if re.fullmatch(r"02[2-9]\d{6,7}", d):                 # 지역번호 다음 첫 자리는 2~9 (0·1이면 사업자번호 조각 등)
        return f"02-{d[2:-4]}-{d[-4:]}"
    if re.fullmatch(r"0(3[1-3]|4[1-4]|5[1-5]|6[1-4]|70|80)[2-9]\d{6,7}", d):
        return f"{d[:3]}-{d[3:-4]}-{d[-4:]}"
    if re.fullmatch(r"1[5-8]\d{6}", d):
        return f"{d[:4]}-{d[4:]}"
    m = re.fullmatch(r"0\d{1,2}(1[5-8]\d{6})", d)           # 위에서 안 맞을 때만: 02-1661-3261 → 1661-3261
    if m:
        return f"{m.group(1)[:4]}-{m.group(1)[4:]}"
    return None


def plan_contacts(values, layout, contacts, headers=HEADER_ROWS):
    """find_contacts.py 결과(summary.csv)를 브랜드관리번호로 붙여 담당자·직책·부서·담당자연락처의 빈 칸을 채운다.
    채운 칸은 보라 배경. 사람이 입력해 둔 칸은 절대 덮어쓰지 않는다."""
    hdr = {}
    for hr in headers:
        for ci, v in enumerate(values[hr - 1] if hr - 1 < len(values) else []):
            for label in CONTACT_COLS + ["담당자이메일", EMAIL_SRC, *EVIDENCE_COLS]:
                if clean(v) == clean(label) and label not in hdr:
                    hdr[label] = ci + 1
    c_id = layout["col"]["NEW:브랜드관리번호"]
    by_id = {}
    for r in contacts.to_dict("records"):
        if not empty(r.get("브랜드관리번호")):
            by_id.setdefault(str(r["브랜드관리번호"]).strip(), r)
    actions, notes = [], []
    get = lambda row, ci: row[ci - 1] if ci and ci - 1 < len(row) else ""
    for ri in range(max(headers) + 1, len(values) + 1):
        row = values[ri - 1]
        ids = [x.strip() for x in str(get(row, c_id) or "").split(",") if x.strip()]
        rec = next((by_id[i] for i in ids if i in by_id), None)
        if not rec:
            continue
        officer = str(rec.get("자동화_책임자") or "").strip()
        m = re.match(r"^(.*?)\s*(?:\((.*)\))?$", officer)
        name, title = (m.group(1).strip(), (m.group(2) or "").strip()) if officer else ("", "")
        if not valid_name(name):          # '비스화면', '이메일' 같은 잘린 글자 → 이름·직책 모두 버림
            name, title = "", ""
        title = valid_title(title) or ""   # 괄호 안 이메일·'전면'·'KISA' 등은 직책이 아님
        phone = next((p for p in (normalize_phone(x) for x in str(rec.get("자동화_전화") or "").split(";")) if p), "")
        found = {"담당자": name, "직책": title, "부서": str(rec.get("자동화_부서") or "").strip(), "담당자연락처": phone}
        for label, column in EVIDENCE_COLS.items():
            value = rec.get(column)
            if not empty(value):
                text, separator, url = str(value).strip().rpartition(" | ")
                if separator and 0 < len(text) <= 100 and re.fullmatch(r"https?://[^\s]+", url):
                    found[label] = value
        # 이메일은 자동으로 적지 않고, 사람이 열어 보고 복사할 페이지 주소만 남긴다 (담당자이메일이 비어 있을 때만)
        pages = [u.strip() for u in str(rec.get("자동화_이메일페이지") or "").split(";")]   # 이메일이 실제로 적힌 페이지만
        pages = list(dict.fromkeys(re.sub(r"\s+", "", u) for u in pages if u.startswith("http")))[:2]
        if pages and blank(get(row, hdr.get("담당자이메일"))):
            found[EMAIL_SRC] = " | ".join(pages)
        wrote = []
        for label, val in found.items():
            ci = hdr.get(label)
            if not ci or empty(val) or "@" in str(val) or not blank(get(row, ci)):
                continue   # 값이 없거나, 이메일이 섞였거나, 이미 사람이 입력한 칸
            actions += [("set", ri, ci, val), ("fill", ri, ci, AUTO_COLOR)]
            wrote.append(f"{label}={val}")
        if wrote:
            notes.append({"행": ri, "브랜드": get(row, layout["col"]["브랜드"]), "자동 기입": ", ".join(wrote),
                          "자동화_상태": rec.get("자동화_상태"), "출처": rec.get("자동화_출처")})
    return actions, pd.DataFrame(notes)


def export_contact_targets(values, path):
    """홈페이지가 있고, ① 담당자 5칸이 모두 비었거나 ② 교육 근거·현장지원 근거가 비어 있는 행 → find_contacts.py 입력 CSV
    (②: 연락처는 이미 있어도 근거는 아직 없는 행. 시트에 쓸 때는 어차피 빈 칸만 채운다)"""
    col = {}
    for hr in HEADER_ROWS:
        for ci, v in enumerate(values[hr - 1] if hr - 1 < len(values) else []):
            for label in CONTACT_COLS + ["담당자이메일", "홈페이지", "가맹본부(회사)", "브랜드", "브랜드관리번호", "사업자번호",
                                         *EVIDENCE_COLS]:
                if clean(v) == clean(label) and label not in col:
                    col[label] = ci
    get = lambda row, k: str(row[col[k]]).strip() if k in col and col[k] < len(row) else ""
    out = []
    for ri in range(max(HEADER_ROWS) + 1, len(values) + 1):
        row = values[ri - 1]
        if not get(row, "홈페이지") or blank(get(row, "홈페이지")) or not get(row, "브랜드관리번호"):
            continue
        contacts_empty = all(blank(get(row, k)) for k in CONTACT_COLS + ["담당자이메일"])
        evidence_empty = any(blank(get(row, k)) for k in EVIDENCE_COLS)   # 근거 열이 아직 없으면 빈 것으로 봄
        if not (contacts_empty or evidence_empty):
            continue   # 담당자도 있고 근거도 다 있는 행
        out.append({"홈페이지": get(row, "홈페이지"), "가맹본부(회사)": get(row, "가맹본부(회사)"), "브랜드": get(row, "브랜드"),
                    "브랜드관리번호": get(row, "브랜드관리번호").split(",")[0].strip(),
                    "사업자번호": get(row, "사업자번호"), "시트 행": ri})
    pd.DataFrame(out).to_csv(path, index=False, encoding="utf-8-sig")
    print(f"담당자·근거 탐색 대상 {len(out):,}행 → {path}")


def new_brand_candidates(leads, present_ids, limit=None):
    """시트에 없는 브랜드 중 총 매장수(가맹점수 + 직영점수)가 NEW_RANGE 안인 것 (매장수 많은 순)"""
    lo, hi = NEW_RANGE
    f = pd.to_numeric(leads["가맹점수"], errors="coerce")
    d = pd.to_numeric(leads["직영점수"], errors="coerce")
    total = pd.to_numeric(leads["매장수 (개)"], errors="coerce").fillna(f.fillna(0) + d.fillna(0))
    cand = leads[total.between(lo, hi) & ~leads["브랜드관리번호"].isin(present_ids)].copy()
    cand = cand.drop_duplicates("브랜드관리번호")   # 공정위 목록의 같은 번호 중복 행은 한 번만 추가
    cand["_t"], cand["_f"] = total, f
    cand = cand.sort_values(["_t", "_f"], ascending=False)
    return cand.head(limit) if limit else cand


def plan_new_rows(cand, layout, naver_home=None):
    """신규 브랜드를 마지막 데이터 행 다음부터 한 행씩 쓴다."""
    fcol, col = layout["fcol"], layout["col"]
    c_hq, c_brand = col["가맹본부(회사)"], col["브랜드"]
    nc = {n: col["NEW:" + n] for n in NEW_COLS}
    actions, rows = [], []
    ri, no = layout["last_data_row"], layout["max_no"]
    for r in cand.to_dict("records"):
        ri, no = ri + 1, no + 1
        own = not empty(r.get("홈페이지")) and (to_int(r.get("브랜드수")) or 1) <= 1
        home, st_ = (r["홈페이지"], "공정위등록") if own else (naver_home or {}).get(r["브랜드관리번호"], (None, None))
        if not home and not empty(r.get("홈페이지")):
            home, st_ = r["홈페이지"], "본부사이트"
        home = home or NO_HOME
        vals = {c_hq: r["가맹본부(회사)"], c_brand: r["브랜드"]}
        if fcol.get("번호"):
            vals[fcol["번호"]] = no
        for label, v in NEW_ROW_FIXED.items():
            if fcol.get(label):
                vals[fcol[label]] = v
        for label, lcol, level, kind in FIELDS:
            if not fcol.get(label):
                continue
            v = home if kind == "url" else (T.address_to_region(r["주소"]) if kind == "region"
                                           else field_value(kind, r.get(lcol)))
            if v is not None:
                vals[fcol[label]] = v
        vals[nc["공정위 확인"]] = "신규 추가" + (" · 홈페이지 확인필요" if home and st_ not in ("공정위등록", "검증됨") else "")
        vals[nc["사업자번호"]] = r.get("사업자번호")
        vals[nc["브랜드관리번호"]] = r["브랜드관리번호"]
        actions += [("set", ri, c, v) for c, v in vals.items() if v is not None]
        rows.append({"행": ri, "가맹본부": r["가맹본부(회사)"], "브랜드": r["브랜드"], "업종": r.get("업종"),
                     "가맹점수": to_int(r.get("가맹점수")), "직영점수": to_int(r.get("직영점수")),
                     "홈페이지": home, "주소": r.get("주소")})
    layout["new_last_row"] = ri
    return actions, pd.DataFrame(rows)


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
    for at, _, _ in layout.get("inserts", []):
        ws.insert_cols(at)
    if any(a[0] == "header" and a[2] >= layout["new_first"] for a in actions):
        format_new_cols_xlsx(ws, layout)
    t = layout.get("last_data_row")
    for r in range(ws.max_row + 1, layout.get("new_last_row", 0) + 1):   # 신규 행: 마지막 데이터 행 서식 복사
        for c in range(1, layout["last_col"] + 1):
            ws.cell(r, c)._style = copy.copy(ws.cell(t, c)._style)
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
    from gspread.http_client import BackOffHTTPClient   # 요청 한도(429) 걸리면 기다렸다 재시도
    sh = gspread.service_account(filename=sa, http_client=BackOffHTTPClient).open_by_key(m.group(1))
    ws = sh.get_worksheet_by_id(int(gid.group(1))) if gid else sh.sheet1
    return sh, ws


def contact_only_plan(values, contacts):
    """연락처 동기화는 공정위 수집 결과 없이 독립 실행할 수 있다."""
    labels = {"브랜드", "브랜드관리번호"}
    for start in ((1,), HEADER_ROWS):
        present = {clean(v) for row in start if row <= len(values) for v in values[row - 1]}
        if labels <= present:
            headers = start
            break
    else:
        raise SystemExit("대상 시트에서 브랜드와 브랜드관리번호 머리글을 찾지 못했습니다")
    values, inserts = ensure_inserted_cols(values, headers, contacts=True)
    columns = {clean(v): i for r in headers for i, v in enumerate(values[r - 1], 1) if clean(v)}
    layout = {"col": {"브랜드": columns["브랜드"], "NEW:브랜드관리번호": columns["브랜드관리번호"]},
              "inserts": inserts, "last_col": max(map(len, values))}
    layout["new_first"] = layout["last_col"] + 1
    actions, notes = plan_contacts(values, layout, contacts, headers)
    return [("header", row, col, label) for col, label, row in inserts] + actions, layout, notes


def keep_latest_backup(sh, prefix, keep_id):
    """백업 탭은 가장 최근 1개만 남기고 숨긴다 (이 도구가 만든 '…_백업_월일_시분' 탭만 대상)."""
    reqs = [{"updateSheetProperties": {"properties": {"sheetId": keep_id, "hidden": True}, "fields": "hidden"}}]
    old = [w for w in sh.worksheets(exclude_hidden=False) if w.title.startswith(prefix) and w.id != keep_id]
    reqs += [{"deleteSheet": {"sheetId": w.id}} for w in old]
    sh.batch_update({"requests": reqs})
    if old:
        print(f"  이전 백업 탭 {len(old)}개 삭제: {', '.join(w.title.replace(prefix, '') for w in old)}")


def apply_gsheet(sh, ws, actions, layout):
    from gspread.utils import rowcol_to_a1
    stamp = dt.datetime.now().strftime("%m%d_%H%M")
    prefix = f"{ws.title[:60]}_백업_"
    backup = f"{prefix}{stamp}"
    new_ws = sh.duplicate_sheet(ws.id, new_sheet_name=backup)
    print(f"  백업 탭 만듦: {backup} (숨김)")
    keep_latest_backup(sh, prefix, new_ws.id)
    for at, lab, hrow in layout.get("inserts", []):   # 새 열 끼워 넣기 (왼쪽 열 서식 상속), 앞에서부터 차례로
        c0 = at - 1
        reqs = [{"insertDimension": {"range": {"sheetId": ws.id, "dimension": "COLUMNS", "startIndex": c0, "endIndex": c0 + 1},
                                     "inheritFromBefore": True}}]
        if hrow == min(HEADER_ROWS):   # 기준 열 머리글이 2~4행 병합이면 새 열도 같게 ('주소' 등)
            reqs.append({"mergeCells": {"range": {"sheetId": ws.id, "startRowIndex": hrow - 1, "endRowIndex": max(HEADER_ROWS),
                                                  "startColumnIndex": c0, "endColumnIndex": c0 + 1}, "mergeType": "MERGE_ALL"}})
        # 테두리 등은 왼쪽 열을 따르되, 데이터 행 배경(보라·빨강)은 물려받지 않도록 흰색으로 되돌림
        reqs.append({"repeatCell": {"range": {"sheetId": ws.id, "startRowIndex": max(HEADER_ROWS),
                                              "startColumnIndex": c0, "endColumnIndex": c0 + 1},
                                    "cell": {"userEnteredFormat": {"backgroundColor": {"red": 1, "green": 1, "blue": 1}}},
                                    "fields": "userEnteredFormat.backgroundColor"}})
        sh.batch_update({"requests": reqs})
        print(f"  '{lab}' 열 추가")
    if layout.get("inserts"):
        ws = sh.get_worksheet_by_id(ws.id)
    if layout["last_col"] > ws.col_count:
        ws.add_cols(layout["last_col"] - ws.col_count)
    grid_rows = ws.row_count
    if layout.get("new_last_row", 0) > grid_rows:   # 신규 브랜드가 시트 끝을 넘으면 행 추가 + 서식 복사
        ws.add_rows(layout["new_last_row"] - grid_rows)
        t = layout["last_data_row"] - 1
        sh.batch_update({"requests": [{"copyPaste": {
            "source": {"sheetId": ws.id, "startRowIndex": t, "endRowIndex": t + 1,
                       "startColumnIndex": 0, "endColumnIndex": layout["last_col"]},
            "destination": {"sheetId": ws.id, "startRowIndex": grid_rows, "endRowIndex": layout["new_last_row"],
                            "startColumnIndex": 0, "endColumnIndex": layout["last_col"]},
            "pasteType": "PASTE_FORMAT"}}]})
    data = [{"range": rowcol_to_a1(a[1], a[2]), "values": [[a[3] if a[3] is not None else ""]]}
            for a in actions if a[0] in ("set", "header")]
    for i in range(0, len(data), 5000):   # 한 번에 5,000칸씩 (요청 수를 줄여 분당 한도를 피함)
        ws.batch_update(data[i:i + 5000], value_input_option="RAW")
        print(f"    값 쓰기 {min(i + 5000, len(data)):,}/{len(data):,}", flush=True)
    if any(a[0] == "header" and a[2] >= layout["new_first"] for a in actions):  # 새 컬럼 처음 만들 때만: 서식 복사·너비·병합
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
    for i in range(0, len(reqs), 1000):
        sh.batch_update({"requests": reqs[i:i + 1000]})


# ---------------------------------------------------------------------------

def clean_auto_contacts(sh, ws, apply=False, reset_email_pages=False):
    """이미 자동 기입된(보라) 담당자·직책·담당자연락처 칸을 다시 검증해서
    잘못된 값은 지우고 보라색도 없애고, 전화번호는 형식을 맞춘다. 사람이 입력한 칸(보라 아님)은 건드리지 않는다."""
    from gspread.utils import rowcol_to_a1
    values = ws.get_all_values()
    hdr = {}
    for hr in HEADER_ROWS:
        for ci, v in enumerate(values[hr - 1]):
            for label in CONTACT_COLS + ["담당자이메일", EMAIL_SRC]:
                if clean(v) == clean(label) and label not in hdr:
                    hdr[label] = ci + 1
    c0, c1 = min(hdr.values()), max(hdr.values())
    rng = f"'{ws.title}'!{rowcol_to_a1(1, c0)[:-1]}{max(HEADER_ROWS) + 1}:{rowcol_to_a1(1, c1)[:-1]}{ws.row_count}"
    grid = sh.fetch_sheet_metadata({"includeGridData": True, "ranges": [rng]})["sheets"][0]["data"][0].get("rowData", [])
    want = {"red": int(AUTO_COLOR[0:2], 16) / 255, "blue": int(AUTO_COLOR[4:6], 16) / 255}
    is_auto = lambda c: (abs(c.get("effectiveFormat", {}).get("backgroundColor", {}).get("red", 1) - want["red"]) < 0.02 and
                         abs(c.get("effectiveFormat", {}).get("backgroundColor", {}).get("blue", 1) - want["blue"]) < 0.02)
    label_of = {ci: lab for lab, ci in hdr.items()}
    sets, clears, log_ = [], [], []
    for i, row in enumerate(grid):
        ri = max(HEADER_ROWS) + 1 + i
        cells = {c0 + j: c for j, c in enumerate(row.get("values", []))}
        auto = {label_of[ci]: (ci, c.get("formattedValue") or "") for ci, c in cells.items() if ci in label_of and is_auto(c)}
        name_bad = "담당자" in auto and not valid_name(auto["담당자"][1])
        for lab, (ci, val) in auto.items():
            if lab == "담당자" and name_bad:
                new = None
            elif lab == "직책":
                new = None if name_bad else valid_title(val)
            elif lab == "담당자연락처":
                new = normalize_phone(val)
            elif lab == EMAIL_SRC:
                new = None if reset_email_pages else val   # --reset-email-pages: 새 결과로 다시 채우기 위해 비움
            elif lab == "담당자이메일" or "@" in val:
                new = None
            else:
                new = val
            if new is None:
                clears.append((ri, ci)); log_.append({"행": ri, "칸": lab, "기존": val, "처리": "삭제"})
            elif new != val:
                sets.append((ri, ci, new)); log_.append({"행": ri, "칸": lab, "기존": val, "처리": f"수정 → {new}"})
    report = pd.DataFrame(log_)
    print(f"자동 기입 칸 점검: 삭제 {len(clears)}칸 / 형식 수정 {len(sets)}칸")
    if len(report):
        print(report.groupby(["칸", report["처리"].str.split(" ").str[0]]).size().to_string())
    if apply and (sets or clears):
        stamp = dt.datetime.now().strftime("%m%d_%H%M")
        prefix = f"{ws.title[:60]}_백업_"
        new_ws = sh.duplicate_sheet(ws.id, new_sheet_name=f"{prefix}{stamp}")
        keep_latest_backup(sh, prefix, new_ws.id)
        data = [{"range": rowcol_to_a1(r, c), "values": [[v]]} for r, c, v in sets]
        data += [{"range": rowcol_to_a1(r, c), "values": [[""]]} for r, c in clears]
        ws.batch_update(data, value_input_option="RAW")
        white = {"red": 1, "green": 1, "blue": 1}
        sh.batch_update({"requests": [{"repeatCell": {
            "range": {"sheetId": ws.id, "startRowIndex": r - 1, "endRowIndex": r, "startColumnIndex": c - 1, "endColumnIndex": c},
            "cell": {"userEnteredFormat": {"backgroundColor": white}}, "fields": "userEnteredFormat.backgroundColor"}}
            for r, c in clears]})
        print("시트에 반영 완료 (백업 탭 1개 유지)")
    return report


def find_homepages(need, workers=None):
    """{브랜드관리번호: (브랜드, 본부)} → {브랜드관리번호: (url, 상태)}  (collect.py와 같은 판별 로직)"""
    import sources
    from concurrent.futures import ThreadPoolExecutor

    def one(item):
        no, (brand, hq) = item
        try:
            return no, T.pick_homepage(brand, hq or "", sources.naver_local(brand),
                                       sources.naver_webkr(f"{brand} 공식 홈페이지"))
        except Exception:  # noqa: BLE001
            return no, (None, None)
    import json
    cache_path = os.path.join(config.OUTPUT_DIR, "naver_homepage_cache.json")   # 같은 날 다시 돌릴 때 재검색 방지
    try:
        cache = json.load(open(cache_path, encoding="utf-8"))
        if cache.get("date") != dt.date.today().isoformat():
            cache = {}
    except (OSError, ValueError):
        cache = {}
    hits = cache.get("data", {})
    out = {k: tuple(v) for k, v in hits.items() if k in need}
    todo = {k: v for k, v in need.items() if k not in out}
    if out:
        print(f"    (오늘 찾아 둔 {len(out):,}개는 캐시 사용, 새로 {len(todo):,}개 검색)", flush=True)
    with ThreadPoolExecutor(max_workers=workers or config.NAVER_WORKERS) as ex:
        for i, (no, res) in enumerate(ex.map(one, todo.items()), 1):
            out[no] = res
            if i % 200 == 0:
                print(f"    … {i:,}/{len(todo):,}", flush=True)
    hits.update({k: list(v) for k, v in out.items()})
    os.makedirs(config.OUTPUT_DIR, exist_ok=True)
    json.dump({"date": dt.date.today().isoformat(), "data": hits}, open(cache_path, "w", encoding="utf-8"), ensure_ascii=False)
    return out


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
    ap.add_argument("--no-fill", action="store_true", help="홈페이지·주소·업종·매장수 등 채우기/수정 안 함")
    ap.add_argument("--no-new", action="store_true", help="신규 브랜드 행 추가 안 함")
    ap.add_argument("--new-limit", type=int, help="신규 브랜드 최대 개수 (기본: 기준에 맞는 전부)")
    ap.add_argument("--no-naver", action="store_true", help="홈페이지를 네이버로 찾지 않음 (공정위 등록 홈페이지만)")
    ap.add_argument("--addr-fill-only", action="store_true", help="주소는 빈 칸만 채우고 기존 주소는 바꾸지 않음")
    ap.add_argument("--export-contact-targets", metavar="CSV",
                    help="담당자 5칸이 모두 비어 있고 홈페이지가 있는 행을 CSV로 저장하고 끝냄 (find_contacts.py 입력용)")
    ap.add_argument("--clean-auto-contacts", action="store_true",
                    help="이미 자동 기입된(보라) 담당자 칸을 다시 검증해 잘못된 값 삭제·전화 형식 수정 (--apply 시 반영)")
    ap.add_argument("--reset-email-pages", action="store_true",
                    help="--clean-auto-contacts 와 함께: 자동 기입된 '이메일 확인 페이지' 칸을 비움 (새 탐색 결과로 다시 채우기 전)")
    ap.add_argument("--only-contacts", action="store_true", help="--contacts 와 함께: 담당자 칸만 쓰고 다른 변경은 하지 않음")
    ap.add_argument("--contacts", help="find_contacts.py 결과 csv (예: output/summary.csv) → 담당자·직책·부서·담당자연락처 빈 칸 채움 (보라 배경)")
    args = ap.parse_args()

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
    if args.clean_auto_contacts:
        if args.xlsx:
            raise SystemExit("--clean-auto-contacts 는 구글 시트에서만 동작합니다")
        rep = clean_auto_contacts(sh, ws, apply=args.apply, reset_email_pages=args.reset_email_pages)
        if len(rep):
            path = os.path.join(config.OUTPUT_DIR, f"clean_contacts_{dt.datetime.now():%Y%m%d_%H%M}.xlsx")
            rep.to_excel(path, index=False)
            print(f"→ 점검 내역: {path}")
        if not args.apply:
            print("(미리보기만 했습니다. 반영하려면 --apply 를 붙이세요)")
        return
    if args.export_contact_targets:
        export_contact_targets(values, args.export_contact_targets)
        return
    if args.only_contacts:
        if not args.contacts:
            ap.error("--only-contacts에는 --contacts가 필요합니다")
        actions, layout, notes = contact_only_plan(values, pd.read_csv(args.contacts, dtype=str))
        print(f"연락처·홈페이지 근거 자동 기입 {len(notes)}행, 새 열 {len(layout['inserts'])}개 "
              "(빈 칸만, 보라 배경. 담당자이메일은 자동 기입하지 않음)")
        if len(notes):   # 칸별 개수만 보여 주고, 행별 내용은 미리보기 파일로
            labels = notes["자동 기입"].str.findall(r"(?:^|, )([^=,]+)=").explode().str.strip()
            print("  칸별: " + ", ".join(f"{k} {v}" for k, v in labels.value_counts().items()))
        os.makedirs(config.OUTPUT_DIR, exist_ok=True)
        stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        prev_path = os.path.join(config.OUTPUT_DIR, f"sync_preview_{stamp}.xlsx")
        with pd.ExcelWriter(prev_path) as w:
            (notes if len(notes) else pd.DataFrame(columns=["행", "브랜드", "자동 기입"])).to_excel(
                w, sheet_name="담당자 자동 기입", index=False)
        print(f"→ 미리보기: {prev_path}")
        if args.xlsx:
            out = os.path.join(config.OUTPUT_DIR, f"sync_test_{stamp}.xlsx")
            apply_xlsx(args.xlsx, args.sheet_name, actions, layout, out)
            print(f"→ 적용된 사본: {out}")
        elif args.apply and actions:
            print("\n구글 시트에 반영 중…")
            apply_gsheet(sh, ws, actions, layout)
            print("완료")
        elif not args.apply:
            print("\n(미리보기만 했습니다. 시트에 반영하려면 --apply 를 붙이세요)")
        return

    leads_path = args.leads or max(glob.glob(os.path.join(config.OUTPUT_DIR, "leads_*.csv")), key=os.path.getmtime)
    leads = pd.read_csv(leads_path, dtype=str)
    if "이전 가맹본부" not in leads.columns:
        raise SystemExit(f"{leads_path} 는 변경 감지 컬럼이 없는 옛 결과입니다. collect.py run 을 다시 돌려주세요.")
    print(f"공정위 수집 결과: {leads_path} ({len(leads):,}개 브랜드)")
    values, inserts = ensure_inserted_cols(values, evidence=bool(args.contacts))
    if inserts:
        from gspread.utils import rowcol_to_a1
        for at, lab, _ in inserts:
            print(f"'{lab}' 컬럼을 {rowcol_to_a1(1, at)[:-1]}열에 새로 끼워 넣습니다 (오른쪽 열은 한 칸씩 밀림)")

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

    run = lambda nh: plan(values, leads, args.strike and args.strike_no_brand, frozenset(prev_names), args.strike,
                          naver_home=nh, addr_fill_only=args.addr_fill_only)
    actions, report, layout = run(None)                       # 1차: 네이버로 찾을 홈페이지 목록
    cand = pd.DataFrame() if args.no_new else new_brand_candidates(leads, layout["present_ids"], args.new_limit)
    need = {} if args.no_fill else dict(layout["need_home"])
    need.update({r["브랜드관리번호"]: (r["브랜드"], r["가맹본부(회사)"]) for r in cand.to_dict("records")
                 if empty(r.get("홈페이지")) or (to_int(r.get("브랜드수")) or 1) > 1})
    naver_home = {}
    if need and not args.no_naver:
        print(f"홈페이지 네이버 검색 {len(need):,}개 (공정위에 등록 홈페이지가 없는 브랜드)…", flush=True)
        naver_home = find_homepages(need)
    actions, report, layout = run(naver_home)                 # 2차: 최종 계획
    if args.no_fill:
        report["값 채움·수정"] = None
        fill_cols = {layout["fcol"][f[0]] for f in FIELDS if f[0] in layout["fcol"]}
        actions = [a for a in actions if not (a[0] == "set" and a[2] in fill_cols)]
    new_actions, new_rows = plan_new_rows(cand, layout, naver_home) if len(cand) else ([], pd.DataFrame())
    actions += new_actions
    contact_notes = pd.DataFrame()
    if args.contacts:
        c_actions, contact_notes = plan_contacts(values, layout, pd.read_csv(args.contacts, dtype=str))
        actions = c_actions if args.only_contacts else actions + c_actions
    for at, lab, hrow in reversed(inserts):
        actions.insert(0, ("header", hrow, at, lab))
    layout["inserts"] = inserts

    n_strike = sum(1 for a in actions if a[0] == "strike" and a[2])
    n_unstrike = sum(1 for a in actions if a[0] == "strike" and not a[2])
    print("\n처리 결과 (행 기준):")
    print(report["결과"].str.replace(r" \(.*", "", regex=True).value_counts().to_string())
    print(f"\n브랜드 업데이트 {report['브랜드 →'].notna().sum()}행 / 가맹본부 업데이트 {report['가맹본부 →'].notna().sum()}행 / "
          f"취소선 긋기 {n_strike}행 / 풀기 {n_unstrike}행 / 중복 표시(빨강) {report['중복 행'].notna().sum()}행 / "
          f"셀 쓰기 {sum(1 for a in actions if a[0] in ('set', 'header'))}개")

    if layout["field_counts"] and not args.no_fill:
        fc = layout["field_counts"]
        print("\n값 채움·수정 (행 수):")
        for label, *_ in FIELDS:
            a_, b_ = fc.get((label, "채움"), 0), fc.get((label, "수정"), 0)
            if a_ or b_:
                print(f"  {label}: 빈칸 채움 {a_} / 틀린 값 수정 {b_}")
    if len(new_rows):
        print(f"\n신규 브랜드 {len(new_rows):,}개 → {new_rows['행'].min()}행부터 {new_rows['행'].max()}행까지 추가 "
              f"(총 매장수 {NEW_RANGE[0]}~{NEW_RANGE[1]}개, 많은 순)")

    if args.contacts:
        print(f"\n담당자 자동 기입 {len(contact_notes)}행 (빈 칸만, 보라 배경). 담당자이메일은 자동 기입하지 않음")

    os.makedirs(config.OUTPUT_DIR, exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M")
    prev_path = os.path.join(config.OUTPUT_DIR, f"sync_preview_{stamp}.xlsx")
    changed = report[report["브랜드 →"].notna() | report["가맹본부 →"].notna() | report["취소선"].notna()
                     | report["중복 행"].notna()]
    with pd.ExcelWriter(prev_path) as w:
        changed.to_excel(w, sheet_name="바뀌는 행", index=False)
        filled = report[report["값 채움·수정"].notna()][["행", "시트 가맹본부", "시트 브랜드", "값 채움·수정"]]
        filled.to_excel(w, sheet_name="값 채움·수정", index=False)
        if len(new_rows):
            new_rows.to_excel(w, sheet_name="신규 브랜드", index=False)
        if len(contact_notes):
            contact_notes.to_excel(w, sheet_name="담당자 자동 기입", index=False)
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

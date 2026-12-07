"""마이프차(myfranchise.kr) '브랜드 탐색' 수집기.

    python collect_myfranchise.py          # 전체 수집 → output/myfranchise_YYYYmmdd_HHMM.csv (+ myfranchise_latest.csv)
    python collect_myfranchise.py --limit 1 # 업종 1개만 (시험용)
    python collect_myfranchise.py --raw     # 중단·종료 포함 검색 응답 → output/myfranchise.csv
    python collect_myfranchise.py --refresh-xlsx --baseline 본사DB.xlsx  # 로컬 미리보기
    python collect_myfranchise.py --refresh-xlsx --baseline 본사DB.xlsx --sheet-url URL --apply
        # 구글의 0-1 마이프차(중단/종료 반영포함) 탭을 갱신 (본사DB는 엑셀에만)
    python collect_myfranchise.py --publish-xlsx 검증본.xlsx --sheet-url URL --apply  # 재수집 없이 반영
    python collect_myfranchise.py --check-query browser.graphql  # 브라우저 조회 쿼리 비교

- 사이트의 브랜드 탐색 화면이 브라우저에서 보내는 공개 검색 요청(franchiseSearch)과 같은 조건으로 받는다.
  (검색 비노출·테스트·비프랜차이즈 제외, 가맹 중단·종료 브랜드 제외 = '현재 탐색' 브랜드)
- 로그인이 필요한 본사 상세(대표자·전화·주소·이메일)는 수집하지 않는다. 연락처는 기존처럼 홈페이지 탐색으로 채운다.
- 요청 사이에 쉬는 시간을 둔다 (기본 1초).
"""
import argparse
import csv
from collections import Counter, defaultdict
import difflib
import json
import datetime as dt
import os
import re
import sys
import time
from pathlib import Path
from tempfile import NamedTemporaryFile
from urllib.parse import quote

import requests

import config

API = "https://b2c-backend.myfranchise.kr/graphql"
SITE = "https://myfranchise.kr"
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120 Safari/537.36",
    "Origin": SITE, "Referer": SITE + "/", "Content-Type": "application/json",
}
# 브랜드 탐색 화면의 업종 21개 (사이트 업종 메뉴 순서)
CATEGORIES = ["커피", "제과제빵", "디저트", "한식", "중식", "일식", "양식", "별식·퓨전요리", "주점", "치킨", "피자", "분식",
              "패스트푸드", "편의점", "도소매", "PC방", "여가·오락", "교육·유아", "스터디카페·독서실", "빨래방", "생활서비스"]
PAGE = 1000          # 한 번에 받는 브랜드 수
ES_WINDOW = 10000    # 검색 엔진 한계: skip+limit이 이 값을 넘을 수 없음 (업종별로 나눠 받는 이유)

Q_ITEMS = """query businessItemMany($filter: FilterFindManyBusinessItemInput) {
  result: businessItemMany(filter: $filter) { id alias }
}"""
Q_SEARCH = """query franchiseSearch($query: FranchiseESQuery, $sort: [FranchiseESSortEnum], $limit: Int, $skip: Int) {
  result: franchiseSearch(query: $query, sort: $sort, limit: $limit, skip: $skip) {
    count
    hits { _id _source {
      id name registrationNumber currentCompany stopped terminated
      franchiseeCount directStoresCount ftcDocumentUpdatedAt startAt
      businessItemsString _businessItems { alias name }
      initialCost { total }
    } }
  }
}"""

# 사이트 기본 필터와 같음 + 현재 탐색(가맹 중단·종료 제외)
BASE_FILTER = [
    {"bool": {"must_not": [{"term": {"metadata__searchBlind": {"value": True}}}]}},
    {"bool": {"must_not": [{"match": {"sourceType": {"query": "non-franchise"}}}]}},
    {"bool": {"must_not": [{"term": {"metadata__isTesting": {"value": True}}}]}},
    {"term": {"stopped": {"value": False}}},
    {"term": {"terminated": {"value": False}}},
]

COLUMNS = ["마이프차 브랜드ID", "브랜드", "마이프차 본사ID", "업종(마이프차)", "세부업종(마이프차)", "가맹점수(마이프차)",
           "직영점수(마이프차)", "표시매장수(마이프차)", "창업비용(만원)", "창업비용 구간", "사이트등록번호", "공정위 연결키",
           "정보공개서 갱신일", "가맹사업 시작일", "마이프차 URL", "수집일"]


def log(*a):
    print(*a, flush=True)


def gql(session, query, variables, retries=3):
    for i in range(retries):
        try:
            r = session.post(API, json={"query": query, "variables": variables}, timeout=60)
            r.raise_for_status()
            j = r.json()
            if j.get("errors"):
                raise RuntimeError(j["errors"][0].get("message"))
            return j["data"]["result"]
        except Exception as e:
            if i == retries - 1:
                raise
            log(f"  재시도 {i + 1}: {type(e).__name__} {e}")
            time.sleep(5 * (i + 1))


def kst_date(iso):
    if not iso:
        return ""
    t = dt.datetime.fromisoformat(iso.replace("Z", "+00:00")) + dt.timedelta(hours=9)
    return t.date().isoformat()


def cost_band(won, *, detailed=False):
    if not won:
        return "정보 미확인" if detailed else "미확인"
    if detailed:
        for limit, label in (
            (50, "5천만원 이하"), (100, "5천만원~1억원"), (150, "1억~1억5천만원"),
            (200, "1억5천만~2억원"), (250, "2억~2억5천만원"), (300, "2억5천만~3억원"),
        ):
            if won <= limit * 1_000_000:
                return label
        return "3억원 이상"
    man = won / 10000
    if man <= 5000:
        return "5천만원 이하"
    if man <= 10000:
        return "5천만원~1억원"
    if man <= 20000:
        return "1억원~2억원"
    return "2억원 초과"


def ftc_key(reg):
    """마이프차 사이트등록번호 → 공정위 브랜드관리번호와 맞출 키 (연도 4자리 + 일련번호 정수).
    공정위 'BRD_20110100215'와 마이프차 '20110100215' / '20210552'는 같은 연도·일련번호다.
    8자리·11자리 숫자만 공정위 번호로 본다 (13~14자리는 사이트 수동 등록 번호)."""
    d = re.sub(r"\D", "", str(reg or ""))
    if len(d) not in (8, 11):
        return ""
    return f"{d[:4]}-{int(d[4:])}"


def row_of(src, today):
    items = src.get("_businessItems") or []
    alias = (items[0].get("alias") or []) if items else []
    fr, dm = src.get("franchiseeCount"), src.get("directStoresCount")
    shown = (fr or 0) + (dm or 0) if (fr is not None or dm is not None) else None
    cost = (src.get("initialCost") or {}).get("total")
    reg = src.get("registrationNumber") or ""
    return {
        "마이프차 브랜드ID": src["id"], "브랜드": src.get("name") or "", "마이프차 본사ID": src.get("currentCompany") or "",
        "업종(마이프차)": alias[-1] if alias else (src.get("businessItemsString") or ""),
        "세부업종(마이프차)": items[0].get("name", "") if items else "",
        "가맹점수(마이프차)": fr, "직영점수(마이프차)": dm, "표시매장수(마이프차)": shown,
        "창업비용(만원)": round(cost / 10000) if cost else None, "창업비용 구간": cost_band(cost),
        "사이트등록번호": reg, "공정위 연결키": ftc_key(reg),
        "정보공개서 갱신일": kst_date(src.get("ftcDocumentUpdatedAt")), "가맹사업 시작일": kst_date(src.get("startAt")),
        # 사이트 브랜드 페이지 주소 형식 (예: https://myfranchise.kr/20260965/홍미마라%26떡볶이)
        "마이프차 URL": f"{SITE}/{reg}/{quote(src.get('name') or '', safe='')}" if reg else "", "수집일": today,
    }


def flatten_fields(record, prefix=""):
    for name, value in record.items():
        escaped = name.replace("%", "%25").replace(".", "%2E")
        key = f"{prefix}.{escaped}" if prefix else escaped
        if isinstance(value, dict) and value:
            yield from flatten_fields(value, key)
        else:
            if isinstance(value, (dict, list)):
                value = json.dumps(value, ensure_ascii=False)
            yield key, value


def write_raw_csv(records, path):
    if not records:
        raise ValueError("수집된 브랜드가 없습니다")
    rows = [dict(flatten_fields(record)) for record in records]
    headers = ["id", *sorted(set().union(*(row.keys() for row in rows)) - {"id"})]
    path = Path(path)
    temporary = None
    try:
        with NamedTemporaryFile(mode="w", encoding="utf-8-sig", newline="",
                                dir=path.parent, delete=False) as file:
            temporary = Path(file.name)
            writer = csv.DictWriter(file, fieldnames=headers)
            writer.writeheader()
            writer.writerows(rows)
        temporary.replace(path)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)
    return len(headers)


def compare_search_query(path):
    # 비교 대상은 브라우저에서 확인한 단일 franchiseSearch 쿼리다.
    pattern = r'"(?:\\.|[^"\\])*"|#[^\r\n]*|\.\.\.|[_A-Za-z][_0-9A-Za-z]*|\S'
    def tokens(query):
        return [token for token in re.findall(pattern, query) if not token.startswith("#") and token != ","]
    public = tokens(path.read_text(encoding="utf-8-sig"))
    if public[:2] != ["query", "franchiseSearch"]:
        raise SystemExit("브라우저에서 확인한 franchiseSearch 쿼리 한 개를 지정하세요.")
    local = tokens(Q_SEARCH)
    if local == public:
        log("franchiseSearch 조회 쿼리가 같습니다.")
        return
    print("\n".join(difflib.unified_diff(local, public, "현재 수집 쿼리", "확인한 브라우저 쿼리", lineterm="")))
    raise SystemExit(1)


def collect(limit=None, delay=1.0, *, raw=False):
    s = requests.Session()
    s.headers.update(HEADERS)
    today = dt.date.today().isoformat()
    rows, check = {}, []
    filters = BASE_FILTER[:-2] if raw else BASE_FILTER
    sort = ["ftcId__asc", "sortingScore__desc"]
    def search(must, size, skip=0):
        return gql(s, Q_SEARCH, {"query": {"bool": {"must": must}}, "sort": sort, "limit": size, "skip": skip})

    expected = search(filters, 1)["count"] if raw and limit is None else None
    if expected is not None:
        time.sleep(delay)
    for cat in CATEGORIES[:limit]:
        ids = [x["id"] for x in gql(s, Q_ITEMS, {"filter": {"containsAlias": [cat]}})]
        time.sleep(delay)
        must = filters + [{"bool": {"should": [{"term": {"businessItems": {"value": i}}} for i in ids]}}]
        skip, count = 0, None
        seen = set()
        while True:
            res = search(must, PAGE, skip)
            if raw and count is not None and count != res["count"]:
                raise SystemExit(f"{cat}: 수집 중 검색 건수가 변경됐습니다.")
            count = res["count"]
            if count > ES_WINDOW:
                raise SystemExit(f"'{cat}' 업종이 {count:,}개로 한 번에 받을 수 있는 {ES_WINDOW:,}개를 넘습니다. 세부업종으로 나눠야 합니다.")
            for h in res["hits"]:
                source = h["_source"]
                brand_id = source["id"]
                seen.add(brand_id)
                if raw:
                    record = rows.setdefault(brand_id, {})
                    for key, value in source.items():
                        if key not in record or record[key] is None:
                            record[key] = value
                else:
                    rows.setdefault(brand_id, row_of(source, today))
            skip += PAGE
            time.sleep(delay)
            if not res["hits"] or skip >= count:
                break
        check.append((cat, count, len(seen)))
        log(f"  {cat}: 검색 {count:,}개 / 받은 고유 브랜드 {len(seen):,}개" + ("" if count == len(seen) else "  ⚠ 차이 있음"))
    if raw:
        if expected is not None:
            final_count = search(filters, 1)["count"]
            if expected != final_count or len(rows) != expected:
                raise SystemExit(f"전체 검색 {expected} → {final_count}건 / 수집 {len(rows)}건으로 일치하지 않습니다.")
        return list(rows.values()), check
    import pandas as pd

    df = pd.DataFrame(list(rows.values()), columns=COLUMNS)
    for c in ["가맹점수(마이프차)", "직영점수(마이프차)", "표시매장수(마이프차)", "창업비용(만원)"]:
        df[c] = df[c].astype("Int64")   # 빈 값이 섞여도 정수로 (0.0 → 0)
    return df, check


KST = dt.timezone(dt.timedelta(hours=9))
BRAND_FIELDS = [
    "브랜드ID", "브랜드명", "본사ID", "본사명", "업종", "원천세부업종", "탐색 상태",
    "표시매장수(개)", "창업비용구간", "사이트등록번호", "공정위 연결키", "정보공개서갱신일",
    "가맹사업시작일(사이트값)", "출처URL", "상세조회상태", "본사명연결방법",
    "가맹점수(개)", "직영점수(개)", "창업비용 합계(원)", "업종 분류 원본", "창업비용 원본",
]
HISTORY_FIELDS = ["최초수집일", "최종확인일", "수집 상태", "변경된 칸"]
DATE_FIELDS = {"정보공개서갱신일", "가맹사업시작일(사이트값)", *HISTORY_FIELDS[:2], "수집일"}
COMPARE_FIELDS = (
    "브랜드명", "본사ID", "본사명", "탐색 상태", "표시매장수(개)", "가맹점수(개)", "직영점수(개)",
    "창업비용 합계(원)", "사이트등록번호", "정보공개서갱신일", "가맹사업시작일(사이트값)", "원천세부업종",
)
COUNT_FIELDS = {"표시매장수(개)", "가맹점수(개)", "직영점수(개)", "창업비용 합계(원)"}
PRESENT_STATES = {"신규", "변경", "변경 없음"}
HQ_FIELDS = [
    "본사ID", "본사명", "현재탐색브랜드수(개)", "중단종료브랜드수(개)", "전체연결브랜드수(개)",
    "현재탐색업종", "현재탐색브랜드목록", "전체연결브랜드목록", "현재브랜드표시매장수합계(개)",
    "매장수미확인브랜드수(개)", "탐색분류", "대표자", "본사전화", "이메일", "본사주소", "홈페이지",
    "연락처확인상태", "대표출처URL", "최초수집일", "최종확인일", "비고", "이번 수집에 없는 브랜드수(개)",
]
ALIASES = {"탐색상태": "탐색 상태"}
STATE_ALIASES = {"가맹 중단": "중단", "가맹 종료": "종료", "가맹 중단·종료": "중단·종료"}
ACTIVE = "중단·종료 미표시"
ABSENT = "이번 수집에 없음"
COMPANY_QUERY = """query brandCompany($filter: FilterFindManyFranchiseInput, $limit: Int) {
  result: franchiseMany(filter: $filter, limit: $limit) {
    id currentCompany { id name }
  }
}"""
RAW_FIELDS = {
    "id", "name", "currentCompany", "businessItemsString", "_businessItems", "stopped",
    "terminated", "franchiseeCount", "directStoresCount", "initialCost", "initialCost.total",
    "registrationNumber", "ftcDocumentUpdatedAt", "startAt",
}


def as_date(value):
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, str) and value:
        try:
            return dt.date.fromisoformat(value)
        except ValueError:
            return value
    return value or None


def history_rows(rows, title, id_field):
    rows = iter(rows)
    fields = [ALIASES.get(f, f) for f in next(rows, ())]
    if len(fields) != len(set(fields)) or id_field not in fields:
        raise ValueError(f"{title}: 유효한 ID 헤더가 필요합니다")
    result = {}
    for values in rows:
        row = dict(zip(fields, values))
        key = row.get(id_field)
        if not key:
            if any(value not in ("", None) for value in values):
                raise ValueError(f"{title}: {id_field}가 빈 데이터 행이 있습니다")
            continue
        if key in result:
            raise ValueError(f"{title}: {id_field}가 중복됩니다")
        for field in DATE_FIELDS & row.keys():
            row[field] = as_date(row[field])
        if "탐색 상태" in row:
            state = row["탐색 상태"]
            row["탐색 상태"] = STATE_ALIASES.get(state, state)
        if id_field == "브랜드ID" and not row.get("탐색 상태"):
            stopped, terminated = (row.get(f) for f in ("가맹중단표시", "가맹종료표시"))
            legacy = {"예": True, "아니오": False}
            if stopped in legacy and terminated in legacy:
                row["탐색 상태"] = search_state(legacy[stopped], legacy[terminated])
        result[key] = row
    return result


def read_history_sheets(path, titles, id_field):
    from openpyxl import load_workbook

    book = load_workbook(path, read_only=True, data_only=True)
    result = {}
    try:
        for title in titles:
            rows = history_rows(book[title].values, title, id_field)
            if result.keys() & rows.keys():
                raise ValueError(f"{title}: 다른 탭과 {id_field}가 중복됩니다")
            result.update(rows)
    finally:
        book.close()
    return result


def load_history(baseline, previous, baseline_tabs, previous_tab, id_field, *, sheet_rows=None,
                 previous_company_ids=None):
    # 기준 엑셀이 없으면(자동 실행) 구글시트의 이력 탭만으로 최초수집일을 잇는다.
    initial = read_history_sheets(baseline, baseline_tabs, id_field) if baseline else {}
    history = {
        key: {**row, "최초수집일": row["수집일"], "최종확인일": row["수집일"]}
        for key, row in initial.items()
    }
    latest = sheet_rows if sheet_rows is not None else (
        read_history_sheets(previous, [previous_tab], id_field) if previous else {}
    )
    if previous_company_ids is not None:
        for snapshot in (initial, latest):
            for brand_id, row in snapshot.items():
                if row.get("본사ID"):
                    previous_company_ids[brand_id].add(row["본사ID"])
    for key, row in latest.items():
        first = history.get(key, {}).get("최초수집일")
        history[key] = {
            **row,
            "최초수집일": first or row.get("최초수집일") or row.get("수집일"),
            "최종확인일": row.get("최종확인일") or row.get("수집일"),
        }
    if any(not all(isinstance(row.get(field), dt.date) for field in HISTORY_FIELDS[:2])
           for row in history.values()):
        raise ValueError("기존 자료의 최초수집일 또는 최종확인일을 확인할 수 없습니다")
    return history


def fetch_companies(records, delay):
    details = {}
    with requests.Session() as session:
        session.headers.update(HEADERS)
        for start in range(0, len(records), 250):
            keys = {row["id"] for row in records[start:start + 250]}
            result = gql(session, COMPANY_QUERY, {
                "filter": {"_operators": {"_id": {"in": sorted(keys)}}}, "limit": len(keys),
            })
            batch = {row["id"]: row for row in result}
            if len(batch) != len(result) or not batch.keys() <= keys:
                raise ValueError("본사명 상세 조회 응답에 중복되거나 예상 외 브랜드ID가 있습니다")
            details.update(batch)
            time.sleep(delay)
            if start % 2500 == 0:
                print(f"본사명 상세 조회 {min(start + 250, len(records)):,}/{len(records):,}", flush=True)
    return details


def search_state(stopped, terminated):
    return {
        (False, False): ACTIVE, (True, False): "중단",
        (False, True): "종료", (True, True): "중단·종료",
    }.get((stopped, terminated), "미확인") if type(stopped) is bool and type(terminated) is bool else "미확인"


def brand_records(records, details, history):
    names = defaultdict(Counter)
    for row in records:
        company = (details.get(row["id"], {}).get("currentCompany") or {})
        if company.get("id") == row.get("currentCompany") and company.get("name"):
            names[company["id"]][company["name"]] += 1
    for row in records:
        key = row["id"]
        hq, reg = row.get("currentCompany"), row.get("registrationNumber")
        company = details.get(key, {}).get("currentCompany") or {}
        direct_name = company.get("name") if company.get("id") == hq else None
        known_names = names.get(hq)
        old = history.get(key, {})
        if direct_name:
            hq_name, method = direct_name, "공개 상세 본사명"
        elif known_names:
            hq_name, method = known_names.most_common(1)[0][0], "같은 본사ID의 다른 브랜드"
        elif hq and old.get("본사ID") == hq and old.get("본사명"):
            hq_name, method = old["본사명"], "직전 확인값"
        else:
            hq_name, method = None, "미확인"

        items = row.get("_businessItems") or []
        display = row_of(row, None)
        fr, direct = row.get("franchiseeCount"), row.get("directStoresCount")
        cost = (row.get("initialCost") or {}).get("total") or None
        yield {
            "브랜드ID": key, "브랜드명": display["브랜드"], "본사ID": hq, "본사명": hq_name,
            "업종": display["업종(마이프차)"],
            "원천세부업종": next((item["name"] for item in items if item.get("name")),
                               row.get("businessItemsString")),
            "탐색 상태": search_state(row.get("stopped"), row.get("terminated")),
            "표시매장수(개)": display["표시매장수(마이프차)"],
            "창업비용구간": cost_band(cost, detailed=True), "사이트등록번호": reg,
            "정보공개서갱신일": as_date(display["정보공개서 갱신일"]),
            "가맹사업시작일(사이트값)": as_date(display["가맹사업 시작일"]),
            "출처URL": display["마이프차 URL"],
            "상세조회상태": "조회 응답 있음" if key in details else "조회 응답 없음",
            "본사명연결방법": method, "가맹점수(개)": fr, "직영점수(개)": direct,
            "창업비용 합계(원)": cost,
            "업종 분류 원본": json.dumps(items, ensure_ascii=False, sort_keys=True),
            "창업비용 원본": json.dumps(row["initialCost"], ensure_ascii=False, sort_keys=True)
            if row.get("initialCost") == {} else None,
            **{f: v for f, v in flatten_fields(row) if f not in RAW_FIELDS},
        }


def comparable(value):
    if isinstance(value, str):
        value = value.strip()
        if value.startswith(("[", "{")):
            try:
                return json.dumps(json.loads(value), ensure_ascii=False, sort_keys=True)
            except ValueError:
                pass
    return None if value == "" else value


def comparison_value(field, value):
    if isinstance(value, str):
        value = value.strip()
    if field == "원천세부업종" and isinstance(value, str) and value.upper() == "N/A":
        return "기타"
    if value in (None, "", "-", "미확인", "정보 미확인", "N/A"):
        return None
    if field in COUNT_FIELDS and isinstance(value, str):
        number = value.replace(",", "")
        if re.fullmatch(r"[+-]?\d+(?:\.0+)?", number):
            return int(number.partition(".")[0])
    if field in DATE_FIELDS:
        return as_date(value)
    if field in ("본사ID", "사이트등록번호"):
        return str(value)
    return value


def company_name_for_history(value):
    """주식회사 표시와 공백을 제외한 비교값. 출력에는 현재 확인한 상호를 쓴다."""
    name = "" if value is None else "".join(str(value).split())
    return re.sub(r"㈜|\(주\)|（주）|주식회사", "", name)


def current_company_spellings(rows, previous_company_ids):
    counts = defaultdict(Counter)
    present_ids = {row.get("본사ID") for row in rows}
    for row in rows:
        hq, name = row.get("본사ID"), row.get("본사명")
        name_key = company_name_for_history(name)
        if hq and name_key and row.get("본사명연결방법") == "공개 상세 본사명":
            counts[hq, name_key][name] += 1
    current = {key: min(names, key=lambda name: (-names[name], name)) for key, names in counts.items()}
    # 이전 본사ID는 같은 브랜드의 이동 이력이 있고 현행 표기가 하나일 때만 따라간다.
    retired = defaultdict(set)
    for row in rows:
        name_key = company_name_for_history(row.get("본사명"))
        name = current.get((row.get("본사ID"), name_key))
        if name:
            for old_id in previous_company_ids.get(row["브랜드ID"], ()):
                if old_id not in present_ids:
                    retired[old_id, name_key].add(name)
    for key, names in retired.items():
        if len(names) == 1:
            current[key] = next(iter(names))
    return current


def with_current_company_name(row, spellings):
    name = row.get("본사명")
    current = spellings.get((row.get("본사ID"), company_name_for_history(name)))
    return {**row, "본사명": current} if current and current != name else row


def changed_fields(old, record):
    changes = []
    for field in COMPARE_FIELDS:
        before = comparison_value(field, old.get(field))
        after = comparison_value(field, record.get(field))
        if before is None or after is None or before == after:
            continue
        if field == "본사명" and company_name_for_history(before) == company_name_for_history(after):
            continue
        changes.append(f"{field}: {before} → {after}")
    return "\n".join(changes)


def is_company_spelling_change(line):
    if not line.startswith("본사명: "):
        return False
    before, arrow, after = line.removeprefix("본사명: ").partition(" → ")
    return bool(arrow) and company_name_for_history(before) == company_name_for_history(after)


def reconcile(current, history, today, *, spellings=None):
    if spellings is None:
        current = list(current)
        spellings = current_company_spellings(current, {})
    seen = set()
    for record in current:
        record = with_current_company_name(record, spellings)
        key = record["브랜드ID"]
        seen.add(key)
        old = history.get(key, {})
        first_seen = old.get("최초수집일") or today
        same_day = old.get("최종확인일") == today and old.get("수집 상태") in PRESENT_STATES
        if first_seen == today:
            state, changes = "신규", None
        elif same_day:
            state, changes = old["수집 상태"], old.get("변경된 칸")
            if state == "변경" and changes:
                changes = "\n".join(line for line in changes.splitlines() if not is_company_spelling_change(line))
                state = "변경" if changes else "변경 없음"
        else:
            changes = changed_fields(old, record)
            state = "변경" if changes else "변경 없음"
        yield {**record, "공정위 연결키": ftc_key(record.get("사이트등록번호")),
               "최초수집일": first_seen, "최종확인일": today, "수집 상태": state, "변경된 칸": changes}
    for key, old in history.items():
        if key not in seen:
            old = with_current_company_name(old, spellings)
            yield {**old, "공정위 연결키": ftc_key(old.get("사이트등록번호")),
                   "수집 상태": ABSENT, "변경된 칸": None}


def company_records(brands, history, today):
    groups = defaultdict(list)
    for row in brands:
        if row.get("본사ID"):
            groups[row["본사ID"]].append(row)

    def joined(rows, key):
        return ", ".join(dict.fromkeys(r[key] for r in rows if r.get(key)))

    for key in dict.fromkeys((*groups, *history)):
        all_brands = groups.get(key, [])
        old = history.get(key, {})
        found = [r for r in all_brands if r["수집 상태"] != ABSENT]
        active = [r for r in found if r["탐색 상태"] == ACTIVE]
        closed = sum(r["탐색 상태"] in ("중단", "종료", "중단·종료") for r in found)
        names = Counter(r["본사명"] for r in (found or all_brands) if r.get("본사명"))
        url = next((r.get("출처URL") for r in active + found + all_brands if r.get("출처URL")), old.get("대표출처URL"))
        yield dict(zip(HQ_FIELDS, [
            key, names.most_common(1)[0][0] if names else old.get("본사명"), len(active), closed, len(found),
            joined(active, "업종"), joined(active, "브랜드명"), joined(found, "브랜드명"),
            sum(r["표시매장수(개)"] for r in active if r.get("표시매장수(개)") is not None),
            sum(r.get("표시매장수(개)") is None for r in active),
            "현재 탐색 포함" if active else "중단·종료 이력" if closed else "미확인" if found else ABSENT,
            None, None, None, None, None, "공개 본사 연락처 미확보", url,
            old.get("최초수집일") or min((r["최초수집일"] for r in all_brands), default=today),
            today if found else old.get("최종확인일") or max(r["최종확인일"] for r in all_brands),
            "본사명 복수 표기" if len(names) > 1 else None, len(all_brands) - len(found),
        ]))


# (엑셀 탭, 구글 탭, ID 칸). 구글 탭이 None이면 엑셀에만 저장하고 시트에는 올리지 않는다.
GOOGLE_TABS = (
    ("브랜드DB", "0-1 마이프차(중단/종료 반영포함)", "브랜드ID"),
    ("본사DB", None, "본사ID"),
)
LEGACY_GOOGLE_TITLES = {"new 0-1. 마이프차 영업시트": "0-1 마이프차(중단/종료 반영포함)"}


def export_tables(brands, companies):
    extra = sorted(set().union(*(set(row) for row in brands)) - set(BRAND_FIELDS) -
                   set(HISTORY_FIELDS) - {"수집일", "가맹중단표시", "가맹종료표시"})
    return ((BRAND_FIELDS + HISTORY_FIELDS + extra, brands), (HQ_FIELDS, companies))


def sheet_value(value):
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False, sort_keys=True)
    if isinstance(value, dt.date):
        return value.isoformat()
    return "" if value is None else value


def google_snapshot(spreadsheet):
    titles = {title for _, title, _ in GOOGLE_TABS if title}
    targets = {sheet.title: sheet for sheet in spreadsheet.worksheets() if sheet.title in titles}
    return {
        title: (sheet.id, sheet.get_all_values(value_render_option="UNFORMATTED_VALUE"))
        for title, sheet in targets.items()
    }


def publish_google(spreadsheet, before, brands, companies):
    from uuid import uuid4
    from openpyxl.utils import get_column_letter

    if google_snapshot(spreadsheet) != before:
        raise ValueError("구글 대상 탭이 수집 중에 변경됐습니다. 다시 실행하세요")
    temporary = []
    requests = []
    try:
        for (_, title, _), (fields, rows) in zip(GOOGLE_TABS, export_tables(brands, companies), strict=True):
            if not title:
                continue
            width = len(fields)
            height = len(rows) + 1
            stage_title = f"_마이프차_갱신_{uuid4().hex}"
            reply = spreadsheet.batch_update({"requests": [{"addSheet": {"properties": {
                "title": stage_title, "hidden": True,
                "gridProperties": {"rowCount": height, "columnCount": width, "frozenRowCount": 1},
            }}}]})
            stage_id = reply["replies"][0]["addSheet"]["properties"]["sheetId"]
            temporary.append((stage_title, stage_id))
            stage = spreadsheet.get_worksheet_by_id(stage_id)

            values = [fields, *[[sheet_value(row.get(field)) for field in fields] for row in rows]]
            # Stay below the recommended request size even when a company owns many brands.
            cursor = 0
            while cursor < height:
                end = min(cursor + 1500, height)
                while len(json.dumps(values[cursor:end], ensure_ascii=False).encode("utf-8")) > 1_500_000:
                    end = cursor + (end - cursor) // 2
                    if end <= cursor:
                        raise ValueError(f"{title}: 한 행이 업로드 크기 한도를 넘습니다")
                address = f"A{cursor + 1}:{get_column_letter(width)}{end}"
                batch = values[cursor:end]
                stage.update(values=batch, range_name=address, value_input_option="RAW")
                saved = stage.get(address, value_render_option="UNFORMATTED_VALUE")
                if len(saved) != len(batch) or any(
                    row + [""] * (width - len(row)) != expected
                    for row, expected in zip(saved, batch, strict=True)
                ):
                    raise ValueError(f"{title}: 임시 탭에 쓴 값 검증 실패 ({address})")
                cursor = end
            print(f"{title}: {len(rows):,}행 업로드 및 검증 완료", flush=True)

            area = {"startRowIndex": 0, "startColumnIndex": 0, "endRowIndex": height, "endColumnIndex": width}
            stage_range = {"sheetId": stage_id, **area}
            if title in before:
                target_id = before[title][0]
                dest = {"sheetId": target_id, **area}
                requests.extend([
                    {"clearBasicFilter": {"sheetId": target_id}},
                    {"updateSheetProperties": {"properties": {
                        "sheetId": target_id,
                        "gridProperties": {"rowCount": height, "columnCount": width,
                                           "frozenRowCount": 1, "frozenColumnCount": min(2, width)},
                    }, "fields": "gridProperties(rowCount,columnCount,frozenRowCount,frozenColumnCount)"}},
                    {"updateCells": {"range": dest, "fields": "userEnteredValue"}},
                    {"copyPaste": {"source": stage_range, "destination": dest, "pasteType": "PASTE_VALUES"}},
                    {"deleteSheet": {"sheetId": stage_id}},
                ])
            else:
                target_id = stage_id
                dest = stage_range
                requests.append({"updateSheetProperties": {
                    "properties": {"sheetId": target_id, "title": title, "hidden": False,
                                   "gridProperties": {"frozenColumnCount": min(2, width)}},
                    "fields": "title,hidden,gridProperties.frozenColumnCount",
                }})
            requests.extend([
                {"setBasicFilter": {"filter": {"range": dest}}},
                {"repeatCell": {
                    "range": {**dest, "endRowIndex": 1},
                    "cell": {"userEnteredFormat": {
                        "textFormat": {"bold": True, "foregroundColor": {"red": 1, "green": 1, "blue": 1}},
                        "backgroundColor": {"red": 0.14, "green": 0.23, "blue": 0.31},
                    }},
                    "fields": "userEnteredFormat(textFormat,backgroundColor)",
                }},
            ])
        if google_snapshot(spreadsheet) != before:
            raise ValueError("구글 대상 탭이 업로드 중에 변경됐습니다. 다시 실행하세요")
        # Google applies this batch atomically to both destination tabs.
        spreadsheet.batch_update({"requests": requests})
    except Exception:
        # A response can fail after the server committed. Only remove sheets still bearing
        # the private staging title, never a tab that has been published.
        try:
            stages = {(sheet.title, sheet.id) for sheet in spreadsheet.worksheets()}
            stale = [{"deleteSheet": {"sheetId": sid}} for name, sid in temporary if (name, sid) in stages]
            if stale:
                spreadsheet.batch_update({"requests": stale})
        except Exception as cleanup_error:
            print(f"구글 임시 탭 정리 실패: {type(cleanup_error).__name__}", file=sys.stderr)
        raise
    published = {sheet.title: sheet for sheet in spreadsheet.worksheets()}
    if any(title and title not in published for _, title, _ in GOOGLE_TABS):
        raise ValueError("반영 후 구글 대상 탭을 확인할 수 없습니다")
    for (_, title, _), (fields, rows) in zip(GOOGLE_TABS, export_tables(brands, companies), strict=True):
        if not title:
            continue
        sheet = published[title]
        width = get_column_letter(len(fields))
        first = sheet.get(f"A1:{width}1", value_render_option="UNFORMATTED_VALUE")
        last = sheet.get(f"A{len(rows) + 1}", value_render_option="UNFORMATTED_VALUE")
        if sheet.row_count != len(rows) + 1 or (not first or first[0] != fields) or not rows or last != [[rows[-1][fields[0]]]]:
            raise ValueError(f"{title}: 반영 후 머리글 또는 마지막 행 확인 실패")
        print(f"{title} → {spreadsheet.url.split('#')[0]}#gid={sheet.id}")
    place_next_to_mf_tab(spreadsheet)


def place_next_to_mf_tab(spreadsheet):
    """반영한 탭을 '0-1. 마이프차 영업시트' 바로 오른쪽에 GOOGLE_TABS 순서대로 둔다."""
    anchor_title = getattr(config, "GSHEET_MF_TAB", "0-1. 마이프차 영업시트")
    previous = anchor_title
    for _, title, _ in GOOGLE_TABS:
        if not title:
            continue
        sheets = {sheet.title: sheet for sheet in spreadsheet.worksheets()}
        if previous not in sheets or title not in sheets:
            return
        # 인덱스는 옮기기 전 기준이라, 앞에서 오든 뒤에서 오든 +1이면 바로 오른쪽에 놓인다.
        spreadsheet.batch_update({"requests": [{"updateSheetProperties": {
            "properties": {"sheetId": sheets[title].id, "index": sheets[previous].index + 1},
            "fields": "index",
        }}]})
        previous = title


def write_workbook(path, brands, companies):
    from openpyxl import Workbook
    from openpyxl.cell import WriteOnlyCell
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    book = Workbook(write_only=True)
    for (name, _, _), (fields, rows) in zip(GOOGLE_TABS, export_tables(brands, companies), strict=True):
        sheet = book.create_sheet(name)
        sheet.freeze_panes = "C2"
        sheet.sheet_view.showGridLines = False
        sheet.auto_filter.ref = f"A1:{get_column_letter(len(fields))}{len(rows) + 1}"
        sheet.row_dimensions[1].height = 30
        header = []
        for i, field in enumerate(fields, 1):
            sheet.column_dimensions[get_column_letter(i)].width = 33 if any(
                term in field for term in ("목록", "URL", "원본", "브랜드명", "본사명")) else 20
            cell = WriteOnlyCell(sheet, value=field)
            cell.font = Font(name="맑은 고딕", color="FFFFFF", bold=True)
            cell.fill = PatternFill("solid", fgColor="233B50")
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            header.append(cell)
        sheet.append(header)
        for row in rows:
            cells = []
            for field in fields:
                value = row.get(field)
                if isinstance(value, (dict, list)):
                    value = json.dumps(value, ensure_ascii=False, sort_keys=True)
                if isinstance(value, str) and len(value.encode("utf-16-le")) // 2 > 32767:
                    raise ValueError(f"{name}: {field} 값이 엑셀의 셀 길이 한도를 넘습니다")
                if isinstance(value, str) and value:
                    cell = WriteOnlyCell(sheet, value=value)
                    cell.data_type = "s"
                    cells.append(cell)
                elif isinstance(value, dt.date):
                    cell = WriteOnlyCell(sheet, value=value)
                    cell.number_format = "yyyy-mm-dd"
                    cells.append(cell)
                else:
                    cells.append(None if value == "" else value)
            sheet.append(cells)
    book.save(path)


def verify_workbook(path, brands, companies):
    from openpyxl import load_workbook

    with path.open("rb") as file:
        workbook = load_workbook(file, read_only=True, data_only=True)
        try:
            for title, expected in (("브랜드DB", brands), ("본사DB", companies)):
                rows = iter(workbook[title].values)
                fields = list(next(rows))
                seen = set()
                for values, original in zip(rows, expected, strict=True):
                    actual = dict(zip(fields, values))
                    if not values[0] or values[0] in seen:
                        raise ValueError(f"{title}: 고유 ID 검증 실패")
                    seen.add(values[0])
                    for key in set(fields) & DATE_FIELDS:
                        actual[key] = as_date(actual[key])
                    for key in fields:
                        value = original.get(key)
                        if key in DATE_FIELDS:
                            value = as_date(value)
                        if isinstance(value, (dict, list)):
                            value = json.dumps(value, ensure_ascii=False, sort_keys=True)
                        if comparable(actual.get(key)) != comparable(value):
                            raise ValueError(f"{title}: 저장값 검증 실패 ({key})")
        finally:
            workbook.close()


def rename_legacy_tabs(spreadsheet):
    """예전 이름의 탭이 있고 새 이름 탭이 없으면 이름만 바꿔 이력을 그대로 잇는다."""
    titles = {sheet.title: sheet for sheet in spreadsheet.worksheets()}
    requests = [
        {"updateSheetProperties": {"properties": {"sheetId": titles[old].id, "title": new}, "fields": "title"}}
        for old, new in LEGACY_GOOGLE_TITLES.items() if old in titles and new not in titles
    ]
    if requests:
        spreadsheet.batch_update({"requests": requests})
        print("탭 이름 변경: " + ", ".join(f"{old} → {new}" for old, new in LEGACY_GOOGLE_TITLES.items()
                                          if old in titles and new not in titles))


def open_refresh_sheet(url):
    from dotenv import load_dotenv

    load_dotenv()
    if not Path(os.environ.get("GOOGLE_SA_JSON") or ".").is_file():
        raise SystemExit("GOOGLE_SA_JSON에 편집 권한이 있는 서비스 계정 키 파일 경로가 필요합니다.")
    from sync_sheet import open_gsheet

    spreadsheet, _ = open_gsheet(url)
    rename_legacy_tabs(spreadsheet)
    return spreadsheet


def publish_workbook(path, url):
    from openpyxl import load_workbook

    book = load_workbook(path, read_only=True, data_only=True)
    try:
        for title, required in (("브랜드DB", BRAND_FIELDS + HISTORY_FIELDS), ("본사DB", HQ_FIELDS)):
            headers = next(iter(book[title].values), ())
            if not set(required) <= set(headers):
                raise ValueError(f"{title}: 현재 수집 코드로 검증한 미리보기 엑셀이 필요합니다")
    finally:
        book.close()

    brands = list(read_history_sheets(path, ["브랜드DB"], "브랜드ID").values())
    companies = list(read_history_sheets(path, ["본사DB"], "본사ID").values())
    for title, rows in (("브랜드DB", brands), ("본사DB", companies)):
        if not rows or any(
            not isinstance(r.get("최초수집일"), dt.date)
            or not isinstance(r.get("최종확인일"), dt.date)
            or not r["최초수집일"] <= r["최종확인일"]
            for r in rows
        ):
            raise ValueError(f"{title}: 반영할 행과 수집 날짜를 확인하세요")
    if not any(r.get("수집 상태") in PRESENT_STATES for r in brands) or any(
        r.get("수집 상태") not in PRESENT_STATES | {ABSENT} for r in brands
    ):
        raise ValueError("브랜드DB: 검증한 수집 상태가 필요합니다")

    spreadsheet = open_refresh_sheet(url)
    before = google_snapshot(spreadsheet)
    for (tab, title, id_field), rows in zip(GOOGLE_TABS, (brands, companies), strict=True):
        if title and title in before:
            old = history_rows(before[title][1], title, id_field)
            newest = max(r["최종확인일"] for r in rows)
            if any(isinstance(r.get("최종확인일"), dt.date) and r["최종확인일"] > newest
                   for r in old.values()):
                raise ValueError(f"{tab}: 구글시트에 미리보기보다 최근 확인값이 있습니다")
    publish_google(spreadsheet, before, brands, companies)


def refresh_workbook(args):
    if args.baseline and args.baseline.resolve() == args.output.resolve():
        raise SystemExit("원본 본사DB와 출력 파일 경로는 달라야 합니다")
    if args.previous and args.output.exists() and args.previous.resolve() != args.output.resolve():
        raise SystemExit("출력 파일이 이미 있습니다. 그 파일을 직전 자료로 사용하려면 --previous를 빼세요")

    spreadsheet, baseline_sheets = None, {}
    if args.apply:
        spreadsheet = open_refresh_sheet(args.sheet_url)
        baseline_sheets = google_snapshot(spreadsheet)
        if args.previous and baseline_sheets:
            raise SystemExit("구글 대상 탭이 이미 있습니다. 이전 이력은 구글시트에서 읽으므로 --previous를 빼세요.")
    previous = args.previous or (args.output if args.output.exists() and not args.apply else None)
    google_history = {
        workbook_tab: history_rows(baseline_sheets[title][1], title, id_field)
        for workbook_tab, title, id_field in GOOGLE_TABS if title and title in baseline_sheets
    }
    if not args.baseline and "브랜드DB" not in google_history:
        # 새 시트에 처음 쓰는 경우: 기준 엑셀이 없으면 이번 수집을 첫 기록으로 삼는다 (모두 '신규', 최초수집일 = 오늘).
        print("구글시트에 마이프차 이력 탭이 없고 --baseline도 없어, 이번 수집을 첫 기록으로 시작합니다.", flush=True)
    previous_company_ids = defaultdict(set)
    history = load_history(args.baseline, previous,
                           ["브랜드DB(현재탐색)", "가맹중단종료이력"], "브랜드DB", "브랜드ID",
                           sheet_rows=google_history.get("브랜드DB"), previous_company_ids=previous_company_ids)
    company_history = load_history(args.baseline, previous, ["전체본사DB"], "본사DB", "본사ID",
                                   sheet_rows=google_history.get("본사DB"))
    today = dt.datetime.now(KST).date()
    if any(row["최종확인일"] > today for row in (*history.values(), *company_history.values())):
        raise ValueError("직전 자료에 오늘보다 늦은 최종확인일이 있습니다")
    records, checks = collect(delay=args.delay, raw=True)
    if not records or any(expected != received for _, expected, received in checks):
        raise ValueError("전체 검색 결과와 수집 건수가 달라 기존 저장본을 보존했습니다")
    details = fetch_companies(records, args.delay)
    current = list(brand_records(records, details, history))
    spellings = current_company_spellings(current, previous_company_ids)
    brands = list(reconcile(current, history, today, spellings=spellings))
    company_history = {key: with_current_company_name(row, spellings) for key, row in company_history.items()}
    companies = list(company_records(brands, company_history, today))
    args.output.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(dir=args.output.parent, suffix=".xlsx", delete=False) as file:
        temporary = Path(file.name)
    try:
        write_workbook(temporary, brands, companies)
        verify_workbook(temporary, brands, companies)
        temporary.replace(args.output)
    finally:
        temporary.unlink(missing_ok=True)
    if spreadsheet is not None:
        publish_google(spreadsheet, baseline_sheets, brands, companies)
    counts = Counter(row["수집 상태"] for row in brands)
    print(f"브랜드 {len(brands):,}개 / 본사 {len(companies):,}개 / {dict(counts)}")
    print(args.output.resolve())


def main():
    ap = argparse.ArgumentParser(description="마이프차 브랜드 탐색 수집")
    ap.add_argument("--limit", type=int, help="앞에서부터 업종 N개만 (시험용)")
    ap.add_argument("--delay", type=float, default=1.0, help="요청 사이 쉬는 시간(초)")
    mode = ap.add_mutually_exclusive_group()
    mode.add_argument("--refresh-xlsx", action="store_true", help="전체 검색 후 브랜드·본사 이력 엑셀 갱신")
    mode.add_argument("--publish-xlsx", type=Path, metavar="FILE", help="검증한 엑셀을 재수집 없이 구글시트에 반영")
    mode.add_argument("--raw", action="store_true", help="중단·종료 포함 공개 검색 응답을 동적 헤더 CSV로 저장")
    mode.add_argument("--check-query", type=Path, metavar="FILE", help="브라우저에서 확인한 franchiseSearch 쿼리와 비교")
    ap.add_argument("--baseline", type=Path, help="최초수집일 기준인 본사DB 엑셀 (--apply이고 시트에 이력 탭이 있으면 생략 가능)")
    ap.add_argument("--previous", type=Path, help="처음 갱신할 때 참고할 직전 엑셀")
    ap.add_argument("--output", type=Path, help="갱신 미리보기 엑셀 저장 경로")
    ap.add_argument("--sheet-url", help="반영할 구글 스프레드시트 주소")
    ap.add_argument("--apply", action="store_true", help="검증한 갱신 결과를 구글시트에 반영")
    args = ap.parse_args()
    if args.publish_xlsx:
        if not args.apply or not args.sheet_url or args.baseline or args.previous or args.output or args.limit is not None:
            ap.error("--publish-xlsx에는 --sheet-url과 --apply가 필요합니다. 수집 관련 옵션은 제외하세요.")
        publish_workbook(args.publish_xlsx, args.sheet_url)
        return
    if args.refresh_xlsx:
        if (not args.baseline and not args.apply) or args.limit is not None:
            ap.error("--refresh-xlsx에는 --baseline이 필요합니다(--apply로 구글시트에 쓸 때는 생략 가능: "
                     "시트의 이력 탭을 잇고, 탭이 없으면 첫 기록으로 시작). --limit은 사용할 수 없습니다.")
        if bool(args.sheet_url) != args.apply:
            ap.error("구글시트 반영에는 --sheet-url과 --apply가 함께 필요합니다.")
        if args.delay < 0:
            ap.error("--delay는 0 이상이어야 합니다.")
        args.output = args.output or Path(config.OUTPUT_DIR) / "마이프차_전체갱신.xlsx"
        refresh_workbook(args)
        return
    if args.baseline or args.previous or args.output or args.sheet_url or args.apply:
        ap.error("엑셀·구글시트 갱신 옵션에는 --refresh-xlsx 또는 --publish-xlsx가 필요합니다.")
    if args.check_query:
        compare_search_query(args.check_query)
        return
    if args.limit is not None and not 1 <= args.limit <= len(CATEGORIES):
        ap.error(f"--limit 값은 1~{len(CATEGORIES)} 사이여야 합니다.")
    if args.delay < 0:
        ap.error("--delay는 0 이상이어야 합니다.")
    os.makedirs(config.OUTPUT_DIR, exist_ok=True)
    log(f"마이프차 브랜드 탐색 수집 시작 (업종 {args.limit or len(CATEGORIES)}개)")
    df, check = collect(args.limit, args.delay, raw=args.raw)
    bad = [c for c in check if c[1] != c[2]]
    if args.raw:
        if bad:
            raise SystemExit("업종별 검색 건수와 수집 건수가 일치하지 않습니다.")
        filename = "myfranchise_sample.csv" if args.limit else "myfranchise.csv"
        path = Path(config.OUTPUT_DIR) / filename
        count = write_raw_csv(df, path)
        log(f"완료: 브랜드 {len(df):,}개, 칼럼 {count}개 → {path}")
        return
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M")
    path = os.path.join(config.OUTPUT_DIR, f"myfranchise_{stamp}.csv")
    df.to_csv(path, index=False, encoding="utf-8-sig")
    if not args.limit:
        df.to_csv(os.path.join(config.OUTPUT_DIR, "myfranchise_latest.csv"), index=False, encoding="utf-8-sig")
    linked = (df["공정위 연결키"] != "").sum()
    log(f"완료: 브랜드 {len(df):,}개 (공정위 번호 형식 {linked:,}개) → {path}")
    if bad:
        log(f"⚠ 검색 수와 받은 수가 다른 업종 {len(bad)}개: " + ", ".join(f"{c}({a}≠{b})" for c, a, b in bad))
        sys.exit(1)


if __name__ == "__main__":
    main()

"""마이프차(myfranchise.kr) '브랜드 탐색' 수집기.

    python collect_myfranchise.py          # 전체 수집 → output/myfranchise_YYYYmmdd_HHMM.csv (+ myfranchise_latest.csv)
    python collect_myfranchise.py --limit 1 # 업종 1개만 (시험용)
    python collect_myfranchise.py --raw     # 중단·종료 포함 검색 응답 → output/myfranchise.csv
    python collect_myfranchise.py --check-query browser.graphql  # 브라우저 조회 쿼리 비교

- 사이트의 브랜드 탐색 화면이 브라우저에서 보내는 공개 검색 요청(franchiseSearch)과 같은 조건으로 받는다.
  (검색 비노출·테스트·비프랜차이즈 제외, 가맹 중단·종료 브랜드 제외 = '현재 탐색' 브랜드)
- 로그인이 필요한 본사 상세(대표자·전화·주소·이메일)는 수집하지 않는다. 연락처는 기존처럼 홈페이지 탐색으로 채운다.
- 요청 사이에 쉬는 시간을 둔다 (기본 1초).
"""
import argparse
import csv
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


def cost_band(won):
    if not won:
        return "미확인"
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


def main():
    ap = argparse.ArgumentParser(description="마이프차 브랜드 탐색 수집")
    ap.add_argument("--limit", type=int, help="앞에서부터 업종 N개만 (시험용)")
    ap.add_argument("--delay", type=float, default=1.0, help="요청 사이 쉬는 시간(초)")
    mode = ap.add_mutually_exclusive_group()
    mode.add_argument("--raw", action="store_true", help="중단·종료 포함 공개 검색 응답을 동적 헤더 CSV로 저장")
    mode.add_argument("--check-query", type=Path, metavar="FILE", help="브라우저에서 확인한 franchiseSearch 쿼리와 비교")
    args = ap.parse_args()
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

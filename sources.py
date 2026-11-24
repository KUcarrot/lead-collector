"""외부 데이터 소스 호출: 공공데이터포털(공정위) API, NAVER API HUB."""

import json
import os
import re
import time
import xml.etree.ElementTree as ET
from urllib.parse import unquote

import requests

import config

SESSION = requests.Session()
TIMEOUT = 20


class ApiError(RuntimeError):
    pass


def _check_todo(value, name):
    if not value or str(value).startswith("TODO"):
        raise ApiError(f"config.py의 {name} 값을 먼저 채워주세요 (현재: {value!r})")


# ---------------------------------------------------------------------------
# 공공데이터포털 응답 파싱 (JSON/XML 둘 다 대응)
# ---------------------------------------------------------------------------

def _find_items_json(obj):
    """JSON 안에서 dict들의 리스트(=데이터 행)를 찾아 반환."""
    if isinstance(obj, list):
        if obj and all(isinstance(x, dict) for x in obj):
            return obj
        for x in obj:
            found = _find_items_json(x)
            if found is not None:
                return found
    elif isinstance(obj, dict):
        # items.item 이 dict 하나로 오는 경우 (결과 1건)
        for key in ("items", "item", "data", "list"):
            if key in obj:
                v = obj[key]
                if isinstance(v, dict) and "item" in v:
                    v = v["item"]
                if isinstance(v, dict):
                    return [v]
                found = _find_items_json(v)
                if found is not None:
                    return found
        for v in obj.values():
            found = _find_items_json(v)
            if found is not None:
                return found
    return None


def _find_key(obj, names):
    if isinstance(obj, dict):
        for k, v in obj.items():
            if k in names and not isinstance(v, (dict, list)):
                return v
        for v in obj.values():
            r = _find_key(v, names)
            if r is not None:
                return r
    elif isinstance(obj, list):
        for v in obj:
            r = _find_key(v, names)
            if r is not None:
                return r
    return None


def parse_data_go_kr(text):
    """응답 본문 → (rows: list[dict], total_count: int|None)."""
    text = text.strip()
    if text.startswith("{") or text.startswith("["):
        data = json.loads(text)
        code = _find_key(data, {"resultCode"})
        msg = _find_key(data, {"resultMsg"})
        if code not in (None, "00", "0", "000", 0, "INFO-000"):
            raise ApiError(f"API 오류 resultCode={code} resultMsg={msg}")
        rows = _find_items_json(data) or []
        total = _find_key(data, {"totalCount", "total_count", "totCnt"})
        return rows, int(total) if total not in (None, "") else None

    # XML
    root = ET.fromstring(text)
    auth_msg = root.findtext(".//returnAuthMsg")
    if auth_msg:
        hint = ""
        if "SERVICE_KEY" in auth_msg:
            hint = " (Decoding 키를 쓰고 있는지, 해당 API를 활용신청했는지 확인. 신청 직후엔 1~2시간 걸릴 수 있음)"
        raise ApiError(f"인증 오류: {auth_msg}{hint}")
    code = root.findtext(".//resultCode")
    if code not in (None, "00", "0", "000"):
        raise ApiError(f"API 오류 resultCode={code} resultMsg={root.findtext('.//resultMsg')}")
    rows = [{c.tag: (c.text or "").strip() for c in item} for item in root.iter("item")]
    total = root.findtext(".//totalCount")
    return rows, int(total) if total else None


def data_go_kr_get(url, params, max_pages=None):
    """페이지를 넘기며 전부 가져온다."""
    _check_todo(url, "API url")
    key = (os.environ.get("DATA_GO_KR_KEY") or "").strip().strip('"').strip("'")
    if not key:
        raise ApiError(".env에 DATA_GO_KR_KEY(Decoding 키)를 넣어주세요")
    if "%" in key:  # Encoding 키를 넣은 경우 → 디코딩 (requests가 다시 인코딩하므로 이중 인코딩 방지)
        key = unquote(key)
    c = config.DATA_GO_KR_COMMON
    all_rows, page = [], 1
    while True:
        p = {c["key_param"]: key, c["page_param"]: page, c["size_param"]: c["page_size"],
             c["type_param"]: c["type_value"], **params}
        r = SESSION.get(url, params=p, timeout=TIMEOUT)
        if r.status_code != 200:
            raise ApiError(f"HTTP {r.status_code}: {r.text[:300]}")
        rows, total = parse_data_go_kr(r.text)
        all_rows.extend(rows)
        if total and total > 5 * c["page_size"] and page % 20 == 0:
            print(f"    … {len(all_rows):,}/{total:,}행", flush=True)
        time.sleep(config.REQUEST_DELAY_SEC)
        if not rows or total is None or len(all_rows) >= total:
            break
        if max_pages and page >= max_pages:
            break
        page += 1
    return all_rows


def count_rows(url, params):
    """API 결과 전체 건수(totalCount)만 확인 (1건만 요청)."""
    key = (os.environ.get("DATA_GO_KR_KEY") or "").strip().strip('"').strip("'")
    if "%" in key:
        key = unquote(key)
    c = config.DATA_GO_KR_COMMON
    p = {c["key_param"]: key, c["page_param"]: 1, c["size_param"]: 1, c["type_param"]: c["type_value"], **params}
    r = SESSION.get(url, params=p, timeout=TIMEOUT)
    if r.status_code != 200:
        raise ApiError(f"HTTP {r.status_code}: {r.text[:200]}")
    return parse_data_go_kr(r.text)[1] or 0


def latest_year(log=print):
    """정보공개서가 충분히 쌓인 가장 최근 기준년도.
    최근 3개 연도의 브랜드 수를 보고, 가장 많은 해의 95% 이상인 해 중 가장 최근 해를 고른다
    (새 연도는 등록이 진행 중이라 한동안 브랜드 수가 적음)."""
    import datetime as _dt
    api = config.BRAND_MASTER_API
    now = _dt.date.today().year
    counts = {}
    for y in (now - 2, now - 1, now):
        try:
            counts[y] = count_rows(api["url"], {api["year_param"]: y, **api["extra_params"]})
        except ApiError:
            counts[y] = 0
    top = max(counts.values()) or 1
    year = max(y for y, n in counts.items() if n >= 0.95 * top)
    log("  기준년도 자동 선택: " + ", ".join(f"{y}년 {n:,}개" for y, n in counts.items()) + f" → {year}")
    return year


def _map_fields(rows, field_map):
    out = []
    for r in rows:
        out.append({ours: (r.get(theirs) if theirs and not str(theirs).startswith("TODO") else None)
                    for ours, theirs in field_map.items()})
    return out


def fetch_brand_list(year, max_pages=None):
    """브랜드 목록만 (본부 정보 조인 없음). 작년 데이터와 비교할 때 쓴다."""
    api = config.BRAND_MASTER_API
    return _map_fields(data_go_kr_get(api["url"], {api["year_param"]: year, **api["extra_params"]},
                                      max_pages), api["fields"])


def fetch_brand_master(year, max_pages=None):
    api = config.BRAND_MASTER_API
    _check_todo(api["year_param"], "BRAND_MASTER_API.year_param")
    rows = _map_fields(data_go_kr_get(api["url"], {api["year_param"]: year, **api["extra_params"]},
                                      max_pages), api["fields"])
    # 본부 상호명·주소·홈페이지는 가맹본부 일반정보 API에서 가맹본부관리번호로 붙인다
    hq = fetch_hq_info(year, max_pages)
    for r in rows:
        h = hq.get(str(r.get("hq_no") or ""), {})
        for k in ("hq_name", "address", "homepage", "brand_cnt"):
            r[k] = r.get(k) or h.get(k)
    return rows


def fetch_hq_info(year, max_pages=None):
    """가맹본부관리번호 → {hq_name, address, homepage}. 여러 API 결과를 합친다 (먼저 채운 값 우선)."""
    merged = {}
    for api in getattr(config, "HQ_INFO_APIS", []):
        try:
            rows = data_go_kr_get(api["url"], {api["year_param"]: year, **api["extra_params"]}, max_pages)
        except ApiError as e:
            print(f"  [본부정보 API 건너뜀] {api['url'].split('/')[-2]}: {e}", flush=True)
            continue
        for r in _map_fields(rows, api["fields"]):
            if not r.get("hq_no"):
                continue
            cur = merged.setdefault(str(r["hq_no"]), {})
            for k, v in r.items():
                if v and not cur.get(k):
                    cur[k] = v
    return merged


def fetch_all_store_counts(year):
    """기준년도 전체 브랜드의 가맹점·직영점 행을 한 번에 받아 브랜드관리번호별로 묶는다 (약 200회 호출)."""
    api = config.STORE_COUNT_API
    rows = _map_fields(data_go_kr_get(api["url"], {api["year_param"]: year, **api["extra_params"]}),
                       api["fields"])
    by_brand = {}
    for r in rows:
        by_brand.setdefault(str(r.get("brand_no") or ""), []).append(r)
    return by_brand


def fetch_store_counts(year, brand_no):
    api = config.STORE_COUNT_API
    _check_todo(api["year_param"], "STORE_COUNT_API.year_param")
    _check_todo(api["brand_param"], "STORE_COUNT_API.brand_param")
    rows = data_go_kr_get(api["url"], {api["year_param"]: year, api["brand_param"]: brand_no,
                                       **api["extra_params"]})
    return _map_fields(rows, api["fields"])


# ---------------------------------------------------------------------------
# NAVER API HUB
# ---------------------------------------------------------------------------

def _naver_headers():
    cid, secret = os.environ.get("NAVER_CLIENT_ID"), os.environ.get("NAVER_CLIENT_SECRET")
    if not cid or not secret:
        raise ApiError(".env에 NAVER_CLIENT_ID / NAVER_CLIENT_SECRET을 넣어주세요")
    return {"X-NCP-APIGW-API-KEY-ID": cid, "X-NCP-APIGW-API-KEY": secret}


TAG_RE = re.compile(r"<[^>]+>")


def naver_search(path, query, display):
    _check_todo(path, "NAVER 검색 경로")
    for attempt in range(5):
        r = requests.get(config.NAVER_BASE_URL + path, headers=_naver_headers(),
                         params={"query": query, "display": display}, timeout=TIMEOUT)
        time.sleep(config.REQUEST_DELAY_SEC)
        if r.status_code == 429:  # 초당 호출 한도 초과 → 잠깐 쉬고 재시도
            time.sleep(1 + attempt * 2)
            continue
        break
    if r.status_code != 200:
        raise ApiError(f"NAVER HTTP {r.status_code}: {r.text[:300]}")
    items = r.json().get("items", [])
    for it in items:
        for k in ("title", "description", "category"):
            if k in it and isinstance(it[k], str):
                it[k] = TAG_RE.sub("", it[k])
    return items


def naver_local(query):
    return naver_search(config.NAVER_LOCAL_PATH, query, display=5)


def naver_webkr(query):
    return naver_search(config.NAVER_WEBKR_PATH, query, display=10)

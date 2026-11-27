"""홈페이지 확보·검증 + 홈페이지 하단 주소로 본사 주소 확인.

브랜드마다:
  1) 홈페이지가 없으면 네이버 검색(지역·웹문서)으로 후보를 찾는다 (collect.py와 같은 pick_homepage 규칙)
  2) 홈페이지(기존 또는 후보)를 열어 하단의 사업자번호·주소를 읽는다
  3) 하단 사업자번호가 공정위 사업자번호와 같으면 '검증됨' → 그 홈페이지를 쓰고, 하단 주소가 공정위 주소와 다르면 주소를 바꾼다
     같지 않으면 홈페이지는 '후보(확인필요)'로만 남기고 주소는 바꾸지 않는다

결과는 output/homepage_check.json 에 브랜드관리번호별로 저장해, CACHE_DAYS 안에는 다시 방문·검색하지 않는다.
"""
import datetime as dt
import json
import os
import re
from concurrent.futures import ThreadPoolExecutor
from urllib.parse import urlparse

import requests

import config

UA = {"User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120 Safari/537.36"}
CACHE = os.path.join(config.OUTPUT_DIR, "homepage_check.json")
CACHE_DAYS = 30
VERIFIED = "검증됨(사업자번호 일치)"
CANDIDATE = "후보(확인필요)"
NOT_FOUND = "미발견"
REGION = r"(?:서울|부산|대구|인천|광주|대전|울산|세종|경기|강원|충청|충북|충남|전라|전북|전남|경상|경북|경남|제주)"
ADDR_LABEL = re.compile(r"(?:본사\s*)?(?:주소|소재지|ADDRESS|Address)\s*[:：]?\s*(" + REGION + r"[^|\n]{4,90}?)"
                        r"(?=\s*(?:\||T\.|TEL|Tel|tel|전화|대표|사업자|통신판매|Copyright|COPYRIGHT|ⓒ|©|F\.|FAX|Fax|E\.|이메일|"
                        r"개인정보|고객센터|$))")
ADDR_BARE = re.compile("(" + REGION + r"[가-힣]*\s+[가-힣]+(?:시|군|구)\s+[^|\n]{2,60}?(?:로|길)\s?\d+(?:-\d+)?"
                       r"(?:\s?번?길\s?\d+(?:-\d+)?)?(?:[^|\n]{0,25}?(?:층|호))?)")
# 주소 뒤에 붙어 나오는 다른 글자 (저작권·다른 사업장·연락처)
ADDR_TAIL = re.compile(r"\s*(?:Cap?yright|Copyright|COPYRIGHT|copyright|ⓒ|©|All\s*rights|물류|공장|연구소|지사|센터\s*[:：]|"
                       r"R&D|TEL|Tel|tel|전화|팩스|FAX|Fax|E-?mail|이메일|대표|사업자|통신판매|개인정보|고객센터|\|).*$")
SIDO = {"서울": "서울", "부산": "부산", "대구": "대구", "인천": "인천", "광주": "광주", "대전": "대전", "울산": "울산", "세종": "세종",
        "경기": "경기", "강원": "강원", "충북": "충북", "충청북": "충북", "충남": "충남", "충청남": "충남", "전북": "전북", "전라북": "전북",
        "전남": "전남", "전라남": "전남", "경북": "경북", "경상북": "경북", "경남": "경남", "경상남": "경남", "제주": "제주"}


def clean_addr(a):
    """하단에서 읽은 주소 정리: 뒤에 붙은 저작권·연락처·다른 사업장 글자 제거."""
    a = re.sub(r"\s+", " ", str(a or "")).strip()
    return ADDR_TAIL.sub("", a).strip(" ,.-:")


def addr_sig(a):
    """주소 비교용 (시도, 도로명, 번호들). 띄어쓰기·'서울특별시/서울시' 차이 무시. 도로명이 없으면 None.
    예: '서울특별시 노원구 덕릉로83길 14-7' / '서울시 노원구 덕릉로 83길 14-7 3층' → ('서울', '덕릉로', ['83', '14', '7'])"""
    a = re.sub(r"\(.*?\)|,", " ", str(a or "")).strip()
    if not a:
        return None
    t0 = a.replace(" ", "")
    sido = next((v for k, v in SIDO.items() if t0.startswith(k)), t0[:2])
    m = re.search(r"([가-힣A-Za-z0-9]+?(?:대로|로|길))\s*(\d+)(?:-(\d+))?(?:\s*번?길\s*(\d+)(?:-(\d+))?)?", a)
    if not m:
        return None
    road = re.sub(r"^[가-힣]+?(?:구|군)(?=[가-힣]+(?:대로|로|길)$)", "", m.group(1))   # '노원구덕릉로' → '덕릉로'
    return sido, road, [x for x in m.groups()[1:] if x]


def addr_moved(new, old):
    """홈페이지 하단 주소(new)가 기존 주소(old)와 다른 곳인지. 둘 다 도로명 주소이고 시도·도로명·번호가 다를 때만 True.
    번호는 한쪽이 다른 쪽 앞부분이면 같은 곳으로 본다('강남대로 78' ≈ '강남대로78길 12').
    지번 주소처럼 도로명이 없어 비교할 수 없으면 바꾸지 않는다."""
    a, b = addr_sig(new), addr_sig(old)
    if not a or not b:
        return False
    if a[0] != b[0] or a[1] != b[1]:
        return True
    n = min(len(a[2]), len(b[2]))
    return a[2][:n] != b[2][:n]


BIZ = re.compile(r"(\d{3})\s*-\s*(\d{2})\s*-\s*(\d{5})")


def _digits(v):
    return re.sub(r"\D", "", str(v or ""))


def page_text(url, timeout=10):
    """홈페이지 글자 (스크립트·스타일 제외). 못 열면 ''."""
    import html
    for u in (url, url.replace("https://", "http://", 1)) if url.startswith("https://") else (url,):
        try:
            r = requests.get(u, headers=UA, timeout=timeout, allow_redirects=True)
            if r.status_code >= 400:
                continue
            r.encoding = r.apparent_encoding or r.encoding
            t = re.sub(r"<script.*?</script>|<style.*?</style>", " ", r.text, flags=re.S | re.I)
            t = html.unescape(re.sub(r"<[^>]+>", " ", t))
            return re.sub(r"[ \t\r\f\v]+", " ", re.sub(r"\s*\n\s*", "\n", t))
        except Exception:  # noqa: BLE001  (접속 실패·잘못된 주소(한글 도메인 오류 등) → 못 연 것으로)
            continue
    return ""


def footer_info(text):
    """하단 사업자번호들과 본사 주소 (사업자번호 근처의 '주소:' 우선)."""
    biz = {"".join(m.groups()) for m in BIZ.finditer(text)}
    addr = None
    tail = text[-4000:]   # 하단 위주
    m = ADDR_LABEL.search(tail) or ADDR_LABEL.search(text) or ADDR_BARE.search(tail)
    if m:
        addr = clean_addr(m.group(1)) or None
    return biz, addr


def find_homepage(brand, hq):
    import sources
    import transform
    try:
        return transform.pick_homepage(brand, hq or "", sources.naver_local(brand),
                                       sources.naver_webkr(f"{brand} 공식 홈페이지"))
    except Exception:  # noqa: BLE001  (네이버 키 없음·한도 초과 등 → 이번엔 건너뜀)
        return None, NOT_FOUND


def _addr_key(a):
    from sync_sheet import addr_key
    return addr_key(a)


def check_one(item):
    """item: {key, brand, hq, brno, homepage, address} → 결과 dict. 어떤 오류가 나도 전체가 멈추지 않게."""
    try:
        return _check_one(item)
    except Exception as e:  # noqa: BLE001
        return {"homepage": item.get("homepage") or "", "status": NOT_FOUND, "footer_address": "",
                "searched": not item.get("homepage"), "error": f"{type(e).__name__}: {e}"[:120]}


def _check_one(item):
    url, status = item.get("homepage") or "", ""
    if not url:
        url, status = find_homepage(item["brand"], item.get("hq"))
        if not url:
            return {"homepage": "", "status": NOT_FOUND, "footer_address": "", "searched": True}
    text = page_text(url)
    biz, addr = footer_info(text) if text else (set(), None)
    ok = bool(_digits(item.get("brno"))) and _digits(item.get("brno")) in biz
    return {"homepage": url, "status": VERIFIED if ok else (CANDIDATE if status or not text else CANDIDATE),
            "footer_address": addr if ok and addr else "", "searched": not item.get("homepage"),
            "page_ok": bool(text)}


def run(items, workers=16, log=print):
    """items: [{key, brand, hq, brno, homepage, address}] → {key: 결과}. 캐시 사용."""
    cache = {}
    if os.path.exists(CACHE):
        with open(CACHE, encoding="utf-8") as fh:
            cache = json.load(fh)
    today = dt.date.today()
    fresh = lambda c: (today - dt.date.fromisoformat(c["checked"])).days < CACHE_DAYS
    todo = [it for it in items if not (it["key"] in cache and fresh(cache[it["key"]])
                                       and (cache[it["key"]]["homepage"] or not it.get("homepage")))]
    log(f"  홈페이지 확인 대상 {len(items):,}개 중 새로 확인 {len(todo):,}개 (나머지는 {CACHE_DAYS}일 안에 확인한 결과 재사용)")
    done = 0
    with ThreadPoolExecutor(max_workers=workers) as ex:
        for it, res in zip(todo, ex.map(check_one, todo)):
            cache[it["key"]] = {**res, "checked": today.isoformat()}
            done += 1
            if done % 500 == 0:
                log(f"    … {done:,}/{len(todo):,}")
                with open(CACHE, "w", encoding="utf-8") as fh:
                    json.dump(cache, fh, ensure_ascii=False)
    os.makedirs(config.OUTPUT_DIR, exist_ok=True)
    with open(CACHE, "w", encoding="utf-8") as fh:
        json.dump(cache, fh, ensure_ascii=False)
    out = {it["key"]: cache[it["key"]] for it in items if it["key"] in cache}
    by_key = {x["key"]: x for x in items}
    for k, r in out.items():   # 주소가 바뀌었는지 (공정위·시트 주소와 비교)
        r = out[k] = dict(r)
        r["footer_address"] = clean_addr(r.get("footer_address"))
        r["address_changed"] = bool(r["footer_address"]) and addr_moved(r["footer_address"], by_key[k].get("address"))
    return out


def refresh_footers(workers=16, log=print):
    """캐시에서 '검증됨'인 홈페이지만 다시 열어 하단 주소를 새 규칙으로 다시 읽는다 (네이버 검색 없음)."""
    with open(CACHE, encoding="utf-8") as fh:
        cache = json.load(fh)
    keys = [k for k, v in cache.items() if v["status"] == VERIFIED and v.get("homepage")]

    def one(k):
        text = page_text(cache[k]["homepage"])
        return k, (footer_info(text)[1] if text else None)
    with ThreadPoolExecutor(max_workers=workers) as ex:
        for k, addr in ex.map(one, keys):
            if addr is not None:
                cache[k]["footer_address"] = addr
    with open(CACHE, "w", encoding="utf-8") as fh:
        json.dump(cache, fh, ensure_ascii=False)
    log(f"검증된 홈페이지 {len(keys):,}개 하단 주소 다시 읽음")


if __name__ == "__main__":   # 시험: python homepage_check.py 빨콩 "(주)태웅푸드" 124-87-19693  /  python homepage_check.py --refresh
    import sys
    from dotenv import load_dotenv
    load_dotenv()
    if sys.argv[1:] == ["--refresh"]:
        refresh_footers()
        sys.exit()
    b, h, n = sys.argv[1:4]
    print(check_one({"key": "t", "brand": b, "hq": h, "brno": n, "homepage": sys.argv[4] if len(sys.argv) > 4 else ""}))

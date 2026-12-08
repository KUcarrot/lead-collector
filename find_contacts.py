#!/usr/bin/env python3
"""fransol-contact-finder: 프랜차이즈 본사 컨택 입구 자동 탐색기 (v0.5)

SKILL.md v0.4 검증 전략 → 코드 구현.
- 푸터 우선, http 재시도, 개인정보처리방침 책임자 추출(겸직 판정),
  SPA/차단 판정 시 Playwright 렌더링 자동 전환, 개인 이메일 수집 금지.
"""
import csv, json, os, re, sys, hashlib, pathlib, datetime
from urllib.parse import unquote, urldefrag, urlparse, urljoin
import requests
from bs4 import BeautifulSoup

import config

UA = {"User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0 Safari/537.36"}
TIMEOUT = 15
MIN_TEXT_LEN = 1000  # 이보다 짧으면 SPA/차단 의심 → 렌더링 전환
MAX_PAGES = 10
LINK_HINTS = (("가맹", "창업", "교육", "지원", "franchise", "startup"),
              ("브랜드", "brand", "about"))
EVIDENCE_PATTERNS = {
    "education": (re.compile(r"교육(?!\s*비)|실습"), re.compile(r"점주|가맹|조리|위생|발주|운영|현장|본사|직원|제조")),
    "support": (re.compile(r"[슈수]퍼\s*바이[저져징]|바이[저져]|\bSV\b|코칭|(?:현장|오픈|개점|운영)\s*(?:지원|관리|점검)|매장\s*(?:방문|점검)", re.I),
                re.compile(r"지원|서포트|방문|점검|관리|지도|케어|코칭|바이징")),
}


def site_host(url):
    return (urlparse(url).hostname or "").lower().removeprefix("www.")


def page_key(url):
    p = urlparse(url)
    return site_host(url), p.path.rstrip("/"), p.query


def evidence_links(html, url):
    links = {}
    for a in BeautifulSoup(html, "html.parser").find_all("a", href=True):
        href = a["href"].strip()
        if not href or href.startswith("#"):
            continue
        try:
            target = urldefrag(urljoin(url, href))[0]
            p = urlparse(target)
            if p.scheme not in ("http", "https") or site_host(target) != site_host(url) or p.username:
                continue
        except ValueError:
            continue
        if re.search(r"\.(?:pdf|zip|jpe?g|png|xlsx?)$|/(?:login|logout|admin)(?:/|$)", p.path, re.I):
            continue
        label = (a.get_text(" ", strip=True) + " " + unquote(p.path) + " " + unquote(p.query)).lower()
        for priority, hints in enumerate(LINK_HINTS):
            if any(word in label for word in hints):
                links[target] = min(priority, links.get(target, priority))
                break
    return links.items()


def page_evidence(html, url, best):
    soup = BeautifulSoup(html, "html.parser")
    for tag in soup.select("script, style, nav, header, footer, form, noscript"):
        tag.decompose()
    for tag in soup.select("p, li, tr, dd, div"):
        if tag.name == "div" and tag.find(["div", "p", "li", "tr", "dd"]):
            continue
        text = " ".join(" ".join(tag.stripped_strings).split())
        if len(text) < 8 or "@" in text:
            continue
        for signal, (keyword, context) in EVIDENCE_PATTERNS.items():
            match = keyword.search(text)
            if not match or not context.search(text):
                continue
            if signal == "support" and not re.search(r"가맹점|매장|점주|오픈|개점|현장", text):
                continue
            sentences = re.split(r"(?<=[.!?。])\s+", text)
            snippet = next((s for s in sentences if len(s) <= 100 and keyword.search(s) and context.search(s)), "")
            if not snippet:
                start = max(0, min(match.start() - 35, len(text) - 100))
                snippet = text[start:start + 100].strip()
                if start and " " in snippet[:15]:
                    snippet = snippet.split(" ", 1)[1]
            score = len(set(context.findall(snippet))) + len(set(keyword.findall(snippet)))
            if signal not in best or score > best[signal][0]:
                best[signal] = (score, snippet, url)

# 폴백 AI가 발견한 서브페이지 URL 패턴(역전파): 폴백 성공 경로를 코드에 포장
SUBPAGE_HINTS = ("/about", "/doc/company1.php", "/doc/franchise1.php", "/doc/franchise3.php",
                 "/company", "/intro", "/info", "/founder", "/startup", "/franchise", "/contact")

# 정보통신망법: 무단 수집 금지 대상(개인용 이메일 도메인)
PERSONAL_EMAIL_DOMAINS = {"naver.com", "gmail.com", "daum.net", "hanmail.net", "nate.com", "kakao.com", "hotmail.com", "yahoo.com"}
GENERIC_PREFIXES = {"info", "contact", "cs", "help", "support", "sales", "partners", "franchise", "biz", "office", "admin", "master", "ceo", "pr", "marketing"}
# 언론사·외부 서비스 도메인 필터 (진이푸드 사례: news@beyondpost.co.kr 등 오탐)
NEWS_DOMAINS = {"beyondpost.co.kr", "mt.co.kr", "yna.co.kr", "hankyung.com", "chosun.com", "joongang.co.kr", "khan.co.kr", "dt.co.kr", "etnews.com", "sedaily.com", "mk.co.kr", "asiae.co.kr", "zdnet.co.kr", "bloter.net", "news1.kr", "ytn.co.kr", "kbs.co.kr", "mbc.co.kr", "sbs.co.kr", "jtbc.co.kr", "foodnews.co.kr", "thinkfood.co.kr", "biztribune.co.kr"}
PRIVACY_PATH_HINTS = ("privacy", "policy", "personal")
PHONE_RE = re.compile(r"(?:02|031|032|033|041|042|043|044|050\d|051|052|053|054|055|061|062|063|064|070|15\d\d|16\d\d|18\d\d)-?\d{3,4}-?\d{4}|1566-?\d{4}|1677-?\d{4}|1800-?\d{4}|1522-?\d{4}|1644-?\d{4}")
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
# --no-email: 이메일 주소는 아예 읽지 않음 (자식 프로세스에도 전달되도록 환경변수로)
NO_EMAIL = os.environ.get("FIND_CONTACTS_NO_EMAIL") == "1"


def normalize_url(url: str) -> list[str]:
    """https 우선, 실패 대비 http 후보도 반환 (한글 도메인 http 우회 교훈)."""
    url = url.strip()
    if not url.startswith("http"):
        url = "https://" + url
    out = [url]
    if url.startswith("https://"):
        out.append(url.replace("https://", "http://", 1))
    return out


def fetch(url: str) -> tuple[str | None, str]:
    """정적 fetch. (html, final_url) 반환. 실패 시 (None, url)."""
    try:
        r = requests.get(url, headers=UA, timeout=TIMEOUT)
        ctype = r.headers.get("content-type", "")
        if r.status_code != 200 or "html" not in ctype:
            return None, url
        r.encoding = r.apparent_encoding or "utf-8"
        return r.text, str(r.url)
    except Exception:
        return None, url


def render(url: str) -> tuple[str | None, str]:
    """Playwright 렌더링 (SPA 대응). 미설치/실패 시 None."""
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        return None, url
    try:
        with sync_playwright() as p:
            b = p.chromium.launch(headless=True)
            pg = b.new_page(user_agent=UA["User-Agent"])
            pg.goto(url, timeout=25000, wait_until="domcontentloaded")
            pg.wait_for_timeout(1200)  # 동적 콘텐츠 여유
            html, final = pg.content(), pg.url
            b.close()
            return html, final
    except Exception:
        return None, url


def looks_blocked(html: str, text: str) -> bool:
    """캡차/차단/빈 본문 판정."""
    low = text.lower()
    if any(k in low for k in ("captcha", "access denied", "접속 거부", "보안 확인")):
        return True
    return len(text.strip()) < MIN_TEXT_LEN


def parse_page(html: str, base_url: str) -> dict:
    soup = BeautifulSoup(html, "html.parser")
    for t in soup(["script", "style", "noscript"]):
        t.decompose()
    # 푸터 우선 추출 (푸터 없으면 전체에서)
    footer = soup.find("footer") or soup
    ftext = footer.get_text(" ", strip=True)
    body_text = soup.get_text(" ", strip=True)

    result = {"emails": [], "phones": [], "privacy_url": None, "form_links": [], "raw_footer": ftext[:500]}

    seen_em = set()
    seen_ex = set()
    if NO_EMAIL:
        # 주소는 저장하지 않고, 업무용 이메일이 이 페이지에 '있는지'만 표시 (사람이 열어 보고 직접 복사)
        result["email_on_page"] = any(
            m.group(0).lower().split("@")[1] not in PERSONAL_EMAIL_DOMAINS | NEWS_DOMAINS
            for m in EMAIL_RE.finditer(ftext + " " + body_text))
    for em in ([] if NO_EMAIL else EMAIL_RE.findall(ftext) + EMAIL_RE.findall(body_text)):
        e = em.lower()
        dom = e.split("@")[1]
        if dom in PERSONAL_EMAIL_DOMAINS or dom in NEWS_DOMAINS:
            # 개인용 도메인(hanmail 등)은 자동 수집하지 않지만 **기록만 남김** — 폴백이 발견한 오레시피 사례:
            # 회사가 업무용으로 공개한 연락처라 수동 확인 대상으로 별도 등급(excluded_personal_domain) 기록
            if e not in seen_ex:
                seen_ex.add(e)
                result.setdefault("excluded_emails", []).append({"email": e, "reason": "personal_domain", "note": "자동 수집 제외 — 수동 확인 대상"})
            continue
        if e not in seen_em:
            seen_em.add(e)
            local = e.split("@")[0]
            etype = "confirmed_generic" if local in GENERIC_PREFIXES else "confirmed_domain"
            result["emails"].append({"email": e, "type": etype})

    # 푸터 강화: 푸터 텍스트가 너무 짧으면(컨테이너 분리 등) 페이지 전체 하단 3000자도 스캔
    footer_pool = ftext if len(ftext) > 200 else ftext + " " + body_text[-3000:]
    seen_ph = set()
    for ph in PHONE_RE.findall(footer_pool):
        ph = ph.strip()
        if ph not in seen_ph and not ph.startswith("010"):
            seen_ph.add(ph)  # 휴대전화(010)는 수집하지 않음 - 개인정보 주의
            result["phones"].append(ph)

    for a in soup.find_all("a", href=True):
        href = a["href"]
        joined = urljoin(base_url, href)
        low = href.lower()
        if any(h in low for h in PRIVACY_PATH_HINTS) and "privacy_url" not in result:
            result["privacy_url"] = joined
        if any(k in low for k in ("contact", "franchise", "inquiry", "apply", "가맹", "창업")):
            result["form_links"].append(joined)
    result["form_links"] = list(dict.fromkeys(result["form_links"]))[:5]

    # 사업자번호·대표자 (푸터 + 본문 하단에서 정규식 강화)
    m = re.search(r"사업자(?:등록)?번호\s*[:：]?\s*(\d{3}-\d{2}-\d{5})", ftext + " " + body_text)
    if m:
        result["biz_no"] = m.group(1)
    m = re.search(r"(?:대표(?:자|이사)?|상호명)\s*[:：]?\s*([가-힣]{2,8}(?:\(주\)|주식회사)?)\s+(?:대표|사업자|주소|전화|가맹)|대표\s*[:：]\s*([가-힣]{2,4})", ftext)
    if m:
        name = (m.group(1) or m.group(2) or "").strip()
        if re.fullmatch(r"[가-힣]{2,4}", name):
            result["ceo"] = name

    # 개인정보보호책임자 (방침 전문 또는 본문)
    for src in (body_text,):
        m = re.search(r"개인정보(?:보호|관리|취급)(?:보호)?책임자[^\n]{0,120}?성명\s*[:：]\s*([가-힣]{2,4})\s*\(([^)]+)\)", src)
        if m:
            result["officer"] = {"name": m.group(1), "title": m.group(2), "source": "privacy_policy"}
            break
        m2 = re.search(r"개인정보(?:보호|관리|취급)(?:보호)?책임자\s*[:：]\s*([가-힣]{2,4})", src)
        if m2:
            result["officer"] = {"name": m2.group(1), "title": None, "source": "page"}
            break
    return result


def extract_privacy_officer(html: str) -> dict | None:
    soup = BeautifulSoup(html, "html.parser")
    text = soup.get_text("\n", strip=True)
    m = re.search(r"성명\s*[:：]\s*([가-힣]{2,4})\s*\(([^)]{1,20})\)", text)
    if m:
        return {"name": m.group(1), "title": m.group(2), "source": "privacy_policy"}
    m = re.search(r"개인정보(?:보호|관리|취급)(?:보호)?책임자[^\n]{0,80}?([가-힣]{2,4})\s*\(([^)]{1,20})\)", text)
    if m:
        return {"name": m.group(1), "title": m.group(2), "source": "privacy_policy"}
    return None


def is_same_person(officer: dict | None, ceo: str | None) -> bool:
    """겸직 판정: 책임자 == 대표 (SKILL 교훈: 대표 2건, 실무 1건 겸직 확인됨)."""
    return bool(officer and ceo and officer.get("name") == ceo)


def find_company(url: str, company: str = "", brand: str = "") -> dict:
    rec = {"company": company or urlparse(url).netloc, "brand": brand, "url": url,
           "emails": [], "phones": [], "officer": None, "form_links": [],
           "ceo": None, "biz_no": None, "method": None, "status": "failed", "email_pages": []}

    visited, cached, best = set(), {}, {}

    def visit(target, browser=False):
        key = page_key(target)
        cache_key = target, browser
        if cache_key in cached:
            return cached[cache_key]
        if key not in visited and len(visited) >= MAX_PAGES:
            return None, target
        visited.add(key)
        result = (render if browser else fetch)(target)
        cached[cache_key] = result
        if result[0]:
            cached.setdefault((result[1], browser), result)
        return result

    html = final = None
    for u in normalize_url(url):  # https → http 재시도
        html, final = visit(u)
        if html:
            rec["method"] = "static"
            break
    if html:
        text = BeautifulSoup(html, "html.parser").get_text(" ", strip=True)
        if looks_blocked(html, text):
            html = None  # 렌더링 전환

    if not html:
        html, final = visit(normalize_url(url)[0], browser=True)  # SPA/차단 → Playwright 전환
        if html:
            rec["method"] = "rendered"

    if not html:
        # 폴백이 발견한 서브페이지 패턴 시도(역전파) — 메인만으로 부족할 때 서브페이지 훑기
        base = final or url
        for hint in SUBPAGE_HINTS:
            cand = urljoin(base, hint)
            sh, sfinal = visit(cand)
            if sh:
                stext = BeautifulSoup(sh, "html.parser").get_text(" ", strip=True)
                if len(stext) > MIN_TEXT_LEN and not looks_blocked(sh, stext):
                    html, final = sh, sfinal
                    rec["method"] = "subpage"
                    break

    if not html:
        rec["status"] = "blocked_or_spa"  # 캡차 가능성: 사람 확인 단계로 분기
        return rec

    parsed = parse_page(html, final)
    page_evidence(html, final, best)
    rec.update({k: parsed[k] for k in ("emails", "phones", "form_links", "ceo", "biz_no") if parsed.get(k)})
    if parsed.get("email_on_page"):
        rec["email_pages"].append(final or url)

    # 개인정보처리방침: 링크 href뿐 아니라 **메인 페이지 본문에 방침 전문이 포함된 경우**(모달·아코디언)도 처리 — 두찜 사례
    officer = None
    if parsed.get("privacy_url"):
        phtml, _ = visit(parsed["privacy_url"])
        if phtml:
            text = BeautifulSoup(phtml, "html.parser").get_text(" ", strip=True)
            if len(text) < MIN_TEXT_LEN:
                phtml, _ = visit(parsed["privacy_url"], browser=True)  # 방침 페이지도 SPA면 렌더링
                text = BeautifulSoup(phtml, "html.parser").get_text(" ", strip=True) if phtml else ""
        else:
            phtml, _ = visit(parsed["privacy_url"], browser=True)
            text = BeautifulSoup(phtml, "html.parser").get_text(" ", strip=True) if phtml else ""
        if text and len(text) >= MIN_TEXT_LEN:
            officer = extract_privacy_officer(phtml)

    # 방침 본문이 메인 HTML에 포함된 경우 (javascript:void(0) 모달)
    if not officer:
        officer = extract_privacy_officer(html)

    if officer:
        rec["officer"] = officer

    # 서브페이지 병행 탐색: 이메일·전화가 비었으면 폴백 발견 패턴 URL을 추가 조회 (excluded 포함하여 판단)
    if not rec["emails"] and not rec["phones"]:
        base = final or url
        for hint in SUBPAGE_HINTS:
            cand = urljoin(base, hint)
            sh, _ = visit(cand)
            if not sh:
                continue
            sp = parse_page(sh, cand)
            if sp.get("email_on_page") and cand not in rec["email_pages"]:
                rec["email_pages"].append(cand)
            for e in sp["emails"]:
                if e["email"] not in [x["email"] for x in rec["emails"]]:
                    rec["emails"].append(e)
            # 서브페이지에서 제외 등급 이메일 발견 시 기록만 유지(수동 확인 대상)
            for ex in sp.get("excluded_emails", []):
                rec.setdefault("excluded_emails", [])
                if ex["email"] not in [x["email"] for x in rec["excluded_emails"]]:
                    rec["excluded_emails"].append(ex)
            for p in sp["phones"]:
                if p not in rec["phones"]:
                    rec["phones"].append(p)
            if sp.get("officer") and not rec.get("officer"):
                rec["officer"] = sp["officer"]
            if rec["emails"] or rec["phones"] or rec.get("excluded_emails") or rec["email_pages"]:
                rec["status"] = "ok"
                rec["method"] = rec.get("method", "static") + "+subpage"
                break

    if not rec["officer"] and parsed.get("officer"):
        rec["officer"] = parsed["officer"]

    # 겸직 판정
    if is_same_person(rec.get("officer"), rec.get("ceo")):
        rec["officer"]["dual_role"] = True

    # 최종 판정: 서브페이지 탐색 결과 반영 후 재평가
    rec["status"] = "ok" if (rec["emails"] or rec["phones"] or rec["officer"] or rec["email_pages"]) else "no_contact_found"
    pending = [(priority, 1, target) for target, priority in evidence_links(html, final)]
    scanned = {page_key(final)}
    while pending:
        pending.sort(key=lambda item: item[:2])
        _, depth, target = pending.pop(0)
        key = page_key(target)
        if key in scanned:
            continue
        if key not in visited and len(visited) >= MAX_PAGES:
            break
        scanned.add(key)
        body, actual = visit(target)
        if body and site_host(actual) != site_host(final):
            continue
        if not body or looks_blocked(body, BeautifulSoup(body, "html.parser").get_text(" ", strip=True)):
            dynamic, dynamic_url = visit(target, browser=True)
            if dynamic:
                body, actual = dynamic, dynamic_url
        if not body or site_host(actual) != site_host(final):
            continue
        scanned.add(page_key(actual))
        page_evidence(body, actual, best)
        if depth < 2:
            pending.extend((priority, depth + 1, link) for link, priority in evidence_links(body, actual))

    rec["evidence"] = {signal: f"{snippet} | {source}" for signal, (_, snippet, source) in best.items()}
    return rec


# 입력 CSV 컬럼: 영문(url/company/brand) 또는 lead-collector 결과의 한글 컬럼 둘 다 받는다
COL_URL = ("url", "홈페이지")
COL_COMPANY = ("company", "가맹본부(회사)")
COL_BRAND = ("brand", "브랜드")


def url_key(url: str) -> str:
    """같은 사이트인지 비교하는 키: 도메인(대소문자 구분 없음)만 소문자로, 경로는 그대로, 끝의 '/'와 공백 제거.
    http://WWW.Example.com/ 과 http://www.example.com 은 같은 키, /Brand 와 /brand 는 다른 키."""
    u = re.sub(r"\s+", "", url or "")
    p = urlparse(u if "://" in u else "http://" + u)
    return f"{p.scheme.lower()}://{p.netloc.lower()}{p.path.rstrip('/')}" + (f"?{p.query}" if p.query else "")


def pick(r: dict, names: tuple) -> str:
    for n in names:
        v = (r.get(n) or "").strip()
        if v:
            return v
    return ""


def safe_name(s: str) -> str:
    return re.sub(r'[\\/:*?"<>|]', "_", s).strip() or "unknown"


def main():
    import argparse
    ap = argparse.ArgumentParser(description="프랜차이즈 본사 컨택 입구 자동 탐색기")
    ap.add_argument("infile", help="입력 CSV (lead-collector 결과 또는 url/company/brand 컬럼)")
    ap.add_argument("--no-email", action="store_true", help="이메일 주소는 읽지 않음 (전화·책임자·문의 폼만)")
    ap.add_argument("--workers", type=int, default=1, help="동시에 방문할 사이트 수 (기본 1)")
    args = ap.parse_args()
    if args.no_email:
        os.environ["FIND_CONTACTS_NO_EMAIL"] = "1"
        global NO_EMAIL
        NO_EMAIL = True
    infile = pathlib.Path(args.infile)
    outdir = pathlib.Path(config.OUTPUT_DIR)
    outdir.mkdir(exist_ok=True)
    rows = list(csv.DictReader(open(infile, encoding="utf-8-sig")))
    cols = set(rows[0].keys()) if rows else set()
    if not cols & set(COL_URL):
        sys.exit(f"입력 CSV에 홈페이지 컬럼이 없습니다 ({' 또는 '.join(COL_URL)} 필요). 현재 컬럼: {sorted(cols)}")
    skip_cols = {c.lower() for c in COL_URL + COL_COMPANY + COL_BRAND}
    pre = {}   # --workers > 1: 고유 홈페이지를 먼저 병렬로 방문
    if args.workers > 1:
        from concurrent.futures import ProcessPoolExecutor
        jobs = {}
        for r in rows:
            u = pick(r, COL_URL)
            if u:
                jobs.setdefault(url_key(u), (u, pick(r, COL_COMPANY), pick(r, COL_BRAND)))
        print(f"고유 홈페이지 {len(jobs):,}곳을 {args.workers}개씩 동시에 방문합니다" + (" (이메일 제외)" if NO_EMAIL else ""), flush=True)
        with ProcessPoolExecutor(max_workers=args.workers) as ex:
            futs = {k: ex.submit(find_company, *v) for k, v in jobs.items()}
            for i, (k, f_) in enumerate(futs.items(), 1):
                try:
                    pre[k] = f_.result()
                except Exception as e:  # noqa: BLE001
                    u, c_, b_ = jobs[k]
                    pre[k] = {"company": c_, "brand": b_, "url": u, "emails": [], "phones": [], "officer": None,
                              "form_links": [], "ceo": None, "biz_no": None, "method": None, "status": f"error: {e}"[:80]}
                if i % 50 == 0:
                    print(f"  … {i:,}/{len(jobs):,}", flush=True)
    summary, done, n_skip = [], {}, 0
    for r in rows:
        url = pick(r, COL_URL)
        if not url:
            n_skip += 1
            continue
        company, brand = pick(r, COL_COMPANY), pick(r, COL_BRAND)
        key = url_key(url)
        if key not in done:
            done[key] = pre.get(key) or find_company(url, company, brand)
        # 같은 홈페이지는 한 번만 방문하되, 회사명·브랜드·주소는 이 행의 값으로 (다른 회사 행에 앞 행 값이 붙지 않게, PR #2)
        rec = dict(done[key], company=company or urlparse(url).netloc, brand=brand, url=url)
        # 상세 근거 파일: 브랜드관리번호가 있으면 그걸로 (회사명이 같아도 덮어쓰지 않게)
        fname = safe_name((r.get("브랜드관리번호") or "").strip() or f"{rec['company']}_{brand}")
        (outdir / f"{fname}.json").write_text(json.dumps(rec, ensure_ascii=False, indent=2), encoding="utf-8")
        # 시트 반영용 8컬럼 (sheet-column-spec.md 스펙)
        src_urls = sorted({s.get("url", "") for e in rec["emails"] if isinstance(e.get("source"), dict) and e["source"].get("url")} |
                          {rec.get("url", "")})
        # 입력 CSV의 회사명·브랜드·URL 외 컬럼(관리번호 등)은 컬럼명 그대로 결과에 따라붙임 (빈 값도 유지)
        passthrough = {k: (r.get(k) or "").strip() for k in r.keys() if k and k.strip().lower() not in skip_cols}
        summary.append({
            "자동화_상태": {"ok": "ok", "no_contact_found": "no_contact", "blocked_or_spa": "blocked"}.get(rec["status"], rec["status"]),
            "자동화_전화": "; ".join(rec["phones"][:3]),
            "자동화_이메일": "; ".join(e["email"] for e in rec["emails"]),
            "자동화_책임자": ((rec["officer"] or {}).get("name", "") + (" (" + (rec["officer"] or {}).get("title", "") + ")" if (rec["officer"] or {}).get("title") else "")) or "",
            "자동화_사업자번호": rec.get("biz_no") or "",
            "자동화_문의URL": "; ".join(rec["form_links"][:2]),
            "자동화_이메일페이지": "; ".join(rec.get("email_pages", [])[:2]),   # 이메일이 적힌 페이지 (주소는 저장 안 함)
            "자동화_교육근거": rec.get("evidence", {}).get("education", ""),
            "자동화_지원근거": rec.get("evidence", {}).get("support", ""),
            "자동화_출처": "; ".join(u for u in src_urls if u)[:300],
            "자동화_실행일": datetime.date.today().isoformat(),
            # 내부용 (시트 미반영, 연동 참고)
            "company": rec["company"], "brand": brand, "method": rec["method"],
            "dual_role": (rec["officer"] or {}).get("dual_role", ""), "ceo": rec.get("ceo"),
        })
        for column, value in passthrough.items():   # 입력 CSV 컬럼이 결과 컬럼을 덮어쓰지 않게 (PR #2)
            summary[-1].setdefault(column, value)
        if args.workers <= 1:
            print(f"[{rec['status']}] {rec['company']} / {brand} method={rec['method']} emails={len(rec['emails'])} officer={rec['officer'] and rec['officer']['name']}")
    if n_skip:
        print(f"(홈페이지가 비어 있어 건너뛴 행: {n_skip}개)")
    if not summary:
        sys.exit("처리한 행이 없습니다. 입력 CSV의 홈페이지 컬럼에 값이 있는지 확인하세요.")
    fields = list(dict.fromkeys(k for s_ in summary for k in s_))   # 모든 행의 컬럼을 합침 (첫 행에 없는 컬럼도 포함)
    with open(outdir / "summary.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=fields, restval="")
        w.writeheader(); w.writerows(summary)
    from collections import Counter
    print(f"\n완료: {len(summary)}곳 (방문 {len(done)}곳) → {outdir.as_posix()}/summary.csv")
    print("상태:", dict(Counter(x["자동화_상태"] for x in summary)))


if __name__ == "__main__":
    main()

"""공식 홈페이지 HTML에서 가맹점 운영 근거를 찾는다."""

import re
from urllib.parse import urljoin, urlsplit, urlunsplit

from bs4 import BeautifulSoup

from sources import ApiError, fetch_public_html

SIGNALS = (
    ("점주 운영 교육 상태", "교육 근거 문구", "교육 근거 URL"),
    ("현장·운영 지원 상태", "지원 근거 문구", "지원 근거 URL"),
)
EVIDENCE_COLUMNS = [column for signal in SIGNALS for column in signal]

EDUCATION = re.compile(r"교육|실습|연수")
EDUCATION_FEE = re.compile(r"교육\s*비(?:용)?")
EDUCATION_CONTEXT = re.compile(r"점주|가맹점|조리|위생|발주|매장\s*운영|현장\s*교육|본사[\s의]*교육|직원\s*교육|음료\s*제조")
SUPPORT = re.compile(r"[슈수]퍼\s*바이[저져징]|바이[저져]|(?<![A-Za-z])SV(?![A-Za-z])|코칭|"
                     r"(?:현장|오픈|개점|운영)\s*(?:지원|관리|점검)|매장\s*(?:방문|점검)|지속적인\s*본사\s*관리", re.I)
SUPPORT_CONTEXT = re.compile(r"지원|방문|점검|관리|지도|케어|코칭|바이징|서포트")
LINK_SKIP = re.compile(r"(?:^|[/_=-])(?:logout|login|delete|register|download|admin)(?:[/?&_.=-]|$)|"
                       r"\.(?:pdf|zip|jpg|jpeg|png|gif|svg|mp[34]|xlsx?|docx?)$", re.I)


def normalize_url(value):
    raw = str(value or "").strip()
    if not raw or any(c.isspace() for c in raw):
        return None
    try:
        url = urlsplit(raw if "://" in raw else "https://" + raw)
        if (url.scheme not in ("http", "https") or not url.hostname or "." not in url.hostname
                or url.username is not None or url.port not in (None, 80, 443)):
            return None
        return urlunsplit((url.scheme, url.netloc.lower(), url.path or "/", url.query, ""))
    except ValueError:
        return None


def _host(url):
    host = urlsplit(url).hostname
    return host[4:] if host.startswith("www.") else host


def _links(page, url):
    links = {}
    for tag in page.select("a[href]"):
        href = tag["href"].strip()
        if not href or href.startswith("#"):
            continue
        try:
            absolute = urljoin(url, href)
            parts = urlsplit(absolute)
        except ValueError:
            continue
        if parts.scheme not in ("http", "https") or LINK_SKIP.search(parts.path + ("?" + parts.query if parts.query else "")):
            continue
        target = normalize_url(absolute)
        if target and target != url and _host(target) == _host(url):
            links.setdefault(target, None)
    return links


def _blocks(page):
    for tag in page.select("script, style, nav, header, footer, noscript, template, form"):
        tag.decompose()
    blocks = []
    for tag in page.select("p, li, tr, dd, h1, h2, h3, h4, div"):
        if tag.name == "div" and tag.find(["div", "p", "li", "tr", "h1", "h2", "h3", "h4", "dd"]):
            continue
        text = " ".join(" ".join(tag.stripped_strings).split())
        if len(text) >= 8 and re.search("[가-힣]", text):
            blocks.append(text)
    return list(dict.fromkeys(blocks))


def _strength(text, signal):
    if signal == 0:
        if not EDUCATION.search(text):
            return 0
        return 2 if EDUCATION.search(EDUCATION_FEE.sub("", text)) and EDUCATION_CONTEXT.search(text) else 1
    if not SUPPORT.search(text):
        return 0
    context = re.search(r"매장|가맹점|점주|오픈|개점|현장", text)
    return 2 if context and SUPPORT_CONTEXT.search(text) else 1


def empty_evidence(status):
    return {key: status if index == 0 else None
            for signal in SIGNALS for index, key in enumerate(signal)}


def crawl_evidence(start_url):
    """시작 페이지와 동일 호스트의 1단계 링크에서 신호별 대표 근거를 찾는다."""
    url = normalize_url(start_url)
    if not url:
        return empty_evidence("수집 불가")
    host = _host(url)
    try:
        url, html = fetch_public_html(url, host)
    except ApiError:
        return empty_evidence("수집 불가")

    first = BeautifulSoup(html, "html.parser")
    links = _links(first, url)
    best = [(0, None, None), (0, None, None)]
    has_text = False
    failed = False

    def examine(page, source_url):
        nonlocal has_text
        blocks = _blocks(page)
        has_text |= bool(blocks)
        for block in blocks:
            # 긴 목록은 앞부분만 보여주고, 실제 표현이 잘린 경우에는 표시하지 않는다.
            excerpt = block[:500].strip()
            for i in range(len(SIGNALS)):
                strength = _strength(excerpt, i)
                if strength > best[i][0]:
                    best[i] = (strength, excerpt, source_url)

    examine(first, url)
    visited = {url}
    for link in links:
        if link in visited:
            continue
        try:
            page_url, html = fetch_public_html(link, host)
        except ApiError:
            failed = True
            continue
        if page_url not in visited:
            examine(BeautifulSoup(html, "html.parser"), page_url)
            visited.add(page_url)

    missing = "본문 부족" if not has_text else ("일부 수집 실패" if failed else "수집 범위 내 미발견")
    out = empty_evidence(missing)
    for (status, snippet, source), (strength, text, page_url) in zip(SIGNALS, best):
        if strength:
            if text.startswith(("=", "+", "-", "@")):
                text = "'" + text  # 웹 본문을 Excel에서 수식으로 해석하지 않도록 한다.
            out.update({status: "근거 확인" if strength == 2 else "검토 필요",
                        snippet: text, source: page_url})
    return out

"""정제·매칭·집계·홈페이지 판별 로직 (외부 호출 없음 → 단독 테스트 가능)."""

import difflib
import re
from urllib.parse import urlparse

import config

# ---------------------------------------------------------------------------
# 이름 정규화
# ---------------------------------------------------------------------------

CORP_TOKENS = ["주식회사", "유한회사", "(주)", "㈜", "(유)", "(사)", "(재)", "주)", "(주"]


def norm_company(name):
    """회사명 정규화: 법인 표기·괄호·공백·특수문자 제거, 소문자."""
    if not name:
        return ""
    s = str(name)
    for t in CORP_TOKENS:
        s = s.replace(t, "")
    s = re.sub(r"[\s\.\,\-_·&'\"/]", "", s)
    s = re.sub(r"[()\[\]{}]", "", s)
    return s.lower()


def norm_brand(name, drop_paren=True):
    """브랜드명 정규화. drop_paren=True면 괄호 안 영문 병기 등을 제거."""
    if not name:
        return ""
    s = str(name)
    if drop_paren:
        s = re.sub(r"\([^)]*\)", "", s)
    return norm_company(s)


def split_brands(cell):
    """'원할머니, 박가부대' 처럼 한 칸에 여러 브랜드가 적힌 경우 분리."""
    if not cell:
        return []
    return [b.strip() for b in re.split(r"[,/\n]", str(cell)) if b.strip()]


# ---------------------------------------------------------------------------
# 주소 → 대분류
# ---------------------------------------------------------------------------

REGION_MAP = [
    ("서울", "서울"), ("부산", "부산"), ("대구", "대구"), ("인천", "인천"), ("광주", "광주"),
    ("대전", "대전"), ("울산", "울산"), ("세종", "세종"), ("경기", "경기"), ("강원", "강원"),
    ("충청북", "충청"), ("충북", "충청"), ("충청남", "충청"), ("충남", "충청"),
    ("전라북", "전라"), ("전북", "전라"), ("전라남", "전라"), ("전남", "전라"),
    ("경상북", "경상"), ("경북", "경상"), ("경상남", "경상"), ("경남", "경상"), ("제주", "제주"),
]


def address_to_region(addr):
    """기존 영업 시트 표기(서울/경기/충청/전라/경상...)에 맞춘 대분류."""
    if not addr:
        return None
    head = str(addr).strip()[:6]
    for key, val in REGION_MAP:
        if head.startswith(key):
            return val
    return None


# ---------------------------------------------------------------------------
# 매장수 집계 (지역별 행 → 브랜드 1행)
# ---------------------------------------------------------------------------

def _num(v):
    try:
        return int(float(str(v).replace(",", "")))
    except (TypeError, ValueError):
        return None


def aggregate_store_counts(rows):
    if not rows:
        return {}
    nat = config.STORE_COUNT_API.get("nationwide_region_value")
    nat_values = [nat] if nat is not None else ["전체", "전국", "합계", "계", "총계"]
    nat_rows = [r for r in rows if str(r.get("region") or "").strip() in nat_values]
    if nat_rows:  # 합계 행이 있으면 그것만 사용 (지역행과 합산하면 두 배가 됨)
        rows = nat_rows[:1]
    fr = [_num(r.get("franchise_cnt")) for r in rows]
    di = [_num(r.get("direct_cnt")) for r in rows]
    to = [_num(r.get("total_cnt")) for r in rows]
    franchise = sum(x for x in fr if x is not None) if any(x is not None for x in fr) else None
    direct = sum(x for x in di if x is not None) if any(x is not None for x in di) else None
    total = sum(x for x in to if x is not None) if any(x is not None for x in to) else None
    if total is None and (franchise is not None or direct is not None):
        total = (franchise or 0) + (direct or 0)
    first = rows[0]
    ind_l, ind_m = first.get("industry_l"), first.get("industry_m")
    industry = " > ".join([x for x in (ind_l, ind_m) if x]) or None
    return {
        "가맹점수": franchise, "직영점수": direct, "매장수 (개)": total, "업종": industry,
        "_brand_name": first.get("brand_name"), "_hq_name": first.get("hq_name"),
    }


# ---------------------------------------------------------------------------
# 홈페이지 판별
# ---------------------------------------------------------------------------

def domain_of(url):
    if not url:
        return ""
    try:
        host = urlparse(url if "://" in url else "http://" + url).netloc.lower()
    except ValueError:
        return ""
    return host[4:] if host.startswith("www.") else host


NEWS_DOMAIN = re.compile(r"news|ilbo|daily|times|press|media|journal|herald|economy|biz\.|tribune|sisa|ytn|kbs|mbc|sbs|jtbc")


def is_blocked(url):
    d = domain_of(url)
    if (not d) or any(d == b or d.endswith("." + b) for b in config.BLOCKED_DOMAINS):
        return True
    return bool(NEWS_DOMAIN.search(d.split(".")[0] if d.count(".") <= 1 else d.rsplit(".", 2)[0]))  # 언론사 사이트


def root_url(url):
    p = urlparse(url if "://" in url else "http://" + url)
    return f"{p.scheme}://{p.netloc}/"


def pick_homepage(brand, hq, local_items, web_items, *, keep_path=False):
    """
    지역·웹문서 검색 결과에서 공식 홈페이지 후보를 고른다.
    반환: (url, 상태) — 상태: 검증됨 / 후보(확인필요) / 미발견
    """
    nb, nh = norm_brand(brand), norm_company(hq)
    cands = {}

    def add(url, title, src):
        if not url or is_blocked(url):
            return
        d = domain_of(url)
        c = cands.setdefault(d, {"url": root_url(url), "original": url, "score": -1, "src": set()})
        c["src"].add(src)
        t = norm_brand(title)
        path_depth = len([x for x in urlparse(url).path.split("/") if x])
        score = 0
        if nb and nb in t:
            score += 2
        if nh and nh in t:
            score += 1
        if path_depth <= 1:
            score += 1
        if score > c["score"] or (score == c["score"] and path_depth and not urlparse(c["original"]).path.strip("/")):
            c["score"] = score
            c["original"] = url

    for it in local_items or []:
        add(it.get("link"), it.get("title"), "local")
    for it in web_items or []:
        add(it.get("link"), it.get("title"), "web")

    if not cands:
        return None, "미발견"
    for c in cands.values():
        c["score"] += len(c["src"])  # 지역·웹문서 양쪽에서 나오면 가산
    best = max(cands.values(), key=lambda c: c["score"])
    status = "검증됨" if (best["score"] >= 4 and len(best["src"]) == 2) else "후보(확인필요)"
    return best["original" if keep_path else "url"], status


# ---------------------------------------------------------------------------
# 브랜드 매칭 (기존 시트 ↔ 공정위 마스터)
# ---------------------------------------------------------------------------

def build_brand_index(master_rows):
    idx = {}
    for r in master_rows:
        for key in {norm_brand(r.get("brand_name")), norm_brand(r.get("brand_name"), drop_paren=False)}:
            if key:
                idx.setdefault(key, []).append(r)
    return idx


def match_brand(brand, hq, index, fuzzy_cutoff=0.88):
    """반환: (마스터 행 or None, 매칭방식)"""
    keys = [norm_brand(brand), norm_brand(brand, drop_paren=False)]
    for k in keys:
        if k in index:
            rows = index[k]
            if len(rows) == 1:
                return rows[0], "정확"
            nh = norm_company(hq)  # 같은 브랜드명 여러 개 → 본부명으로 구분
            for r in rows:
                if nh and (nh in norm_company(r.get("hq_name")) or norm_company(r.get("hq_name")) in nh):
                    return r, "정확(본부명)"
            return rows[0], "중복후보(확인필요)"
    k = keys[0]
    if k:
        close = difflib.get_close_matches(k, list(index.keys()), n=1, cutoff=fuzzy_cutoff)
        if close:
            return index[close[0]][0], f"유사({close[0]})"
    return None, "매칭실패"


# ---------------------------------------------------------------------------
# 작년 대비 사명 변경 · 본부 이관 · 브랜드명 변경
# ---------------------------------------------------------------------------

def fmt_brno(brno):
    """'2148881745' → '214-88-81745'"""
    d = re.sub(r"\D", "", str(brno or ""))
    return f"{d[:3]}-{d[3:5]}-{d[5:]}" if len(d) == 10 else (str(brno) if brno else None)


def _same_company_name(a, b):
    """괄호 속 영문 병기·법인 표기 차이는 같은 이름으로 본다. 예) (주)큐아이그룹(Qi-group) = (주)큐아이그룹"""
    return norm_brand(a) == norm_brand(b)


def detect_changes(cur, prev):
    """
    cur, prev: 같은 브랜드관리번호의 올해/작년 브랜드 행 (brand_name, hq_name, brno)
    반환: {"이전 가맹본부": "(주)바탕 (214-88-81745)" or None, "이전 브랜드": "따봉찜닭" or None}
      - 사업자번호가 다르면 본부 이관 → 이전 가맹본부 기록
      - 사업자번호가 같고 회사명이 다르면 사명 변경 → 이전 가맹본부 기록
      - 브랜드명이 다르면 → 이전 브랜드 기록
    """
    out = {"이전 가맹본부": None, "이전 브랜드": None}
    if not prev:
        return out
    moved = prev.get("brno") and cur.get("brno") and str(prev["brno"]) != str(cur["brno"])
    renamed = not _same_company_name(prev.get("hq_name"), cur.get("hq_name"))
    if moved or renamed:
        out["이전 가맹본부"] = f"{prev.get('hq_name')} ({fmt_brno(prev.get('brno'))})"
    if norm_brand(prev.get("brand_name")) != norm_brand(cur.get("brand_name")):
        out["이전 브랜드"] = prev.get("brand_name")
    return out


def add_previous_names(index, master_rows, prev_by_no):
    """영업 시트에 옛 브랜드명이 적혀 있어도 찾을 수 있게, 작년 브랜드명 → 올해 행을 색인에 추가."""
    for r in master_rows:
        p = prev_by_no.get(str(r.get("brand_no")))
        if p and norm_brand(p.get("brand_name")) != norm_brand(r.get("brand_name")):
            for key in {norm_brand(p.get("brand_name")), norm_brand(p.get("brand_name"), drop_paren=False)}:
                if key and key not in index:
                    index[key] = [r]
    return index


# ---------------------------------------------------------------------------
# 3개월 재수집 시 변경 감지
# ---------------------------------------------------------------------------

TRACKED = ["가맹본부(회사)", "홈페이지", "주소", "업종", "매장수 (개)", "직영점수", "가맹점수"]


def diff_rows(new, old):
    if old is None:
        return "신규"
    changes = []
    for col in TRACKED:
        a, b = old.get(col), new.get(col)
        a = None if a in ("", "nan") or (isinstance(a, float) and a != a) else a
        b = None if b in ("", "nan") or (isinstance(b, float) and b != b) else b
        if str(a) != str(b) and not (_num(a) is not None and _num(a) == _num(b)):
            changes.append(f"{col}: {a} → {b}")
    return "; ".join(changes) if changes else ""

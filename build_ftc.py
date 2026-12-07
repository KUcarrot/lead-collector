"""
공정위 API 3개를 칼럼 하나도 빼지 않고 받아 브랜드 1개당 1줄로 붙인다 → output/ftc.csv

  python build_ftc.py 2026 2025 --fill 2024   # 2025 바탕에 2026 덮어쓰기 + 매장 수 빈칸만 2024로 채움 (12/4 결정)
  python build_ftc.py 2026 2025   # 2025를 바탕으로 2026 값을 덮어씀
  python build_ftc.py 2025        # 한 해만
  python build_ftc.py auto        # collect.py --year auto 와 같은 방식 (가장 최근 해 자동 선택)
  python build_ftc.py             # 기준년도 = config.BASE_YEAR

  여러 해를 주면 앞에 쓴 해가 우선(덮어씀). 새 해 값이 빈칸이면 이전 해 값 유지, 이전 해에만 있는 브랜드도 유지
  → 덮어쓴 줄의 '가맹사업기준년도'는 새 해로 바뀐다
  --fill 뒤의 해는 브랜드를 추가하지 않고, 매장 수가 빈 줄만 채운다 (회계년도도 그 값의 해로)

붙이는 기준
  - 브랜드 목록 + 가맹본부 일반정보: 사업자등록번호(brno)
  - 브랜드 목록 + 가맹점·직영점: 브랜드관리번호(brandMnno)
    · 가맹점·직영점은 지역별 여러 줄 → 기존 방식(transform.aggregate_store_counts)과 같이
      '전체' 줄만 쓰고, 없으면 지역별 숫자를 더한다
  - 같은 칼럼이 여러 API에 있으면 하나만 남긴다 (브랜드 목록 값 우선, 빈칸만 다른 API 값으로 채움)
  - 같은 브랜드관리번호에 본부가 2곳 이상인 브랜드 (지은님 규칙, 12/4)
    1. 브랜드명이 다르면 → 2줄 유지
    2. 사업자번호가 같으면 → 나중 JNG 번호로 1줄
    3. 다르면 국세청 사업자 상태조회 → 한쪽만 폐업이면 살아 있는 쪽 1줄, 폐업 쪽은 '이전 가맹본부' 칸에
    4. 둘 다 계속사업자면 → 2줄 + 비고 '본부 확인필요' (사람이 확인)
       규칙에 없는 경우(휴업, 둘 다 폐업, 조회 실패)도 지우지 않고 4번처럼 2줄 + '본부 확인필요'
    5. (4번 중) 대표자 같음 + 개인·법인 짝 + 법인 사업자등록일이 더 나중 → 법인 1줄,
       개인은 '이전 가맹본부' 칸, 비고 '개인→법인 전환으로 정리' (12/4 지은님 OK)
    본부 2곳 이상 브랜드 줄에는 '사업자상태' 칸에 국세청 조회 결과를 남긴다 (어떤 경우였는지 확인용)
    국세청 API: 공공데이터포털 15081808 활용신청 필요 (인증키는 DATA_GO_KR_KEY 그대로)
"""
import os
import re
import sys
import time
from urllib.parse import unquote

import pandas as pd
import requests
from dotenv import load_dotenv

import config
import sources
from dump_apis import KOREAN

NATIONWIDE = ["전체", "전국", "합계", "계", "총계"]  # transform.aggregate_store_counts 와 같은 값
COUNT_COLS = ["frcsCnt", "dmsCnt", "allFrcsDmsCnt"]


def newest_year():
    """올해 정보공개서 브랜드가 1건이라도 있으면 올해, 아니면 작년."""
    import datetime as _dt
    api = config.BRAND_MASTER_API
    this = _dt.date.today().year
    try:
        n = sources.count_rows(api["url"], {api["year_param"]: this, **api["extra_params"]})
    except sources.ApiError:
        n = 0
    year = this if n else this - 1
    print(f"  기준년도 자동: {this}년 브랜드 {n:,}개 → {year}년부터")
    return year


def get_years():
    """'2026 2025 --fill 2024' → ([2026, 2025], [2024])"""
    args = sys.argv[1:] or [str(config.BASE_YEAR)]
    fill = []
    if "--fill" in args:
        i = args.index("--fill")
        args, fill = args[:i], args[i + 1:]
    # 'auto' = 브랜드 목록이 1건이라도 있는 가장 최근 해, 'auto-1' = 그 전 해
    # (자동 실행용: auto auto-1 --fill auto-2 → 지금이면 2026 2025 --fill 2024)
    latest = None

    def year(a):
        nonlocal latest
        m = re.fullmatch(r"auto(?:-(\d+))?", a.lower())
        if not m:
            return int(a)
        latest = latest or newest_year()
        return latest - int(m.group(1) or 0)
    years, fill = [year(a) for a in args], [year(a) for a in fill]
    return years, fill


def fetch(api, year):
    # dtype=object: 빈칸이 섞인 숫자 칸이 35 → 35.0 으로 바뀌지 않게
    rows = sources.data_go_kr_get(api["url"], {api["year_param"]: year})
    df = pd.DataFrame(rows, dtype=object).astype("string")
    # API가 값 대신 빈 글자("")를 주는 칸이 있음 → 빈칸(NA)으로 통일해야 이전 해 값으로 채워진다
    return df.mask(df.apply(lambda s: s.str.strip() == "").fillna(False))


def one_row_per_brand(store):
    """지역별 여러 줄 → 브랜드·본부당 1줄 ('전체' 줄 우선, 없으면 지역 합산)"""
    keys = ["brandMnno", "jnghdqrtrsMnno"]
    is_nat = store["areaNm"].str.strip().isin(NATIONWIDE)
    nat = store[is_nat].drop_duplicates(keys)
    rest = store[~store.set_index(keys).index.isin(nat.set_index(keys).index)]
    if len(rest):
        nums = rest[keys + COUNT_COLS].copy()
        for c in COUNT_COLS:
            nums[c] = pd.to_numeric(nums[c], errors="coerce")
        summed = nums.groupby(keys, as_index=False)[COUNT_COLS].sum(min_count=1)
        summed[COUNT_COLS] = summed[COUNT_COLS].astype("Int64")  # 합산 결과도 35.0 이 아니라 35
        first = rest.drop(columns=COUNT_COLS).drop_duplicates(keys)
        rest = first.merge(summed, on=keys, how="left").astype("string")
    print(f"  가맹점·직영점: '전체' 줄 {len(nat):,}개 / 지역 합산 {len(rest):,}개")
    return pd.concat([nat, rest], ignore_index=True).drop(columns=["areaNm"])


def merge_keep_one(left, right, on):
    """같은 칼럼은 하나만: 왼쪽 값 우선, 왼쪽이 빈칸이면 오른쪽 값"""
    same = [c for c in right.columns if c in left.columns and c not in on]
    m = left.merge(right, on=on, how="left", suffixes=("", "__r"))
    for c in same:
        m[c] = m[c].where(m[c].notna() & (m[c].str.strip() != ""), m[f"{c}__r"])
    return m.drop(columns=[f"{c}__r" for c in same])


NTS_URL = "https://api.odcloud.kr/api/nts-businessman/v1/status"


def nts_status(brnos):
    """국세청 사업자 상태조회 → {사업자번호: '계속사업자'/'휴업자'/'폐업자'/''} (1회 100건)"""
    key = unquote((os.environ.get("DATA_GO_KR_KEY") or "").strip().strip('"').strip("'"))
    out = {}
    brnos = sorted({str(b) for b in brnos})
    for i in range(0, len(brnos), 100):
        for attempt in range(4):   # 응답이 늦거나 일시 오류면 잠깐 쉬고 다시 (최대 3번 재시도)
            try:
                r = sources.SESSION.post(NTS_URL, params={"serviceKey": key},
                                         json={"b_no": brnos[i:i + 100]}, timeout=60)
            except requests.RequestException:
                r = None
            if r is not None and r.status_code == 200:
                break
            if attempt == 3:
                detail = f"HTTP {r.status_code}: {r.text[:300]}" if r is not None else "응답 없음"
                raise sources.ApiError(f"국세청 상태조회 실패 ({i:,}번째부터 100건): {detail}")
            time.sleep(5 * (attempt + 1))
        for d in r.json().get("data", []):
            out[str(d.get("b_no"))] = d.get("b_stt") or ""
    return out


def personal_to_corp(g, st):
    """규칙 5: 둘 다 계속사업자 + 대표자 같음 + 개인(10)·법인(11) 짝 + 법인 사업자등록일이 더 나중
    → (남길 법인 줄, 지울 개인 줄). 아니면 None"""
    if len(g) != 2 or not (st == "계속사업자").all():
        return None
    reps = g["jnghdqrtrsRprsvNm"].fillna("").str.replace(" ", "")
    if reps.iloc[0] == "" or reps.nunique() != 1:
        return None
    code = g["indvdlCorpSeCd"].fillna("")
    if sorted(code) != ["10", "11"]:
        return None
    corp, pers = g.index[code == "11"][0], g.index[code == "10"][0]
    d_corp, d_pers = g.at[corp, "bzmnRgsDate"], g.at[pers, "bzmnRgsDate"]
    if pd.isna(d_corp) or pd.isna(d_pers) or not str(d_corp) > str(d_pers):
        return None                                   # 개인이 나중이거나 같은 날 → 확인필요 유지
    return corp, pers


def resolve_two_hq(ftc):
    """같은 브랜드관리번호에 본부가 2곳 이상인 줄 정리 (지은님 규칙 1~4)"""
    ftc["이전 가맹본부"] = pd.NA
    ftc["비고"] = pd.NA
    # 모든 줄의 사업자번호를 국세청에 조회: 계속사업자/휴업자/폐업자/조회안됨/사업자번호 없음
    brno = ftc["brno"].fillna("").astype(str).str.replace(r"\D", "", regex=True)
    print(f"  국세청 사업자 상태조회 {brno[brno != ''].nunique():,}건…", flush=True)
    status = nts_status(brno[brno != ""])
    ftc["사업자상태"] = brno.map(lambda b: (status.get(b) or "조회안됨") if b else "사업자번호 없음")
    print(f"  사업자상태: {ftc['사업자상태'].value_counts().to_dict()}")
    dup = ftc[ftc["brandMnno"].duplicated(keep=False)]
    if dup.empty:
        return ftc, []

    drop, log = [], []
    for no, g in dup.groupby("brandMnno"):
        name = " / ".join(g["brandNm"].unique())
        if g["brandNm"].nunique() > 1:                                   # 규칙 1
            log.append((no, name, "1. 브랜드명 다름 → 2줄 유지"))
            continue
        if g["brno"].nunique() == 1:                                      # 규칙 2
            keep = g["jnghdqrtrsMnno"].idxmax()
            drop += [i for i in g.index if i != keep]
            log.append((no, name, f"2. 사업자번호 같음 → {g.at[keep, 'jnghdqrtrsMnno']} 1줄"))
            continue
        st = g["brno"].map(lambda b: status.get(str(b), ""))
        alive, closed = g[st == "계속사업자"], g[st == "폐업자"]
        states = ", ".join(f"{g.at[i, 'jnghdqrtrsConmNm']}={st[i] or '조회안됨'}" for i in g.index)
        if len(alive) == 1 and len(alive) + len(closed) == len(g):        # 규칙 3
            keep = alive.index[0]
            ftc.at[keep, "이전 가맹본부"] = " / ".join(closed["jnghdqrtrsConmNm"].dropna())
            drop += list(closed.index)
            log.append((no, name, f"3. 한쪽 폐업 → 계속사업자 1줄 ({states})"))
        elif corp := personal_to_corp(g, st):                             # 규칙 5 (12/4 지은님 OK)
            keep, gone = corp
            ftc.at[keep, "이전 가맹본부"] = g.at[gone, "jnghdqrtrsConmNm"]
            ftc.at[keep, "비고"] = "개인→법인 전환으로 정리"
            drop.append(gone)
            log.append((no, name, f"5. 개인→법인 전환 → 법인 1줄 ({states})"))
        else:                                                             # 규칙 4 (+ 규칙에 없는 경우)
            ftc.loc[g.index, "비고"] = "본부 확인필요"
            log.append((no, name, f"4. 2줄 + 본부 확인필요 ({states})"))
    return ftc.drop(index=drop), log


def build_year(year):
    """한 해의 공정위 3개 API → 브랜드·본부당 1줄 (영문 칼럼)"""
    print(f"\n[{year}] 1) 브랜드 목록 받는 중…", flush=True)
    brand = fetch(config.BRAND_MASTER_API, year)
    print(f"[{year}] 2) 가맹본부 일반정보 받는 중…", flush=True)
    hq = fetch(config.HQ_INFO_APIS[0], year)
    print(f"[{year}] 3) 가맹점·직영점 받는 중 (약 20만 행, 몇 분 걸림)…", flush=True)
    store = one_row_per_brand(fetch(config.STORE_COUNT_API, year))
    print(f"  → 브랜드 {len(brand):,}개")

    # 본부 상호명: 브랜드 목록 corpNm 과 일반정보 jnghdqrtrsConmNm 은 같은 뜻 → 하나로
    brand = brand.rename(columns={"corpNm": "jnghdqrtrsConmNm"})

    ftc = merge_keep_one(brand, hq.drop_duplicates("brno"), on=["brno"])
    # 매장 수: 브랜드관리번호+본부관리번호가 같은 짝 우선, 없으면 브랜드관리번호만으로
    pair = merge_keep_one(ftc, store.drop_duplicates(["brandMnno", "jnghdqrtrsMnno"]),
                          on=["brandMnno", "jnghdqrtrsMnno"])
    only = merge_keep_one(ftc, store.drop_duplicates("brandMnno").drop(columns=["jnghdqrtrsMnno"]),
                          on=["brandMnno"])
    miss = pair["allFrcsDmsCnt"].isna()
    pair.loc[miss] = only.loc[miss, pair.columns].values
    return pair, store


def fill_store_counts(ftc, stores):
    """매장 수가 빈 줄만 다른 해 매장 수로 채운다 (줄은 늘지 않음).
    stores = [(해, 그 해 매장 표)] 쓰는 순서대로. 같은 브랜드·같은 본부 우선, 없으면 같은 브랜드.
    채울 때 회계년도도 그 값의 해로 같이 바꾼다."""
    cols = COUNT_COLS + ["acntgYr"]
    keys = ["brandMnno", "jnghdqrtrsMnno"]
    done = {}
    for year, st in stores:
        st = st.dropna(subset=["allFrcsDmsCnt"])
        for on in (keys, ["brandMnno"]):
            miss = ftc["allFrcsDmsCnt"].isna()
            if not miss.any():
                return ftc, done
            src = st.drop_duplicates(on).set_index(on)[cols]
            idx = pd.MultiIndex.from_frame(ftc.loc[miss, on]) if len(on) > 1 else ftc.loc[miss, on[0]]
            got = src.reindex(idx)
            hit = got["allFrcsDmsCnt"].notna().values
            rows = ftc.index[miss][hit]
            ftc.loc[rows, cols] = got[hit].values
            done[year] = done.get(year, 0) + len(rows)
    return ftc, done


def main():
    load_dotenv()
    years, fill_years = get_years()
    print(f"기준년도 {' → '.join(map(str, years))} (앞이 우선)"
          + (f" / 매장 수 빈칸만 채울 해: {fill_years}" if fill_years else ""))
    stores = {}

    # 뒤에 쓴 해(예: 2025)를 바탕으로 깔고, 앞에 쓴 해(예: 2026)에 있는 브랜드는 그 해 값으로 덮어쓴다
    #  - 덮어쓴 줄에서 새 해 값이 빈칸인 칸은 바탕 해의 같은 브랜드·같은 본부 값을 그대로 둔다
    #  - 새 해에만 있는 브랜드(신규)는 추가된다
    keys = ["brandMnno", "jnghdqrtrsMnno"]
    ftc = None
    for year in reversed(years):
        new, stores[year] = build_year(year)
        if ftc is None:
            ftc = new
            continue
        old = ftc
        keep_old = old[~old["brandMnno"].isin(new["brandMnno"])]          # 새 해에 없는 브랜드는 그대로
        base = old.drop_duplicates(keys).set_index(keys)
        new = new.set_index(keys)
        if "acntgYr" in new:   # 매장 수가 빈 줄은 회계년도도 비워서, 이전 해 매장 수와 그 해 회계년도가 같이 채워지게
            new.loc[new["allFrcsDmsCnt"].isna(), "acntgYr"] = pd.NA
        filled =new.combine_first(base.reindex(new.index))[new.columns.union(base.columns, sort=False)]
        n_fill = int((new.isna() & filled[new.columns].notna()).sum().sum())
        ftc = pd.concat([keep_old, filled.reset_index()], ignore_index=True)
        print(f"  → {year}년으로 덮어쓴 브랜드 {new.index.get_level_values(0).nunique():,}개"
              f" (빈칸이라 이전 해 값 유지한 칸 {n_fill:,}개) / 이전 해 그대로 {keep_old['brandMnno'].nunique():,}개")

    # 매장 수 빈칸 채우기: 앞에 쓴 해부터, 그다음 --fill 해 (줄은 늘지 않음)
    for y in fill_years:
        print(f"\n[{y}] 매장 수만 받는 중 (빈칸 채우기용)…", flush=True)
        stores[y] = one_row_per_brand(fetch(config.STORE_COUNT_API, y))
    before = int(ftc["allFrcsDmsCnt"].isna().sum())
    ftc, done = fill_store_counts(ftc, [(y, stores[y]) for y in years + fill_years])
    ftc.loc[ftc["allFrcsDmsCnt"].isna(), "acntgYr"] = pd.NA   # 매장 수가 끝내 비면 회계년도도 비움
    print(f"  매장 수 빈칸 {before:,}줄 → 다른 해 값으로 채움 {done} → 남은 빈칸 {int(ftc['allFrcsDmsCnt'].isna().sum()):,}줄")

    unknown = [c for c in ftc.columns if c not in KOREAN]
    print("\n4) 본부 2곳 브랜드 정리 (국세청 사업자 상태조회)…", flush=True)
    ftc, two_hq_log = resolve_two_hq(ftc)
    ftc = ftc.rename(columns=KOREAN)

    os.makedirs(config.OUTPUT_DIR, exist_ok=True)
    out = os.path.join(config.OUTPUT_DIR, "ftc.csv")
    ftc.to_csv(out, index=False, encoding="utf-8-sig")

    n_brand = ftc["브랜드관리번호"].nunique()
    print(f"\n→ {out}")
    print(f"  줄 수 {len(ftc):,} / 브랜드 {n_brand:,}개 / 칼럼 {len(ftc.columns)}개")
    print(f"  기준년도별 줄 수: {ftc['가맹사업기준년도'].value_counts().sort_index().to_dict()}")
    print(f"  본부 2곳 이상이라 2줄 이상 남은 브랜드: {ftc['브랜드관리번호'].duplicated().sum()}개")
    for no, name, how in two_hq_log:
        print(f"    {no} {name}: {how}")
    print(f"  규칙별 브랜드 수: { {k: sum(1 for *_, h in two_hq_log if h.startswith(k)) for k in '12345'} }")
    chk = ftc[ftc["비고"] == "본부 확인필요"]
    print(f"  '본부 확인필요' {len(chk):,}줄의 사업자상태: {chk['사업자상태'].value_counts().to_dict()}")
    print(f"  본부 정보 못 붙은 줄: {int(ftc['소재지주소'].isna().sum())}")
    print(f"  매장 수 못 붙은 줄: {int(ftc['전체가맹점직영점수'].isna().sum())}")
    if unknown:
        print(f"  한글 이름표에 없는 칼럼(영어 그대로): {unknown}")


if __name__ == "__main__":
    main()

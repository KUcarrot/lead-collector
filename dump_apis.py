"""
공정위 API 원본 응답을 그대로 받아 엑셀로 저장한다 (API별 탭, 머리글은 '한글명 (영문필드)').
브랜드 목록과 가맹본부 정보가 빠짐없이 연결되는지도 함께 확인한다.

  python dump_apis.py          # 기준년도 = config.BASE_YEAR
  python dump_apis.py 2024     # 다른 연도

결과: output/api_raw_<연도>.xlsx
"""
import sys

import pandas as pd
from dotenv import load_dotenv

import config
import sources

# ---------------------------------------------------------------------------
# 영문 필드명 → 한글명 (각 API의 공식 명세서 기준)
# ---------------------------------------------------------------------------
KOREAN = {
    # 공통
    "jngBizCrtraYr": "가맹사업기준년도",
    "brandMnno": "브랜드관리번호",
    "jnghdqrtrsMnno": "가맹본부관리번호",
    "brno": "사업자등록번호",
    "crno": "법인등록번호",
    "jnghdqrtrsRprsvNm": "가맹본부대표자명",
    "indvdlCorpSeCd": "개인법인구분코드(10개인/11법인)",
    "jnghdqrtrsConmNm": "가맹본부상호명",
    "areaNm": "지역명",
    "indutyLclasNm": "업종대분류명",
    "indutyMlsfcNm": "업종중분류명",
    # ① 브랜드 목록
    "brandNm": "브랜드명",
    "majrGdsNm": "주요상품명",
    "jngBizStrtDate": "가맹사업개시일자",
    "corpNm": "가맹본부상호명(명세서엔 없음)",
    # ④ 가맹본부 일반 정보 상세
    "entScaleNm": "기업규모명",
    "hmpgUrladr": "홈페이지주소",
    "bzmnRgsDate": "사업자등록일자",
    "corpRgDate": "법인등기일자",
    "jnghdqrtrsRprsTelno": "대표전화번호",
    "jnghdqrtrsRprsFxno": "대표팩스번호",
    "jnghdqrtrsOzip": "구우편번호",
    "lctnAddr": "소재지주소",
    "lctnDaddr": "소재지상세주소",
    "brandCnt": "브랜드수",
    "affltsCnt": "계열회사수",
    "jngInstNm": "가맹기관명",
    # ③ 가맹점 및 직영점정보
    "acntgYr": "회계년도",
    "frcsCnt": "가맹점수",
    "dmsCnt": "직영점수",
    "allFrcsDmsCnt": "전체가맹점직영점수",
}


def korean_header(df):
    """'brandNm' → '브랜드명 (brandNm)'"""
    return df.rename(columns={c: f"{KOREAN[c]} ({c})" if c in KOREAN else c for c in df.columns})


def main():
    load_dotenv()
    year = int(sys.argv[1]) if len(sys.argv) > 1 else config.BASE_YEAR

    # 1) 각 API 원본 그대로 받기 (페이지를 넘기며 전부)
    apis = {
        "1_브랜드목록": config.BRAND_MASTER_API,
        "2_가맹본부일반정보상세": config.HQ_INFO_APIS[0],
    }
    raw = {}
    for name, api in apis.items():
        print(f"{name} 받는 중…", flush=True)
        raw[name] = pd.DataFrame(sources.data_go_kr_get(api["url"], {api["year_param"]: year}))
        print(f"  → {len(raw[name]):,}행")
    # 매장수 API는 20만 행이라 앞 5페이지(5,000행)만 샘플로
    api = config.STORE_COUNT_API
    print("3_가맹점직영점 받는 중 (앞 5,000행만)…", flush=True)
    raw["3_가맹점직영점(일부)"] = pd.DataFrame(
        sources.data_go_kr_get(api["url"], {api["year_param"]: year}, max_pages=5))

    # 2) 브랜드 목록 ↔ 가맹본부 정보가 빠짐없이 연결되는지 확인
    b, g = raw["1_브랜드목록"], raw["2_가맹본부일반정보상세"]
    blank = b["corpNm"].isna() | (b["corpNm"].astype(str).str.strip() == "")
    m = b.merge(g[["jnghdqrtrsMnno", "jnghdqrtrsConmNm"]], on="jnghdqrtrsMnno", how="left")
    summary = pd.DataFrame([
        ["기준년도", year],
        ["브랜드 수 (브랜드 목록)", len(b)],
        ["가맹본부 수 (가맹본부 일반정보)", len(g)],
        ["브랜드 목록에서 본부명(corpNm)이 빈 브랜드", int(blank.sum())],
        ["본부가 가맹본부 일반정보에 없는 브랜드 (주소·홈페이지 못 붙음)", int(m["jnghdqrtrsConmNm"].isna().sum())],
        ["corpNm 과 일반정보 상호명이 다른 브랜드", int((m["jnghdqrtrsConmNm"].notna() & (m["corpNm"] != m["jnghdqrtrsConmNm"])).sum())],
    ], columns=["항목", "값"])
    print("\n" + summary.to_string(index=False))

    # 3) 엑셀 저장 (머리글 한글화)
    out = f"output/api_raw_{year}.xlsx"
    with pd.ExcelWriter(out) as w:
        summary.to_excel(w, sheet_name="요약", index=False)
        for name, df in raw.items():
            korean_header(df).to_excel(w, sheet_name=name[:31], index=False)
        for ws in w.sheets.values():  # 열 너비 넓히기
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = 24
    print(f"\n→ {out}")


if __name__ == "__main__":
    main()

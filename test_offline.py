"""
API 키 없이 로직만 확인하는 오프라인 테스트.
  python test_offline.py                 # 단위 테스트
  python test_offline.py 영업시트.xlsx   # + 가짜 API 응답으로 run 전체 흐름 시험
"""

import sys
import types

import transform as T
import sources


def test_units():
    assert T.norm_company("(주)다날에프엔비") == T.norm_company("다날 에프엔비 주식회사")
    assert T.norm_brand("달콤.엔(Dal.Komm.N)") == "달콤엔"
    assert T.split_brands("원할머니, 박가부대") == ["원할머니", "박가부대"]
    assert T.address_to_region("경기도 성남시 분당구") == "경기"
    assert T.address_to_region("충청남도 천안시") == "충청"
    assert T.address_to_region("서울특별시 강남구") == "서울"

    agg = T.aggregate_store_counts([
        {"region": "서울", "franchise_cnt": "100", "direct_cnt": "3", "total_cnt": "",
         "industry_l": "외식", "industry_m": "치킨"},
        {"region": "경기", "franchise_cnt": "50", "direct_cnt": "2", "total_cnt": ""},
    ])
    assert agg["가맹점수"] == 150 and agg["직영점수"] == 5 and agg["매장수 (개)"] == 155
    assert agg["업종"] == "외식 > 치킨"
    agg = T.aggregate_store_counts([
        {"region": "전체", "franchise_cnt": "150", "direct_cnt": "5", "total_cnt": "155"},
        {"region": "서울", "franchise_cnt": "100", "direct_cnt": "3", "total_cnt": "103"},
    ])
    assert agg["매장수 (개)"] == 155 and agg["가맹점수"] == 150  # 합계 행 + 지역 행 이중 합산 방지

    url, st = T.pick_homepage(
        "두찜", "(주)기영에프앤비",
        [{"title": "<b>두찜</b> 본점", "link": "https://www.twozzim.com/"}],
        [{"title": "두찜 공식 홈페이지", "link": "https://twozzim.com/main"},
         {"title": "두찜 후기", "link": "https://blog.naver.com/x/1"}])
    assert T.domain_of(url) == "twozzim.com" and st == "검증됨", (url, st)
    assert T.pick_homepage("x", "", [], [{"title": "x", "link": "https://blog.naver.com/a"}])[1] == "미발견"

    idx = T.build_brand_index([{"brand_name": "두찜", "hq_name": "(주)기영에프앤비", "brand_no": "B1"},
                               {"brand_name": "달콤.엔", "hq_name": "(주)다날에프엔비", "brand_no": "B2"}])
    assert T.match_brand("두찜", "", idx)[0]["brand_no"] == "B1"
    assert T.match_brand("달콤.엔(Dal.Komm.N)", "", idx)[0]["brand_no"] == "B2"
    assert T.match_brand("없는브랜드", "", idx)[1] == "매칭실패"

    # 작년 대비 변경 감지
    assert T.fmt_brno("2148881745") == "214-88-81745"
    cur = {"brand_name": "양촌리 돈가스", "hq_name": "(주)럭키초이스", "brno": "4438703277"}
    moved = T.detect_changes(cur, {"brand_name": "양촌리 돈가스", "hq_name": "(주)바탕", "brno": "2148881745"})
    assert moved == {"이전 가맹본부": "(주)바탕 (214-88-81745)", "이전 브랜드": None}, moved
    renamed = T.detect_changes({"brand_name": "연남물갈비", "hq_name": "(주)퍼팩트폼", "brno": "1"},
                               {"brand_name": "연남물갈비", "hq_name": "(주)티에스케이패밀리", "brno": "1"})
    assert renamed["이전 가맹본부"].startswith("(주)티에스케이패밀리")
    same = T.detect_changes({"brand_name": "역전의 찜닭", "hq_name": "(주)큐아이그룹", "brno": "1"},
                            {"brand_name": "역전의 찜닭", "hq_name": "(주)큐아이그룹(Qi-group)", "brno": "1"})
    assert same == {"이전 가맹본부": None, "이전 브랜드": None}, same  # 표기 차이는 변경 아님
    rebrand = T.detect_changes({"brand_name": "솥뚜껑이닭", "hq_name": "A", "brno": "1"},
                               {"brand_name": "따봉찜닭", "hq_name": "A", "brno": "1"})
    assert rebrand == {"이전 가맹본부": None, "이전 브랜드": "따봉찜닭"}
    assert T.detect_changes(cur, None) == {"이전 가맹본부": None, "이전 브랜드": None}
    m = [{"brand_name": "솥뚜껑이닭", "brand_no": "B9"}]
    ix = T.add_previous_names(T.build_brand_index(m), m, {"B9": {"brand_name": "따봉찜닭"}})
    assert T.match_brand("따봉찜닭", "", ix)[0]["brand_no"] == "B9"  # 옛 브랜드명으로도 찾음

    assert T.diff_rows({"가맹점수": 160}, {"가맹점수": "150"}) == "가맹점수: 150 → 160"
    assert T.diff_rows({"가맹점수": 150}, {"가맹점수": "150"}) == ""

    rows, total = sources.parse_data_go_kr(
        '{"response":{"header":{"resultCode":"00"},"body":{"items":{"item":[{"a":1},{"a":2}]},"totalCount":2}}}')
    assert len(rows) == 2 and total == 2
    rows, total = sources.parse_data_go_kr(
        "<response><header><resultCode>00</resultCode></header><body><items><item><a>1</a></item>"
        "</items><totalCount>1</totalCount></body></response>")
    assert rows == [{"a": "1"}] and total == 1
    try:
        sources.parse_data_go_kr("<OpenAPI_ServiceResponse><cmmMsgHeader><returnAuthMsg>"
                                 "SERVICE_KEY_IS_NOT_REGISTERED_ERROR</returnAuthMsg></cmmMsgHeader>"
                                 "</OpenAPI_ServiceResponse>")
        raise AssertionError("에러가 나야 함")
    except sources.ApiError as e:
        assert "Decoding" in str(e)
    print("단위 테스트 통과")


def test_flow(xlsx):
    """가짜 API 응답으로 run 전체 흐름 확인."""
    import collect
    from existing_sheet import read_sales_sheet

    sheet = read_sales_sheet(xlsx)
    fake_master, fake_counts = [], {}
    for i, r in enumerate(sheet[:40]):
        for b in T.split_brands(r.get("브랜드")):
            no = f"B{i}_{b}"
            fake_master.append({"brand_name": b, "hq_name": r.get("가맹본부(회사)"), "brand_no": no,
                                "hq_no": f"H{i}", "address": r.get("주소")})
            fc = r.get("가맹점수") or 0
            fake_counts[no] = [{"region": "전체", "franchise_cnt": fc, "direct_cnt": r.get("직영점수") or 0,
                                "total_cnt": "", "industry_l": "외식", "industry_m": "기타"}]

    sources.fetch_brand_master = lambda year, max_pages=None: fake_master
    sources.fetch_brand_list = lambda year, max_pages=None: []  # 작년 데이터 없음
    sources.fetch_store_counts = lambda year, no: fake_counts.get(no, [])
    sources.naver_local = lambda q: [{"title": q, "link": f"https://www.{abs(hash(q)) % 9999}.co.kr/"}]
    sources.naver_webkr = lambda q: []

    args = types.SimpleNamespace(year=2024, from_sheet=xlsx, sheet_name=None, limit=30, gsheet=False)
    collect.cmd_run(args)
    print("흐름 테스트 통과")


if __name__ == "__main__":
    test_units()
    if len(sys.argv) > 1:
        test_flow(sys.argv[1])

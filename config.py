"""
설정 파일. 공정위 API 3종과 NAVER API HUB 경로는 공식 명세(swagger) 기준으로 채워져 있다.
남은 것: GSHEET_SPREADSHEET_ID (구글 시트 업로드할 때만), BASE_YEAR (매년 갱신).

공공데이터포털 활용신청 (인증키는 하나로 공통) — 아래 3개
  15125467 브랜드 목록 (브랜드·본부명·업종)
  15125450 가맹본부 일반 정보 상세 (본부명·주소·홈페이지)
  15125490 브랜드 가맹점 및 직영점정보 (가맹점수·직영점수·매장수)
"""

# ---------------------------------------------------------------------------
# 1. 공공데이터포털 (공정거래위원회) API
# ---------------------------------------------------------------------------

# 정보공개서 기준년도 (정보공개서는 전년도 기준으로 1년에 한 번 갱신됨)
BASE_YEAR = 2025

# (A) 브랜드 목록: 브랜드명 / 브랜드관리번호 / 가맹본부관리번호 / 업종
#     공정거래위원회_가맹정보_브랜드 목록 정보 제공 서비스 (data.go.kr 15125467)
BRAND_MASTER_API = {
    "url": "https://apis.data.go.kr/1130000/FftcBrandRlsInfo2_Service/getBrandinfo",
    "year_param": "jngBizCrtraYr",
    "extra_params": {},
    "fields": {
        "brand_name": "brandNm",
        "brand_no": "brandMnno",
        "hq_no": "jnghdqrtrsMnno",
        "hq_name": "corpNm",          # 응답에 본부 상호명이 바로 들어 있음
        "brno": "brno",               # 사업자등록번호 — 회사 판별 키 (사명 변경·본부 이관 감지)
        "industry_l": "indutyLclasNm",
        "industry_m": "indutyMlsfcNm",
    },
}

# (A-2) 가맹본부 정보 → 가맹본부관리번호로 (A)에 붙임. 활용신청 안 된 API는 경고 후 건너뜀.
HQ_INFO_APIS = [
    # 본부 상호명 + 소재지 주소 + 홈페이지 (data.go.kr 15125450, 가맹본부 일반 정보 상세)
    {
        "url": "https://apis.data.go.kr/1130000/FftcJnghdqrtrsGnrlDtl3_Service/getjnghdqrtrsGnlinfo2",
        "year_param": "jngBizCrtraYr",
        "extra_params": {},
        "fields": {"hq_no": "jnghdqrtrsMnno", "hq_name": "jnghdqrtrsConmNm",
                   "address": "lctnAddr", "homepage": "hmpgUrladr", "brand_cnt": "brandCnt"},
    },
    # ※ 15125441 '가맹본부 등록 목록'은 위 API의 부분집합(같은 본부·같은 상호명)이라 쓰지 않는다.
]

# (B) 브랜드 가맹점 및 직영점정보: 업종 / 가맹점수 / 직영점수 / 전체매장수 (지역별 행)
#     공정거래위원회_가맹정보_브랜드 가맹점 및 직영점정보 제공 서비스 (data.go.kr 15125490)
STORE_COUNT_API = {
    "url": "https://apis.data.go.kr/1130000/FftcBrandFrcsDropInfo3_Service/getbrandFrcsDmsstus2",
    "year_param": "jngBizCrtraYr",
    "brand_param": "brandMnno",
    "extra_params": {},
    "fields": {
        "brand_no": "brandMnno",      # 전체 일괄 조회 시 브랜드별로 묶는 키
        "region": "areaNm",
        "franchise_cnt": "frcsCnt",
        "direct_cnt": "dmsCnt",
        "total_cnt": "allFrcsDmsCnt",
        "industry_l": "indutyLclasNm",
        "industry_m": "indutyMlsfcNm",
        "brand_name": "",
        "hq_name": "",
    },
    # 전국 합계 행의 지역명. None이면 '전체/전국/합계' 행을 자동으로 찾고, 없으면 지역별 합산
    "nationwide_region_value": None,
}

# 공공데이터포털 공통 파라미터
DATA_GO_KR_COMMON = {
    "key_param": "serviceKey",  # 인증키 파라미터명
    "page_param": "pageNo",
    "size_param": "numOfRows",
    "page_size": 1000,
    "type_param": "resultType",  # JSON 요청 파라미터명 (API마다 resultType/type/_type 등 다름)
    "type_value": "json",
}

# ---------------------------------------------------------------------------
# 2. NAVER API HUB (네이버 클라우드 플랫폼)
# ---------------------------------------------------------------------------
NAVER_BASE_URL = "https://naverapihub.apigw.ntruss.com"
NAVER_LOCAL_PATH = "/search/v1/local"    # display 최대 5
NAVER_WEBKR_PATH = "/search/v1/webkr"    # display 최대 100

# 홈페이지 후보에서 제외할 도메인 (블로그·배달앱·포털·SNS 등)
BLOCKED_DOMAINS = [
    "blog.naver.com", "m.blog.naver.com", "cafe.naver.com", "post.naver.com",
    "map.naver.com", "m.place.naver.com", "place.naver.com", "smartstore.naver.com",
    "tistory.com", "brunch.co.kr", "velog.io", "youtube.com", "instagram.com",
    "facebook.com", "twitter.com", "x.com", "namu.wiki", "wikipedia.org",
    "baemin.com", "yogiyo.co.kr", "coupangeats.com", "mangoplate.com",
    "diningcode.com", "siksinhot.com", "jobkorea.co.kr", "saramin.co.kr",
    "catch.co.kr", "incruit.com", "mychef.kr", "franchise.ftc.go.kr",
    "news.naver.com", "n.news.naver.com",
]

# ---------------------------------------------------------------------------
# 3. 출력 / 구글 시트
# ---------------------------------------------------------------------------
OUTPUT_DIR = "output"

# 구글 시트에 쓸 때 (선택). 서비스 계정 JSON 경로는 .env의 GOOGLE_SA_JSON
GSHEET_SPREADSHEET_ID = ""          # 시트 URL의 /d/ 와 /edit 사이 문자열
GSHEET_TAB_NAME = "리드DB(자동)"     # 영업 시트와 분리된 탭에만 씀

# 영업 시트에 적힌 이름 → 공정위에 등록된 브랜드명 (표기가 달라 자동으로 못 찾는 경우만 추가)
BRAND_ALIASES = {
    "베스킨라빈스31": "배스킨라빈스",
    "베스킨라빈스": "배스킨라빈스",
}

# sync_sheet.py 가 업데이트할 영업 시트 (gid = 탭)
GSHEET_SALES_URL = "https://docs.google.com/spreadsheets/d/1Oat-sO7CnR58aqRKzcyMTnDJ1Uej01b6C2MliP5UE6U/edit?gid=1707981053"
GSHEET_MF_TAB = "0-1. 마이프차 영업시트"      # sync_myfranchise.py가 통째로 다시 쓰는 탭 (영업 시트 바로 오른쪽)
GSHEET_MERGED_TAB = "0-2. 공정위+마이프차"    # 공정위 + 마이프차 + 영업 시트 담당자 정보

# 요청 간 대기(초). 공공 API·네이버 API 과호출 방지
REQUEST_DELAY_SEC = 0.2

# 네이버 검색을 동시에 몇 개씩 돌릴지 (너무 높이면 429 오류 → 자동 재시도)
NAVER_WORKERS = 4

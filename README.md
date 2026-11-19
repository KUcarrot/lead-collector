# 가맹본부 리드 자동 수집기

공정위 공공데이터 API + NAVER API HUB로 아래 9개 컬럼을 자동 수집하고, 3개월마다 다시 돌려 구글 시트에 갱신한다.

`가맹본부(회사)` `브랜드` `홈페이지` `주소` `주소(대분류)` `업종` `매장수 (개)` `직영점수` `가맹점수`

| 컬럼 | 소스 |
|---|---|
| 가맹본부(회사), 브랜드 | ① 브랜드 목록 API |
| 업종 | ③ 가맹점 및 직영점정보 API (없으면 ① 브랜드 목록) |
| 매장수, 직영점수, 가맹점수 | ③ 가맹점 및 직영점정보 API |
| 주소 | ② 가맹본부 일반 정보 상세 API |
| 주소(대분류) | 주소 앞부분에서 추출 (서울/경기/충청/전라/경상…) |
| 홈페이지 | ② 가맹본부 일반 정보 상세 API의 등록 홈페이지 우선. 없으면 NAVER 지역 + 웹문서 검색 → 블로그·배달앱 등 제외 → 두 결과가 같은 도메인이면 '검증됨' |

관리용 컬럼: `브랜드관리번호`(다음 수집부터 매칭 키), `기준년도`, `홈페이지_상태`, `매칭방식`, `변경내역`(직전 수집 대비), `최종확인일`, `출처`

## API별로 가져오는 것

세 API는 공정위 관리번호로 서로 연결된다. ①이 기준 목록이고, ②는 `가맹본부관리번호`로, ③은 `브랜드관리번호`로 ①에 붙는다.
요청 공통 파라미터는 `serviceKey`(인증키), `pageNo`, `numOfRows`(최대 1000), `resultType=json`이다.
각 API 응답 전체(한글 컬럼명 포함)는 `python dump_apis.py` → `output/api_raw_<연도>.xlsx`에서 볼 수 있다.

### ① 공정거래위원회_가맹정보_브랜드 목록 정보 제공 서비스 (15125467)

기준년도에 정보공개서가 등록된 **브랜드 전체 목록**. 브랜드 1개 = 1행 (2025년 11,164개).

- 요청: `https://apis.data.go.kr/1130000/FftcBrandRlsInfo2_Service/getBrandinfo` + `jngBizCrtraYr`(기준년도)

| 필드 | 한글명 | 쓰는 곳 |
|---|---|---|
| `brandNm` | 브랜드명 | **브랜드** |
| `corpNm` | 가맹본부 상호명 (명세서에 없는 필드) | **가맹본부(회사)** |
| `brandMnno` | 브랜드관리번호 | ③과 연결하는 키, 관리용 컬럼 |
| `jnghdqrtrsMnno` | 가맹본부관리번호 | ②와 연결하는 키, 관리용 컬럼 |
| `indutyLclasNm` / `indutyMlsfcNm` | 업종 대분류 / 중분류 | 업종 (③에 없을 때) |
| `brno` / `crno` | 사업자등록번호 / 법인등록번호 | 미사용 (중복연락 판정에 쓸 예정) |
| `jnghdqrtrsRprsvNm` | 가맹본부 대표자명 | 미사용 |
| `majrGdsNm`, `jngBizStrtDate` | 주요상품명, 가맹사업개시일자 | 미사용 |

### ② 공정거래위원회_가맹정보_가맹본부 일반 정보 상세 제공 서비스 (15125450)

**가맹본부(회사) 정보**. 본부 1개 = 1행 (2025년 8,636개). 한 본부가 브랜드 여러 개를 가질 수 있어서 ①보다 행이 적다.

- 요청: `https://apis.data.go.kr/1130000/FftcJnghdqrtrsGnrlDtl3_Service/getjnghdqrtrsGnlinfo2` + `jngBizCrtraYr`

| 필드 | 한글명 | 쓰는 곳 |
|---|---|---|
| `lctnAddr` | 소재지 주소 | **주소**, 주소(대분류) |
| `hmpgUrladr` | 홈페이지 주소 | **홈페이지** (있으면 네이버 검색 생략) |
| `jnghdqrtrsMnno` | 가맹본부관리번호 | ①과 연결하는 키 |
| `jnghdqrtrsConmNm` | 가맹본부 상호명 | 가맹본부(회사) (①의 `corpNm`이 비었을 때) |
| `lctnDaddr` | 소재지 상세주소 | 미사용 |
| `jnghdqrtrsRprsTelno` / `jnghdqrtrsRprsFxno` | 대표전화 / 대표팩스 | 미사용 (중복연락 판정에 쓸 예정) |
| `brandCnt`, `affltsCnt` | 브랜드 수, 계열회사 수 | 미사용 |
| `entScaleNm`, `bzmnRgsDate`, `corpRgDate` 등 | 기업규모, 사업자등록일자, 법인등기일자 | 미사용 |

### ③ 공정거래위원회_가맹정보_브랜드 가맹점 및 직영점정보 제공 서비스 (15125490)

**브랜드별·지역별 매장 수**. 브랜드 1개당 17개 지역 행 + `전체` 합계 행 1개 (2025년 약 20만 행).

- 요청: `https://apis.data.go.kr/1130000/FftcBrandFrcsDropInfo3_Service/getbrandFrcsDmsstus2` + `jngBizCrtraYr` (+ `brandMnno`를 주면 그 브랜드만)
- 수집기는 브랜드가 50개 넘으면 `brandMnno` 없이 전체를 한 번에 받는다 (약 200회 호출).

| 필드 | 한글명 | 쓰는 곳 |
|---|---|---|
| `allFrcsDmsCnt` | 전체 가맹점·직영점 수 | **매장수 (개)** |
| `frcsCnt` | 가맹점수 | **가맹점수** |
| `dmsCnt` | 직영점수 | **직영점수** |
| `indutyLclasNm` / `indutyMlsfcNm` | 업종 대분류 / 중분류 | **업종** (`외식 > 한식` 형태) |
| `areaNm` | 지역명 (`서울`, `경기`…, `전체`) | `전체` 행만 사용. 지역 행과 같이 더하면 2배가 된다 |
| `brandMnno` | 브랜드관리번호 | ①과 연결하는 키 |
| `acntgYr` | 회계년도 (기준년도 - 1) | 미사용 |

### NAVER API HUB 검색 (지역 `/search/v1/local`, 웹문서 `/search/v1/webkr`)

②에 홈페이지가 없는 브랜드만 `브랜드명`, `브랜드명 공식 홈페이지`로 검색해 홈페이지 후보를 고른다. 하루 25,000회 한도.

## 1. 설치

```bash
pip install -r requirements.txt
cp .env.example .env      # 그리고 .env에 키 입력 (공공데이터는 Decoding 키)
```

## 2. API 활용신청 + 연결 확인

`config.py`의 API 주소·파라미터·필드명은 공식 명세 기준으로 이미 채워져 있다.
공공데이터포털에서 아래 API 3개를 **각각 활용신청**한다. 키는 하나로 공통이다.
- 15125467 공정거래위원회_가맹정보_브랜드 목록 정보 제공 서비스 (브랜드, 가맹본부, 업종)
- 15125450 공정거래위원회_가맹정보_가맹본부 일반 정보 상세 제공 서비스 (주소, 홈페이지)
- 15125490 공정거래위원회_가맹정보_브랜드 가맹점 및 직영점정보 제공 서비스 (가맹점수, 직영점수, 매장수)

※ '가맹본부 등록 목록'(15125441)은 일반 정보 상세의 부분집합이라 필요 없다 (`python dump_apis.py`로 확인).

NAVER API HUB에서는 검색 API를 신청한다.

```bash
python collect.py probe               # 공정위 API 3개 + 네이버 검색이 모두 응답하는지 확인
python collect.py probe --year 2025   # 최신 기준년도에 데이터가 있는지 확인
```

## 3. 실행

```bash
# PoC: 기존 영업 시트의 브랜드 30개로 검증 → output/에 결과 + 비교 리포트
python collect.py run --from-sheet 영업시트.xlsx --limit 30

# 전체 수집
python collect.py run

# 결과를 구글 시트 '리드DB(자동)' 탭에 업로드 (영업 시트 탭은 건드리지 않음)
python collect.py run --gsheet
```

키 없이 로직만 확인: `python test_offline.py 영업시트.xlsx`

## 4. 3개월 자동 실행 (GitHub Actions)

`.github/workflows/quarterly.yml`이 1·4·7·10월 1일 09:00(KST)에 `run --gsheet`를 실행한다.

저장소 Settings → Secrets에 다음을 등록한다.
- `DATA_GO_KR_KEY`
- `NAVER_CLIENT_ID`
- `NAVER_CLIENT_SECRET`
- `GOOGLE_SA_JSON_CONTENT` (서비스 계정 JSON 내용 전체)

변경내역은 직전에 업로드된 시트 탭과 비교해서 계산한다.

구글 시트 준비:
1. GCP에서 서비스 계정을 만든다.
2. Google Sheets API를 활성화한다.
3. 대상 시트를 서비스 계정 이메일에 편집자로 공유한다.
4. `config.GSHEET_SPREADSHEET_ID`를 입력한다.

## 주의

- 정보공개서는 1년에 한 번, 전년도 기준으로 갱신된다. 매장수는 3개월마다 돌려도 연 1회만 바뀐다. 그래서 `BASE_YEAR`를 매년 올려야 한다.
- `홈페이지_상태 = 후보(확인필요)`, `매칭방식 = 유사/중복후보/매칭실패`인 행은 사람이 확인한다.
- 이메일, 담당자 개인 연락처는 수집하지 않는다. 정보통신망법상 이메일 무단수집 금지와 개인정보 문제 때문이다.

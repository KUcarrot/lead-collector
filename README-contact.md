# 담당자 연락처 자동 탐색기 (find_contacts.py) 연동 안내

lead-collector가 모은 리드의 홈페이지에서 담당자·전화·이메일 등 컨택 입구를 자동 탐색하는 도구.

## 하는 일
- 각 브랜드 홈페이지에 접속해 푸터·개인정보처리방침·서브페이지에서 대표/가맹 전화, 업무 이메일(cs@, partners@ 등), 개인정보보호책임자, 사업자번호, 문의 폼 URL을 수집
- SPA 사이트는 자동으로 브라우저 렌더링 전환
- 개인 이메일(naver·gmail 등)은 자동 수집 금지 (개인정보보호법 준수)
- 실패 유형 분류: no_contact(연락처 미공개) / blocked(캡차·차단 → 사람 확인 대상)

## 사용법
```bash
python find_contacts.py output/leads_latest.csv   # lead-collector 결과 CSV를 그대로 입력 (한글 컬럼 홈페이지·가맹본부(회사)·브랜드 또는 url·company·brand)
```
- 입력 CSV의 `가맹본부(회사)`, `브랜드`, `홈페이지` 외 컬럼(브랜드관리번호·사업자번호 등)은
  결과에 컬럼명 그대로 따라붙는다 → 시트 매칭은 브랜드관리번호로 바로 가능
- 결과: `output/summary.csv` (시트 반영용 8컬럼 + 내부 필드)
- 상세 근거(출처 URL·책임자·대표자 등): `output/<회사명>.json`

## 결과 컬럼 (시트 반영 스펙)
자동화_상태(ok/no_contact/blocked) · 자동화_전화 · 자동화_이메일 · 자동화_책임자 ·
자동화_사업자번호 · 자동화_문의URL · 자동화_출처 · 자동화_실행일
→ 자세한 규칙은 sheet-column-spec.md 참고

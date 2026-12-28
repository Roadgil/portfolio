원본 경로: OneDrive `<INTERNAL_PATH>/DCD_캔회수_웹앱`. Google Apps Script 웹앱, DCD 소모품 빈 캔 회수 신청/추적(2026-09-01 배포).

- **실행 방법**: Google Apps Script 프로젝트. `Code.gs`가 서버 로직(`doGet` 라우팅), `RequestForm.html`/`AdminList.html`/`CommonStyle.html`/`KakaoSearch.html`이 클라이언트 화면. Apps Script 에디터에서 "배포 → 웹앱"으로 배포. **코드를 고친 뒤에는 반드시 새 버전으로 재배포해야 반영됨**(기존 배포에 덮어쓰기만 하면 안 됨).
- **필요 패키지**: 없음(Apps Script는 Google 서버에서 실행, pip/npm 불필요).
- **외부 의존성**: Google Sheets(데이터 저장소, `SpreadsheetApp.openById`), Kakao 주소/지도 검색 API(`KakaoSearch.html` 관련).
- **재사용 시 반드시 고쳐야 할 것**:
  - `Code.gs`의 `SHEET_ID`는 원 소유자(담당자Z)의 Google Sheet ID라 다른 계정에서 그대로 못 씀 — 새 시트를 만들어 ID를 바꿔야 함.
  - `ADMIN_TOKEN`과 `KAKAO_KEY`는 Apps Script의 Script Properties에서 읽는다. 재사용 시 각자 발급한 값을 등록할 것.
- **2026-12-08 최신화**: 운영 중인 최신본으로 동기화.

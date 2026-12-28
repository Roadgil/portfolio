# 이력서용 불릿 · AI 사용량(토큰) 최적화

AI/LLM 운영, Automation, Ops Excellence, PM 쪽 JD에 맞춰 골라 쓰는 문장 모음. 한국어 이력서는 왼쪽, 영문 이력서는 오른쪽 문장을 그대로 쓰면 된다.
공개 저장소라 사람 이름은 뺐다. 비용은 월 AI 비용 약 $1,500(정확한 청구액 아님)에 토큰 비율을 곱한 추정치다.
상세 페이지: [파트오더 전 구간 자동화](../portfolio_part_order_app.html) (AI Cost · 2026.12 카드)

---

## 요약 1줄 (이력서 상단용)

| 한국어 | 영문 | JD 키워드 |
|---|---|---|
| 사내 AI 담당(IT)과 Claude 사용량을 업무별로 점검하고 판단이 필요 없는 단계를 스크립트로 옮겨, 파트오더 업무 토큰을 근무일 평균 45%, 전체 사용량을 30% 줄임(월 약 $450 절감 추정). | Reviewed Claude usage by type of work with the company's AI lead in IT and moved no-judgment steps into scripts, cutting part-order tokens per working day by 45% and total usage by 30% (an estimated $450 a month). | LLM cost optimization, AI governance |

## 세부 불릿 (2026.11~12)

| # | 한국어 | 영문 | JD 키워드 |
|---|---|---|---|
| 1 | 로컬 Claude Code 세션 로그로 월간 토큰 사용량을 업무별(수작업 운영·자동화 개발·분석·예약 작업)로 분류하는 측정 스크립트를 만들어 IT에 월간 보고, 11월 고객 파트오더 수작업이 전체의 37%로 가장 큰 비중임을 확인. | Built a script that classifies monthly token usage from local Claude Code session logs by type of work (hands-on ops, automation build, analysis, scheduled jobs) and reported it to IT each month, showing hands-on customer part orders were the largest share at 37% in November. | Usage analytics, FinOps for AI |
| 2 | IT 감사 의견(판단 없는 단계는 스크립트, Claude는 예외만)을 받아 승인 후 처리 목록 생성·병원 Location 매칭·접수 규칙 3단계를 스크립트와 설정 파일로 전환. | Acted on IT's audit advice (scripts for steps that need no judgment, Claude only for exceptions) by moving three steps, post-approval work lists, clinic Location matching and intake rules, into scripts and config files. | Process redesign, Human-in-the-loop |
| 3 | 근무일 평균 파트오더 수작업 토큰 35M → 19M(−45%), 전체 사용량 90M → 63M(−30%). 같은 측정법으로 변경 전(12/1~9: 32M·89M)과 후(12/10~18)를 나눠 효과를 분리. | Hands-on part-order tokens per working day 35M → 19M (−45%) and total usage 90M → 63M (−30%), with the same method applied before (Dec 1–9: 32M, 89M) and after (Dec 10–18) the change to isolate its effect. | Measurable impact, Before/after analysis |
| 4 | 승인 후 처리 목록을 Salesforce SOQL 조회와 입금 원장으로 자동 생성, 2주 53건 검증에서 36건이 Claude 없이 진행되고 사람 확인으로 넘긴 16건은 모두 선출고·백오더 등 실제 판단 건. | Auto-built the post-approval work list from a Salesforce SOQL query and the deposit ledger; in a two-week check of 53 orders, 36 ran without Claude and all 16 held for review were genuine judgment cases such as pre-shipments and backorders. | Exception-based automation, Validation |
| 5 | 병원 Location 매칭을 브라우저 검색에서 SOQL 조회 + 별칭 학습 파일로 바꾸고 4개월 이력 116곳을 미리 채워 반복 병원은 LLM 호출 없이 처리. | Replaced browser search with a SOQL lookup plus a learned alias file for clinic Location matching, back-filled with four months of history (116 locations) so repeat clinics need no LLM call. | Data matching, Cost reduction |
| 6 | 통관·수출·출고 자동화는 실행 시 토큰을 쓰지 않는 순수 Python으로 운영하고, Claude를 부르는 예약 작업은 3개(전체의 3%)로 제한. | Runs customs, export and shipping automations as plain Python with zero tokens at run time, limiting Claude to three scheduled jobs (3% of usage). | Architecture, LLM where it adds value |
| 7 | 월 AI 비용 약 $1,500 기준으로 토큰 사용량 감소분을 환산해 월 약 $450(연 약 $5,400) 절감 추정, 그중 파트오더 몫이 월 약 $260. | Converted the token reduction at a roughly $1,500 monthly AI bill into an estimated $450 a month ($5,400 a year) in savings, about $260 of it from part orders. | AI cost, ROI |
| 8 | 줄인 AI 사용량을 반복 처리 대신 분석에 돌려, 월마감 대시보드의 엔지니어별·장비별 분석에서 유상 청구 비율 17%, 미청구 레이버(533건 중 24건만 청구), 30일 재방문율 13~30% 같은 경영 지표를 도출. | Redirected AI usage from repetitive processing to analysis, deriving management metrics from engineer- and device-level month-end analysis: a 17% billed share of field part cost, unbilled labor (24 of 533 lines charged) and 13-30% 30-day repeat visits. | AI for analytics, Insight |

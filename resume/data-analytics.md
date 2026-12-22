# 이력서용 불릿 · Data Analytics

Data Analyst · BI · Service/Sales Ops · S&OP 쪽 JD에 맞춰 골라 쓰는 이력서 문장 모음. 한국어 이력서는 왼쪽, 영문 이력서는 오른쪽 문장을 그대로 쓰면 된다.
공개 저장소라 사람 이름, 내부 매출·원가 금액은 넣지 않고 건수·비율만 썼다.
상세 페이지: [Inventory & Service 월마감 대시보드](../portfolio_fse_inventory.html) · [KRP 재고 대시보드](../portfolio_inventory_dashboard.html) · [영업 대시보드](../portfolio_sales_dashboard.html)

---

## 요약 1줄 (이력서 상단용)

| 한국어 | 영문 | JD 키워드 |
|---|---|---|
| Salesforce·Oracle 원천 데이터를 직접 뽑아 엔지니어별 매출 구조·업무량·성과 지표, 수요예측 백테스트, 창고 처리량 분석을 만들고 월마감 대시보드로 매달 자동 갱신. | Built engineer-level revenue, workload and quality metrics, demand-forecast backtests and warehouse throughput analysis straight from Salesforce and Oracle data, refreshed monthly in a month-end dashboard. | Data analytics, BI, KPI design |

## 서비스 분석 · 엔지니어 매출 / 업무량 / 성과 (2026.12)

| # | 한국어 | 영문 | JD 키워드 |
|---|---|---|---|
| 1 | Salesforce 서비스 오더 라인 9,102건(WO 2,990건)을 라인 단위로 분석해 엔지니어별 유상 파트 매출·마진, 무상 부품원가, 계약 매출 구조를 만들고, FSE 출고 부품원가 중 유상 청구분이 약 17%임을 확인. | Analyzed 9,102 Salesforce service-order lines across 2,990 work orders to break out billed-parts revenue and margin, free-of-charge part cost and contract revenue per engineer, showing only about 17% of field part cost is ever billed. | Revenue analysis, Service analytics, SQL (SOQL) |
| 2 | 담당 엔지니어 칸이 70%만 채워진 계약 매출을 '병원별 WO 최다 처리 엔지니어' 기준으로 배분하고, 기존 칸과 82% 일치를 검증한 뒤 채택. | Attributed contract revenue, whose owner field was only 70% filled, to the engineer with the most work orders at each clinic, adopting the rule after confirming 82% agreement with the existing field. | Data quality, Attribution logic |
| 3 | 엔지니어 성과 지표로 30일 내 같은 장비 재방문율(One-time fix)을 설계, 긴급수리 WO만 보면 생기는 왜곡(한 엔지니어가 WO 90%를 긴급으로 등록)을 유형 무관 계산으로 바로잡아 13~30% 분포로 정리. | Designed a 30-day repeat-visit rate as an engineer quality KPI, correcting the skew from counting only emergency work orders (one engineer logged 90% that way) by counting all types, giving a 13-30% spread. | KPI design, Bias correction |
| 4 | 엔지니어별 WO 입력 시점을 실측(최대 92% 사후 입력, 월말 당일 88~96% · 7일 후 95~99% 입력)해, 월말+7일이 안 지난 달은 '입력 진행 중'으로 표시하고 다음 갱신 때 자동 보정. | Measured work-order entry lag by engineer (up to 92% logged after the fact; 88-96% in by month-end, 95-99% after 7 days) and flagged months under 7 days past close as still being entered, self-correcting on the next refresh. | Data latency, Reporting accuracy |
| 5 | 가격표에 레이버 표준요율이 없어 유상 WO 레이버 533건(825시간) 중 24건만 청구되던 구조를 찾아 미청구 추정 KPI로 대시보드에 추가. | Found that with no standard labor rate in any price book only 24 of 533 labor lines (825 hours) on billable work orders were charged, and added an unbilled-labor KPI to the dashboard. | Revenue leakage, T&M |
| 6 | 원가가 빈 608라인을 추적해 607건이 부품이 아닌 출장 항목임을 확인, 무상 부품원가와 청구 비율 계산이 맞다는 것을 검증. | Traced 608 lines with no cost and found 607 were travel charges keyed as parts, confirming the free-part cost and billing ratio stood as computed. | Data validation |
| 7 | 엔지니어가 WO에 첨부하는 장비 로그 파일의 펄스 카운터를 읽어 레이저 1,262대의 연간 샷 사용량을 산출(설치일 기준 연도 배분, 이상치·카운터 리셋·중고 장비 자동 판별). | Derived annual shot usage for 1,262 installed lasers by parsing pulse counters from log files attached to work orders, with day-weighted yearly allocation and automatic outlier, counter-reset and used-unit detection. | Unstructured data, Feature engineering |
| 8 | 서비스 분석을 월마감 자동 수집 다음 단계로 붙여 매달 1월부터 전 기간을 다시 계산, 늦게 입력된 WO가 지난달 수치에 자동 반영되게 구성. | Chained the service analysis onto the month-end collection run so the full period is recomputed every month and late work orders flow back into prior months. | Data pipeline, Automation |

## 재고 분석 · FSE / 창고

| # | 한국어 | 영문 | JD 키워드 |
|---|---|---|---|
| 9 | 11개 재고 카테고리 월마감 대시보드 안에 FSE 엔지니어 10명별 온핸드·소비·입고·회전율 모듈을 만들어 과다재고·부족 위험을 구간별로 표시. | Built a per-engineer module (on-hand, consumption, receipts, turnover for 10 field engineers) inside an 11-category month-end inventory dashboard, flagging excess and shortage risk by band. | Inventory analytics, Dashboard |
| 10 | 월별 상관분석으로 FSE 부품 소비가 WO 증가와 같이 움직임(부품 사용 WO↔소비 0.82)을 보이고, 출고 증가의 상당 부분이 신규 엔지니어 투입 효과임을 설명. | Showed with monthly correlation that field part consumption tracks work-order volume (0.82 between part-using WOs and consumption) and that much of the rise came from newly added engineers. | Correlation analysis, Root cause |
| 11 | FSE 로케이션 SLOB 재고를 담당자별로 추적하고, 엔지니어 확인 결과를 반영해 반납 기준을 '12개월 미소모 + $1,000 이상'으로 재설정. | Tracked slow and obsolete (SLOB) stock in field engineer locations and reset the return rule to 12 months idle and $1,000+ after engineer feedback. | SLOB, Inventory policy |
| 12 | 2022년 이후 오라클 입출고 트랜잭션을 월별로 수집·집계해 창고 처리량 2.1배(CAGR 약 21%) 증가를 보여주고 APAC 리전에 창고 확장 근거로 제시(연간 추정치는 과거 연도 백테스트로 오차 평균 -1.6% 검증). | Quantified a 2.1x rise in warehouse throughput since 2022 (about 21% CAGR) from monthly Oracle transaction data to make the case for expansion to APAC, backtesting the full-year estimate method at -1.6% average error. | Trend analysis, Business case |
| 13 | Oracle export가 5,000행에서 경고 없이 잘리는 문제를 찾아 기간 분할 재추출과 Transaction ID 중복 제거로 원천 데이터 누락을 차단. | Caught Oracle exports silently truncating at 5,000 rows and prevented data loss with date-split re-exports deduplicated on transaction ID. | Data integrity, ETL |

## 수요예측 · S&OP

| # | 한국어 | 영문 | JD 키워드 |
|---|---|---|---|
| 14 | 2022년 이후 품목별 출하 이력으로 시계열 모델(Chronos-2, TimesFM, LightGBM, 이동평균 등)과 본사 S&OP 예측을 6개 회차 롤링 백테스트, 품목별 정확도는 모델(WAPE 46.5% vs 52.2%), 총량은 S&OP(편향 -11% vs -30%)가 낫다는 결론으로 역할 분담 제안. | Backtested time-series models (Chronos-2, TimesFM, LightGBM, moving averages) against the HQ S&OP forecast over six rolling cycles, recommending models for item mix (WAPE 46.5% vs 52.2%) and S&OP for the total (bias -11% vs -30%). | Forecasting, Backtesting, S&OP |
| 15 | Salesforce 설치장비 대수를 수요 변수로 붙여 품목 예측을 보강하고, 소모성 키트는 누적 출고 장비 대수 기반 회귀로 WAPE 14.6%(이동평균 16.0%)를 기록. | Added installed-base counts from Salesforce as a demand driver, reaching 14.6% WAPE on a consumable kit with an installed-base regression versus 16.0% for a moving average. | Driver-based forecasting, Regression |
| 16 | 5종 월간 데이터를 합쳐 본사 S&OP 예측이 실제 평균 판매와 30% 이상 어긋난 SKU를 자동 표시하는 재고 대시보드 구축, 예측 조정 요청 근거로 활용. | Built an inventory dashboard merging five monthly sources that auto-flags SKUs where the HQ S&OP forecast drifts 30%+ from actual average sales, used as evidence for forecast adjustment requests. | Forecast accuracy, Exception reporting |

## BI · 영업 (PM/BI/Sales Ops JD에서만, SCM JD에는 빼거나 1줄)

| # | 한국어 | 영문 | JD 키워드 |
|---|---|---|---|
| 17 | Sales Admin과 협업해 사내 영업 실적 대시보드 구축을 주도, Salesforce에 없는 출하 기준 매출·담당자별 목표·거래 구분 데이터 통합. | Led the build of an internal sales performance dashboard with Sales Admin, adding shipment-based revenue, per-rep targets and channel detail not visible in Salesforce. | BI, Stakeholder management |
| 18 | 월별·분기별 Top Sales Meeting 발표자료를 실데이터 리포트로 대체하고 기존 덱 수치와 대조 검증. | Replaced the manually built monthly and quarterly Top Sales Meeting deck with a live-data report, reconciled against prior deck figures. | Reporting automation |
| 19 | DCD 주문 감소 병원을 3단계로 자동 판정하고, 장비 로그(쿨링 방식·Alex/YAG 샷)로 환자 감소·에어쿨링 전환과 구분해 써드파티(비정품) 캔 의심 병원을 추출(첫 분석 감소 19곳 중 11곳), 정품 사용 병원 리스트에서 제외. 매달 월마감 때 자동 재분석. | Auto-flagged clinics with falling DCD orders in three tiers, then used laser logs (cooling mode, Alex/YAG shots) to separate patient decline and air-cooling switches from suspected third-party (non-genuine) can use (11 of 19 flagged in the first run), removing them from the genuine-user clinic list; re-run automatically at each month-end close. | Sales analytics, Anomaly detection, Log analysis |
| 20 | 영업팀·Sales Admin의 요구사항을 모아 범위와 일정을 정하고 2026년 6월까지 구축, 2분기 말 오픈 후 3·4분기 내내 기존 실적 엑셀과 나란히 운영하며 숫자를 건별로 맞춘 뒤 영업팀장과 정한 일정대로 2027년 1월부터 엑셀을 대체. | Gathered what the sales team and Sales Admin needed, set the scope and schedule and built it by June 2026; after launching at the end of Q2, ran it through Q3 and Q4 alongside the existing sales spreadsheets and matched figures line by line, then replaced the spreadsheets from January 2027 on a timeline agreed with the sales team lead. | Project lead, Rollout |

---

## 1페이지 이력서에 넣을 때 추천 조합

- **Data Analyst / BI**: 요약 1줄 + #1, #3, #14, #12 (매출 구조 · KPI 설계 · 예측 · 비즈니스 케이스)
- **Service Ops / Field Service**: #1, #3, #5, #7
- **S&OP / Demand Planning**: #14, #15, #10, #16
- **SCM / Inventory**: #9, #11, #12, #1

## Skills 줄 (영문)

SQL (SOQL), Python (pandas), time-series forecasting and backtesting (WAPE, bias), KPI design, Excel, HTML/JS dashboards, Salesforce, Oracle Fusion, Playwright data collection

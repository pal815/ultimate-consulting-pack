# 04 — 슬라이드 디자인 아키타입 라이브러리

> 출처: 2차 추출 워크플로 (2026-06-10), 로컬 `pdf/` 사본 기준 페이지 번호 병기.
> 가장 가치 높은 소스: 실제 클라이언트 산출물 2건 (McKinsey LA 덱·NJ 제안서) + 슬라이드 네이티브 3건 (BCG AI Radar, KPMG Decoding Value, KPMG AI Pulse).

---

## 1. 모니터링·트래킹 아키타입 (분기/월간 반복 보고의 표준)

### 1-1. KPMG AI Quarterly Pulse (9pp, 분기 반복 서베이 readout) — 반복 모니터링 산출물의 최근접 원형 ⭐
- **Executive summary = 3등분 컬럼**: 각 컬럼 상단에 2~3줄 굵은 선언형 테마 헤드라인 + 하단 불릿 (p.2)
- **QoQ 미니표**: 지표명 좌측, "X%, compared to Y% last quarter" 우측, 행 교차 음영 (p.3)
- **스탯 콜아웃 밴드**: 틴트 가로 스트립에 초대형 % + 굵은 주장 ("57% expect to achieve measurable ROI in 12 months.")
- **괄호 델타 관용구**: 모든 불릿 지표에 "(82% up from 56%)" 부착
- **Q2 vs Q3 쌍막대**: 막대 내부 데이터 라벨, 색으로 분기 구분 (navy=전분기, purple=당분기) (p.5)
- **도넛 게이지 5카드 스펙트럼**: 카드마다 거대 % + 정의 한 줄 (p.6-7)
- 레이아웃: 좌측 ~22% 다크네이비 세로 레일에 섹션 타이틀, 우측 백색 영역에 모듈형 스탯 블록 적층

### 1-2. Deloitte State of AI (41pp, 웨이브 추적 서베이) — 웨이브 간 변화 표현의 표준
- **Today vs In-two-years 사다리**: 5단계 척도(Not at all → Fully integrated)의 100% 적층 컬럼 2개 + 박스 테이크어웨이 ("23% today / 74% in two years") (Fig.7 p.17)
- **YoY 추적 칩**: top-box 점수 옆 "+4pp / −3pp / +6pp" 알약 주석 (Fig.12 p.28)
- **달성 중 vs 희망 쌍막대** = 가치실현 갭 차트 (Fig.2 p.10) → "현 SoV vs 목표 SoV" 직행 템플릿
- **워크호스 레이아웃**: 좌 1/3 헤드라인+내러티브, 우 2/3 엑시빗 1개 — 캡션에 "Figure N: title (percent)" + 서베이 문항 + N= + 반올림 각주 **상시 인쇄**
- 지도+지역 스탯 알약 ("56% Today → 77% in 2 years") (Fig.10 p.23)

### 1-3. 실제 산출물의 트래커 슬라이드 (McKinsey LA p.15) ⭐
- **권고 이행 현황표**: 이전 보고서 권고 10건을 거버넌스/시스템 성과로 그룹핑, 상태 열 = Implemented / Partially implemented, 변화 유형 태그 = Policy / Operational
- 타이틀이 곧 집계: "implemented 5/10 recommended improvements with the rest in progress"
- **개입 전후 성과 차트** (p.18): 단일 시계열 막대 + 개입 시점 연결 성장 주석 (+13%, +35%)

### 1-4. 콘텐츠 트래커 디바이더 (McKinsey LA p.4/14/20)
- 같은 3항목 목차를 장 전환마다 반복, 현재 섹션만 강조 — 긴 덱의 위치 감각 유지 장치

---

## 2. KPI 트리·밸류 드라이버 아키타입

### 2-1. KPMG SG&A 드라이버 트리 (Driver-based Planning p.4)
- 4계층: Target SG&A → Selling/G&A → Marketing·Sales Personnel → leaf (Media Fees, Market Share, # of Media Platforms)
- **범례로 정성(연청)/정량(진청) 드라이버 구분** — 비정량 지표 처리의 시각 표준
- 정량 leaf에는 산식 명기, 정성 leaf에는 Low/High Impact Indicator

### 2-2. KPMG Decoding Value 트리 슬라이드 3장 (pp.9-11, PowerPoint 네이티브)
- 4계층 분류: Target Indicator → Financial Indicators → Strategic/Operational Value Drivers → External Factors
- 매출/비용/운전자본 각각 1장씩 — 트리 1장에 다 넣지 않고 분할

### 2-3. Deloitte Enterprise Value Map (1pp 포스터) — 트리+매트릭스 이중 구조의 정점 ⭐
- 5계층 트리: navy 정점(Shareholder Value) → rust 1티어 4개 → rust 2티어 10개(재무제표 라인 매핑) → 백색 적윤곽 "Improve X" 레버 → 수백 개 실천 카드
- **행 오버레이**: 좌측 레일이 "How Value is Created" / "What You Can Do" → "Change What You Do"(구조 전환) vs "Do What You Do Better"(운영 개선) 행으로 분할 — 모든 카드가 열 부모(드라이버)와 행 유형(레버 종류)을 동시 보유
- **색 = 제2 분류축**: 실천 카드를 7개 비즈니스 프로세스 그룹 색으로 구분 + 좌하단 범례
- 폰트 크기 사다리(12pt→1.6pt)만으로 계층 인코딩, 한 페이지 2,392개 텍스트 스팬 (벽 포스터용)
- **양방향 traversal 규칙**: 위→아래 "이걸 어떻게 개선하나?", 아래→위 "왜 이걸 하나?" — 모든 전술이 KPI에, 모든 KPI가 전술에 닿는지 QA
- → AEO 버전: 정점 = AI 답변 점유율, 1티어 = 인용 가시성/정확성/후보 포착/전환, 카드 색 = 실행 주체(콘텐츠/웹개발/PR/데이터)

---

## 3. 우선순위·로드맵 아키타입

- **버블 매트릭스** (KPMG Decoding Value p.15): Business risk × Implementation Complexity, 버블 크기 = EBITDA impact, 탈락 항목에 "(deprioritised)" 명기
- **3-wave self-funding 로드맵** (p.17): Wave 1 (4-6개월) 현금 창출 → Wave 2 (6-9개월) → Wave 3 (6-12개월), "cash-positive order" + 누적 순가치창출 곡선 병기
- **What's Next 성숙도 분기 권고 그리드** (Accenture pp.20/32/45/57): 4~5 컬럼 = 도입 성숙도 페르소나 (early adopter / just preparing / slower approach / how to preserve trust), 각 컬럼에 명령형 동사 액션 블록 2개 — 계열사/제품라인별 성숙도 차등 로드맵에 직행
- **수요-공급 워터폴** (McKinsey LA p.13): Supply Today → 증분 → Supply Gap → Demand 2025, 괄호 주석
- **솔루션 워터폴 + 비용 스트립** (LA p.23): 유입을 출구 채널별로 분해, 막대 아래 $비용 행 ($3M → ~$360-410M) 병행 — 액션과 비용을 한 장에
- **시나리오 감응도 쌍둥이 레이아웃** (LA p.24): 동일 워터폴을 0% vs 9% 가정 하에 좌우 병치, CAGR 대비 (-0.4% vs +3.4%)

---

## 4. 진단·증명(Proof) 아키타입

- **OHI proof 차트**: Top 25% = 68 / Middle = 48 / Bottom = 31 + "2x" 콜아웃 — 점수와 재무성과 상관을 한 장에
- **Bain 성숙도-성과 결합 차트** (Fig.2): 5단계 성숙 모델 각 단계에 "재무 리더 비율" 15/17/29/43/62% 부착
- **상관 엑시빗** (LA p.9): 이중축 콤보 (PIT 카운트 vs Fair Market Rent, 2007-2017) + CAGR 콜아웃
- **누진 빌드 코로플레스** (LA p.10-12): 동일 지도(시애틀 zip별 임대료 부담)를 2011→2014→2017 3연속 슬라이드로 반복, 범례 고정, 패널 추가 — 악화 추세의 서사적 시각화
- **배율 격차 차트** (LA p.8): 일반 vs 노숙 인구의 인종별 100% 적층 2개 + 배율 열 (0.1x~6x)
- **긴장쌍 빅넘버** (BCG p.6): 좌 green 패널 거대 "75%" vs 우 off-white "… but, only 25%" — 말줄임표로 연결
- **거대 배율 콜아웃** (Accenture): 차트당 1개 "17x / 41x / 4x" 초대형 주석

---

## 5. 실제 클라이언트 덱의 페이지 가구 (McKinsey LA — 산출물 표준)

모든 본문 슬라이드에:
1. 엑시빗 위 **키커 라인**: 지표명 + 단위 명시
2. 좌하단 **SOURCE 라인**
3. **번호 각주**에 방법론·범위 단서 (수치마다 명시적 range)
4. 날짜 + 기밀 표기 푸터, 좌상단 페이지 번호
5. 표지: 엔게이지먼트 타이틀 + "Final report | December 15, 2017" + CONFIDENTIAL AND PROPRIETARY 블록(언론 문의 라우팅 포함)
6. **Context and approach 슬라이드** (p.3): 좌 = Context(범위·이전 보고서 연결), 우 = Approach & resources (인터뷰/보고서/데이터/신디케이션 4개 인풋 스트림)
7. **거버넌스 책임 그리드** (p.16): 3역할(정책방향/재원배분/지원기능) × 3주체 매트릭스 + 좌측 여백 'so what' 콜아웃 — "influence but not authority" 진단
8. **재원 매트릭스** (p.17): 개입유형 10행 × 재원주체 4열, 셀 = $M+행비중%, 'Majority investor' 음영

---

## 6. 제안서(Proposal) 아키타입 (McKinsey NJ, 165pp — 희귀 원본)

- **하이브리드 포맷**: 세로 Word 본문 + 가로 PPT 엑시빗 인라인 삽입, 캡션 "Exhibit N: <완전한 선언문>" (이탤릭 블루) — "본문이 서술하고 슬라이드가 증명한다"
- **RFP 미러링 탭 구조**: "1.0 Management Overview – Tab 1" ~ "10.0 Additional Requirements – Tab 10" — 평가 항목과 1:1 대응
- **Practice qual-pack 1페이저**: Who we serve / Areas of expertise / Example engagements / Recent publications 4분면
- **프레스 인용 모자이크**: 제3자 인용 박스 5-6개 타일링 (FDNY 서장, 지미 카터, NYT...) — 문서 내 3회 반복
- **펌 팩트 밴드**: 좌측 카테고리 라벨 적층 (Established firm / Global reach / ...) + 정량 증거 불릿 (17,000명, 99개 오피스 56개국)
- **표준 이력서 템플릿**: 헤더 블록 (Proposed Role / Role in McKinsey / Years...) + Background + Education 표 + Work History 표 + Relevant Experience
- **리스크 레지스터**: 주(State) 측 실행 리스크 ↔ McKinsey 회피·완화 액션 쌍 테이블
- **2열 대비 엑시빗** (Ex.41): 셰브론 헤더 밴드 "Many successes to date… / …yet a long road ahead" + 좌 성과 불릿 + WSJ 인용 박스 / 우 사진+배너 카테고리 카드 3개
- **세그먼테이션 엑시빗** (Ex.33): 130개 솔라 프로젝트를 3가지 절단(지역/기능/클라이언트 섹터)으로 분해, "100% =" 관행

---

## 7. 펌별 브랜드 디자인 시스템 비교

| 펌 | 팔레트·타이포 | 시그니처 장치 |
|---|---|---|
| **BCG** (AI Radar) | 그린 패밀리 = 리더/긍정, 그레이 = 후발/중립, 블랙 = 대비 패널; Henderson풍 휴머니스트 산스 초굵은 헤드라인 | 40/60 하프스플릿(단색 패널+엑시빗 1개); 헤드라인 내 2~4단어만 그린 하이라이트; 풀블리드 그라데이션 디바이더에 중앙 백색 질문 1개 (번호 아젠다 대신 질문 아젠다); 도넛 위 백색 호 브래킷 "+80%" |
| **Accenture** (Tech Vision) | 백 + 풀블랙 패널 + 단일 바이올렛 액센트; 생성형 3D 리퀴드글래스 아트 | 6부 챕터 스켈레톤 고정 반복 (opener→타임라인→Big Picture→Technology→Implications→What's Next→Portrait); 다크 타임라인에서 과거=백, 예측=퍼플 (색이 사실/전망 구분); 'The Technology' 50/50 페이지 (좌 3질문 그리드: What is it? / How does it connect? / Who is doing it today?) |
| **KPMG** (Pulse) | 다크네이비 + 일렉트릭 퍼플/코발트 + 시안; 컨덴스드 엑스트라볼드 백색 타이틀 | 좌 22% 다크 레일 + 우 모듈 스탯 블록; 라운드 카드 그리드 (콜론 종결 선언형 리드인); 도넛 게이지 카드 |
| **Deloitte** (State of AI) | 백 바탕 + 그린 액센트 + 무지개 그라데이션 스월 모티프 | 좌 1/3 텍스트 + 우 2/3 엑시빗 1개; Figure N 캡션 규율 (문항+N=+각주 상시); 풀폭 인용 밴드; 권고 6개 각 1페이지 (원형 아이콘 + 2줄 명령형 타이틀 + 2열 본문) |
| **McKinsey** (산출물) | 절제된 차트 중심, 페이지 가구 규율 | 수치 내장 완전문장 타이틀; SOURCE/각주/range 명시; 접속사 수평 논리 |

---

## 8. AEO/GEO 덱 적용 우선순위 (디자인 차원)

1. **분기 모니터링 리포트** → KPMG Pulse 골격 (3컬럼 요약 + QoQ 미니표 + 델타 관용구) + Deloitte 추적 칩(+Npp)
2. **KPI 거버넌스 1장 맵** → Deloitte Value Map 구조 (정점=AI 답변 점유율, 카드 색=실행 주체) — 임원이 한 장에서 KPI와 주체를 동시에 읽음
3. **8축 액션 우선순위** → KPMG 버블 매트릭스 + "(deprioritised)" 명기, 이어서 3-wave self-funding 로드맵
4. **진단 증명** → 긴장쌍 빅넘버 (BCG) + 성숙도-성과 결합 (Bain) + 상관 콤보 차트 (LA p.9)
5. **이행 점검(차기 보고)** → LA p.15 트래커 표 + p.18 개입 전후 차트
6. **페이지 가구** → LA 표준 (키커·SOURCE·range 각주) — 본 프로젝트의 no-fabrication 원칙과 직결

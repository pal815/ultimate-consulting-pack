# 02 — 스토리라인·로직 패턴 라이브러리 (MBB / Big4 공통 문법)

> 출처: deep-research 1차 워크플로 (2026-06-10), 7개 1차 소스 25개 주장 전건 3-0 적대적 검증 통과.
> 모든 구성 요소는 펌 공식 도메인 PDF에서 verbatim 확인된 것이며, 패턴 추상화 자체는 분석자 종합임.

---

## 1. 진단 → KPI → 로드맵 스토리라인의 공통 문법 (4단계)

검증된 7개 문서(McKinsey ×3, Bain ×1, KPMG ×3, PwC Strategy& ×1)가 모두 동일한 4단계 서사 구조로 수렴:

### ① 복합 진단 지수(Composite Index)를 톱다운으로 분해
| 펌 | 지수 | 분해 구조 |
|---|---|---|
| McKinsey DQ (2015) | Digital Quotient | 4개 차원 (Culture, Strategy, Capabilities, Organization & Talent) → 명명된 management practices (Risk appetite, Test and learn, Two-speed IT) |
| McKinsey OHI (~2011) | Organizational Health Index | 지수 → 9 elements (Direction, Leadership, Accountability, Coordination & control, Capability, Motivation, Environment & values, External orientation, Innovation) → 37 practices |
| KPMG Decoding Value (2025) | Value Driver Tree | Target Indicator → Financial Indicators → Strategic/Operational Value Drivers → External Factors (4계층) |

**규칙**: 지수는 반드시 "차원 → 하위 실천항목"의 2~4계층으로 분해되어 측정 가능성을 보여줘야 한다. (AEO/GEO 적용: AI 가시성 지수 → 요소 → 실천항목)

### ② 점수-재무성과 연결 증명 차트 (Proof Chart) — 액션 제안 전에 반드시 등장
- OHI: 상위 25% 분위 = EBITDA/매출 중앙값 초과 확률 **68%** vs 하위 25% = **31%**, "**2x**" 콜아웃
- Bain (2017): 디지털 성숙 5단계별 "재무 리더 기업 비율" **15% → 17% → 29% → 43% → 62%** (성숙도와 성과를 한 슬라이드에 결합)

**규칙**: 진단 점수는 액션을 제안하기 전에 반드시 화폐화/성과화된다. "점수가 높으면 돈을 번다"를 한 장으로 증명.

### ③ 우선순위화: "한 줌(handful)"의 이니셔티브로 압축
- McKinsey DQ: "**no more than three to five**" 기회 영역으로 압축
- KPMG Decoding Value p.15: 2축 버블 매트릭스 (Business risk × Implementation Complexity, 버블 크기 = EBITDA impact), 탈락 항목에 명시적 "**(deprioritised)**" 라벨

**규칙**: 우선순위 매트릭스에는 탈락한 것도 보여주고 탈락했다고 명시한다 (전부 다 하자는 인상 금지).

### ④ 웨이브/페이즈 로드맵 + 추적 주기 명시
- KPMG: 3-wave self-funding 로드맵 (Wave 1: 4-6개월, Wave 2: 6-9개월, Wave 3: 6-12개월) — 1차 웨이브의 현금 창출이 후속 웨이브 재원 ("cash-positive order") + 누적 가치창출 곡선(cumulative net value creation curve) 병기
- OHI: "periodically ... track progress" — 주기적 재서베이로 모니터링 체계화
- PwC SPM: "12~18개월" 실행·변화관리 로드맵

**규칙**: 로드맵은 (a) 웨이브 단위, (b) 자체 재원 조달(self-funding) 논리, (c) 재측정 주기를 갖춰야 완결.

---

## 2. McKinsey DQ의 3단계 클로징 문법 (보고서 마무리 표준)

> "1. Agree on where you really are → 2. Prioritize those areas likely to generate the greatest value → 3. Focus on rapidly scaling — not just launching — priority initiatives"

- 현재 위치 합의 → 가치 기준 우선순위 → **출시가 아니라 스케일링**에 집중.
- "rapidly scaling — not just launching" 같은 대조 강조(not just X)는 McKinsey 클로징의 전형 수사.

---

## 3. OHI 엔게이지먼트 모델 — 진단→액션→모니터링 워크플로 전체 템플릿

4단계: ① 진단 서베이 → ② 독점 DB(900+ 조직) 벤치마킹 → ③ 리더십 워크숍에서 interventions/initiatives/milestones 도출 → ④ 주기적 추적 서베이.

> verbatim: "McKinsey leaders share OHI results with leadership and facilitate management workshops to discuss implications, set aspirations, develop interventions and initiatives, and identify milestones... The OHI survey is conducted periodically to comprehensively or selectively track progress"

**주의(검증자 메모)**: 2023-24 OHI 리프레시에서 37→43 practices, DB 2,500+ 조직으로 확대. 이 브로셔는 "고전 아키텍처 패턴"으로만 인용할 것. 현행 스펙으로 인용 금지.

---

## 4. MBB vs Big4 구조 차이 (검증된 셋 내에서 관찰)

| | MBB (McKinsey, Bain) | Big4 (KPMG, PwC) |
|---|---|---|
| 도입부 | **독점 지수**와 그 재무성과 상관관계로 시작 | **서베이 통계** 또는 재무 분해(드라이버 트리, 라이프사이클 KPI 표)로 시작 |
| 방법론 위치 | 지수 자체가 곧 방법론 (전면 배치) | 펌 방법론은 마지막 장 ("How KPMG can help", "At KPMG, we would typically start with...") |
| 정당화 방식 | 지수↔성과 상관 + 명망 로고 | 표본 규모 + 워크드 예시(worked example) |

---

## 5. 신뢰성 확보 수사 (Credibility Moves)

1. **표본 규모 + 명망 로고**: "alpha tested with more than 100 thought leaders and 200 companies worldwide, including Google, AOL, Nickelodeon, Starwood, and Twitter" (McKinsey DQ)
2. **독점 데이터베이스**: "900+ organization database" (OHI), "2,500+" (현행)
3. **글로벌 서베이 스펙 명시**: "1,993 participants in 105 nations... weighted by the contribution of each respondent's nation to global GDP" (McKinsey State of AI 2025 — 'About the research' 단락 문법의 표준)
4. **케이스를 'business situation → impact' 포맷으로**: PwC SPM의 금융기관 3개 사례

---

## 6. 균형 잡힌 KPI 거버넌스 설계 (PwC Strategy& SPM, 2017)

명명된 4요소 SPM 프레임워크:
1. 전략 목표를 일상 운영 목표로 캐스케이드
2. 보고용 균형성과표(balanced scorecard) 구축 — 4차원: financial, customer, internal business/operations, innovation & growth
3. "metrics that matter"로 보고 간소화
4. 운영·전략 의사결정의 테스트/검증

클라이언트 도입 플레이북 (verbatim 확인): 목표 캐스케이드 → **KPI library 정의** → BU별 KPI 대시보드 → 월간 운영 리포트 목업 → 다차원 P&L → 12~18개월 실행 로드맵.
(주의: 보고서 본문은 Kaplan-Norton을 명시 인용하지 않음 — 그 매핑은 해석임)

---

## 7. KPI 트리 메커니즘 (KPMG Driver-based Planning, 2023)

- **양방향 캐스케이드 로직**: "cascade **up** the tree" (운영 레버 → 재무 결과, 예측용) / "cascade **down**" (재무 목표 → 운영 의사결정, 전략용)
- **정성/정량 혼합 측정**: 정량 드라이버에는 명시적 산식 (예: Market Demand = Total Category − Substitute Products), 정성 드라이버에는 Low/High "Impact Indicator"
- → AEO/GEO 직접 적용: 인용(citation)·감성(sentiment)처럼 정량화가 어려운 드라이버는 Impact Indicator 패턴으로 처리

---

## 8. 라이프사이클 단계별 KPI 처방 (KPMG Decoding Value, 2025, p.4)

"KPI / What it is / What it indicates" 3열 표 포맷:
- **Start-up**: CAC, CLTV, net burn & runway, MAU/DAU
- **Growth**: revenue growth, gross margin, retention, operating margin
- **Maturity**: diluted EPS, FCF/share, economic profit, ROIC
- **Decline**: cost reduction, asset turnover, D/E, divestiture proceeds

**패턴**: KPI를 한 번에 다 주지 않고 "단계"에 따라 다른 KPI 세트를 처방 → AEO/GEO 성숙 단계별 KPI 세트 설계에 직접 전용 가능.

---

## 9. AEO/GEO 덱으로의 직접 매핑 (종합)

> AEO 가시성 지수 (→ elements → practices) → share-of-answer→매출 증명 차트 → risk×complexity 우선순위 매트릭스 → self-funding 웨이브 로드맵 + 주기적 재측정.

| 표준 문법 | AEO/GEO 적용 |
|---|---|
| 복합 지수 분해 | AI Commerce Readiness 지수 → 6 컴포넌트 → 실천항목 (이미 v37 산식과 동형) |
| Proof chart | "AI 답변 인용률 상위 분위 vs 하위 분위의 전환·매출 차이" 한 장 |
| 3~5개 압축 + (deprioritised) | 8축 액션을 버블 매트릭스에 올리고 탈락 항목 명시 |
| 웨이브 로드맵 + 재측정 | Wave 1 quick-win(메타데이터·FAQ)이 만든 성과로 Wave 2~3 정당화, 분기별 재진단 |

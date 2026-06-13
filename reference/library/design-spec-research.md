# 06 — 정밀 디자인 스펙·레이아웃 택소노미·구현 교훈 (웹 deep-research)

> 출처: 5차 deep-research 워크플로 (2026-06-13), 5개 각도 × 22개 소스 × 97개 추출 주장 → 상위 25개 적대 검증.
> **검증 강도 경고**: 25개 중 **3-vote 적대 검증을 통과한 강한 주장은 1건(2-0)뿐**이고, 나머지는 서버 rate limit으로 검증 에이전트가 무투표(0-0)로 남았다. 따라서 아래 스펙은 **신뢰도 라벨(HIGH/MEDIUM/LOW)** 을 반드시 함께 읽어야 하며, HEX·폰트·치수는 **공식 가이드라인이 아니라 서드파티 관찰·추정**임을 전제로 "템플릿 디폴트의 출발점"으로만 쓴다.
> **로컬 실측과의 관계**: 본 문서는 *웹에서 수집한 일반론·추정 스펙*이다. 우리가 실물 PDF를 보유한 펌(McKinsey·BCG·Bain·Deloitte·PwC·EY·KPMG·Accenture)의 **정확한 HEX·기하**는 [07_graphic_design_system.md](07_graphic_design_system.md) + `design_tokens/*.json`의 **픽셀 실측값이 본 문서의 추정값보다 우선**한다. 06은 폰트명·라이선스·택소노미·구현 패턴처럼 이미지로 측정 불가한 정보의 1차 소스다.

---

## 1. 정밀 디자인 스펙 (각도 1)

### 1-1. 펌 전용 서체와 폴백 전략 ★ 템플릿 설계의 핵심 결론

| 펌 | 브랜드 서체 (관찰) | 템플릿 폴백 | 신뢰도 | 출처 |
|---|---|---|---|---|
| **BCG** | **Henderson Sans** — ZeCraft(Jean François Porchez) 디자인 **독점 폰트, 영구 비공개** | 클론 불가 → 휴머니스트 산스로 룩앤필 근사 (Arial 메트릭 호환은 **반증됨**) | **HIGH (2-0)** | [zecraft](https://www.zecraft.com/fonts/bcg-henderson-sans/), [behance](https://www.behance.net/gallery/41791781) |
| **McKinsey** | **Bower**(serif, Marvin Bower 명명) + **McKinsey Sans**(body) | 템플릿에서 **Bower→Georgia, McKinsey Sans→Arial** 치환이 실무 관행 | MEDIUM | [slideworks](https://slideworks.io/resources/decoding-mckinseys-visual-identity-and-powerpoint-template) |
| **Deloitte** | 브랜드 산스 (2022 현대화) — **Open Sans** 채택, 로고에서 블루 제거→흑백+그린닷 강조 | Open Sans / system humanist sans | MEDIUM | [prweek](https://www.prweek.com/article/1399193/deloitte-modernizes-its-brand-image) |
| **PwC** | 2025.04.29 리브랜드 — 'momentum mark' 로고 + **오렌지 시그니처 컬러** | 미확인(공식 HEX 미공개) | LOW (미검증) | [pwc](https://www.pwc.com/ph/en/news/2025/pwc-unveils-new-brand-positioning.html) |
| **KPMG** | 3색 블루 체계 | KPMG Blue #00338D / Medium #005EB8 / Light #0091DA | LOW (aggregator) | [colorcodeshub](https://colorcodeshub.com/brand/kpmg) |

**실행 규칙**: 전용 서체는 모두 비공개·임베딩 불가가 원칙(Henderson Sans가 그 일반화 근거). 따라서 200장 템플릿의 폰트 사다리는 **임베딩 없이 모든 PC에서 동일 렌더되는 시스템 폰트**(Arial·Georgia·Open Sans·Noto Sans KR/맑은 고딕)로 구성한다. → consulting-deck `theme.py`의 `FONT="Arial"` 기본값과 정합.

> **주의(반증된 주장)**: "Henderson Sans는 Arial과 metrically interchangeable" 주장은 **0-1로 반증**. Arial 폴백이 字寬 호환을 보장한다고 가정 금지 — 레이아웃은 폴백 폰트 기준으로 재측정해야 한다.
> **시대 정정**: 과제 제목의 'Deloitte 2025 리브랜드'는 사실 **2022 Tokyo world meeting 발표 refresh**. PwC만 2025.04 리브랜드가 실재(단 비주얼 디테일 미검증).

### 1-2. 코드화된 HEX·타이포 사다리 후보 (LOW — 비공식 모방, 출발점용)

- **mckinsey-pptx**(비공식 모방 프로젝트) `theme.py` 하드코딩: `deep_navy #0A1F3D`, `dark_navy #0F2A4A`, `bright_blue #2E9BD6`, `mid_blue #1F6FA8`, `light_blue #4FB2E5`, `royal_blue #2A2AE5`, status `green #4CAF50 / amber #F4C57A / red #E04E5E`. 폰트 Arial 5단 사다리: **타이틀 24 / 섹션 14 / 본문 12 / 차트 10 / 푸터 9 pt**. 마스터 16:9 = **13.333×7.5 in**, 마진 L/R 0.45·top 0.35·bottom 0.3, 타이틀 영역 top 0.45/높이 0.7 in. [출처](https://github.com/seulee26/mckinsey-pptx)
- **Anthropic 공식 pptx 스킬** 처방 사다리: 타이틀 36–44 bold / 섹션 20–24 / 본문 14–16 / 캡션 10–12 pt, 마진 최소 0.5 in. [출처](https://github.com/anthropics/skills)
- → 우리 `theme.py`는 액션타이틀 22pt·본문 12pt·캡션 9pt로 이미 양자 사이의 합리적 지점. **펌 정확 HEX는 07의 실측 토큰을 쓰고, 본 절은 교차검증·디폴트 출발점으로만 참조.**

---

## 2. 슬라이드 레이아웃 아키타입 택소노미 (각도 2)

### 2-1. Pareto 원칙 — ~20종이 덱의 80% ★ 200장 구성 근거

160+ McKinsey 덱 코퍼스에서 **약 20종의 distinct 슬라이드 타입이 전체 레이아웃의 80%**를 차지(MEDIUM). → 200장은 **~20개 코어 아키타입을 두텁게(각 펌 변주 포함), 나머지는 롱테일로 얇게** 구성하는 것이 정답. [slideworks](https://slideworks.io/resources/47-real-mckinsey-presentations)

### 2-2. 교차검증된 택소노미 3종 (통합)

**A. mckinsey-pptx 40종 명명 레이아웃** (python-pptx 코드화, 재현성 최고):
cover_slide, section_divider, agenda, executive_summary_takeaways, dark_navy_summary, growth_share/bcg_matrix(2x2), prioritization_matrix(3x3), issue_tree, org_chart, phases_chevron_3, gantt_timeline, funnel, comparison_table(Harvey balls), kpi_dashboard, waterfall 등. [출처](https://github.com/seulee26/mckinsey-pptx)

**B. PPT PowerTools 21종 컨설팅 표준** (Peter Lucas, 2024-10):
표지/목차/디바이더 · 익젝서머리 · 프레임워크 · 표준 텍스트 · 가설 · 옵션 평가 · 경쟁사 평가 · M&A 분석 · 마켓 스캔 · 프로세스·저니 · 트리 다이어그램 · 조직도 · 컬럼·바 차트 · 워터폴 · 라인 차트 · 버블·스캐터 · 파이 · 멀티 차트 · 인사이트·권고 · 타임라인·실행계획 · 넥스트 스텝. [출처](https://pptpowertools.com/slides-every-consultant-needs-in-their-template-deck/)

**C. McKinsey 빈출 본문 유형**: 익젝서머리(전 덱 등장) · 시장규모/성장 · 경쟁 포지셔닝 매트릭스 · 밸류체인 분해 · 시나리오 비교 · 권고안 요약 · 넥스트스텝/의사결정 프레임. [slideworks](https://slideworks.io/resources/47-real-mckinsey-presentations)

→ **셋의 합집합이 consulting-deck의 152 컴포넌트와 거의 1:1 매핑**된다. 200장 템플릿의 레이아웃 목록은 이 택소노미를 빈도순으로 정렬해 결정한다.

---

## 3. 미확보 슬라이드 실물 수확처 (각도 3)

- **고수율 venue**: Slideworks 큐레이션(BCG 105+, McKinsey 47+) · **Scribd · SlideShare · 정부 웹사이트 · 직접 펌 링크** (Slideworks가 자기 출처를 명시). [출처](https://slideworks.io/resources/54-real-bcg-presentations)
- **문서형 제안서 실물**: alexanderjarvis.com에 McKinsey Boston Public Schools 73pp RFP 응답(세로형, 1.0/2.1/3.2.1 번호체계, Table of Contents + **Table of Exhibits**: 타임라인·조직도·스킬매트릭스·프레임워크·가치도식 5종). [출처](https://www.alexanderjarvis.com/wp-content/uploads/2023/04/RFP-McKinsey-Boston-Public-Schools-Operational-AuditReview-RFP-Response.pdf)
- **여전한 공백**: 그래픽 KPI 대시보드·RACI/변혁 거버넌스·스티어링커미티 운영 슬라이드의 *브랜드 실물*은 이번에도 직접 확보 못함 → 우리 `kpi_tiles`·`raci`·`org_chart`·`maturity` 컴포넌트로 합성하는 것이 현실적 경로.

---

## 4. 차트·엑시빗 스타일 규약 (각도 4)

**MBB/McKinsey 정량 차트 원칙** (Umbrex, ex-McKinsey 네트워크, MEDIUM):
1. **절제된 중립 베이스 팔레트 + 단일 강조색** — 대부분 시리즈는 중립(그레이/네이비), 가장 중요한 요소(클라이언트·권고 시나리오)에만 강조색 1개. 무지개색·그라데이션·무거운 채움 금지.
2. **범례보다 직접 라벨링** — 라인/바에 직접 라벨, 중요 포인트(시작·핵심 변곡·끝)만 라벨링(전 데이터 라벨 금지).
[출처](https://umbrex.com/resources/the-busy-consultants-guide-to-quantitative-charts/design-principles-for-mckinsey-quantitative-charts/)

→ **consulting-deck `theme.py`의 데이터-잉크 규율(ACCENT 1색 강조 + 나머지 navy/grey, 그리드라인·3D·그림자 금지)과 정확히 일치** — 기존 설계가 옳았음을 외부 검증. think-cell과 MBB 관행의 정량적 차이는 미확보(open question).

---

## 5. AI 슬라이드 생성 구현 교훈 (각도 5) ★ 스킬 아키텍처 청사진

| 프로젝트 | 스택 | 핵심 패턴 | 출처 |
|---|---|---|---|
| **Anthropic 공식 pptx 스킬** | **pptxgenjs(JS)** 신규생성 + OOXML unpack 편집 | 3단계 강제: 분석(markitdown/thumbnail) → 생성/편집 → **검증(soffice→PDF, pdftoppm→JPEG, 서브에이전트 visual-QA 루프로 overlap/contrast/placeholder/alignment 점검)** | [anthropics/skills](https://github.com/anthropics/skills) |
| **tristan-mcinnis/pptx-from-layouts** | python-pptx | **Profile→Author→Render** — 마스터 레이아웃 프로파일링→`layout-catalog.md`+`config.json`→마크다운에 `[HINT: layout]` 태깅→placeholder 채우기 | [repo](https://github.com/tristan-mcinnis/pptx-from-layouts-skill) |
| **seulee26/mckinsey-pptx** | python-pptx | 40종 명명 레이아웃 + 전용 슬라이드 선택 서브에이전트 + theme.py 토큰 | [repo](https://github.com/seulee26/mckinsey-pptx) |

**스킬 설계 결론**:
1. **렌더-QA 루프 내장은 프로덕션 검증된 필수 요소** — consulting-deck의 `visual-qa` 서브에이전트 + `render_and_inspect.py`가 이미 이 패턴(우리는 LibreOffice 대신 PowerPoint COM 사용). 외부 검증 통과.
2. **2갈래 아키텍처가 모두 유효** — placeholder 채우기(python-pptx) vs scratch 생성(pptxgenjs). 우리는 **편집 가능 .pptx 산출 + 절대좌표 컴포넌트 합성**(python-pptx) 노선이며, 이는 "복잡한 MBB 다이어그램(Marimekko·Harvey·고스트애로우)은 placeholder로 표현 불가"라는 제약 때문에 정당. 단 **표지/디바이더/익젝서머리 같은 정형 페이지 가구는 마스터 레이아웃+placeholder 방식이 더 깔끔**하므로 ultimate-consulting-pack은 하이브리드(정형=마스터, 비정형=컴포넌트 합성)를 채택할 수 있다.
3. **레이아웃 카탈로그를 머신리더블로 열거** — pptx-from-layouts의 `layout-catalog.md`+`config.json` 패턴을 차용해, 200장 각각을 `{layout_id, firm_theme, component, placeholders}`로 인덱싱.

---

## 6. Open questions (다음 라운드 단서)

1. 펌 공식 브랜드 가이드라인 유출본(정확 HEX·웨이트·그리드·마스터 치수) — 현재 전부 서드파티 추정. **단 07의 픽셀 실측이 이 갭을 실물 기반으로 상당 부분 해소.**
2. PwC 2025 리브랜드 실제 비주얼(momentum mark·오렌지 공식 HEX), EY 리브랜드 여부.
3. think-cell 표준 vs MBB 차트 관행의 정량 사양 차이.
4. 브랜드 실물 KPI 대시보드·RACI·스티어링커미티 슬라이드.

---

## Provenance
- 5차 deep-research: 5각도·22소스·97주장 추출 → 25주장 검증. **confirmed 1(Henderson Sans 비공개, 2-0) / 나머지 24는 rate-limit으로 무투표.** 종합 단계가 신뢰도 라벨(HIGH/MEDIUM/LOW)로 정직 분류.
- 사용 규칙: ① HEX·폰트·치수는 LOW 기본, 07 실측을 우선. ② 폰트명·라이선스·택소노미·구현 패턴은 본 문서가 1차. ③ 클라이언트 실물 내용(수치·고유명사) 차용 금지 — 형식·구조만.

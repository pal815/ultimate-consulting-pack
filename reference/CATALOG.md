# Component Catalog — pick by data shape, then by message

This skill ships ~57 reusable `python-pptx` components in `components/`, grouped into three
buckets: **charts**, **named frameworks**, and **layouts & primitives**. For each slide the
`deck-architect` picks ONE primary component and DEFENDS the choice against the **data shape**
and the **message** — never by aesthetics.

> **Selection principle (Zelazny):** the *message* — not the raw data — picks the chart. The
> same dataset becomes a column chart, a bar ranking, or a slopegraph depending on the point
> you are making. First decide the takeaway, then route via the table below.

All components import shared tokens from `components/theme.py` (palette, fonts, grid, the
`add_action_title` / `add_callout` / `add_legend` primitives). Re-skin everything by editing
`theme.py` once. Exact parameters are in each function's docstring.

## Routing rule — data relationship → component (FT Visual Vocabulary)

| If the message is about… | Reach for |
|---|---|
| **Part-to-whole** (composition) | `add_stacked_column`, `add_stacked_bar_100`, `add_doughnut`, `add_marimekko`, `add_treemap`, `add_waterfall` |
| **Change over time** | `add_line_chart`, `add_area_chart`, `add_column_chart` (time), `add_slopegraph`, `add_gantt` |
| **Ranking** | `add_bar_chart` (sorted), `add_pareto`, `add_dumbbell` |
| **Magnitude / comparison** | `add_column_chart`, `add_bullet`, `add_kpi_tiles` |
| **Correlation** | `add_scatter`, `add_bubble` |
| **Distribution** | `add_heatmap`, `add_dumbbell` |
| **Deviation** (vs a baseline) | `add_deviation_bar`, `add_tornado`, `add_waterfall` |
| **Flow** | `add_sankey`, `add_waterfall`, `add_chevron_flow` |
| **Scoring** (options × criteria) | `add_scorecard` (Harvey balls), `add_comparison_table` |
| **Named strategic question** | a framework — see the framework table |

## Bucket A — Charts

| Component (KO) | Function | When to use | Data shape |
|---|---|---|---|
| 세로 막대(클러스터) | `add_column_chart` | item / period comparison | categories × series |
| 가로 막대(랭킹) | `add_bar_chart` | ranking (sorted) | categories × 1, sorted |
| 누적 세로 막대 | `add_stacked_column` | part-to-whole over categories | categories × series |
| 100% 누적 막대 | `add_stacked_bar_100` | composition-share comparison | categories × series |
| 꺾은선 | `add_line_chart` | trend over time | time × series |
| 영역(누적) | `add_area_chart` | cumulative magnitude/composition over time | time × series |
| 도넛 | `add_doughnut` | single-entity part-to-whole (≤6) | one series |
| 산점도 | `add_scatter` | correlation of two metrics | (x, y) points |
| 버블 | `add_bubble` | 3-variable magnitude/correlation | (x, y, size) |
| 실적+목표선 | `add_combo_target` | actual vs target | categories × 1 + target |
| 파레토 | `add_pareto` | 80/20 ranking + cumulative | categories × 1 |
| 레이더 | `add_radar` | multi-criterion profile | entities × criteria |
| 마리메코 | `add_marimekko` | 2-D part-to-whole (size × share) | columns {total, segments} |
| 워터폴 | `add_waterfall` | bridge / decomposition of a net change | start / deltas / end |
| 불릿 | `add_bullet` | KPI vs target with bands | value / target / bands |
| 하비볼 스코어카드 | `add_scorecard` · `add_harvey_ball` | options × criteria scoring | matrix of 0–1 |
| 토네이도 | `add_tornado` | sensitivity / two-sided compare | var × (low, high) |
| 슬로프그래프 | `add_slopegraph` | before→after ranking change | items × 2 |
| 덤벨 | `add_dumbbell` | gap between two points | category × (a, b) |
| 퍼널 | `add_funnel` | stage-to-stage conversion | ordered stages |
| 간트/타임라인 | `add_gantt` | workstream schedule | tasks × (start, end) |
| 히트맵 표 | `add_heatmap` | magnitude across a 2-D grid | rows × cols of values |
| 편차 막대 | `add_deviation_bar` | variance vs a baseline/zero | signed values |
| 트리맵 | `add_treemap` | hierarchical part-to-whole | weighted items |
| 생키 | `add_sankey` | flow source → use | flows (best-effort) |
| 고스트 애로우 / 셰브론 | `add_ghost_arrow` · `add_chevron_flow` | momentum / linear process | ordered steps |

## Bucket B — Named frameworks (100 total)

The 19 below are the original **core set**; the **81 in the extended library** (5× expansion)
follow under it, grouped by management domain. Each is a render-verified component —
call `add_<func>(slide, left, top, width, height, ...)` (inputs in each function's docstring).

### Core set

| Framework (KO) | Function | When to use |
|---|---|---|
| 2×2 매트릭스 | `add_matrix_2x2` | positioning on two dimensions |
| BCG 성장-점유율 | `add_bcg_matrix` | portfolio: growth × share, bubble = size |
| GE-맥킨지 9박스 | `add_ge_mckinsey` | portfolio: attractiveness × strength |
| Porter's Five Forces | `add_porter` | industry competitive structure |
| 가치사슬 | `add_value_chain` | activities → margin |
| 맥킨지 7S | `add_mckinsey_7s` | organizational alignment |
| Ansoff 매트릭스 | `add_ansoff` | growth strategy (product × market) |
| SWOT | `add_swot` | internal/external × positive/negative |
| PESTEL | `add_pestel` | macro-environment scan |
| 비즈니스 모델 캔버스 | `add_bmc` | 9-block business model |
| 고객 여정맵 | `add_journey_map` | stages × touchpoints + emotion |
| 이슈 트리 | `add_issue_tree` | MECE decomposition of a question |
| 가설 트리 | `add_hypothesis_tree` | hypothesis → sub → evidence |
| 가치동인 트리 | `add_value_driver_tree` | metric decomposed via +/× drivers |
| RACI | `add_raci` | responsibility across tasks × roles |
| 이해관계자 맵 | `add_stakeholder_map` | actors by power × interest |
| 성숙도 히트맵 | `add_maturity` | capabilities × maturity levels |
| 3 Horizons | `add_three_horizons` | growth across H1/H2/H3 |
| 균형성과표(BSC) | `add_balanced_scorecard` | objectives across 4 perspectives |

### Extended library — strategy · competition · portfolio · growth

| Framework (KO) | Function |
|---|---|
| Blue Ocean ERRC 그리드 | `add_errc_grid` |
| Blue Ocean 전략 캔버스 | `add_strategy_canvas` |
| 가치 디시플린(Treacy-Wiersema) | `add_value_disciplines` |
| 전략 다이아몬드(Hambrick-Fredrickson) | `add_strategy_diamond` |
| VRIO 프레임워크 | `add_vrio` |
| ADL 라이프사이클 매트릭스 | `add_adl_matrix` |
| 방향성 정책 매트릭스(DPM) | `add_dpm` |
| 핵심역량(Hamel-Prahalad) | `add_core_competence` |
| 경험곡선 | `add_experience_curve` |
| 산업 수명주기 | `add_industry_lifecycle` |
| 시나리오 플래닝 2x2 | `add_scenario_matrix` |
| 7 Powers(Helmer) | `add_seven_powers` |
| 포터의 다이아몬드 | `add_porter_diamond` |
| 포터 본원적 전략 | `add_porter_generic` |
| BCG 어드밴티지 매트릭스 | `add_bcg_advantage_matrix` |

### Extended library — change · org design · leadership

| Framework (KO) | Function |
|---|---|
| Kotter 8단계 변화 | `add_kotter_8step` |
| ADKAR 변화 모델 | `add_adkar` |
| Lewin 3단계 변화 | `add_lewin_change` |
| Bridges 전환 모델 | `add_bridges_transition` |
| Galbraith 스타 모델 | `add_galbraith_star` |
| Weisbord 6박스 모델 | `add_weisbord_six_box` |
| Burke-Litwin 변화 모델 | `add_burke_litwin` |
| Nadler-Tushman 일치 모델 | `add_nadler_tushman` |
| Greiner 성장곡선 | `add_greiner_curve` |
| Tuckman 팀 발달 단계 | `add_tuckman_stages` |
| Belbin 팀 역할 | `add_belbin_roles` |
| 상황적 리더십(Hersey-Blanchard) | `add_situational_leadership` |
| 관리격자(Blake-Mouton) | `add_managerial_grid` |
| GRPI 팀 효과성 모델 | `add_grpi` |
| 맥킨지 영향력 모델 | `add_influence_model` |
| 변화 곡선(Kübler-Ross) | `add_change_curve` |

### Extended library — marketing · customer · brand

| Framework (KO) | Function |
|---|---|
| STP 마케팅 | `add_stp` |
| 마케팅 믹스 4P | `add_marketing_4p` |
| 서비스 마케팅 믹스 7P | `add_marketing_7p` |
| AIDA 모델 | `add_aida` |
| AARRR 해적지표 | `add_aarrr` |
| RACE 디지털 마케팅 | `add_race` |
| Kano 모델 | `add_kano` |
| 고객생애가치(CLV) 분해 | `add_clv` |
| RFM 고객 세분화 | `add_rfm` |
| 브랜드 자산 피라미드(Keller CBBE) | `add_cbbe_pyramid` |
| 브랜드 포지셔닝 맵 | `add_positioning_map` |
| NPS 체계 | `add_nps` |
| 제품-시장 적합성 피라미드 | `add_pmf_pyramid` |
| Jobs-to-be-Done(JTBD) | `add_jtbd` |
| 마케팅 퍼널 | `add_marketing_funnel` |
| 5A 고객경로(Kotler) | `add_path_5a` |

### Extended library — finance · risk · operations · decision

| Framework (KO) | Function |
|---|---|
| 듀폰 분해 | `add_dupont` |
| 손익분기(CVP) 분석 | `add_breakeven` |
| 리스크 매트릭스(확률-영향) | `add_risk_matrix` |
| TOWS 전략 매트릭스 | `add_tows` |
| 의사결정 트리 | `add_decision_tree` |
| 아이젠하워 매트릭스 | `add_eisenhower` |
| MoSCoW 우선순위 | `add_moscow` |
| RICE 우선순위 스코어링 | `add_rice` |
| ABC 분석(파레토 분류) | `add_abc_analysis` |
| SIPOC 다이어그램 | `add_sipoc` |
| 가치흐름맵(VSM) | `add_vsm` |
| 5 Whys 근본원인 | `add_five_whys` |
| 피쉬본(이시카와) | `add_fishbone` |
| PDCA 사이클 | `add_pdca` |
| DMAIC(식스시그마) | `add_dmaic` |
| OKR(목표·핵심결과) | `add_okr` |
| Hoshin Kanri X-매트릭스 | `add_hoshin_xmatrix` |
| 크랄릭 구매 매트릭스 | `add_kraljic` |
| STEEPLE 분석 | `add_steeple` |

### Extended library — innovation · digital · org psychology

| Framework (KO) | Function |
|---|---|
| 더블 다이아몬드 | `add_double_diamond` |
| 디자인씽킹 5단계 | `add_design_thinking` |
| 양손잡이 조직 | `add_ambidexterity` |
| 기술수용주기(캐즘) | `add_adoption_chasm` |
| S-커브 | `add_s_curve` |
| 플랫폼/생태계 맵 | `add_ecosystem_map` |
| Wardley 맵 | `add_wardley_map` |
| 린 캔버스 | `add_lean_canvas` |
| 가치제안 캔버스 | `add_vpc` |
| Cynefin 프레임워크 | `add_cynefin` |
| OODA 루프 | `add_ooda` |
| 매슬로 욕구단계 | `add_maslow` |
| 허즈버그 2요인 | `add_herzberg` |
| Hofstede 문화차원 | `add_hofstede` |
| 혁신 야망 매트릭스 | `add_innovation_ambition` |

## Bucket C — Layouts & primitives

| Layout (KO) | Function | When to use |
|---|---|---|
| Executive Summary | `add_exec_summary` | SCQA governing-thought summary |
| 로드맵 타임라인 | `add_roadmap` | phased plan over time |
| 스윔레인 | `add_swimlane` | process across actors/lanes |
| Before / After | `add_before_after` | state-change contrast |
| 옵션 비교표 | `add_comparison_table` | options × criteria table |
| 장단점 | `add_pros_cons` | two-sided assessment |
| KPI 타일 | `add_kpi_tiles` | headline metrics dashboard |
| 권고 박스 | `add_recommendation` | emphasized recommendation |
| 섹션 표지 | `add_section_divider` | chapter / section break |
| 피라미드 | `add_pyramid` | Minto pyramid / hierarchy |
| 핵심 시사점 패널 | `add_takeaways` | numbered key takeaways |
| 아젠다 / 목차 | `add_agenda` | section list with current highlighted |
| (primitives) | `add_action_title` · `add_callout` · `add_legend` · `add_rect` · `add_text` | every-slide scaffolding |

## Non-negotiables for every component
- One hero visual per slide; an **action title** (the takeaway); a source line; a so-what `add_callout`.
- Color encodes meaning: ONE teal `ACCENT` highlights the message series; everything else is navy/grey.
- Data-ink first: no gridlines, 3D, shadows, or chartjunk.
- If the data fits a plain bar, use a plain bar. Complexity is not sophistication.

## Build & verify
Render any deck to per-slide PNGs for the visual-QA loop:
```
python scripts/render_and_inspect.py <deck>.pptx --out <dir>
```
A full demo of every component lives in `build/build_catalog.py` (→ `build/catalog.pptx`).

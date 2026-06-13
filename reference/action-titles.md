# Action Titles — few-shot library (inject as in-context examples)

An **action title** (a.k.a. message title) states the slide's takeaway as a complete
sentence. A **descriptive title** just labels the topic. AI tools regress to descriptive
titles by default — this is the #1 failure mode. Use these pairs as in-context examples.

## The test
A title passes if: (1) it is a full sentence with a verb, (2) it states a *so-what* a reader
could agree or disagree with, (3) it contains no "and"/"그리고" (one message), and (4) read in
sequence with the other titles, it advances a single argument.

## English pairs (✗ descriptive → ✓ action)
| ✗ Descriptive (topic label) | ✓ Action (takeaway) |
|---|---|
| Market Overview | The market is polarizing into premium and value, squeezing the mid-tier |
| Q3 Revenue Analysis | Revenue fell 12% in Q3, driven by three churned enterprise accounts |
| Competitive Landscape | Two challengers now control 40% of new logos, up from 15% in 2023 |
| Cost Structure | Logistics, not labor, drives 60% of the cost gap versus peers |
| Our Recommendation | Exit the mid-tier and reinvest the freed €40M into premium within 18 months |
| Customer Segmentation | Three segments exist, but only "power users" are profitable to serve |
| Implementation Roadmap | The plan pays back in 14 months if we sequence the EU rollout first |

## Korean pairs (✗ 주제 라벨 → ✓ 액션 타이틀)
| ✗ 디스크립티브 | ✓ 액션 타이틀 |
|---|---|
| 시장 현황 | 시장은 프리미엄·가치로 양극화되며 중간층이 무너지고 있다 |
| 3분기 매출 분석 | 3분기 매출은 핵심 3개 고객 이탈로 12% 감소했다 |
| 경쟁 구도 | 후발 2개사가 신규 고객의 40%를 잠식했다(2023년 15%) |
| 비용 구조 | 인건비가 아니라 물류비가 경쟁사 대비 비용 격차의 60%를 만든다 |
| 제언 | 중간 세그먼트에서 철수하고 확보된 400억을 18개월 내 프리미엄에 재투자해야 한다 |
| 고객 세분화 | 세그먼트는 3개지만 수익이 나는 곳은 '헤비 유저'뿐이다 |
| 추진 로드맵 | EU를 먼저 전개하면 14개월 만에 투자비를 회수한다 |

## Patterns that produce strong action titles
- **Quantify**: put the number in the title ("12%", "€40M", "70%").
- **Name the driver**: "...driven by X", "...because of Y" → invites the body to prove it.
- **State the implication**: not "costs are high" but "costs are high *enough to erase margin*".
- **Make it falsifiable**: a reader should be able to challenge it; that means it says something.

## Anti-patterns (auto-reject in QA)
- Noun phrases with no verb ("Strategic Options", "Key Findings", "전략적 시사점").
- Vague intensifiers with no number ("significant growth", "큰 폭의 개선").
- Two clauses joined by "and"/"그리고" → split the slide.
- Restating the chart's axis label as the title ("Revenue by Region").

# Phrasing library — consulting-style sentence polishing (문장 다듬기)

Partner-grade decks are not just well-laid-out — every **sentence** reads like a strategy
partner wrote it. This is the reference for the **phrasing-polish** pass: turn draft text
(action titles, body/evidence lines, callouts, exec-summary rows) into partner-grade
consulting Korean **without changing meaning, facts, numbers, proper nouns, or quotes**.

> Polish = STYLE only. If a rewrite changes a number, a claim, a causal link, an order, or a
> named entity, it is wrong — revert it. Meaning is invariant; only rhythm, register, and
> word choice change.

## 0. The polish loop (per sentence)
1. Identify the sentence's job (title = the so-what claim · body = the proof · callout = the
   recommendation · S/C/Q/A row = its slot in the argument).
2. Rewrite to the grammar for that job (below).
3. Strip AI-tells (§6). Read it aloud — does it sound like a partner or a chatbot?
4. Verify meaning unchanged vs the draft (numbers, entities, logic identical).

## 1. Action titles — the #1 polish (topic label → so-what sentence)
A title must be a **complete sentence stating the takeaway**, ideally with the load-bearing
number embedded. Never a topic label. If it contains "and / 그리고", it carries two messages →
split into two slides.
- ✗ "Q3 매출 분석"            ✓ "Q3 매출은 3개 이탈 고객 탓에 12% 줄었다"
- ✗ "시장 현황"               ✓ "프리미엄 세그먼트가 전체 성장의 70%를 견인한다"
- ✗ "비용 구조 개선 방안"      ✓ "운영비의 60%가 물류에 몰려 있어 여기서 절감 여지가 가장 크다"

Title forms that read partner-grade:
- **수치 내장 단언**: "온라인 매출은 3년 연속 우상향하며 오프라인을 추월했다"
- **대조(not just / 그러나)**: "출시가 아니라 스케일링이 성패를 가른다" · "성장은 견조하나 이탈률 상승이 유일한 경고 신호다"
- **배율/격차 강조**: "상위 인용 분위가 전환에서 2배 앞선다"
- **조건부 권고**: "기반 구축이 6개월 차에 마무리돼야 이후 확장이 지연 없이 이어진다"

The Ghost Deck Test: titles read top-to-bottom must tell the whole story alone.

## 2. Body / evidence lines — prove the title, no filler
The body answers "why is the title true?". Each line is a fact that supports the claim.
- Cut hedges and throat-clearing: "~라고 볼 수 있다", "~인 것으로 판단된다", "기본적으로", "결론적으로 말하자면".
- Lead with the fact, not the framing: ✗ "매출 측면에서 살펴보면 감소했다" → ✓ "매출이 12% 감소했다".
- Quantify: "크게 늘었다" → "47% 늘었다". Name the cut dimension for any grouping.
- One idea per line. If a bullet has two clauses joined by "및/그리고", split it.

## 3. Recommendation grammar (callouts, "so-what")
Form: **[행동 명령/필요] + [근거]**. The recommendation is the message; ground it.
- "프리미엄 전환에 예산을 우선 배분하라 — 마진이 일반 라인의 2배이기 때문이다."
- "~할 필요가 있다. 이는 단기 비용을 감수하더라도 점유율을 지키는 전략적 선택이다."
- Avoid limp closers ("~하면 좋을 것 같다", "~을 고려해 볼 수 있다") for the headline action;
  reserve tentativeness for genuinely optional moves.

## 4. SCQA / executive-summary phrasing
- **S 상황**: 다툼 없는 사실. "지난 3년 매출은 연 6% 성장했다."
- **C 복잡성**: 긴장을 만드는 전환. "그러나 영업이익률은 12%→7%로 하락했다."
- **Q 질문**: 한 문장 의문형. "어디에 자원을 집중해야 수익성을 되돌리는가?"
- **A 답**: 수치 근거를 담은 단언. "프리미엄(매출 24%, 마진 2배)에 투자를 집중한다."
- Closing grammar (3단계): 현재 위치 합의 → 가치 기준 우선순위 → 출시가 아닌 스케일링에 집중.

## 5. Korean consulting register (tone)
- **기본 톤 = 건조한 명사형/단언체** (임원 보고의 안전 기본값). 과장·감탄 금지.
- **수평 논리 접속**: 그러나 / 한편 / 따라서를 절제해 한 번씩. 같은 단락에서 "그리고" 연발 금지.
- **은유·시적 표현은 훅(표지·핵심 디바이더)에만** 1~2곳. 본문은 직설.
- **권고 종결**은 §3, **클로징 마지막 장만** 합니다체로 전환 가능.

## 6. AI-tell removal (strip the chatbot smell)
Draft text from an LLM carries tells — remove them in the polish pass:
- **헤징 남발**: "~인 것으로 보인다 / 일반적으로 / 다양한 / 등을 통해" 반복 → 단언으로.
- **기계적 병렬·균일 리듬**: 모든 문장이 같은 길이·같은 구조 → 길이를 섞고 한두 문장은 짧게 끊어라.
- **번역투**: "~에 대한 / ~을 위한 / ~에 의해 / ~화하다" 과다 → 한국어 동사로 ("최적화를 진행하다" → "최적화하다", "개선에 대해 검토" → "개선을 검토").
- **공허한 형용사**: "혁신적인 · 효율적인 · 강력한 · 핵심적인" 남발 → 구체 수치/사실로 대체.
- **영어 인용 과다**: 굳이 영어 병기할 필요 없는 곳의 (English) 제거. 고유 프레임워크명만 유지.
- **불릿·이모지 과다**: 불릿은 MECE 2~4개만. 이모지·과장 문장부호(!! …) 금지.
- **메타 문장**: "이 슬라이드에서는 ~을 살펴보겠습니다" 류 진행 멘트 삭제 — 슬라이드는 결론부터.

## 7. Before → after (polish examples)
| draft (AI/rough) | partner-grade |
|---|---|
| "매출 분석 결과 다양한 요인에 의해 전반적으로 감소한 것으로 보인다" | "매출은 3개 이탈 고객 탓에 12% 줄었다" |
| "프리미엄 전환을 고려해 보는 것이 좋을 것 같습니다" | "프리미엄 전환에 투자를 집중하라 — 마진이 2배다" |
| "효율성 개선을 통해 비용 최적화를 진행할 수 있을 것으로 기대됩니다" | "물류 자동화로 운영비를 18% 줄인다" |
| "고객 만족도 측면에서 긍정적인 부분이 있다고 판단됩니다" | "재구매율이 전년 대비 11%p 올랐다" |

## 8. Hard rules (non-negotiable)
1. Never alter numbers, units, dates, proper nouns, quotes, or the causal/temporal order.
2. Never invent facts to make a sentence punchier — if the draft lacks the number, flag it,
   don't fabricate one.
3. Keep the language the draft is in (don't translate KO↔EN unless asked).
4. One message per title; split "and/그리고" titles.
5. After polishing, re-read titles-only — they must still pass the Ghost Deck Test.

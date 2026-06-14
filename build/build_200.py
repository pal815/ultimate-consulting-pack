# -*- coding: utf-8 -*-
"""Build the 200-slide Ultimate Consulting Pack catalog deck.

Composition:
  Intro (neutral)  ->  8 firm brand boards  ->  cover gallery  ->  divider gallery
  ->  page-furniture gallery  ->  worked SCQA mini-deck (McKinsey)  ->  component
  showcase (136 demos grouped into 7 firm-themed buckets with dividers)  ->  closing.

Run:  python build/build_200.py   (writes build/ultimate_pack_200.pptx into cwd)
Render:  python scripts/render_lo.py build/ultimate_pack_200.pptx --out build/render_200
"""
import os, sys, importlib, traceback
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
sys.stdout.reconfigure(encoding="utf-8")

import components as C
import theme_engine as TE
import firm_furniture as F
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

prs = C.set_widescreen(Presentation())

def S():
    return C.blank_slide(prs)

# ── bucket map: component module-stem -> (section, firm theme) ───────────────
BUCKETS = [
    ("정량 차트 라이브러리", "mckinsey", [
        "column_chart","bar_chart","stacked_column","stacked_bar_100","line_chart","area_chart",
        "doughnut_chart","scatter_plot","bubble_chart","combo_target","pareto_chart","radar_chart",
        "marimekko","waterfall","bullet_chart","harvey_ball","tornado_chart","slopegraph","dumbbell",
        "funnel_chart","gantt_chart","heatmap_table","deviation_bar","treemap","sankey_flow","ghost_arrow"]),
    ("전략·포트폴리오 프레임워크", "bcg", [
        "matrix_2x2","bcg_matrix","ge_mckinsey","porter_five_forces","porter_diamond","porter_generic",
        "value_chain","ansoff_matrix","swot","pestel","pestle_extended","three_horizons","blue_ocean_errc",
        "strategy_canvas","value_disciplines","strategy_diamond","vrio","adl_matrix","directional_policy_matrix",
        "core_competence","experience_curve","industry_lifecycle","scenario_matrix","seven_powers",
        "bcg_advantage_matrix","mckinsey_7s"]),
    ("변화·조직·리더십", "deloitte", [
        "kotter_8step","adkar","lewin_change","bridges_transition","galbraith_star","weisbord_six_box",
        "burke_litwin","nadler_tushman","greiner_curve","tuckman_stages","belbin_roles","situational_leadership",
        "managerial_grid","grpi_model","mckinsey_influence","kubler_ross_change","raci_matrix","stakeholder_map",
        "org_chart"]),
    ("마케팅·고객·브랜드", "pwc", [
        "stp_marketing","marketing_mix_4p","marketing_mix_7p","aida_funnel","pirate_metrics","race_framework",
        "kano_model","clv_breakdown","rfm_segmentation","brand_equity_pyramid","positioning_map","nps_system",
        "product_market_fit","jobs_to_be_done","marketing_funnel","customer_path_5a","customer_journey"]),
    ("재무·리스크·운영·의사결정", "kpmg", [
        "dupont_analysis","cvp_breakeven","risk_matrix","tows_matrix","decision_tree","eisenhower_matrix",
        "moscow","rice_scoring","abc_analysis","sipoc","value_stream_map","five_whys","fishbone","pdca_cycle",
        "dmaic","okr","hoshin_xmatrix","kraljic_matrix","balanced_scorecard","value_driver_tree","issue_tree",
        "hypothesis_tree","maturity_heatmap"]),
    ("혁신·디지털·조직심리", "accenture", [
        "double_diamond","design_thinking","ambidexterity","technology_adoption","s_curve","ecosystem_map",
        "wardley_map","lean_canvas","value_proposition_canvas","cynefin","ooda_loop","maslow_hierarchy",
        "herzberg_two_factor","hofstede_dimensions","innovation_ambition_matrix","business_model_canvas"]),
    ("레이아웃·구성요소", "ey", [
        "exec_summary","roadmap_timeline","swimlane","before_after","comparison_table","pros_cons","kpi_tiles",
        "recommendation_box","pyramid_diagram","takeaways_panel","agenda","big_stat","section_divider"]),
]

# discover every module that has a demo()
def has_demo(stem):
    try:
        m = importlib.import_module("components." + stem)
        return hasattr(m, "demo")
    except Exception:
        return False

all_stems = sorted(f[:-3] for f in os.listdir(os.path.join(ROOT, "components"))
                   if f.endswith(".py") and not f.startswith("_") and f != "theme.py")
demo_stems = [s for s in all_stems if has_demo(s)]
assigned = set()
for _, _, lst in BUCKETS:
    for s in lst:
        assigned.add(s)
catchall = [s for s in demo_stems if s not in assigned]
if catchall:
    BUCKETS.append(("기타 구성요소", "bain", catchall))

def run_demo(stem):
    m = importlib.import_module("components." + stem)
    sl = S()
    try:
        m.demo(sl)
    except Exception as e:
        # leave a visible marker rather than crashing the whole build
        C.add_action_title(sl, f"[demo 오류] {stem}", kicker="SHOWCASE")
        C.add_text(sl, C.MARGIN, Inches(2.0), Inches(11), Inches(3), str(e)[:300], size=11)
    return sl

# ════════════════════════ COMPOSE ════════════════════════
n = 0

# ── Part 0: intro (neutral) ─────────────────────────────────────────────────
TE.apply_theme("neutral")
tok = TE.current()
F.cover(S(), tok, "Ultimate Consulting Pack",
        subtitle="MBB·Big4 파트너급 200-슬라이드 디자인 시스템 · 8개 펌 테마 · 147 컴포넌트",
        meta="픽셀 실측 design_tokens 기반 · 2026"); n += 1

s = S(); C.add_action_title(s, "한 줄의 액션타이틀과 한 장의 히어로 비주얼로 메시지를 전달한다",
        kicker="HOW TO USE", source="theme_engine.apply_theme(firm) → 147 컴포넌트 즉시 리스킨")
C.add_takeaways(s, C.MARGIN, Inches(1.9), Inches(11.8), Inches(5.0), [
    ("테마 선택", "apply_theme('mckinsey'…'accenture')로 8개 펌 또는 neutral 적용 — 색·차트시리즈가 한 번에 바뀐다"),
    ("페이지 가구", "firm_furniture: 펌 시그니처 표지·디바이더·브랜드보드·아젠다·클로징"),
    ("컴포넌트 선택", "데이터 형태로 1개 히어로 비주얼 선택 (reference/CATALOG.md의 FT 라우팅)"),
    ("로직 규율", "액션타이틀·Minto 피라미드·MECE·SCQA (reference/ 규칙) — 빌드 전 Ghost Deck Test"),
    ("검증", "scripts/render_lo.py로 렌더 후 visual-qa 서브에이전트 루프"),
]); n += 1

s = S(); C.add_action_title(s, "8개 펌 브랜드 시스템을 픽셀 실측 토큰으로 재현한다", kicker="THEME INDEX",
        source="design_tokens/*.json")
firms = ["mckinsey","bcg","bain","deloitte","pwc","ey","kpmg","accenture"]
for i, fm in enumerate(firms):
    t = TE.load_token(fm); ac = t["colors"]["accent"]; pr = t["colors"].get("primary", ac)
    cx = C.MARGIN + (i % 4) * Inches(3.0); cy = Inches(2.1) + (i // 4) * Inches(2.4)
    C.add_rect(s, cx, cy, Inches(2.7), Inches(1.0), fill=RGBColor.from_string(pr.lstrip("#")))
    C.add_rect(s, cx + Inches(1.9), cy, Inches(0.8), Inches(1.0), fill=RGBColor.from_string(ac.lstrip("#")))
    C.add_text(s, cx, cy + Inches(1.1), Inches(2.7), Inches(0.3), TE.FIRM_LABELS.get(fm, fm),
               size=11, bold=True, color=C.Palette.INK)
    C.add_text(s, cx, cy + Inches(1.4), Inches(2.7), Inches(0.3), f"{pr} / {ac}", size=9,
               color=C.Palette.GREY_600)
TE.apply_theme("neutral"); n += 1

F.agenda(S(), TE.current(), ["디자인 시스템 (8 펌 브랜드보드)","표지·디바이더 갤러리",
    "페이지 가구","워크드 예시: 진단→KPI→로드맵","컴포넌트 라이브러리 (147)"], active=0,
    title="이 팩의 구성"); n += 1

s = S(); C.add_action_title(s, "파트너급은 차트 다양성이 아니라 로직 규율과 시각 완성도에서 나온다",
        kicker="5 ABSOLUTE RULES", source="reference/pyramid-rules.md · action-titles.md")
C.add_takeaways(s, C.MARGIN, Inches(1.9), Inches(11.8), Inches(5.0), [
    ("액션타이틀만 쓴다", "모든 타이틀은 so-what을 담은 완전한 문장. 'and/그리고'가 있으면 두 장으로 나눈다."),
    ("한 장 = 한 메시지", "거버닝 쏘트를 맨 위에 두는 톱다운. 두 아이디어 금지."),
    ("덱 = 하나의 SCQA 논증", "상황→복잡성→질문→답. 차트 더미가 아니라 논리적 서사."),
    ("수직 논리 = Q&A", "타이틀은 주장, 본문은 증명. 본문이 '왜 타이틀이 참인가'에 답해야 한다."),
    ("MECE 그루핑", "2–4 그룹, 자른 차원을 명시, 일 없는 박스는 없앤다. Ghost Deck Test로 게이트."),
], highlight=0); n += 1

# ── Part 1: 8 firm brand boards ─────────────────────────────────────────────
for fm in firms:
    F.brand_board(S(), TE.apply_theme(fm)); n += 1

# ── Part 2: cover gallery (short brand label keeps the title on one clean line) ──
SHORT = {"mckinsey": "McKinsey", "bcg": "BCG", "bain": "Bain", "deloitte": "Deloitte",
         "pwc": "PwC", "ey": "EY", "kpmg": "KPMG", "accenture": "Accenture"}
for fm in firms:
    F.cover(S(), TE.apply_theme(fm), f"{SHORT[fm]} 스타일 표지",
            subtitle="AI 시대의 전략 실행 — 진단부터 모니터링까지", meta="CONFIDENTIAL · 2026"); n += 1

# ── Part 3: divider gallery ─────────────────────────────────────────────────
for i, fm in enumerate(firms):
    F.divider(S(), TE.apply_theme(fm), (i % 4) + 1, "진단: 현재 위치를 정확히 파악한다",
              subtitle="AI 가시성 지수의 6개 구성요소"); n += 1

# ── Part 4: page-furniture gallery ──────────────────────────────────────────
for fm in ["mckinsey","deloitte","pwc"]:
    F.agenda(S(), TE.apply_theme(fm), ["시장 진단","KPI 체계 설계","액션 로드맵","모니터링 거버넌스"],
             active=2, title="목차"); n += 1
for fm in ["bcg","kpmg"]:
    TE.apply_theme(fm)
    s = S()
    C.add_action_title(s, "AI 답변 점유율을 끌어올릴 3개 레버에 6개월 집중 투자한다",
                       kicker="EXECUTIVE SUMMARY", source="출처: 예시 · SCQA")
    C.add_exec_summary(s, C.MARGIN, Inches(2.0), Inches(8.1), Inches(4.5),
        governing="AI 답변 엔진이 검색 트래픽의 관문이 되는 가운데, 자사의 AI 인용 점유율은 "
                  "경쟁사 절반 수준에 머물러 3개 레버에 집중 투자가 필요하다.",
        rows=[("S","상황","AI 답변 엔진이 구매 여정의 첫 접점이 되고 있다."),
              ("C","복잡성","그러나 자사 도메인의 AI 인용 점유율은 경쟁사 대비 절반 수준이다."),
              ("Q","질문","점유율을 끌어올릴 우선 레버는 무엇인가?"),
              ("A","답","콘텐츠 구조화·기술 접근성·신뢰신호 3개 레버에 6개월 집중한다.")])
    C.add_callout(s, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.3),
                  "답(A)이 메시지다. 3개 레버에 자원을 집중해 AI 답변 점유율을 반전시켜라."); n += 1
F.closing(S(), TE.apply_theme("accenture"), "감사합니다", contact="ultimate-consulting-pack"); n += 1

# ── Part 5: worked SCQA mini-deck (McKinsey theme) ──────────────────────────
TE.apply_theme("mckinsey"); tok = TE.current()
F.divider(S(), tok, 1, "워크드 예시: AI 답변 최적화 진단·실행 스토리라인",
          subtitle="진단 → KPI → 로드맵 → 모니터링의 4단계 공통 문법 (reference/storyline-patterns)"); n += 1
ex = [
  ("exec_summary", None),
  ("value_driver_tree", "AI 가시성 지수를 6개 구성요소로 분해해 측정 가능성을 보인다"),
  ("bubble_chart", "상위 인용 분위가 전환·매출에서 2배 앞선다 — 점수는 화폐화된다"),
  ("bcg_matrix", "8개 액션을 risk×complexity로 우선순위화하고 탈락 항목을 명시한다"),
  ("roadmap_timeline", "Wave 1 quick-win이 만든 성과로 Wave 2·3를 자체 재원으로 정당화한다"),
  ("kpi_tiles", "분기 Pulse로 재측정한다 — 모든 KPI에 전분기 대비 델타를 부착한다"),
]
for stem, title in ex:
    m = importlib.import_module("components." + stem)
    s = S()
    try:
        m.demo(s)
    except Exception:
        C.add_action_title(s, title or stem, kicker="WORKED EXAMPLE")
    n += 1

# ── Part 5b: 펌별 적용 스냅샷 (같은 스토리를 4개 펌 테마로) ──────────────────
def worked_snippet(fm):
    tok = TE.apply_theme(fm)
    F.divider(S(), tok, 1, "적용 예시: AI 답변 최적화 진단·실행",
              subtitle=f"{TE.FIRM_LABELS[fm]} 테마")
    s = S()
    C.add_action_title(s, "AI 답변 점유율을 끌어올릴 3개 레버에 6개월 집중 투자한다",
                       kicker="EXECUTIVE SUMMARY", source="출처: 예시 · SCQA")
    C.add_exec_summary(s, C.MARGIN, Inches(2.0), Inches(8.1), Inches(4.5),
        governing="AI 답변 엔진이 구매 여정의 관문이 되는 가운데, 자사 인용 점유율은 경쟁사 "
                  "절반 수준에 머물러 3개 레버에 집중 투자가 필요하다.",
        rows=[("S","상황","AI 답변 엔진이 첫 접점이 되고 있다."),
              ("C","복잡성","자사 AI 인용 점유율은 경쟁사 대비 절반이다."),
              ("Q","질문","우선 레버는 무엇인가?"),
              ("A","답","콘텐츠 구조화·기술 접근성·신뢰신호 3개에 6개월 집중한다.")])
    C.add_callout(s, Inches(9.05), Inches(2.0), Inches(3.7), Inches(3.3),
                  "답(A)이 메시지다. 3개 레버에 자원을 집중하라.")
    importlib.import_module("components.roadmap_timeline").demo(S())

for fm in ["bcg", "deloitte", "pwc", "ey"]:
    worked_snippet(fm); n += 3

# ── Part 6: component showcase (themed buckets) ─────────────────────────────
for sec_title, fm, stems in BUCKETS:
    tok = TE.apply_theme(fm)
    F.divider(S(), tok, 0, sec_title, subtitle=f"{TE.FIRM_LABELS.get(fm, fm)} 테마 적용"); n += 1
    for stem in stems:
        if stem in demo_stems:
            run_demo(stem); n += 1

# ── closing ─────────────────────────────────────────────────────────────────
F.closing(S(), TE.apply_theme("neutral"), "Ultimate Consulting Pack",
          contact="8 펌 테마 · 147 컴포넌트 · opus4.8 + Codex"); n += 1

out = os.path.abspath(os.path.join(ROOT, "build", "ultimate_pack_200.pptx"))
prs.save(out)
print(f"saved {out}  slides={n}  bytes={os.path.getsize(out)}")

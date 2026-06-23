"""consulting-deck MBB chart & layout component library (python-pptx)."""
from .theme import (
    Palette, SERIES, FONT, set_widescreen, blank_slide,
    add_text, add_rect, add_action_title, add_callout, add_legend,
    lum, ink_on,
    SLIDE_W, SLIDE_H, MARGIN, CONTENT_TOP, CONTENT_W,
)

from .abc_analysis import add_abc_analysis
from .adkar import add_adkar
from .adl_matrix import add_adl_matrix
from .agenda import add_agenda
from .aida_funnel import add_aida
from .ambidexterity import add_ambidexterity
from .ansoff_matrix import add_ansoff
from .area_chart import add_area_chart
from .balanced_scorecard import add_balanced_scorecard
from .bar_chart import add_bar_chart
from .bcg_advantage_matrix import add_bcg_advantage_matrix
from .bcg_matrix import add_bcg_matrix
from .before_after import add_before_after
from .big_stat import add_big_stat
from .belbin_roles import add_belbin_roles
from .blue_ocean_errc import add_errc_grid
from .brand_equity_pyramid import add_cbbe_pyramid
from .bridges_transition import add_bridges_transition
from .bubble_chart import add_bubble
from .bullet_chart import add_bullet
from .burke_litwin import add_burke_litwin
from .business_model_canvas import add_bmc
from .clv_breakdown import add_clv
from .column_chart import add_column_chart
from .combo_target import add_combo_target
from .comparison_table import add_comparison_table
from .core_competence import add_core_competence
from .customer_journey import add_journey_map
from .customer_path_5a import add_path_5a
from .cvp_breakeven import add_breakeven
from .cynefin import add_cynefin
from .decision_tree import add_decision_tree
from .design_thinking import add_design_thinking
from .deviation_bar import add_deviation_bar
from .directional_policy_matrix import add_dpm
from .dmaic import add_dmaic
from .double_diamond import add_double_diamond
from .doughnut_chart import add_doughnut
from .dumbbell import add_dumbbell
from .dupont_analysis import add_dupont
from .ecosystem_map import add_ecosystem_map
from .eisenhower_matrix import add_eisenhower
from .exec_summary import add_exec_summary
from .experience_curve import add_experience_curve
from .fishbone import add_fishbone
from .five_whys import add_five_whys
from .funnel_chart import add_funnel
from .galbraith_star import add_galbraith_star
from .gantt_chart import add_gantt
from .ge_mckinsey import add_ge_mckinsey
from .ghost_arrow import add_ghost_arrow, add_chevron_flow
from .greiner_curve import add_greiner_curve
from .grpi_model import add_grpi
from .harvey_ball import add_harvey_ball, add_scorecard
from .heatmap_table import add_heatmap
from .herzberg_two_factor import add_herzberg
from .hofstede_dimensions import add_hofstede
from .hoshin_xmatrix import add_hoshin_xmatrix
from .hypothesis_tree import add_hypothesis_tree
from .industry_lifecycle import add_industry_lifecycle
from .innovation_ambition_matrix import add_innovation_ambition
from .issue_tree import add_issue_tree
from .jobs_to_be_done import add_jtbd
from .kano_model import add_kano
from .kotter_8step import add_kotter_8step
from .kpi_tiles import add_kpi_tiles
from .kraljic_matrix import add_kraljic
from .kubler_ross_change import add_change_curve
from .lean_canvas import add_lean_canvas
from .lewin_change import add_lewin_change
from .line_chart import add_line_chart
from .managerial_grid import add_managerial_grid
from .marimekko import add_marimekko
from .marketing_funnel import add_marketing_funnel
from .marketing_mix_4p import add_marketing_4p
from .marketing_mix_7p import add_marketing_7p
from .maslow_hierarchy import add_maslow
from .matrix_2x2 import add_matrix_2x2
from .maturity_heatmap import add_maturity
from .mckinsey_7s import add_mckinsey_7s
from .mckinsey_influence import add_influence_model
from .moscow import add_moscow
from .nadler_tushman import add_nadler_tushman
from .nps_system import add_nps
from .okr import add_okr
from .ooda_loop import add_ooda
from .org_chart import add_org_chart
from .pareto_chart import add_pareto
from .pdca_cycle import add_pdca
from .pestel import add_pestel
from .pestle_extended import add_steeple
from .pirate_metrics import add_aarrr
from .porter_diamond import add_porter_diamond
from .porter_five_forces import add_porter
from .porter_generic import add_porter_generic
from .positioning_map import add_positioning_map
from .product_market_fit import add_pmf_pyramid
from .pros_cons import add_pros_cons
from .pyramid_diagram import add_pyramid
from .race_framework import add_race
from .raci_matrix import add_raci
from .radar_chart import add_radar
from .recommendation_box import add_recommendation
from .rfm_segmentation import add_rfm
from .rice_scoring import add_rice
from .risk_matrix import add_risk_matrix
from .roadmap_timeline import add_roadmap
from .s_curve import add_s_curve
from .sankey_flow import add_sankey
from .scatter_plot import add_scatter
from .scenario_matrix import add_scenario_matrix
from .section_divider import add_section_divider
from .seven_powers import add_seven_powers
from .sipoc import add_sipoc
from .situational_leadership import add_situational_leadership
from .slopegraph import add_slopegraph
from .stacked_bar_100 import add_stacked_bar_100
from .stacked_column import add_stacked_column
from .stakeholder_map import add_stakeholder_map
from .stp_marketing import add_stp
from .strategy_canvas import add_strategy_canvas
from .strategy_diamond import add_strategy_diamond
from .swimlane import add_swimlane
from .swot import add_swot
from .takeaways_panel import add_takeaways
from .technology_adoption import add_adoption_chasm
from .three_horizons import add_three_horizons
from .tornado_chart import add_tornado
from .tows_matrix import add_tows
from .treemap import add_treemap
from .tuckman_stages import add_tuckman_stages
from .value_chain import add_value_chain
from .value_disciplines import add_value_disciplines
from .value_driver_tree import add_value_driver_tree
from .value_proposition_canvas import add_vpc
from .value_stream_map import add_vsm
from .vrio import add_vrio
from .wardley_map import add_wardley_map
from .waterfall import add_waterfall
from .weisbord_six_box import add_weisbord_six_box

__all__ = [
    'Palette', 'SERIES', 'FONT', 'set_widescreen', 'blank_slide', 'add_text',
    'add_rect', 'add_action_title', 'add_callout', 'add_legend', 'SLIDE_W', 'SLIDE_H',
    'MARGIN', 'CONTENT_TOP', 'CONTENT_W', 'add_abc_analysis', 'add_adkar', 'add_adl_matrix',
    'add_agenda', 'add_aida', 'add_ambidexterity', 'add_ansoff', 'add_area_chart', 'add_balanced_scorecard',
    'add_bar_chart', 'add_bcg_advantage_matrix', 'add_bcg_matrix', 'add_before_after', 'add_belbin_roles', 'add_errc_grid',
    'add_cbbe_pyramid', 'add_bridges_transition', 'add_bubble', 'add_bullet', 'add_burke_litwin', 'add_bmc',
    'add_clv', 'add_column_chart', 'add_combo_target', 'add_comparison_table', 'add_core_competence', 'add_journey_map',
    'add_path_5a', 'add_breakeven', 'add_cynefin', 'add_decision_tree', 'add_design_thinking', 'add_deviation_bar',
    'add_dpm', 'add_dmaic', 'add_double_diamond', 'add_doughnut', 'add_dumbbell', 'add_dupont',
    'add_ecosystem_map', 'add_eisenhower', 'add_exec_summary', 'add_experience_curve', 'add_fishbone', 'add_five_whys',
    'add_funnel', 'add_galbraith_star', 'add_gantt', 'add_ge_mckinsey', 'add_ghost_arrow', 'add_chevron_flow',
    'add_greiner_curve', 'add_grpi', 'add_harvey_ball', 'add_scorecard', 'add_heatmap', 'add_herzberg',
    'add_hofstede', 'add_hoshin_xmatrix', 'add_hypothesis_tree', 'add_industry_lifecycle', 'add_innovation_ambition', 'add_issue_tree',
    'add_jtbd', 'add_kano', 'add_kotter_8step', 'add_kpi_tiles', 'add_kraljic', 'add_change_curve',
    'add_lean_canvas', 'add_lewin_change', 'add_line_chart', 'add_managerial_grid', 'add_marimekko', 'add_marketing_funnel',
    'add_marketing_4p', 'add_marketing_7p', 'add_maslow', 'add_matrix_2x2', 'add_maturity', 'add_mckinsey_7s',
    'add_influence_model', 'add_moscow', 'add_nadler_tushman', 'add_nps', 'add_okr', 'add_ooda',
    'add_pareto', 'add_pdca', 'add_pestel', 'add_steeple', 'add_aarrr', 'add_porter_diamond',
    'add_porter', 'add_porter_generic', 'add_positioning_map', 'add_pmf_pyramid', 'add_pros_cons', 'add_pyramid',
    'add_race', 'add_raci', 'add_radar', 'add_recommendation', 'add_rfm', 'add_rice',
    'add_risk_matrix', 'add_roadmap', 'add_s_curve', 'add_sankey', 'add_scatter', 'add_scenario_matrix',
    'add_section_divider', 'add_seven_powers', 'add_sipoc', 'add_situational_leadership', 'add_slopegraph', 'add_stacked_bar_100',
    'add_stacked_column', 'add_stakeholder_map', 'add_stp', 'add_strategy_canvas', 'add_strategy_diamond', 'add_swimlane',
    'add_swot', 'add_takeaways', 'add_adoption_chasm', 'add_three_horizons', 'add_tornado', 'add_tows',
    'add_treemap', 'add_tuckman_stages', 'add_value_chain', 'add_value_disciplines', 'add_value_driver_tree', 'add_vpc',
    'add_vsm', 'add_vrio', 'add_wardley_map', 'add_waterfall', 'add_weisbord_six_box',
]

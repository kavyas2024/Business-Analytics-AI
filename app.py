import streamlit as st
import pandas as pd
import plotly.express as px
import re
import base64
from io import BytesIO
from pptx import Presentation
from openpyxl import load_workbook
from analytics_engine import analyse_dataset, make_summary, build_forecast, answer_data_question, infer_field_roles, build_segment_analysis, build_universal_insights
from deck_generator import create_pitch_deck
from report_generator import create_pdf_report
from excel_report_generator import create_excel_report
from adaptive_atmosphere import apply_adaptive_atmosphere
from bulk_upload import profile_uploads, combine_compatible
from template_mapper import suggest_mapping, template_headers, fill_template
from calculation_engine import AGGREGATIONS, calculate_metric, calculate_ratio, formula_preview
from copilot_engine import SUPPORTED as COPILOT_OPERATIONS, build_plan, apply_plan, DataFrameHistory

st.set_page_config(page_title="Business Analytics AI", page_icon="✦", layout="wide", initial_sidebar_state="expanded")
THEMES = {
 "Futuristic Dark": ("#090D1A","#F4F7FF","#8B7CFF","#37D6F5"),
 "Luxury Professional": ("#101113","#F4F1E9","#D7C28A","#9DB4C8"),
 "Modern Minimal": ("#F4F6FA","#172033","#5865D9","#087F78")
}
# Keep the familiar sidebar. Its controls are styled from the active visual identity below.
with st.sidebar:
    st.markdown("## ✦ Business Analytics AI")
    theme = st.selectbox("Visual identity", list(THEMES), key="workspace_theme")
    uploads = st.file_uploader("Upload Excel or CSV files", type=["csv", "xlsx", "xls"], accept_multiple_files=True, help="Select several files together. Each file is validated independently.")
    template_upload = st.file_uploader("Reference Excel template (optional)", type=["xlsx"], help="Upload a separate workbook whose layout and formatting should be preserved.")
    st.caption("Use synthetic or anonymised data. Avoid uploading confidential information to a public deployment.")

bg,fg,accent,accent2=THEMES[theme]
def _contrast_text(hex_color):
    """Choose black or white text using relative luminance for readable contrast."""
    value = hex_color.lstrip("#")
    channels = [int(value[i:i+2], 16) / 255 for i in (0, 2, 4)]
    linear = [v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4 for v in channels]
    luminance = 0.2126 * linear[0] + 0.7152 * linear[1] + 0.0722 * linear[2]
    return "#000000" if (luminance + 0.05) / 0.05 >= 4.5 else "#FFFFFF"
accent_text = _contrast_text(accent)

def render_chart(fig, height=None):
    """Apply the active workspace theme consistently to Plotly figures."""
    axis_color = "rgba(148,163,184,0.28)" if theme != "Modern Minimal" else "rgba(71,85,105,0.22)"
    palette = {
        "Futuristic Dark": ["#37D6F5", "#8B7CFF", "#4ADE80", "#FBBF24", "#F472B6", "#94A3B8"],
        "Luxury Professional": ["#D7C28A", "#9DB4C8", "#F4F1E9", "#7C8A78", "#B58B72", "#7D8490"],
        "Modern Minimal": ["#5865D9", "#087F78", "#E59B45", "#8B5CF6", "#D66A86", "#64748B"],
    }[theme]
    fig.update_layout(
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font={"color": fg, "family": "Inter, sans-serif"},
        title={"font": {"color": fg, "size": 18}},
        legend={"font": {"color": fg}},
        margin={"l": 18, "r": 18, "t": 58, "b": 24},
        hoverlabel={"bgcolor": bg, "font": {"color": fg}},
        colorway=palette,
        transition={"duration": 420, "easing": "cubic-in-out"},
    )
    fig.update_xaxes(showgrid=True, gridcolor=axis_color, zerolinecolor=axis_color, tickfont={"color": fg}, title_font={"color": fg})
    fig.update_yaxes(showgrid=True, gridcolor=axis_color, zerolinecolor=axis_color, tickfont={"color": fg}, title_font={"color": fg})
    if height is not None:
        fig.update_layout(height=height)
    if getattr(fig.layout, "scene", None):
        fig.update_layout(scene={
            "bgcolor": "rgba(0,0,0,0)",
            "xaxis": {"backgroundcolor": "rgba(0,0,0,0)", "gridcolor": axis_color, "color": fg},
            "yaxis": {"backgroundcolor": "rgba(0,0,0,0)", "gridcolor": axis_color, "color": fg},
            "zaxis": {"backgroundcolor": "rgba(0,0,0,0)", "gridcolor": axis_color, "color": fg},
        })
    return fig

st.markdown(f"""<style>
.stApp{{background:radial-gradient(ellipse at 12% 8%,{accent}30 0%,transparent 34%),radial-gradient(ellipse at 88% 18%,{accent2}25 0%,transparent 32%),linear-gradient(145deg,{bg} 0%,{bg} 55%,{accent}12 100%);background-attachment:fixed;color:{fg}}}
.stApp:before{{content:"";position:fixed;inset:0;pointer-events:none;z-index:0;opacity:.20;background-image:linear-gradient({accent}18 1px,transparent 1px),linear-gradient(90deg,{accent}18 1px,transparent 1px);background-size:52px 52px;mask-image:linear-gradient(to bottom,black,transparent 82%)}}
.stApp:after{{content:"";position:fixed;width:42vw;height:42vw;max-width:620px;max-height:620px;right:-14vw;top:28vh;border-radius:50%;pointer-events:none;z-index:0;background:radial-gradient(circle,{accent}18 0%,{accent}08 36%,transparent 70%);filter:blur(22px);animation:ambient-drift 22s ease-in-out infinite alternate}}
@keyframes ambient-drift{{from{{transform:translate3d(0,-3%,0) scale(.94)}}to{{transform:translate3d(-9%,8%,0) scale(1.08)}}}}
[data-testid="stSidebar"]{{background:linear-gradient(180deg,{bg}F2 0%,{bg}E8 100%);border-right:1px solid {accent}35}}
[data-testid="stHeader"]{{background:transparent}}
div[data-testid="stVerticalBlockBorderWrapper"]{{border-color:{accent}35!important;background:linear-gradient(145deg,{accent}0A,{bg}88)}}
.stTextInput input,.stNumberInput input,.stSelectbox div[data-baseweb="select"]>div,.stMultiSelect div[data-baseweb="select"]>div{{border-color:{accent}55!important;border-radius:12px!important}}
.stButton>button,.stDownloadButton>button{{transition:transform .18s ease,box-shadow .18s ease,border-color .18s ease}}
.stButton>button:hover,.stDownloadButton>button:hover{{transform:translateY(-2px);box-shadow:0 10px 28px {accent}22;border-color:{accent}}}
@media (prefers-reduced-motion: reduce){{.stApp:after{{animation:none}}.stButton>button,.stDownloadButton>button{{transition:none}}}}
.block-container{{position:relative;z-index:1;padding-top:2rem;max-width:1440px}}
.hero{{position:relative;overflow:hidden;padding:clamp(28px,5vw,64px);border:1px solid {accent}88;border-radius:28px;background:linear-gradient(115deg,{bg}F2 0%,{accent}26 52%,{accent2}22 100%);box-shadow:0 22px 70px {accent}20;margin-bottom:22px}}
.hero:after{{content:"✦";position:absolute;right:7%;top:8%;font-size:clamp(100px,18vw,230px);line-height:1;color:{accent};opacity:.16;transform:rotate(14deg);text-shadow:0 0 50px {accent}}}
.hero small{{letter-spacing:.18em;font-weight:700;color:{accent}}}
.hero h1,.hero p{{color:{fg};position:relative;z-index:1}}
.hero h1{{font-size:clamp(2rem,5vw,4.2rem);line-height:1.05;max-width:850px;margin:.6rem 0}}
.hero p{{font-size:1.1rem;max-width:680px;opacity:.86}}
.welcome-card{{height:100%;padding:22px;border:1px solid {accent}55;border-radius:20px;background:linear-gradient(145deg,{accent}18,{bg}CC);box-shadow:0 12px 34px {accent}12}}
.welcome-shell{{display:grid;grid-template-columns:minmax(0,1.3fr) minmax(260px,.7fr);gap:clamp(18px,3vw,38px);align-items:center}}
.welcome-visual{{min-height:300px;position:relative;display:grid;place-items:center;overflow:hidden;border:1px solid {accent}55;border-radius:26px;background:radial-gradient(circle at 50% 45%,{accent}28,transparent 58%),linear-gradient(145deg,{bg}CC,{accent}12);box-shadow:inset 0 1px 0 #FFFFFF18,0 24px 65px {accent}18}}
.orbit{{position:absolute;width:220px;height:220px;border:1px solid {accent}66;border-radius:50%;animation:orbit-spin 28s linear infinite}}
.orbit:before,.orbit:after{{content:"";position:absolute;width:10px;height:10px;border-radius:50%;background:{accent2};box-shadow:0 0 22px {accent2};top:20px;left:28px}}
.orbit:after{{width:7px;height:7px;top:auto;left:auto;right:8px;bottom:48px;background:{accent};box-shadow:0 0 18px {accent}}}
.orbit.orbit-two{{width:285px;height:285px;border-style:dashed;border-color:{accent2}55;animation-direction:reverse;animation-duration:42s}}
.orbit.orbit-three{{width:150px;height:150px;border-color:{accent}88}}
.core-mark{{position:relative;z-index:2;width:112px;height:112px;border-radius:30px;display:grid;place-items:center;font-size:3.3rem;color:{fg};background:linear-gradient(145deg,{accent}55,{accent2}30);border:1px solid {accent}AA;box-shadow:0 0 55px {accent}55,inset 0 1px 0 #FFFFFF55}}
.welcome-eyebrow{{font-size:.76rem;letter-spacing:.2em;font-weight:800;color:{accent};margin-bottom:14px}}
.welcome-heading{{font-size:clamp(2.5rem,5.8vw,5.3rem);line-height:.99;letter-spacing:-.055em;font-weight:850;color:{fg};max-width:850px;margin:0 0 20px}}
.welcome-heading span{{background:linear-gradient(90deg,{accent},{accent2});background-clip:text;-webkit-background-clip:text;color:transparent}}
.welcome-lede{{font-size:clamp(1rem,1.5vw,1.18rem);line-height:1.7;max-width:650px;color:{fg};opacity:.78}}
.welcome-pills{{display:flex;flex-wrap:wrap;gap:9px;margin-top:24px}}
.welcome-pill{{padding:8px 12px;border-radius:999px;border:1px solid {accent}55;background:{accent}12;color:{fg};font-size:.78rem;font-weight:650}}
.welcome-card{{transition:transform .22s ease,border-color .22s ease,box-shadow .22s ease}}
.dashboard-intro{{display:flex;justify-content:space-between;align-items:flex-end;gap:18px;margin:4px 0 18px}}
.dashboard-eyebrow{{font-size:.72rem;letter-spacing:.18em;font-weight:800;color:{accent};text-transform:uppercase}}
.dashboard-heading{{font-size:clamp(1.65rem,3vw,2.45rem);font-weight:820;letter-spacing:-.04em;color:{fg};margin:.25rem 0}}
.dashboard-subtitle{{color:{fg};opacity:.68;font-size:.94rem;max-width:650px}}
.dashboard-panel{{border:1px solid {accent}40;border-radius:20px;padding:18px 20px;background:linear-gradient(145deg,{accent}12,{bg}B8);box-shadow:0 14px 36px {accent}0D}}
.dashboard-panel-title{{font-size:.76rem;letter-spacing:.12em;text-transform:uppercase;font-weight:800;color:{accent};margin-bottom:8px}}
div[data-testid="stMetric"]{{transition:transform .2s ease,border-color .2s ease,box-shadow .2s ease}}
div[data-testid="stMetric"]:hover{{transform:translateY(-3px);border-color:{accent}AA;box-shadow:0 14px 34px {accent}20}}
div[data-testid="stMetric"] label{{font-size:.76rem!important;letter-spacing:.04em;opacity:.78}}
div[data-testid="stMetricValue"]{{font-weight:800;letter-spacing:-.035em}}
@media(max-width:760px){{.dashboard-intro{{display:block}}.dashboard-panel{{padding:14px}}}}
.welcome-card:hover{{transform:translateY(-5px);border-color:{accent}AA;box-shadow:0 18px 42px {accent}20}}
@keyframes orbit-spin{{to{{transform:rotate(360deg)}}}}
@media(max-width:760px){{.welcome-shell{{grid-template-columns:1fr}}.welcome-visual{{min-height:230px;order:-1}}.orbit.orbit-two{{width:220px;height:220px}}.orbit{{width:170px;height:170px}}.orbit.orbit-three{{width:118px;height:118px}}}}
@media(prefers-reduced-motion:reduce){{.orbit{{animation:none}}.welcome-card{{transition:none}}}}
.welcome-kicker{{font-size:.75rem;letter-spacing:.12em;color:{accent};font-weight:750}}
.welcome-title{{font-size:1.35rem;font-weight:750;color:{fg};margin:.45rem 0}}
.welcome-copy{{color:{fg};opacity:.78;font-size:.94rem;line-height:1.5}}
div[data-testid="stMetric"]{{background:linear-gradient(145deg,{accent}20,{bg}CC);border:1px solid {accent}66;padding:14px;border-radius:15px;box-shadow:0 8px 28px {accent}12}}
div[data-testid="stTabs"] button{{font-weight:650}}
div[data-testid="stTabs"] div[role="tablist"]{{gap:.35rem;overflow-x:auto;overflow-y:hidden;flex-wrap:nowrap;scrollbar-width:thin;scrollbar-color:{accent}88 transparent;padding-bottom:.25rem}}
div[data-testid="stTabs"] button[role="tab"]{{flex:0 0 auto;white-space:nowrap;min-height:2.8rem;padding-left:1rem;padding-right:1rem}}
div[data-testid="stTabs"] button[role="tab"]:focus-visible{{outline:2px solid {accent2};outline-offset:2px}}
@media (max-width: 760px){{.block-container{{padding-left:1rem;padding-right:1rem;padding-top:1rem}}div[data-testid="stTabs"] button[role="tab"]{{font-size:.82rem;padding-left:.75rem;padding-right:.75rem}}}}
.stButton>button{{border-radius:12px;border:1px solid {accent}99;min-height:2.8rem}}
/* Shared typography and interaction language across every workspace section. */
html,body,[class*="css"],.stApp{{font-family:Inter,ui-sans-serif,system-ui,-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif}}
.stApp{{line-height:1.55}}
h1,h2,h3,h4,h5,h6{{letter-spacing:-.025em;line-height:1.2}}
p,li,label,small{{line-height:1.55}}
.stMarkdown p{{max-width:90ch}}
.stCaption,[data-testid="stCaptionContainer"]{{line-height:1.45;opacity:.82}}
.stButton>button,.stDownloadButton>button{{font:inherit;font-weight:650;letter-spacing:.005em;border-radius:12px;min-height:2.85rem;padding:.55rem 1rem}}
.stTextInput input,.stNumberInput input,.stTextArea textarea{{font:inherit;line-height:1.45}}
.stSelectbox div[data-baseweb="select"]>div,.stMultiSelect div[data-baseweb="select"]>div{{min-height:2.8rem}}
[data-testid="stExpander"]{{border:1px solid {accent}38;border-radius:14px;overflow:hidden}}
[data-testid="stExpander"] summary{{font-weight:650;line-height:1.4}}
[data-testid="stDataFrame"]{{border:1px solid {accent}30;border-radius:12px;overflow:hidden}}
[data-testid="stPlotlyChart"]{{border-radius:14px}}
a{{text-decoration-thickness:1px;text-underline-offset:3px}}
:where(button,a,input,textarea,[role="tab"],[role="button"],[tabindex]):focus-visible{{outline:2px solid {accent2}!important;outline-offset:3px!important;box-shadow:0 0 0 4px {accent}22!important}}
.stButton>button:disabled,.stDownloadButton>button:disabled{{opacity:.55;cursor:not-allowed}}
@media (max-width:640px){{
  h1,h2,h3{{letter-spacing:-.02em}}
  .stMarkdown p{{max-width:100%}}
  [data-testid="stExpander"] summary{{padding-top:.55rem;padding-bottom:.55rem}}
}}
@media (forced-colors:active){{
  .hero,.welcome-card,.dashboard-panel{{border:1px solid CanvasText}}
  :where(button,a,input,textarea,[role="tab"]):focus-visible{{outline:2px solid Highlight!important}}
}}
/* Responsive workspace refinements: keep desktop composition intact while making dense
   analytics controls and visualisations usable on tablets and small screens. */
@media (max-width: 900px){{
  .block-container{{max-width:100%;padding-left:1.25rem;padding-right:1.25rem}}
  .hero{{padding:clamp(22px,4vw,38px);border-radius:22px}}
  .hero p{{max-width:100%}}
  .dashboard-intro{{align-items:flex-start;flex-direction:column}}
  div[data-testid="stHorizontalBlock"]{{flex-wrap:wrap!important;gap:.85rem!important}}
  div[data-testid="stHorizontalBlock"] > div[data-testid="column"]{{min-width:min(100%,260px)!important;flex:1 1 260px!important}}
}}
@media (max-width: 640px){{
  .block-container{{padding:.85rem .75rem 2rem!important}}
  .hero{{padding:22px 18px;border-radius:18px;margin-bottom:16px}}
  .hero h1{{font-size:clamp(1.8rem,9vw,2.65rem);line-height:1.08}}
  .hero p{{font-size:.98rem;line-height:1.55}}
  .welcome-shell{{grid-template-columns:minmax(0,1fr);gap:16px}}
  .welcome-visual{{min-height:205px;border-radius:20px}}
  .welcome-heading{{font-size:clamp(2.35rem,12vw,3.5rem);overflow-wrap:anywhere}}
  .welcome-lede{{font-size:1rem;line-height:1.6}}
  .welcome-card{{padding:17px;border-radius:16px}}
  .dashboard-heading{{font-size:1.7rem}}
  .dashboard-panel{{padding:14px;border-radius:16px}}
  div[data-testid="stHorizontalBlock"]{{gap:.65rem!important}}
  div[data-testid="stHorizontalBlock"] > div[data-testid="column"]{{min-width:100%!important;flex:1 1 100%!important;width:100%!important}}
  div[data-testid="stMetric"]{{padding:11px;border-radius:13px;min-width:0}}
  div[data-testid="stMetricValue"]{{font-size:clamp(1.25rem,7vw,1.8rem)}}
  div[data-testid="stTabs"] div[role="tablist"]{{gap:.2rem;padding-bottom:.4rem}}
  div[data-testid="stTabs"] button[role="tab"]{{font-size:.78rem;min-height:2.65rem;padding:0 .65rem}}
  [data-testid="stDataFrame"],[data-testid="stTable"]{{max-width:100%;overflow-x:auto}}
  [data-testid="stPlotlyChart"]{{width:100%;max-width:100%;overflow:hidden}}
  .stButton>button,.stDownloadButton>button{{width:100%;min-height:2.9rem;white-space:normal}}
  .stTextInput input,.stNumberInput input{{font-size:16px!important}}
  [data-testid="stFileUploader"]{{width:100%;min-width:0}}
}}
@media (prefers-reduced-motion: reduce){{
  .welcome-card,.stButton>button,.stDownloadButton>button{{transition:none!important}}
  .stApp:after,.orbit{{animation:none!important}}
}}
/* Accessible text contrast across the workspace and accent-filled controls. */
:root{{--app-fg:{fg};--on-accent-text:{accent_text}}}
.stApp,.stApp p,.stApp li,.stApp label,.stApp small,.stApp [data-testid="stMarkdownContainer"],.stApp [data-testid="stMetricValue"],.stApp [data-testid="stMetricLabel"],.stApp [data-testid="stCaptionContainer"],.stApp [data-testid="stExpander"] summary,.stApp input,.stApp textarea,.stApp [role="option"],.stApp [role="listbox"]{{color:var(--app-fg)!important}}
.stApp input::placeholder,.stApp textarea::placeholder{{color:var(--app-fg)!important;opacity:.68}}
.stButton>button,.stDownloadButton>button{{color:var(--on-accent-text)!important}}
.hero h1,.hero p,.welcome-heading,.welcome-lede,.welcome-title,.welcome-copy,.dashboard-heading,.dashboard-subtitle,.core-mark{{color:var(--app-fg)}}

/* Contrast-first rules: normal content follows the active theme foreground.
   Only accent-filled buttons use the calculated accent foreground. */
.stApp,
.stApp p,
.stApp li,
.stApp label,
.stApp small,
.stApp [data-testid="stMarkdownContainer"] *,
.stApp [data-testid="stCaptionContainer"] *,
.stApp [data-testid="stMetric"] *,
.stApp [data-testid="stExpander"] summary,
.stApp [data-testid="stAlert"] *,
.stApp [data-testid="stNotification"] *,
.stApp [data-testid="stStatusWidget"] *,
.stApp [data-testid="stTabs"] button,
.stApp [data-testid="stRadio"] label,
.stApp [data-testid="stCheckbox"] label,
.stApp [data-testid="stToggle"] label,
.stApp [data-testid="stSlider"] *,
.stApp [data-testid="stSelectbox"] *,
.stApp [data-testid="stMultiSelect"] *,
.stApp [data-testid="stTextInput"] *,
.stApp [data-testid="stNumberInput"] *,
.stApp [data-testid="stTextArea"] *,
.stApp [data-testid="stDateInput"] *,
.stApp [data-testid="stFileUploader"] *,
.stApp [data-testid="stDataFrame"] *,
.stApp [data-testid="stTable"] * {{
    color: var(--app-fg) !important;
}}
.stButton>button,
.stDownloadButton>button {{
    color: var(--on-accent-text) !important;
}}
.stApp input,
.stApp textarea,
.stApp [role="combobox"],
.stApp [data-baseweb="select"] *,
.stApp [data-baseweb="input"] *,
.stApp [data-baseweb="textarea"] * {{
    color: var(--app-fg) !important;
    -webkit-text-fill-color: var(--app-fg) !important;
}}
.stApp input::placeholder,
.stApp textarea::placeholder {{
    color: var(--app-fg) !important;
    -webkit-text-fill-color: var(--app-fg) !important;
    opacity: .68 !important;
}}
.stApp [data-testid="stAlert"],
.stApp [data-testid="stNotification"] {{
    background-color: color-mix(in srgb, {bg} 88%, {accent} 12%) !important;
}}
/* Strong theme foreground for app content and the sidebar, including nested labels. */
.stApp, [data-testid="stSidebar"] {{ color: var(--app-fg) !important; }}
.stApp [data-testid="stMarkdownContainer"] *,
.stApp [data-testid="stCaptionContainer"] *,
[data-testid="stSidebar"] *,
.stApp [data-testid="stMetric"] *,
.stApp [data-testid="stFileUploader"] *,
.stApp [data-testid="stSelectbox"] *,
.stApp [data-testid="stMultiSelect"] *,
.stApp [data-testid="stTabs"] button,
.stApp [data-testid="stRadio"] label,
.stApp [data-testid="stCheckbox"] label {{
    color: var(--app-fg) !important;
    -webkit-text-fill-color: var(--app-fg) !important;
}}
.workspace-header {{ padding: 8px 0 18px; margin-bottom: 18px; border-bottom: 1px solid {accent}55; }}
.workspace-eyebrow {{ color: {accent} !important; font-size: .72rem; font-weight: 800; letter-spacing: .16em; margin-bottom: 8px; }}
.workspace-header h1 {{ color: {fg} !important; -webkit-text-fill-color: {fg} !important; font-size: clamp(1.8rem, 3.4vw, 2.8rem); line-height: 1.12; margin: 0 0 8px; }}
.workspace-header p {{ color: {fg} !important; -webkit-text-fill-color: {fg} !important; opacity: .82; margin: 0; }}
/* Force the selected theme colours on BaseWeb select controls, not just their wrapper. */
.stApp [data-testid="stSelectbox"] [data-baseweb="select"] > div,
.stApp [data-testid="stMultiSelect"] [data-baseweb="select"] > div,
[data-testid="stSidebar"] [data-baseweb="select"] > div {{
  background-color: {bg} !important;
  border: 1px solid {accent}88 !important;
  color: {fg} !important;
}}
.stApp [data-testid="stSelectbox"] [data-baseweb="select"] *,
.stApp [data-testid="stMultiSelect"] [data-baseweb="select"] *,
[data-testid="stSidebar"] [data-baseweb="select"] * {{
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
}}
.stApp [data-testid="stSelectbox"] [data-baseweb="select"] svg,
[data-testid="stSidebar"] [data-baseweb="select"] svg {{
  fill: {fg} !important;
  color: {fg} !important;
}}
.stApp [data-baseweb="popover"],
.stApp [data-baseweb="menu"],
.stApp [role="listbox"] {{
  background-color: {bg} !important;
  border-color: {accent}66 !important;
}}
.stApp [data-baseweb="popover"] *,
.stApp [data-baseweb="menu"] *,
.stApp [role="listbox"] * {{
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
}}
/* Theme-aware sidebar controls: readable in both light and dark identities. */
[data-testid="stSidebar"] [data-testid="stFileUploader"] section,
[data-testid="stSidebar"] [data-testid="stFileUploader"] [data-testid="stFileUploaderDropzone"] {{
  background: color-mix(in srgb, {bg} 90%, {accent} 10%) !important;
  border: 1px solid {accent}66 !important;
  border-radius: 14px !important;
}}
[data-testid="stSidebar"] [data-testid="stFileUploader"] section *,
[data-testid="stSidebar"] [data-testid="stFileUploader"] [data-testid="stFileUploaderDropzone"] *,
[data-testid="stSidebar"] [data-testid="stFileUploader"] small,
[data-testid="stSidebar"] [data-testid="stFileUploader"] span,
[data-testid="stSidebar"] [data-testid="stFileUploader"] p {{
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
}}
[data-testid="stSidebar"] [data-testid="stFileUploader"] button {{
  background: {accent} !important;
  border: 1px solid {accent} !important;
  color: {accent_text} !important;
  -webkit-text-fill-color: {accent_text} !important;
}}
[data-testid="stSidebar"] [data-testid="stFileUploader"] button * {{
  color: {accent_text} !important;
  -webkit-text-fill-color: {accent_text} !important;
}}
[data-testid="stSidebar"] [data-testid="stSelectbox"] [data-baseweb="select"] > div,
[data-testid="stSidebar"] [data-baseweb="popover"],
[data-testid="stSidebar"] [data-baseweb="menu"] {{
  background: color-mix(in srgb, {bg} 94%, {accent} 6%) !important;
  border-color: {accent}66 !important;
}}
[data-testid="stSidebar"] [data-testid="stSelectbox"] *,
[data-testid="stSidebar"] [data-baseweb="popover"] *,
[data-testid="stSidebar"] [data-baseweb="menu"] * {{
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
}}
[data-testid="stSidebar"] [data-testid="stSelectbox"] svg {{ fill: {fg} !important; }}
/* Light-theme notice and select surfaces must never inherit Streamlit dark defaults. */
.stApp [data-testid="stAlert"],
.stApp [data-testid="stNotification"],
.stApp [data-baseweb="notification"],
.stApp .stAlert {{
  background: color-mix(in srgb, {bg} 94%, {accent} 6%) !important;
  border: 1px solid {accent}66 !important;
  color: {fg} !important;
}}
.stApp [data-testid="stAlert"] *,
.stApp [data-testid="stNotification"] *,
.stApp [data-baseweb="notification"] *,
.stApp .stAlert * {{
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
}}
.stApp [data-testid="stSelectbox"] div[data-baseweb="select"] > div,
.stApp [data-testid="stMultiSelect"] div[data-baseweb="select"] > div,
[data-testid="stSidebar"] div[data-baseweb="select"] > div {{
  background-color: {bg} !important;
  border: 1px solid {accent}88 !important;
  color: {fg} !important;
}}
.stApp [data-testid="stSelectbox"] div[data-baseweb="select"] *,
.stApp [data-testid="stMultiSelect"] div[data-baseweb="select"] *,
[data-testid="stSidebar"] div[data-baseweb="select"] * {{
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
}}
.stApp [data-testid="stSelectbox"] div[data-baseweb="select"] svg,
[data-testid="stSidebar"] div[data-baseweb="select"] svg {{
  fill: {fg} !important;
  color: {fg} !important;
}}
/* Analytics product visual: abstract chartwork, no fabricated business figures. */
.analytics-hero {{
  position:relative; display:grid; grid-template-columns:minmax(0,1.05fr) minmax(340px,.95fr); gap:clamp(24px,4vw,54px);
  align-items:center; overflow:hidden; padding:clamp(26px,4vw,52px); margin:8px 0 18px;
  border:1px solid {accent}55; border-radius:26px;
  background:radial-gradient(ellipse at 82% 18%,{accent}25,transparent 42%),linear-gradient(120deg,{bg}F5 0%,{bg}E8 58%,{accent}16 100%);
  box-shadow:0 22px 65px {accent}14, inset 0 1px 0 #FFFFFF18;
}}
.analytics-hero:before {{ content:"";position:absolute;inset:0;pointer-events:none;opacity:.14;background-image:linear-gradient({accent}28 1px,transparent 1px),linear-gradient(90deg,{accent}28 1px,transparent 1px);background-size:34px 34px;mask-image:linear-gradient(110deg,transparent 12%,black 100%); }}
.analytics-hero-copy,.analytics-visual {{ position:relative;z-index:1;min-width:0; }}
.analytics-hero .workspace-eyebrow {{ color:{accent}!important;font-size:.7rem;font-weight:850;letter-spacing:.17em;margin-bottom:18px; }}
.hero-chip {{ display:inline-flex;align-items:center;gap:8px;padding:7px 11px;border:1px solid {accent}66;border-radius:999px;background:{accent}14;color:{fg};font-size:.68rem;font-weight:800;letter-spacing:.12em;margin-bottom:12px; }}
.pulse-dot {{ width:7px;height:7px;border-radius:50%;background:{accent2};box-shadow:0 0 12px {accent2}; }}
.analytics-hero h1 {{ color:{fg}!important;-webkit-text-fill-color:{fg}!important;font-size:clamp(2.15rem,4.4vw,4rem);font-weight:850;letter-spacing:-.055em;line-height:1.02;margin:0 0 16px;max-width:650px; }}
.analytics-hero h1 span {{ background:linear-gradient(90deg,{accent},{accent2});background-clip:text;-webkit-background-clip:text;color:transparent!important;-webkit-text-fill-color:transparent!important; }}
.analytics-hero-copy>p {{ color:{fg}!important;font-size:1.02rem;line-height:1.7;max-width:590px;opacity:.82;margin:0; }}
.hero-capabilities {{ display:flex;flex-wrap:wrap;gap:8px;margin-top:22px; }}
.hero-capabilities span {{ border:1px solid {accent}55;background:{accent}12;color:{fg};border-radius:999px;padding:8px 11px;font-size:.73rem;font-weight:700; }}
.analytics-visual {{ border:1px solid {accent}66;border-radius:20px;padding:17px;background:linear-gradient(145deg,{bg}E8,{accent}16);box-shadow:0 18px 48px {accent}18,inset 0 1px 0 #FFFFFF20;transform:perspective(900px) rotateY(-4deg); }}
.visual-topline,.chart-label,.visual-footer {{ display:flex;justify-content:space-between;align-items:center;gap:8px;color:{fg};font-size:.62rem;font-weight:850;letter-spacing:.12em; }}
.live-mark {{ color:{accent2};font-size:.58rem; }}
.visual-metrics {{ display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:9px;margin:16px 0 12px; }}
.visual-metric {{ min-height:66px;border:1px solid {accent}44;border-radius:11px;padding:10px;background:{bg}A8;display:flex;flex-direction:column;justify-content:space-between; }}
.visual-metric small {{ color:{fg};opacity:.68;font-size:.52rem;font-weight:800;letter-spacing:.09em; }}
.visual-metric b {{ color:{accent};font-size:1.3rem;line-height:1; }}
.visual-metric i {{ display:block;width:72%;height:3px;border-radius:9px;background:linear-gradient(90deg,{accent},{accent2});opacity:.72; }}
.visual-chart {{ border:1px solid {accent}38;border-radius:12px;padding:11px 11px 8px;background:{bg}A8; }}
.chart-label {{ font-size:.55rem;opacity:.72;margin-bottom:4px; }}
.visual-chart svg {{ width:100%;height:auto;display:block;overflow:visible; }}
.chart-grid {{ stroke:{accent}35;stroke-width:1;stroke-dasharray:3 5;fill:none; }}
.chart-line {{ stroke:{accent};stroke-width:3.5;stroke-linecap:round;fill:none;filter:drop-shadow(0 0 5px {accent}88); }}
.chart-point {{ fill:{accent2};stroke:{bg};stroke-width:3; }}
.chart-bars {{ display:flex;align-items:flex-end;gap:5px;height:25px;padding:0 3px;opacity:.72; }}
.chart-bars i {{ flex:1;border-radius:3px 3px 0 0;background:linear-gradient(180deg,{accent2},{accent}55);height:var(--h,55%); }}
.chart-bars i:nth-child(3n) {{ height:85%; }}.chart-bars i:nth-child(3n + 1) {{ height:45%; }}.chart-bars i:nth-child(3n + 2) {{ height:68%; }}
.visual-footer {{ justify-content:center;gap:12px;margin-top:13px;font-size:.58rem; }}.visual-footer b {{ color:{accent};font-size:.9rem; }}
.workflow-strip {{ display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px;margin:0 0 22px; }}
.workflow-strip>div {{ display:grid;grid-template-columns:auto 1fr;column-gap:10px;align-items:center;padding:13px 15px;border:1px solid {accent}38;border-radius:14px;background:linear-gradient(130deg,{accent}10,{bg}B8); }}
.workflow-strip>div>span {{ grid-row:span 2;color:{accent};font-size:.72rem;font-weight:900;letter-spacing:.08em; }}
.workflow-strip b {{ color:{fg};font-size:.85rem; }}.workflow-strip small {{ color:{fg};opacity:.68;font-size:.7rem; }}
.upload-guidance {{ padding:15px 18px;border:1px solid {accent}55;border-radius:14px;background:linear-gradient(100deg,{accent}18,{bg}D9);color:{fg};font-weight:600; }}
@media(max-width:850px) {{ .analytics-hero {{ grid-template-columns:1fr; }}.analytics-visual {{ transform:none; }}.workflow-strip {{ grid-template-columns:1fr; }} }}
@media(max-width:560px) {{ .analytics-hero {{ padding:22px 18px;border-radius:18px; }}.visual-metrics {{ gap:6px; }}.visual-metric {{ padding:8px; }}.hero-capabilities span {{ font-size:.67rem; }} }}
/* Definitive theme-aware styling for Streamlit BaseWeb selectbox (including sidebar). */
[data-testid="stSidebar"] [data-testid="stSelectbox"] [data-baseweb="select"] > div,
[data-testid="stSidebar"] [data-testid="stSelectbox"] [role="combobox"],
.stApp [data-testid="stSelectbox"] [data-baseweb="select"] > div {{
  background: {bg} !important;
  background-color: {bg} !important;
  border: 1px solid {accent} !important;
  border-radius: 10px !important;
  color: {fg} !important;
  box-shadow: none !important;
}}
[data-testid="stSidebar"] [data-testid="stSelectbox"] [data-baseweb="select"] span,
[data-testid="stSidebar"] [data-testid="stSelectbox"] [data-baseweb="select"] div,
[data-testid="stSidebar"] [data-testid="stSelectbox"] [data-baseweb="select"] input,
[data-testid="stSidebar"] [data-testid="stSelectbox"] [data-baseweb="select"] svg {{
  color: {fg} !important;
  fill: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
}}
body [data-baseweb="popover"], body [data-baseweb="menu"], body [role="listbox"] {{
  background: {bg} !important;
  background-color: {bg} !important;
  border: 1px solid {accent} !important;
}}
body [data-baseweb="popover"] *, body [data-baseweb="menu"] *, body [role="listbox"] * {{
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
}}
body [role="option"]:hover, body [role="option"][aria-selected="true"] {{
  background: {accent}22 !important;
  color: {fg} !important;
}}
/* Give the landing canvas a deliberate data-product atmosphere without hiding content. */
.stApp {{
  background:
    radial-gradient(ellipse at 86% 8%, {accent}20 0%, transparent 34%),
    radial-gradient(ellipse at 4% 42%, {accent2}12 0%, transparent 32%),
    linear-gradient(145deg, {bg} 0%, color-mix(in srgb, {bg} 92%, {accent} 8%) 100%) !important;
}}
.analytics-hero {{
  min-height: 350px;
  background:
    radial-gradient(circle at 78% 20%, {accent2}24 0%, transparent 28%),
    radial-gradient(ellipse at 94% 86%, {accent}28 0%, transparent 42%),
    linear-gradient(118deg, {bg} 0%, color-mix(in srgb, {bg} 86%, {accent} 14%) 100%) !important;
  border: 1px solid {accent}70 !important;
  box-shadow: 0 24px 70px {accent}18, inset 0 1px 0 #FFFFFF20 !important;
}}
.analytics-visual {{
  background: linear-gradient(145deg, color-mix(in srgb, {bg} 82%, {accent} 18%), {bg}) !important;
  backdrop-filter: blur(14px);
}}
[data-testid="stSidebar"] {{ border-right: 1px solid {accent}44; }}
[data-testid="stSidebar"] [data-testid="stFileUploader"] section,
[data-testid="stSidebar"] [data-testid="stFileUploader"] [data-testid="stFileUploaderDropzone"] {{
  background: color-mix(in srgb, {bg} 92%, {accent} 8%) !important;
  border: 1px solid {accent}66 !important;
}}
[data-testid="stSidebar"] [data-testid="stFileUploader"] section *,
[data-testid="stSidebar"] [data-testid="stFileUploader"] [data-testid="stFileUploaderDropzone"] * {{
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
}}
/* Distinctive floating command navigation instead of the default Streamlit tab strip. */
div[data-testid="stTabs"] {{ margin-top: 1.25rem; }}
div[data-testid="stTabs"] div[role="tablist"] {{
  display:flex !important; align-items:center; gap:.48rem !important;
  padding:.62rem !important; margin:.35rem 0 1.25rem !important;
  border:1px solid {accent}55 !important; border-radius:18px !important;
  background:linear-gradient(110deg,{bg}F2 0%,color-mix(in srgb,{bg} 88%,{accent} 12%) 100%) !important;
  box-shadow:0 10px 30px {accent}12,inset 0 1px 0 #FFFFFF18 !important;
  overflow-x:auto !important; overflow-y:hidden !important; scrollbar-width:thin;
}}
div[data-testid="stTabs"] button[role="tab"] {{
  flex:0 0 auto !important; min-height:2.65rem !important;
  padding:.62rem .95rem !important; border:1px solid transparent !important;
  border-radius:12px !important; background:transparent !important;
  color:{fg} !important; font-size:.82rem !important; font-weight:650 !important;
  letter-spacing:.005em !important; transition:all .18s ease !important;
}}
div[data-testid="stTabs"] button[role="tab"]:hover {{
  background:{accent}18 !important; border-color:{accent}55 !important;
  color:{fg} !important; transform:translateY(-1px);
}}
div[data-testid="stTabs"] button[role="tab"][aria-selected="true"] {{
  background:linear-gradient(135deg,{accent},{accent2}) !important;
  border:1px solid {accent} !important; color:{accent_text} !important;
  box-shadow:0 5px 16px {accent}38 !important; font-weight:800 !important;
}}
div[data-testid="stTabs"] button[role="tab"][aria-selected="true"] * {{
  color:{accent_text} !important; -webkit-text-fill-color:{accent_text} !important;
}}
div[data-testid="stTabs"] [data-baseweb="tab-highlight"] {{ display:none !important; }}
div[data-testid="stTabs"] [data-baseweb="tab-border"] {{ display:none !important; }}
@media(max-width:760px) {{
  div[data-testid="stTabs"] div[role="tablist"] {{ border-radius:14px !important; padding:.45rem !important; gap:.35rem !important; }}
  div[data-testid="stTabs"] button[role="tab"] {{ font-size:.76rem !important; min-height:2.45rem !important; padding:.5rem .72rem !important; }}
}}
/* Increase breathing room between each navigation pill. */
div[data-testid="stTabs"] div[role="tablist"] {{
  gap: .8rem !important;
  padding: .8rem 1rem !important;
}}
div[data-testid="stTabs"] button[role="tab"] {{
  margin: 0 .12rem !important;
  padding: .72rem 1.15rem !important;
}}
@media(max-width:760px) {{
  div[data-testid="stTabs"] div[role="tablist"] {{ gap: .55rem !important; padding: .65rem !important; }}
  div[data-testid="stTabs"] button[role="tab"] {{ padding: .62rem .9rem !important; }}
}}
/* Fix opened dropdown menus: Streamlit renders these in a portal outside the app root. */
body [data-baseweb="popover"],
body [data-baseweb="popover"] > div,
body [data-baseweb="menu"],
body [data-testid="stSelectboxVirtualDropdown"],
body [data-testid="stMultiSelectVirtualDropdown"],
body [role="listbox"] {{
  background: {bg} !important;
  background-color: {bg} !important;
  color: {fg} !important;
  border: 1px solid {accent} !important;
  box-shadow: 0 14px 36px rgba(0,0,0,.24) !important;
}}
body [data-baseweb="popover"] *,
body [data-baseweb="menu"] *,
body [data-testid="stSelectboxVirtualDropdown"] *,
body [data-testid="stMultiSelectVirtualDropdown"] *,
body [role="listbox"] *,
body [role="option"] {{
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
}}
body [role="option"] {{
  background-color: {bg} !important;
  opacity: 1 !important;
}}
body [role="option"]:hover,
body [role="option"][aria-selected="true"],
body [role="option"][data-highlighted="true"] {{
  background: {accent} !important;
  color: {accent_text} !important;
  -webkit-text-fill-color: {accent_text} !important;
}}
body [data-baseweb="popover"] input,
body [data-baseweb="popover"] [role="combobox"] {{
  background: {bg} !important;
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
}}
body [data-baseweb="popover"] svg {{ fill: {fg} !important; color: {fg} !important; }}
/* Final high-specificity fix for selected dataset dropdowns in the main workspace and sidebar. */
.stApp div[data-testid="stSelectbox"] div[data-baseweb="select"],
.stApp div[data-testid="stMultiSelect"] div[data-baseweb="select"],
[data-testid="stSidebar"] div[data-testid="stSelectbox"] div[data-baseweb="select"] {{
  background: {bg} !important;
  background-color: {bg} !important;
  color: {fg} !important;
  border-color: {accent} !important;
}}
.stApp div[data-testid="stSelectbox"] div[data-baseweb="select"] > div,
.stApp div[data-testid="stMultiSelect"] div[data-baseweb="select"] > div,
[data-testid="stSidebar"] div[data-testid="stSelectbox"] div[data-baseweb="select"] > div {{
  background: {bg} !important;
  background-color: {bg} !important;
  color: {fg} !important;
  border-color: {accent} !important;
}}
.stApp div[data-testid="stSelectbox"] div[data-baseweb="select"] span,
.stApp div[data-testid="stSelectbox"] div[data-baseweb="select"] input,
.stApp div[data-testid="stSelectbox"] div[data-baseweb="select"] [role="combobox"],
.stApp div[data-testid="stSelectbox"] div[data-baseweb="select"] svg,
[data-testid="stSidebar"] div[data-testid="stSelectbox"] div[data-baseweb="select"] span,
[data-testid="stSidebar"] div[data-testid="stSelectbox"] div[data-baseweb="select"] [role="combobox"] {{
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
  fill: {fg} !important;
  opacity: 1 !important;
}}
/* Dropdown popup is mounted outside the main app tree; keep options readable too. */
body div[data-baseweb="popover"] div[role="listbox"],
body div[data-baseweb="popover"] ul,
body div[data-baseweb="menu"] {{
  background: {bg} !important;
  background-color: {bg} !important;
  border: 1px solid {accent} !important;
}}
body div[data-baseweb="popover"] [role="option"],
body div[data-baseweb="popover"] [role="option"] span,
body div[data-baseweb="menu"] *,
body div[data-baseweb="popover"] [role="listbox"] * {{
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
  opacity: 1 !important;
}}
body div[data-baseweb="popover"] [role="option"]:hover,
body div[data-baseweb="popover"] [role="option"][aria-selected="true"] {{
  background: {accent} !important;
  color: {accent_text} !important;
  -webkit-text-fill-color: {accent_text} !important;
}}

/* Uploaded-file chip: style the selected file row separately from the drop zone. */
[data-testid="stFileUploader"] [data-testid="stFileUploaderFile"],
[data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] > div,
[data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] [data-testid="stMarkdownContainer"] {{
  background: color-mix(in srgb, {bg} 92%, {accent} 8%) !important;
  background-color: color-mix(in srgb, {bg} 92%, {accent} 8%) !important;
  border: 1px solid {accent}88 !important;
  border-radius: 12px !important;
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
}}
[data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] *,
[data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] span,
[data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] p {{
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
  opacity: 1 !important;
}}
[data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] button {{
  background: transparent !important;
  border: 0 !important;
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
  box-shadow: none !important;
}}
[data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] button svg,
[data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] svg {{
  color: {fg} !important;
  fill: {fg} !important;
}}

/* LAST-WINS theme surfaces for Streamlit controls. Keep these after all component rules. */
html body .stApp [data-testid="stSelectbox"] [data-baseweb="select"] > div,
html body .stApp [data-testid="stMultiSelect"] [data-baseweb="select"] > div,
html body [data-testid="stSidebar"] [data-testid="stSelectbox"] [data-baseweb="select"] > div,
html body [data-testid="stSidebar"] [data-testid="stMultiSelect"] [data-baseweb="select"] > div {{
  background: {bg} !important;
  background-color: {bg} !important;
  color: {fg} !important;
  border: 1px solid {accent} !important;
}}
html body .stApp [data-testid="stSelectbox"] [data-baseweb="select"] *,
html body .stApp [data-testid="stMultiSelect"] [data-baseweb="select"] *,
html body [data-testid="stSidebar"] [data-testid="stSelectbox"] [data-baseweb="select"] *,
html body [data-testid="stSidebar"] [data-testid="stMultiSelect"] [data-baseweb="select"] * {{
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
  opacity: 1 !important;
}}
html body .stApp [data-testid="stSelectbox"] [data-baseweb="select"] svg,
html body [data-testid="stSidebar"] [data-testid="stSelectbox"] [data-baseweb="select"] svg {{
  fill: {fg} !important;
  color: {fg} !important;
}}
/* Streamlit uploaded-file row: force the chip and every text wrapper to the active palette. */
html body [data-testid="stSidebar"] [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"],
html body [data-testid="stSidebar"] [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] > div,
html body [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"],
html body [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] > div {{
  background: {bg} !important;
  background-color: {bg} !important;
  border: 1px solid {accent} !important;
  border-radius: 10px !important;
}}
html body [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] *,
html body [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] span,
html body [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] p,
html body [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] small {{
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
  opacity: 1 !important;
}}
html body [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] button {{
  background: transparent !important;
  color: {fg} !important;
  border: 0 !important;
}}
html body [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] button svg {{
  color: {fg} !important;
  fill: {fg} !important;
}}


/* Final palette lock: neutralise Streamlit's inherited dark surfaces inside controls. */
html body .stApp [data-testid="stSelectbox"] [data-baseweb="select"],
html body [data-testid="stSidebar"] [data-testid="stSelectbox"] [data-baseweb="select"],
html body .stApp [data-testid="stMultiSelect"] [data-baseweb="select"],
html body [data-testid="stSidebar"] [data-testid="stMultiSelect"] [data-baseweb="select"] {{
  background: {bg} !important;
  background-color: {bg} !important;
  color: {fg} !important;
  border-color: {accent} !important;
}}
html body .stApp [data-testid="stSelectbox"] [data-baseweb="select"] > div,
html body [data-testid="stSidebar"] [data-testid="stSelectbox"] [data-baseweb="select"] > div,
html body .stApp [data-testid="stMultiSelect"] [data-baseweb="select"] > div,
html body [data-testid="stSidebar"] [data-testid="stMultiSelect"] [data-baseweb="select"] > div {{
  background: {bg} !important;
  background-color: {bg} !important;
}}
html body .stApp [data-testid="stSelectbox"] [data-baseweb="select"] > div > div,
html body [data-testid="stSidebar"] [data-testid="stSelectbox"] [data-baseweb="select"] > div > div,
html body .stApp [data-testid="stMultiSelect"] [data-baseweb="select"] > div > div,
html body [data-testid="stSidebar"] [data-testid="stMultiSelect"] [data-baseweb="select"] > div > div {{
  background: transparent !important;
  background-color: transparent !important;
}}
html body .stApp [data-baseweb="select"] *,
html body [data-testid="stSidebar"] [data-baseweb="select"] * {{
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
  opacity: 1 !important;
}}
html body .stApp [data-baseweb="select"] svg,
html body [data-testid="stSidebar"] [data-baseweb="select"] svg {{
  color: {fg} !important;
  fill: {fg} !important;
}}
/* Popovers are rendered in a portal; set both the menu surface and each option. */
html body [data-baseweb="popover"],
html body [data-baseweb="popover"] > div,
html body [data-baseweb="menu"],
html body [data-testid="stSelectboxVirtualDropdown"],
html body [data-testid="stMultiSelectVirtualDropdown"],
html body [role="listbox"] {{
  background: {bg} !important;
  background-color: {bg} !important;
  color: {fg} !important;
  border-color: {accent} !important;
}}
html body [data-baseweb="popover"] [role="option"],
html body [data-baseweb="menu"] [role="option"],
html body [role="listbox"] [role="option"],
html body [data-testid="stSelectboxVirtualDropdown"] *,
html body [data-testid="stMultiSelectVirtualDropdown"] * {{
  background-color: {bg} !important;
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
  opacity: 1 !important;
}}
html body [data-baseweb="popover"] [role="option"]:hover,
html body [data-baseweb="popover"] [role="option"][aria-selected="true"],
html body [data-baseweb="menu"] [role="option"]:hover,
html body [data-baseweb="menu"] [role="option"][aria-selected="true"] {{
  background: {accent} !important;
  color: {accent_text} !important;
  -webkit-text-fill-color: {accent_text} !important;
}}
/* Uploaded-file name chip: its nested Streamlit wrapper was retaining a dark fill. */
html body [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] {{
  background: {bg} !important;
  background-color: {bg} !important;
  border: 1px solid {accent} !important;
  border-radius: 10px !important;
  color: {fg} !important;
}}
html body [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] > div,
html body [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] > div > div,
html body [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] [data-testid="stMarkdownContainer"] {{
  background: transparent !important;
  background-color: transparent !important;
}}
html body [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] *,
html body [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] span,
html body [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] p,
html body [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] small {{
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
  opacity: 1 !important;
}}
html body [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] button {{
  background: transparent !important;
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
  border: 0 !important;
}}
html body [data-testid="stFileUploader"] [data-testid="stFileUploaderFile"] button svg {{
  color: {fg} !important;
  fill: {fg} !important;
}}
/* Keep native inputs, labels and uploader instructions readable in every visual identity. */
html body .stApp input,
html body .stApp textarea,
html body [data-testid="stSidebar"] input,
html body [data-testid="stSidebar"] textarea {{
  background-color: {bg} !important;
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
  border-color: {accent} !important;
}}
html body .stApp input::placeholder,
html body .stApp textarea::placeholder {{
  color: {fg} !important;
  -webkit-text-fill-color: {fg} !important;
  opacity: .68 !important;
}}
</style>""",unsafe_allow_html=True)

# Keep the analytics workspace controls above the fold; the large decorative
# landing hero previously pushed the navigation far below the visible screen.
st.markdown(
    '<div class="workspace-compact-header"><div class="workspace-eyebrow">BUSINESS ANALYTICS AI · LIVE WORKSPACE</div><h1>Business Analytics Workspace</h1><p>Explore your data, insights, forecasts and decision-ready reports.</p></div>',
    unsafe_allow_html=True,
)

overview,universal,explore,insights,forecast,calculations,copilot,ask,three_d,deck,pdf_report,excel_report=st.tabs(["◫  Overview","◈  Analytics","⌕  Explore data","✧  Insights","↗  Forecast lab","ƒx  AI calculations","▤  Copilot","◎  Ask AI","◉  3D lab","▧  Pitch deck","▤  PDF report","▦  Excel report"])

if uploads:
    intake = profile_uploads(uploads)
    st.markdown("### Bulk intake queue")
    status_rows = [{"File": item["name"], "Status": item["status"], "Rows": item["rows"], "Columns": item["columns"], "Details": item["error"] or "Validated"} for item in intake]
    st.dataframe(pd.DataFrame(status_rows), use_container_width=True, hide_index=True)
    ready = [item for item in intake if item["status"] == "Ready"]
    st.markdown("#### Individual file analytics")
    for item in ready:
        with st.expander(f"{item['name']} · {item['rows']:,} rows × {item['columns']:,} columns"):
            individual = analyse_dataset(item["frame"], item["name"])
            m1, m2, m3 = st.columns(3)
            m1.metric("Missing cells", f"{individual['missing']:,}")
            m2.metric("Duplicate rows", f"{individual['duplicates']:,}")
            m3.metric("Detected measures", f"{len(individual['kpis']):,}")
            st.write(make_summary(individual))
    ready = [(item["name"], item["frame"]) for item in intake if item["status"] == "Ready"]
    if not ready:
        st.error("No files passed validation. Correct the failed files and upload again.")
        st.stop()
    choices = ["Combined dataset (compatible files only)"] + [name for name, _ in ready] if len(ready) > 1 else [ready[0][0]]
    selected = st.selectbox("Choose the dataset for analysis", choices)
    if selected.startswith("Combined dataset"):
        try:
            df = combine_compatible(ready)
            source_name = f"Combined · {len(ready)} files"
        except ValueError as exc:
            st.warning(str(exc))
            fallback = st.selectbox("Choose one file instead", [name for name, _ in ready], key="single_fallback")
            df = dict(ready)[fallback]
            source_name = fallback
    else:
        df = dict(ready)[selected]
        source_name = selected
elif st.session_state.get("demo"):
    df=pd.read_csv("sample_data/retail_sales_sample.csv"); source_name="Synthetic retail demo"
else:
    # Open the workspace with a clearly labelled sample dataset so all analytics
    # navigation is immediately visible before the user uploads their own file.
    df=pd.read_csv("sample_data/retail_sales_sample.csv")
    source_name="Synthetic retail demo"
    st.info("Preview mode: exploring the synthetic retail dataset. Upload your own Excel or CSV file from the sidebar at any time to analyse your data.")

if df.empty:
    st.error("This dataset contains no rows."); st.stop()
apply_adaptive_atmosphere(df, theme)
report=analyse_dataset(df,source_name); summary=make_summary(report)
st.caption(f"Source: {source_name} · {len(df):,} rows · {len(df.columns):,} columns")

if template_upload is not None:
    with st.expander("✦ Intelligent template cell mapping", expanded=True):
        try:
            template_bytes = template_upload.getvalue()
            template_book = pd.ExcelFile(template_upload)
            sheet_name = st.selectbox("Template worksheet", template_book.sheet_names)
            header_row = st.number_input("Header row in template", min_value=1, value=1, step=1)
            targets = template_headers(template_bytes, sheet_name, int(header_row))
            if not targets:
                st.warning("No headers were found on that row. Select the correct header row.")
            else:
                target_names = [name for _, name in targets]
                guesses = suggest_mapping(df.columns, target_names)
                st.caption("Only unique exact or known-alias matches are preselected. Review every field; uncertain matches remain unmapped.")
                mapping = {}
                options = ["— Leave unmapped —"] + list(df.columns)
                for target in target_names:
                    guess = guesses.get(target)
                    default_index = options.index(guess) if guess in options else 0
                    chosen = st.selectbox(f"Template field: {target}", options, index=default_index, key=f"map_{sheet_name}_{header_row}_{target}")
                    mapping[target] = None if chosen == options[0] else chosen
                start_row = st.number_input("First data row in template", min_value=int(header_row)+1, value=int(header_row)+1, step=1)
                mapped = {target: source for target, source in mapping.items() if source}
                if mapped:
                    st.markdown("**Mapping preview**")
                    preview = pd.DataFrame({target: df[source].head(5).reset_index(drop=True) for target, source in mapped.items()})
                    st.dataframe(preview, use_container_width=True, hide_index=True)
                    st.caption(f"{len(mapped)} of {len(target_names)} template fields mapped · first 5 of {len(df)} source rows shown.")
                else:
                    st.info("Map at least one source field to a template field to enable export.")
                if st.button("Validate and fill template", type="primary", disabled=not mapped):
                    try:
                        output, audit = fill_template(template_bytes, sheet_name, int(header_row), int(start_row), df, mapping)
                        st.success(f"Template prepared: {audit['rows_written']:,} rows written across {len(audit['written_fields'])} mapped fields.")
                        if audit["unmapped_fields"]:
                            st.warning("Unmapped template fields: " + ", ".join(audit["unmapped_fields"]))
                        if audit["formula_cells_preserved"]:
                            st.info(f"Existing formula cells were preserved: {len(audit['formula_cells_preserved'])}.")
                        st.download_button("Download completed Excel template", data=output, file_name="completed_template.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                    except Exception as exc:
                        st.error(f"Template was not changed: {exc}")
        except Exception as exc:
            st.error(f"Unable to inspect the template: {exc}")


with overview:
    st.markdown(f"""
    <div class="dashboard-intro">
      <div>
        <div class="dashboard-eyebrow">Executive command center · {theme}</div>
        <div class="dashboard-heading">Your business, at a glance.</div>
        <div class="dashboard-subtitle">A live overview of dataset coverage, quality signals and the measures detected in your file.</div>
      </div>
    </div>
    """, unsafe_allow_html=True)
    a,b,c,d=st.columns(4)
    a.metric("Total records",f"{report['rows']:,}",help="Number of rows in the selected dataset.")
    b.metric("Data fields",f"{report['cols']:,}",help="Number of columns available for analysis.")
    c.metric("Missing cells",f"{report['missing']:,}",help="Blank or missing values across all fields.")
    d.metric("Duplicate rows",f"{report['duplicates']:,}",help="Rows duplicated across every column.")
    left,right=st.columns([1.15,1])
    with left:
        st.markdown('<div class="dashboard-panel"><div class="dashboard-panel-title">Executive readout</div></div>',unsafe_allow_html=True)
        st.write(summary)
        st.markdown('<div class="dashboard-panel"><div class="dashboard-panel-title">Verified facts from your data</div></div>',unsafe_allow_html=True)
        if report["facts"]:
            for fact in report["facts"]:
                st.markdown(f"- {fact}")
        else:
            st.info("No additional verified facts were generated for this dataset.")
    with right:
        st.markdown('<div class="dashboard-panel"><div class="dashboard-panel-title">Data quality composition</div></div>',unsafe_allow_html=True)
        complete_cells=max(0,report["total_cells"]-report["missing"])
        quality=pd.DataFrame({"Status":["Complete cells","Missing cells"],"Count":[complete_cells,report["missing"]]})
        if report["total_cells"] > 0:
            quality_chart=px.pie(quality,names="Status",values="Count",hole=.72)
            quality_chart.update_traces(textposition="outside",textinfo="percent+label",hovertemplate="%{label}: %{value:,} cells<extra></extra>")
            quality_chart.update_layout(showlegend=False,margin={"l":12,"r":12,"t":24,"b":24},annotations=[{"text":f"{(complete_cells/report['total_cells']):.0%}<br><sup>complete</sup>","x":.5,"y":.5,"showarrow":False,"font":{"size":22,"color":fg}}])
            st.plotly_chart(render_chart(quality_chart,height=300),use_container_width=True)
        else:
            st.info("Quality composition is unavailable because the dataset contains no cells.")
        st.caption(f"{report['missing']:,} missing cells · {report['duplicates']:,} duplicate rows")
    if report["kpis"]:
        st.markdown("### Detected business measures")
        st.caption("Totals below are calculated from the numeric fields identified by the analytics engine.")
        cols=st.columns(min(3,len(report["kpis"])))
        for i,k in enumerate(report["kpis"][:3]):
            cols[i].metric(k["field"],f"{k['total']:,.2f}",help=f"Detected as {k['type']}; calculated as a sum.")


with universal:
    st.markdown(f"""
    <div class="dashboard-intro">
      <div>
        <div class="dashboard-eyebrow">Cross-industry intelligence · {theme}</div>
        <div class="dashboard-heading">Find the story inside your data.</div>
        <div class="dashboard-subtitle">Explore inferred field roles, evidence-backed signals and interactive comparisons—without assuming what industry your data comes from.</div>
      </div>
    </div>
    """, unsafe_allow_html=True)

    roles = infer_field_roles(df)
    role_counts = pd.Series([item["role"].replace("_", " ").title() for item in roles]).value_counts()
    role_lookup = {item["field"]: item for item in roles}
    dimensions = [item["field"] for item in roles if item["role"] == "dimension"]
    measures = [item["field"] for item in roles if item["role"] == "measure"]
    time_fields = [item["field"] for item in roles if item["role"] == "time"]
    identifiers = [item["field"] for item in roles if item["role"] == "identifier"]
    text_fields = [item["field"] for item in roles if item["role"] == "text"]

    st.markdown("### Your dataset, decoded")
    metric_cols = st.columns(4)
    metric_cols[0].metric("Dimensions", f"{len(dimensions):,}", help="Fields inferred as useful grouping categories.")
    metric_cols[1].metric("Measures", f"{len(measures):,}", help="Numeric fields available for quantitative comparison.")
    metric_cols[2].metric("Time fields", f"{len(time_fields):,}", help="Fields inferred as dates or time periods.")
    metric_cols[3].metric("Other fields", f"{len(identifiers) + len(text_fields):,}", help="Identifiers and high-cardinality text fields.")

    field_col, role_col = st.columns([1.55, 1])
    with field_col:
        st.markdown("#### Field intelligence")
        if roles:
            role_frame = pd.DataFrame(roles)[["field", "role", "dtype", "non_missing", "missing", "unique", "unique_ratio"]].copy()
            role_frame["role"] = role_frame["role"].str.replace("_", " ").str.title()
            role_frame["unique_ratio"] = role_frame["unique_ratio"].map(lambda value: f"{value:.1%}")
            st.dataframe(role_frame, use_container_width=True, hide_index=True)
            st.caption("Roles are inferred from data types, cardinality and conservative field-name clues. Review them before relying on automated interpretation.")
        else:
            st.info("No fields are available to classify.")
    with role_col:
        st.markdown("#### Dataset composition")
        if not role_counts.empty:
            role_chart = px.pie(
                names=role_counts.index,
                values=role_counts.values,
                hole=.66,
                title="Inferred field roles",
            )
            role_chart.update_traces(textposition="outside", textinfo="percent+label")
            role_chart.update_layout(showlegend=False)
            st.plotly_chart(render_chart(role_chart, height=330), use_container_width=True)
        else:
            st.info("Role composition will appear when fields are available.")

    st.markdown("### Evidence-backed signals")
    st.caption("Each signal includes the observed evidence and a practical next investigation. Confidence describes the rule-based signal, not certainty about its cause.")
    signals = build_universal_insights(df, roles)
    if signals:
        for offset in range(0, len(signals), 2):
            signal_cols = st.columns(2)
            for col, signal in zip(signal_cols, signals[offset:offset + 2]):
                with col:
                    with st.container(border=True):
                        st.markdown(f"**{signal['title']}**")
                        st.write(signal["evidence"])
                        st.caption(f"Suggested investigation: {signal['action']}")
                        st.caption(f"Signal confidence: {signal['confidence'].title()}")
    else:
        st.info("No high-priority generic signals were detected. This does not mean the dataset is error-free.")

    st.markdown("### Interactive segment comparison")
    st.caption("Compare group totals, averages and record counts. Use the view selector to change the story shown in the chart.")
    if dimensions and measures:
        control_a, control_b, control_c = st.columns([1.15, 1.15, 1])
        dimension = control_a.selectbox("Segment by", dimensions, key="universal_dimension")
        measure = control_b.selectbox("Measure", measures, key="universal_measure")
        comparison_view = control_c.selectbox(
            "Compare using",
            ["Total", "Average", "Records", "Share of total"],
            key="universal_comparison_view",
        )
        top_n = st.slider("Number of segments to display", min_value=3, max_value=30, value=12, step=1, key="universal_top_n")
        segment = build_segment_analysis(df, dimension, measure, top_n=top_n)
        if segment["available"]:
            segment_frame = pd.DataFrame(segment["segments"])
            st.caption(f"{segment['valid_records']:,} valid records included · overall {measure} total: {segment['total']:,.2f}")
            value_map = {
                "Total": ("total", "Total"),
                "Average": ("average", "Average"),
                "Records": ("records", "Records"),
                "Share of total": ("share_of_total", "Share of total"),
            }
            value_field, value_label = value_map[comparison_view]
            chart_frame = segment_frame.dropna(subset=[value_field]).copy()
            if not chart_frame.empty:
                chart_frame = chart_frame.sort_values(value_field, ascending=True, kind="stable")
                chart = px.bar(
                    chart_frame,
                    x=value_field,
                    y="segment",
                    orientation="h",
                    title=f"{value_label} {measure} by {dimension}" if comparison_view != "Records" else f"Record count by {dimension}",
                    text=value_field,
                )
                if comparison_view == "Share of total":
                    chart.update_xaxes(tickformat=".0%")
                    chart.update_traces(texttemplate="%{x:.1%}", hovertemplate="%{y}<br>Share: %{x:.1%}<extra></extra>")
                else:
                    chart.update_traces(texttemplate="%{x:,.3g}", hovertemplate="%{y}<br>Value: %{x:,.3g}<extra></extra>")
                st.plotly_chart(render_chart(chart, height=max(330, min(620, 42 * len(chart_frame) + 110))), use_container_width=True)
                display_frame = segment_frame.rename(columns={
                    "segment": "Segment",
                    "total": f"Total {measure}",
                    "average": f"Average {measure}",
                    "records": "Records",
                    "share_of_total": "Share of total",
                })
                display_frame["Share of total"] = display_frame["Share of total"].map(lambda value: f"{value:.1%}" if pd.notna(value) else "Not available")
                st.dataframe(display_frame, use_container_width=True, hide_index=True)
            else:
                st.info("No values are available for the selected comparison.")
            st.caption(segment["warning"])
        else:
            st.info(segment["reason"])
    else:
        st.info("Segment comparison needs at least one inferred dimension and one numeric measure.")

with explore:
    st.subheader("Explore the underlying data")
    st.caption("Search and page through your dataset without changing the source data used by the analytics tabs.")
    search_term = st.text_input("Search records", placeholder="Search across every column…", key="explore_search")
    if search_term.strip():
        search_mask = pd.Series(False, index=df.index)
        needle = search_term.strip()
        for field in df.columns:
            values = df[field].astype("string")
            search_mask |= values.str.contains(needle, case=False, regex=False, na=False)
        view_df = df.loc[search_mask]
    else:
        view_df = df
    row_choice = st.selectbox("Rows per page", [25, 50, 100, 250], index=1, key="explore_page_size")
    total_pages = max(1, (len(view_df) + row_choice - 1) // row_choice)
    page = st.selectbox("Page", options=list(range(1, total_pages + 1)), index=0, key="explore_page")
    start = (int(page) - 1) * row_choice
    page_df = view_df.iloc[start:start + row_choice]
    st.caption(f"Showing {start + 1 if len(view_df) else 0:,}–{min(start + row_choice, len(view_df)):,} of {len(view_df):,} matching rows · {len(df):,} total source rows")
    st.dataframe(page_df, use_container_width=True, hide_index=True)
    st.download_button("Download filtered results (CSV)", data=view_df.to_csv(index=False).encode("utf-8"), file_name="filtered_data.csv", mime="text/csv", disabled=view_df.empty)
    if report["dates"] and report["numeric"]:
        x=st.selectbox("Date field",report["dates"])
        measure_options=[field for field in report["numeric"] if field not in report["dates"]] or report["numeric"]
        y=st.selectbox("Measure",measure_options)
        if x != y:
            temp=pd.DataFrame({"_date":df[x].copy(),"_value":df[y].copy()})
            temp["_date"]=pd.to_datetime(temp["_date"],errors="coerce")
            temp["_value"]=pd.to_numeric(temp["_value"],errors="coerce")
            temp=temp.dropna().sort_values("_date")
            if not temp.empty: st.plotly_chart(render_chart(px.line(temp,x="_date",y="_value",markers=True,title=f"{y} over time")),use_container_width=True)
        else:
            st.info("Choose a date field and a different numeric measure to draw a trend chart.")
    if report["categories"] and report["numeric"]:
        x=st.selectbox("Segment field",report["categories"]); y=st.selectbox("Segment measure",report["numeric"],key="segment_measure")
        grouped=df.groupby(x,dropna=False)[y].sum().sort_values(ascending=False).head(20).reset_index()
        st.plotly_chart(render_chart(px.bar(grouped,x=x,y=y,color=y,title=f"{y} by {x}")),use_container_width=True)

with insights:
    st.subheader("Evidence-linked findings")
    st.caption("Facts are calculated from your file. Statistical flags and recommendations are investigation prompts, not causal conclusions.")
    for f in report["facts"]: st.markdown(f"- **Verified fact:** {f}")
    st.markdown("### Unusual values")
    if report["anomalies"]:
        for a in report["anomalies"]:
            with st.container(border=True):
                st.markdown(f"**{a['field']}** — {a['count']:,} values ({a['share']:.1%} of records) fall outside the 1.5×IQR range.")
                st.caption(f"Statistical fence: below {a['lower']:,.2f} or above {a['upper']:,.2f}. Sample source indexes: {', '.join(a['sample_rows'])}")
        st.markdown("#### Inspect flagged source records")
        anomaly_fields = [item["field"] for item in report["anomalies"]]
        selected_anomaly = st.selectbox("Choose a flagged measure", anomaly_fields, key="insight_anomaly_field")
        selected_detail = next(item for item in report["anomalies"] if item["field"] == selected_anomaly)
        values = pd.to_numeric(df[selected_anomaly], errors="coerce")
        flagged_mask = (values < selected_detail["lower"]) | (values > selected_detail["upper"])
        flagged_rows = df.loc[flagged_mask.fillna(False)].copy()
        flagged_rows.insert(0, "Source row index", flagged_rows.index.astype(str))
        st.caption(f"{len(flagged_rows):,} source records meet the statistical flag for {selected_anomaly}. Showing up to 100 records here; download the complete flagged set below.")
        st.dataframe(flagged_rows.head(100), use_container_width=True, hide_index=True)
        st.download_button("Download all flagged records (CSV)", data=flagged_rows.to_csv(index=False).encode("utf-8"), file_name=f"flagged_{selected_anomaly}.csv", mime="text/csv", disabled=flagged_rows.empty, key="download_flagged_records")
        st.caption("IQR flags identify unusual values, not errors or causes. Review source context before taking action.")
    else: st.info("No IQR outliers detected in numeric fields with enough variation and observations.")
    st.markdown("### Recommended investigations")
    st.caption("Open an investigation to inspect the supporting records or run a focused comparison. These tools surface context; they do not determine why a pattern occurred.")
    for suggestion_index, item in enumerate(report["suggestions"]):
        with st.expander(f"↗ {item['title']} · Inspect evidence", expanded=False):
            st.write(item["detail"])
            st.caption("Current evidence: " + item["evidence"])
            title = item["title"].lower()

            if "missing values" in title:
                missing_fields = [field for field in df.columns if df[field].isna().any()]
                if missing_fields:
                    field = st.selectbox("Field with missing values", missing_fields, key=f"rec_missing_field_{suggestion_index}")
                    affected = df.loc[df[field].isna()].copy()
                    affected.insert(0, "Source row index", affected.index.astype(str))
                    st.caption(f"{len(affected):,} records have a blank value in {field}.")
                    st.dataframe(affected.head(100), use_container_width=True, hide_index=True)
                    st.download_button("Download records with missing values", data=affected.to_csv(index=False).encode("utf-8"), file_name=f"missing_{field}.csv", mime="text/csv", key=f"rec_missing_download_{suggestion_index}", disabled=affected.empty)
                else:
                    st.info("No missing values remain in this dataset.")

            elif "duplicate records" in title:
                duplicate_rows = df.loc[df.duplicated(keep=False)].copy()
                duplicate_rows.insert(0, "Source row index", duplicate_rows.index.astype(str))
                st.caption(f"{len(duplicate_rows):,} rows belong to duplicate groups. Each row is shown once; original data is unchanged.")
                st.dataframe(duplicate_rows.head(100), use_container_width=True, hide_index=True)
                st.download_button("Download duplicate groups", data=duplicate_rows.to_csv(index=False).encode("utf-8"), file_name="duplicate_groups.csv", mime="text/csv", key=f"rec_duplicate_download_{suggestion_index}", disabled=duplicate_rows.empty)

            elif "unusual values" in title:
                anomaly_fields_for_rec = [entry["field"] for entry in report["anomalies"]]
                if anomaly_fields_for_rec:
                    field = st.selectbox("Flagged measure", anomaly_fields_for_rec, key=f"rec_anomaly_field_{suggestion_index}")
                    detail = next(entry for entry in report["anomalies"] if entry["field"] == field)
                    values = pd.to_numeric(df[field], errors="coerce")
                    flagged = df.loc[((values < detail["lower"]) | (values > detail["upper"])).fillna(False)].copy()
                    flagged.insert(0, "Source row index", flagged.index.astype(str))
                    st.caption(f"{len(flagged):,} records fall outside the 1.5×IQR fence for {field}.")
                    st.dataframe(flagged.head(100), use_container_width=True, hide_index=True)
                    st.download_button("Download flagged records", data=flagged.to_csv(index=False).encode("utf-8"), file_name=f"flagged_{field}.csv", mime="text/csv", key=f"rec_anomaly_download_{suggestion_index}", disabled=flagged.empty)
                    st.caption("An IQR flag is a prompt for review, not proof of an error or exceptional performance.")
                else:
                    st.info("No eligible numeric outlier flags are available.")

            elif "performance over time" in title:
                if report["dates"] and report["numeric"]:
                    left, right = st.columns(2)
                    date_field = left.selectbox("Date field", report["dates"], key=f"rec_time_date_{suggestion_index}")
                    measure_field = right.selectbox("Measure", report["numeric"], key=f"rec_time_measure_{suggestion_index}")
                    if date_field != measure_field:
                        trend = pd.DataFrame({"_date": pd.to_datetime(df[date_field], errors="coerce"),
                                              "_value": pd.to_numeric(df[measure_field], errors="coerce")}).dropna()
                        if not trend.empty:
                            trend["_period"] = trend["_date"].dt.to_period("M").dt.to_timestamp()
                            trend = trend.groupby("_period", as_index=False)["_value"].sum()
                            st.plotly_chart(render_chart(px.line(trend, x="_period", y="_value", markers=True, title=f"{measure_field} by month")), use_container_width=True)
                            st.dataframe(trend.rename(columns={"_period": "Month", "_value": f"Total {measure_field}"}), use_container_width=True, hide_index=True)
                            st.caption("Monthly totals are descriptive. Add known business events separately before interpreting changes.")
                        else:
                            st.info("No usable date-and-measure pairs were found for this comparison.")
                    else:
                        st.info("Choose different fields for the date and measure.")
                else:
                    st.info("A time comparison needs a recognised date field and a numeric measure.")

            elif "business segments" in title:
                if report["categories"] and report["numeric"]:
                    left, right = st.columns(2)
                    dimension = left.selectbox("Segment field", report["categories"], key=f"rec_segment_dimension_{suggestion_index}")
                    measure = right.selectbox("Measure", report["numeric"], key=f"rec_segment_measure_{suggestion_index}")
                    comparison = build_segment_analysis(df, dimension, measure)
                    if comparison["available"]:
                        st.dataframe(pd.DataFrame(comparison["segments"]), use_container_width=True, hide_index=True)
                        st.caption(comparison["warning"])
                    else:
                        st.info(comparison["reason"])
                else:
                    st.info("A segment comparison needs a categorical field and a numeric measure.")

            else:
                st.info("Document field definitions, units, time coverage, and source ownership before interpreting this dataset.")
    if report["correlation"]:
        c=report["correlation"]
        st.info(f"Strongest numeric correlation: {c['a']} vs {c['b']} (Pearson r = {c['r']:.2f}). Correlation does not prove causation.")

with forecast:
    st.subheader("Forecast lab")
    st.write("A transparent linear-trend baseline is evaluated against a naive last-value forecast before future estimates are shown.")
    if report["dates"] and report["numeric"]:
        dc=st.selectbox("Time field",report["dates"],key="fc_date")
        forecast_measures=[field for field in report["numeric"] if field != dc] or [field for field in report["numeric"] if field not in report["dates"]]
        if not forecast_measures:
            st.info("Forecasting needs a numeric measure that is different from the selected date field.")
        else:
            mc=st.selectbox("Measure to forecast",forecast_measures,key="fc_metric")
            periods=st.slider("Periods ahead",1,12,3)
            result=build_forecast(df,dc,mc,periods)
            if result["available"]:
                m1,m2,m3=st.columns(3)
                m1.metric("Holdout MAE",f"{result['mae']:,.2f}")
                m2.metric("Naive baseline MAE",f"{result['naive_mae']:,.2f}")
                m3.metric("Baseline comparison","Trend wins" if result["beats_naive"] else "Naive wins")
                fc=pd.DataFrame(result["future"])
                st.caption(f"{result['history_periods']} historical {result['frequency_label'].lower()} periods · {result['holdout_periods']} holdout periods tested · Forecast frequency: {result['frequency_label'].lower()}")
                st.dataframe(fc,use_container_width=True,hide_index=True)
                hist=pd.DataFrame({"_date":df[dc].copy(),"_value":df[mc].copy()})
                hist["_date"]=pd.to_datetime(hist["_date"],errors="coerce")
                hist["_value"]=pd.to_numeric(hist["_value"],errors="coerce")
                hist=hist.replace([float("inf"),float("-inf")],pd.NA).dropna().sort_values("_date")
                hist["_period"]=hist["_date"].dt.to_period("M").dt.to_timestamp() if result["frequency"]=="MS" else hist["_date"]
                history_plot=hist.groupby("_period",as_index=False)["_value"].sum() if result["frequency"]=="MS" else hist.rename(columns={"_date":"_period"})
                history_plot=history_plot.rename(columns={"_period":"Period","_value":"Actual"})
                future_plot=fc.rename(columns={"period":"Period","forecast":"Forecast"})
                future_plot["Period"]=pd.to_datetime(future_plot["Period"],errors="coerce")
                combined=history_plot.merge(future_plot,on="Period",how="outer").sort_values("Period")
                fig=px.line(combined,x="Period",y=["Actual","Forecast"],markers=True,title=f"{mc} · historical and forecast")
                st.plotly_chart(render_chart(fig),use_container_width=True)
                st.warning(result["warning"])
            else: st.info(result["reason"])
    else: st.info("Forecasting needs at least one recognised date field and one numeric measure.")

with calculations:
    st.subheader("AI calculation assistant")
    st.write("Calculate directly from your uploaded data. The calculation engine executes deterministic operations; it does not ask a language model to invent numeric answers.")
    numeric_fields = list(report["numeric"])
    if not numeric_fields:
        st.info("This dataset has no recognised numeric fields to calculate.")
    else:
        st.markdown("### 1 · Business metric")
        left, middle, right = st.columns([1.2, 1, 1])
        metric_field = left.selectbox("Numeric field", numeric_fields, key="calc_metric_field")
        operation = middle.selectbox("Calculation", list(AGGREGATIONS), key="calc_operation")
        group_options = ["No grouping"] + list(report["categories"])
        group_field = right.selectbox("Break down by", group_options, key="calc_group")
        if st.button("Calculate metric", type="primary", key="run_metric"):
            try:
                result = calculate_metric(df, metric_field, operation, None if group_field == "No grouping" else group_field)
                if isinstance(result, pd.DataFrame):
                    st.dataframe(result, use_container_width=True, hide_index=True)
                else:
                    st.metric(f"{operation} · {metric_field}", f"{result:,.4f}" if isinstance(result, (int, float)) else str(result))
            except Exception as exc:
                st.error(str(exc))

        st.divider()
        st.markdown("### 2 · Ratios and percentages")
        top, bottom, grouping = st.columns([1, 1, 1])
        numerator = top.selectbox("Numerator", numeric_fields, key="ratio_top")
        denominator = bottom.selectbox("Denominator", numeric_fields, index=min(1, len(numeric_fields)-1), key="ratio_bottom")
        ratio_group = grouping.selectbox("Group ratio by", group_options, key="ratio_group")
        multiplier = st.number_input("Scale result by", min_value=0.0001, value=100.0, step=1.0, help="Use 100 for percentages, 1 for a plain ratio.")
        if st.button("Calculate ratio", key="run_ratio"):
            try:
                ratio = calculate_ratio(df, numerator, denominator, multiplier, None if ratio_group == "No grouping" else ratio_group)
                if isinstance(ratio, pd.DataFrame):
                    st.dataframe(ratio, use_container_width=True, hide_index=True)
                else:
                    st.metric("Calculated ratio", f"{ratio:,.4f}" if ratio is not None else "Not available")
                    st.caption("Overall ratio is calculated from the sum of the numerator divided by the sum of the denominator. A zero or missing denominator is reported as unavailable.")
            except Exception as exc:
                st.error(str(exc))

        st.divider()
        st.markdown("### 3 · Custom formula")
        st.caption("Use +, -, *, /, ** and %. Put field names containing spaces inside backticks. Example: `Revenue` - `Total Cost`")
        formula = st.text_input("Formula", placeholder="`Revenue` - `Total Cost`", key="custom_formula")
        if st.button("Evaluate formula", key="run_formula", disabled=not formula.strip()):
            try:
                result, preview = formula_preview(df, formula)
                if isinstance(result, pd.Series):
                    st.success(f"Formula evaluated for {result.notna().sum():,} of {len(result):,} rows.")
                    st.dataframe(preview, use_container_width=True, hide_index=True)
                    export = result.rename("Calculated result").to_frame().to_csv(index=False).encode("utf-8")
                    st.download_button("Download calculated values (CSV)", data=export, file_name="calculated_values.csv", mime="text/csv")
                else:
                    st.metric("Formula result", f"{result:,.4f}")
            except Exception as exc:
                st.error(str(exc))
        st.caption("Safety: formulas use a restricted arithmetic grammar. Function calls and arbitrary Python are blocked. Missing or divide-by-zero results remain blank.")
with ask:
    st.subheader("Ask your data")
    st.write("Ask plain-language questions about the fields in this dataset. Answers are computed from the uploaded data; this is a deterministic first version, not a general-purpose AI chat model.")
    question=st.text_input("Your question",placeholder="What is the average revenue? Which region has the highest sales?")
    if st.button("Answer from my data",type="primary") and question.strip():
        st.markdown(answer_data_question(df,question,report["numeric"],report["categories"],report["dates"]))

with three_d:
    st.subheader("Advanced visualisation lab")
    if len(report["numeric"])>=3:
        cols=st.columns(3)
        x=cols[0].selectbox("X",report["numeric"],index=0); y=cols[1].selectbox("Y",report["numeric"],index=1); z=cols[2].selectbox("Z",report["numeric"],index=2)
        colour=st.selectbox("Colour by category",["None"]+report["categories"])
        max_points = 5000
        if len(df) > max_points:
            st.caption(f"Performance mode: showing a reproducible sample of {max_points:,} from {len(df):,} records. The source dataset is unchanged.")
            plot_df = df.sample(n=max_points, random_state=42)
        else:
            plot_df = df
        fig=px.scatter_3d(plot_df,x=x,y=y,z=z,color=None if colour=="None" else colour,opacity=.8)
        st.plotly_chart(render_chart(fig, height=650),use_container_width=True)
        st.caption(f"Rotate, zoom and hover to inspect records. Plotted {len(plot_df):,} records; a genuine 3D view requires three numeric dimensions.")
    else: st.info("A genuine 3D scatter plot needs at least three numeric fields. We won't invent dimensions when the data doesn't support them.")

with deck:
    st.subheader("Generate an editable decision presentation")
    title=st.text_input("Presentation title","Business Performance & Insights")
    style=st.selectbox("Deck style",["Corporate","Futuristic","Executive"])
    if st.button("Generate pitch deck",type="primary"):
        try:
            data=create_pitch_deck(report,summary,df,title,style)
            st.session_state["preview_pitch_deck"]=data
            st.success("Presentation generated. Review the slide preview before downloading.")
        except Exception as exc:
            st.error(f"Unable to generate the pitch deck: {exc}")
    if st.session_state.get("preview_pitch_deck"):
        deck_bytes=st.session_state["preview_pitch_deck"]
        try:
            presentation=Presentation(BytesIO(deck_bytes))
            st.markdown("#### Pitch deck preview")
            st.caption(f"{len(presentation.slides)} slides · Text and content preview")
            for slide_index,slide in enumerate(presentation.slides, start=1):
                slide_text=[shape.text.strip() for shape in slide.shapes if getattr(shape,"has_text_frame",False) and shape.text.strip()]
                with st.container(border=True):
                    st.markdown(f"**Slide {slide_index}**")
                    if slide_text:
                        for line in slide_text:
                            st.write(line)
                    else:
                        st.caption("Visual slide content")
            st.download_button("Download editable PowerPoint",data=deck_bytes,file_name="business_analytics_ai_insights.pptx",mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",key="download_pitch_deck")
        except Exception as exc:
            st.error(f"Unable to create the slide preview: {exc}")

with pdf_report:
    st.subheader("Generate a decision-ready PDF report")
    st.write("Create a shareable report from the selected dataset, including its executive readout, detected measures, verified facts, statistical review flags, and recommended investigations.")
    pdf_title = st.text_input("Report title", "Business Performance & Insights", key="pdf_report_title")
    pdf_style = st.selectbox("PDF report style", ["Corporate", "Futuristic", "Executive"], key="pdf_report_style")
    if st.button("Generate PDF report", type="primary", key="generate_pdf_report"):
        try:
            st.session_state["preview_pdf_report"] = create_pdf_report(report, summary, source_name, pdf_title, pdf_style)
            st.session_state["preview_pdf_report_title"] = pdf_title
            st.success("PDF report generated. Preview it below before downloading.")
        except Exception as exc:
            st.error(f"Unable to generate the PDF report: {exc}")
    if st.session_state.get("preview_pdf_report"):
        pdf_bytes = st.session_state["preview_pdf_report"]
        safe_title = re.sub(r"[^A-Za-z0-9_-]+", "_", st.session_state.get("preview_pdf_report_title", pdf_title).strip()).strip("_-") or "business_analytics_ai_report"
        st.markdown("#### PDF report preview")
        st.caption("Live content preview of the report. The downloaded PDF contains the same sections in a formatted document.")

        preview_metrics = [
            ("Records", int(report.get("rows", 0) or 0)),
            ("Fields", int(report.get("cols", 0) or 0)),
            ("Missing cells", int(report.get("missing", 0) or 0)),
            ("Duplicate rows", int(report.get("duplicates", 0) or 0)),
        ]
        metric_cols = st.columns(4)
        for metric_col, (label, value) in zip(metric_cols, preview_metrics):
            metric_col.metric(label, f"{value:,}")

        st.markdown(f"### {st.session_state.get('preview_pdf_report_title', pdf_title)}")
        st.caption(f"Source: {source_name} · Style: {pdf_style}")
        with st.container(border=True):
            st.markdown("**Executive readout**")
            st.write(summary if summary else "No executive summary is available for this dataset.")

        preview_kpis = report.get("kpis") or []
        if preview_kpis:
            st.markdown("**Detected business measures**")
            st.dataframe(pd.DataFrame(preview_kpis).head(10), use_container_width=True, hide_index=True)

        preview_stats = report.get("stats") or {}
        if preview_stats:
            st.markdown("**Measure totals at a glance**")
            stats_rows = []
            for field, values in preview_stats.items():
                if isinstance(values, dict):
                    stats_rows.append({"Measure": field, "Total": values.get("sum"), "Average": values.get("mean")})
            if stats_rows:
                st.dataframe(pd.DataFrame(stats_rows).head(10), use_container_width=True, hide_index=True)

        preview_facts = report.get("facts") or []
        with st.container(border=True):
            st.markdown("**Verified data facts**")
            if preview_facts:
                for fact in preview_facts[:12]:
                    st.markdown(f"- {fact}")
            else:
                st.caption("No additional verified facts were returned.")

        preview_anomalies = report.get("anomalies") or []
        st.markdown("**Statistical review flags**")
        if preview_anomalies:
            st.dataframe(pd.DataFrame(preview_anomalies).head(12), use_container_width=True, hide_index=True)
        else:
            st.info("No eligible IQR outlier flags were detected.")

        preview_suggestions = report.get("suggestions") or []
        st.markdown("**Recommended investigations**")
        if preview_suggestions:
            for item in preview_suggestions[:8]:
                with st.container(border=True):
                    st.markdown(f"**{item.get('title', 'Investigation')}**")
                    st.write(item.get("detail", ""))
                    if item.get("evidence"):
                        st.caption(f"Evidence: {item.get('evidence')}")
        else:
            st.caption("No additional investigation prompts were generated.")

        st.download_button(
            "Download PDF report",
            data=pdf_bytes,
            file_name=f"{safe_title[:80]}.pdf",
            mime="application/pdf",
            key="download_pdf_report",
        )



with excel_report:
    st.subheader("Build a customizable Excel analytics dashboard")
    st.write("Choose a business dimension, measure, aggregation and chart style. The exported Excel chart remains editable in Excel.")
    excel_title = st.text_input("Excel report title", "Business Performance & Insights", key="excel_report_title")
    excel_style = st.selectbox("Excel workbook style", ["Corporate", "Futuristic", "Executive"], key="excel_report_style")
    include_raw_data = st.checkbox("Include the original selected dataset as a Raw Data worksheet", value=True, key="excel_include_raw_data")
    dashboard_config = None
    if report["categories"]:
        st.markdown("#### Dashboard chart builder")
        d1, d2, d3, d4 = st.columns(4)
        dashboard_dimension = d1.selectbox("Group by", report["categories"], key="excel_dashboard_dimension")
        dashboard_measure_options = ["Record count"] + list(report["numeric"])
        dashboard_measure = d2.selectbox("Measure", dashboard_measure_options, key="excel_dashboard_measure")
        dashboard_aggregation = d3.selectbox("Aggregation", ["Sum", "Average", "Count"], key="excel_dashboard_aggregation")
        dashboard_chart_type = d4.selectbox("Chart style", ["Bar", "Line", "Pie"], key="excel_dashboard_chart")
        if dashboard_measure == "Record count":
            dashboard_aggregation = "Count"
            preview = df.groupby(dashboard_dimension, dropna=False).size().rename("Records").reset_index()
            preview_measure = "Records"
        else:
            preview = df[[dashboard_dimension, dashboard_measure]].copy()
            preview[dashboard_measure] = pd.to_numeric(preview[dashboard_measure], errors="coerce")
            grouped = preview.groupby(dashboard_dimension, dropna=False)[dashboard_measure].agg({"Sum": "sum", "Average": "mean", "Count": "count"}[dashboard_aggregation]).reset_index()
            preview = grouped
            preview_measure = dashboard_measure
        preview = preview.replace([float("inf"), float("-inf")], pd.NA).dropna().sort_values(preview_measure, ascending=False).head(20)
        if not preview.empty:
            chart_title = f"{dashboard_aggregation} by {dashboard_dimension}"
            if dashboard_chart_type == "Line":
                preview_chart = px.line(preview, x=dashboard_dimension, y=preview_measure, markers=True, title=chart_title)
            elif dashboard_chart_type == "Pie":
                preview_chart = px.pie(preview, names=dashboard_dimension, values=preview_measure, title=chart_title)
            else:
                preview_chart = px.bar(preview, x=dashboard_dimension, y=preview_measure, title=chart_title)
            st.plotly_chart(render_chart(preview_chart), use_container_width=True)
            dashboard_config = {"dimension": dashboard_dimension, "measure": None if dashboard_measure == "Record count" else dashboard_measure, "aggregation": dashboard_aggregation, "chart_type": dashboard_chart_type}
        else:
            st.info("No valid values are available for this dashboard selection.")
    else:
        st.info("A customizable dashboard needs at least one categorical or dimension field.")
    if st.button("Generate Excel analytics report", type="primary", key="generate_excel_report"):
        try:
            st.session_state["preview_excel_report"] = create_excel_report(report, summary, source_name, df, excel_title, excel_style, include_raw_data, dashboard_config)
            st.session_state["preview_excel_report_title"] = excel_title
            st.success("Excel analytics workbook generated. Review the worksheet preview below before downloading.")
        except Exception as exc:
            st.error(f"Unable to generate the Excel report: {exc}")
    if st.session_state.get("preview_excel_report"):
        excel_bytes = st.session_state["preview_excel_report"]
        safe_excel_title = re.sub(r"[^A-Za-z0-9_-]+", "_", st.session_state.get("preview_excel_report_title", excel_title).strip()).strip("_-") or "business_analytics_ai_report"
        try:
            preview_book = load_workbook(BytesIO(excel_bytes), data_only=True)
            st.markdown("#### Workbook preview")
            st.caption(f"{len(preview_book.sheetnames)} worksheets · Select a sheet to inspect its contents before downloading.")
            preview_sheet = st.selectbox("Preview worksheet", preview_book.sheetnames, key="excel_preview_sheet")
            preview_ws = preview_book[preview_sheet]

            if preview_sheet == "Executive Summary":
                st.markdown(f"### {preview_ws['A1'].value or excel_title}")
                st.caption(str(preview_ws["A2"].value or ""))
                st.caption(str(preview_ws["A3"].value or ""))
                if preview_ws["A6"].value:
                    with st.container(border=True):
                        st.markdown("**Executive readout**")
                        st.write(preview_ws["A6"].value)
                summary_metrics = []
                for col in range(1, 5):
                    label = preview_ws.cell(10, col).value
                    value = preview_ws.cell(11, col).value
                    if label is not None:
                        summary_metrics.append((str(label), value))
                if summary_metrics:
                    metric_cols = st.columns(len(summary_metrics))
                    for metric_col, (label, value) in zip(metric_cols, summary_metrics):
                        metric_col.metric(label, f"{value:,}" if isinstance(value, (int, float)) else str(value))
                guide_rows = []
                for row in range(15, min(preview_ws.max_row, 21) + 1):
                    sheet_name = preview_ws.cell(row, 1).value
                    description = preview_ws.cell(row, 2).value
                    if sheet_name:
                        guide_rows.append({"Worksheet": sheet_name, "Contents": description})
                if guide_rows:
                    st.markdown("**Workbook contents**")
                    st.dataframe(pd.DataFrame(guide_rows), use_container_width=True, hide_index=True)
                chart_data = []
                for row in range(2, min(preview_ws.max_row, 11) + 1):
                    label, value = preview_ws.cell(row, 8).value, preview_ws.cell(row, 9).value
                    if label is not None and value is not None:
                        chart_data.append({"Measure": label, "Total": value})
                if chart_data:
                    st.markdown("**Detected KPI totals**")
                    st.dataframe(pd.DataFrame(chart_data), use_container_width=True, hide_index=True)
            else:
                raw_rows = list(preview_ws.iter_rows(min_row=1, max_row=min(preview_ws.max_row, 26),
                                                     max_col=min(preview_ws.max_column, 18), values_only=True))
                cleaned_rows = []
                for row in raw_rows:
                    values = list(row)
                    if any(value is not None for value in values):
                        cleaned_rows.append(values)
                if cleaned_rows:
                    max_used_col = max((i for row in cleaned_rows for i, value in enumerate(row) if value is not None), default=0) + 1
                    cleaned_rows = [row[:max_used_col] for row in cleaned_rows]
                    headers = [str(value) if value is not None else f"Column {i+1}" for i, value in enumerate(cleaned_rows[0])]
                    body = cleaned_rows[1:]
                    if body:
                        preview_frame = pd.DataFrame(body, columns=headers)
                        st.dataframe(preview_frame, use_container_width=True, hide_index=True)
                    else:
                        st.dataframe(pd.DataFrame([headers]), use_container_width=True, hide_index=True)
                    st.caption(f"Showing up to 25 non-empty rows from '{preview_sheet}'. Full data, formulas and editable charts remain in the downloaded workbook.")
                else:
                    st.info("This worksheet has no populated cells to preview.")
            preview_book.close()
            st.download_button(
                "Download Excel analytics report",
                data=excel_bytes,
                file_name=f"{safe_excel_title[:80]}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="download_excel_report",
            )
        except Exception as exc:
            st.error(f"Unable to display the Excel workbook preview: {exc}")


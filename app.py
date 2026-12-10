import streamlit as st
import pandas as pd
import plotly.express as px
from analytics_engine import analyse_dataset, make_summary, build_forecast, answer_data_question
from deck_generator import create_pitch_deck
from adaptive_atmosphere import apply_adaptive_atmosphere

st.set_page_config(page_title="Business Analytics AI", page_icon="✦", layout="wide")
THEMES = {
 "Futuristic Dark": ("#090D1A","#F4F7FF","#8B7CFF","#37D6F5"),
 "Luxury Professional": ("#101113","#F4F1E9","#D7C28A","#9DB4C8"),
 "Modern Minimal": ("#F4F6FA","#172033","#5865D9","#16A6A0")
}
with st.sidebar:
    st.markdown("## ✦ Business Analytics AI")
    theme=st.selectbox("Visual identity",list(THEMES))
    upload=st.file_uploader("Upload Excel or CSV",type=["csv","xlsx","xls"])
    st.caption("Use synthetic or anonymised data. Avoid uploading confidential information to a public deployment.")
bg,fg,accent,accent2=THEMES[theme]
st.markdown(f"""<style>
.stApp{{background:radial-gradient(ellipse at 12% 8%,{accent}30 0%,transparent 34%),radial-gradient(ellipse at 88% 18%,{accent2}25 0%,transparent 32%),linear-gradient(145deg,{bg} 0%,{bg} 55%,{accent}12 100%);background-attachment:fixed;color:{fg}}}
.stApp:before{{content:"";position:fixed;inset:0;pointer-events:none;z-index:0;opacity:.22;background-image:linear-gradient({accent}18 1px,transparent 1px),linear-gradient(90deg,{accent}18 1px,transparent 1px);background-size:44px 44px;mask-image:linear-gradient(to bottom,black,transparent 88%)}}
.block-container{{position:relative;z-index:1;padding-top:2rem;max-width:1440px}}
.hero{{position:relative;overflow:hidden;padding:clamp(28px,5vw,64px);border:1px solid {accent}88;border-radius:28px;background:linear-gradient(115deg,{bg}F2 0%,{accent}26 52%,{accent2}22 100%);box-shadow:0 22px 70px {accent}20;margin-bottom:22px}}
.hero:after{{content:"✦";position:absolute;right:7%;top:8%;font-size:clamp(100px,18vw,230px);line-height:1;color:{accent};opacity:.16;transform:rotate(14deg);text-shadow:0 0 50px {accent}}}
.hero small{{letter-spacing:.18em;font-weight:700;color:{accent}}}
.hero h1,.hero p{{color:{fg};position:relative;z-index:1}}
.hero h1{{font-size:clamp(2rem,5vw,4.2rem);line-height:1.05;max-width:850px;margin:.6rem 0}}
.hero p{{font-size:1.1rem;max-width:680px;opacity:.86}}
.welcome-card{{height:100%;padding:22px;border:1px solid {accent}55;border-radius:20px;background:linear-gradient(145deg,{accent}18,{bg}CC);box-shadow:0 12px 34px {accent}12}}
.welcome-kicker{{font-size:.75rem;letter-spacing:.12em;color:{accent};font-weight:750}}
.welcome-title{{font-size:1.35rem;font-weight:750;color:{fg};margin:.45rem 0}}
.welcome-copy{{color:{fg};opacity:.78;font-size:.94rem;line-height:1.5}}
div[data-testid="stMetric"]{{background:linear-gradient(145deg,{accent}20,{bg}CC);border:1px solid {accent}66;padding:14px;border-radius:15px;box-shadow:0 8px 28px {accent}12}}
div[data-testid="stTabs"] button{{font-weight:650}}
.stButton>button{{border-radius:12px;border:1px solid {accent}99;min-height:2.8rem}}
</style>""",unsafe_allow_html=True)

if upload is None and not st.session_state.get("workspace_entered", False) and not st.session_state.get("demo", False):
    st.markdown(f'<section class="hero"><small>✦ BUSINESS ANALYTICS AI · INTELLIGENCE, REIMAGINED</small><h1>See the story behind your data.</h1><p>Turn spreadsheets into clear business facts, interactive visualisations, practical recommendations and presentation-ready stories.</p><div style="margin-top:24px;color:{accent};font-weight:700">UPLOAD · UNDERSTAND · VISUALISE · DECIDE</div></section>',unsafe_allow_html=True)
    c1,c2,c3=st.columns(3)
    with c1: st.markdown('<div class="welcome-card"><div class="welcome-kicker">01 · DISCOVER</div><div class="welcome-title">Automatic analysis</div><div class="welcome-copy">Profile your data, calculate key measures and surface patterns without building charts manually.</div></div>',unsafe_allow_html=True)
    with c2: st.markdown('<div class="welcome-card"><div class="welcome-kicker">02 · UNDERSTAND</div><div class="welcome-title">Evidence-led insights</div><div class="welcome-copy">Separate verified facts from statistical flags, explanations and suggested next steps.</div></div>',unsafe_allow_html=True)
    with c3: st.markdown('<div class="welcome-card"><div class="welcome-kicker">03 · PRESENT</div><div class="welcome-title">Decision-ready stories</div><div class="welcome-copy">Explore interactive dashboards and generate an editable PowerPoint pitch deck.</div></div>',unsafe_allow_html=True)
    st.markdown("<div style='height:12px'></div>",unsafe_allow_html=True)
    left,right=st.columns([1,2])
    with left:
        if st.button("✦ Launch the live demo",type="primary",use_container_width=True):
            st.session_state.workspace_entered=True
            st.session_state.demo=True
            st.rerun()
    with right:
        st.caption("Your workspace opens with the synthetic retail demo, or upload your own Excel/CSV file from the sidebar.")
    st.stop()

st.markdown(f'<div class="hero"><small>DECISION INTELLIGENCE WORKSPACE · {theme.upper()}</small><h1>From raw data to business decisions.</h1><p>Discover the signal. Validate the evidence. Decide what to do next.</p></div>',unsafe_allow_html=True)

if upload is None:
    if st.button("Explore the synthetic retail demo",type="primary"): st.session_state.demo=True
    if not st.session_state.get("demo"):
        st.info("Upload a CSV or Excel file, or open the included synthetic retail demo.")
        st.stop()
    df=pd.read_csv("sample_data/retail_sales_sample.csv"); source_name="Synthetic retail demo"
else:
    try:
        df=pd.read_excel(upload) if upload.name.lower().endswith(("xlsx","xls")) else pd.read_csv(upload)
        source_name=upload.name
    except Exception as e:
        st.error(f"Unable to read file: {e}"); st.stop()
# Make duplicate spreadsheet/CSV headers unique so pandas always returns a Series per field.
def _unique_headers(columns):
    seen = {}
    names = []
    for raw in columns:
        name = str(raw).strip() or "Unnamed"
        count = seen.get(name, 0)
        seen[name] = count + 1
        names.append(name if count == 0 else f"{name}_{count + 1}")
    return names

df.columns = _unique_headers(df.columns)

if df.empty:
    st.error("This dataset contains no rows."); st.stop()
apply_adaptive_atmosphere(df)
report=analyse_dataset(df,source_name); summary=make_summary(report)
st.caption(f"Source: {source_name} · {len(df):,} rows · {len(df.columns):,} columns")
overview,explore,insights,forecast,ask,three_d,deck=st.tabs(["Executive overview","Explore data","Insights & actions","Forecast lab","Ask your data","3D lab","Pitch deck"])

with overview:
    st.subheader("Business snapshot")
    a,b,c,d=st.columns(4)
    a.metric("Records",f"{report['rows']:,}"); b.metric("Fields",f"{report['cols']:,}")
    c.metric("Missing cells",f"{report['missing']:,}"); d.metric("Duplicate rows",f"{report['duplicates']:,}")
    st.markdown("### Executive readout"); st.write(summary)
    left,right=st.columns([1.2,1])
    with left:
        st.markdown("### Verified facts")
        for fact in report["facts"]: st.markdown(f"- {fact}")
    with right:
        quality=pd.DataFrame({"Check":["Complete cells","Missing cells","Duplicate rows"],"Count":[report["total_cells"]-report["missing"],report["missing"],report["duplicates"]]})
        st.plotly_chart(px.bar(quality,x="Check",y="Count",title="Data quality profile"),use_container_width=True)
    if report["kpis"]:
        st.markdown("### Detected business measures")
        cols=st.columns(min(3,len(report["kpis"])))
        for i,k in enumerate(report["kpis"][:3]):
            cols[i].metric(k["field"],f"{k['total']:,.2f}",help=f"Detected as {k['type']}; calculated as a sum.")

with explore:
    st.subheader("Explore the underlying data")
    st.dataframe(df.head(500),use_container_width=True,hide_index=True)
    if report["dates"] and report["numeric"]:
        x=st.selectbox("Date field",report["dates"])
        measure_options=[field for field in report["numeric"] if field not in report["dates"]] or report["numeric"]
        y=st.selectbox("Measure",measure_options)
        if x != y:
            temp=pd.DataFrame({"_date":df[x].copy(),"_value":df[y].copy()})
            temp["_date"]=pd.to_datetime(temp["_date"],errors="coerce")
            temp["_value"]=pd.to_numeric(temp["_value"],errors="coerce")
            temp=temp.dropna().sort_values("_date")
            if not temp.empty: st.plotly_chart(px.line(temp,x="_date",y="_value",markers=True,title=f"{y} over time"),use_container_width=True)
        else:
            st.info("Choose a date field and a different numeric measure to draw a trend chart.")
    if report["categories"] and report["numeric"]:
        x=st.selectbox("Segment field",report["categories"]); y=st.selectbox("Segment measure",report["numeric"],key="segment_measure")
        grouped=df.groupby(x,dropna=False)[y].sum().sort_values(ascending=False).head(20).reset_index()
        st.plotly_chart(px.bar(grouped,x=x,y=y,color=y,title=f"{y} by {x}"),use_container_width=True)

with insights:
    st.subheader("Evidence-linked findings")
    st.caption("Facts are calculated from your file. Statistical flags and recommendations are investigation prompts, not causal conclusions.")
    for f in report["facts"]: st.markdown(f"- **Verified fact:** {f}")
    st.markdown("### Unusual values")
    if report["anomalies"]:
        for a in report["anomalies"]:
            with st.container(border=True):
                st.markdown(f"**{a['field']}** — {a['count']} values ({a['share']:.1%} of records) fall outside the 1.5×IQR range.")
                st.caption(f"Statistical fence: below {a['lower']:,.2f} or above {a['upper']:,.2f}. Sample row indexes: {', '.join(a['sample_rows'])}")
    else: st.info("No IQR outliers detected in numeric fields with enough variation and observations.")
    st.markdown("### Recommended investigations")
    for item in report["suggestions"]:
        with st.container(border=True):
            st.markdown(f"**↗ {item['title']}**"); st.write(item["detail"]); st.caption("Evidence: "+item["evidence"])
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
            st.stop()
        mc=st.selectbox("Measure to forecast",forecast_measures,key="fc_metric")
        periods=st.slider("Periods ahead",1,12,3)
        result=build_forecast(df,dc,mc,periods)
        if result["available"]:
            m1,m2,m3=st.columns(3)
            m1.metric("Holdout MAE",f"{result['mae']:,.2f}")
            m2.metric("Naive baseline MAE",f"{result['naive_mae']:,.2f}")
            m3.metric("Baseline comparison","Trend wins" if result["beats_naive"] else "Naive wins")
            fc=pd.DataFrame(result["future"])
            st.dataframe(fc,use_container_width=True,hide_index=True)
            hist=pd.DataFrame({"_date":df[dc].copy(),"_value":df[mc].copy()})
            hist["_date"]=pd.to_datetime(hist["_date"],errors="coerce")
            hist["_value"]=pd.to_numeric(hist["_value"],errors="coerce")
            hist=hist.dropna().sort_values("_date")
            st.plotly_chart(px.scatter(hist,x="_date",y="_value",title="Historical observations"),use_container_width=True)
            st.warning(result["warning"])
        else: st.info(result["reason"])
    else: st.info("Forecasting needs at least one recognised date field and one numeric measure.")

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
        fig=px.scatter_3d(df,x=x,y=y,z=z,color=None if colour=="None" else colour,opacity=.8)
        fig.update_layout(height=650); st.plotly_chart(fig,use_container_width=True)
        st.caption("Rotate, zoom and hover to inspect records. A 3D view appears only when three real numeric dimensions exist.")
    else: st.info("A genuine 3D scatter plot needs at least three numeric fields. We won't invent dimensions when the data doesn't support them.")

with deck:
    st.subheader("Generate an editable decision presentation")
    title=st.text_input("Presentation title","Business Performance & Insights")
    style=st.selectbox("Deck style",["Corporate","Futuristic","Executive"])
    if st.button("Generate pitch deck",type="primary"):
        data=create_pitch_deck(report,summary,df,title,style)
        st.download_button("Download editable PowerPoint",data=data,file_name="business_analytics_ai_insights.pptx",mime="application/vnd.openxmlformats-officedocument.presentationml.presentation")
        st.success("Presentation generated. Validate assumptions and business context before presenting.")
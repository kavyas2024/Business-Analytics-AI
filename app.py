import streamlit as st
import pandas as pd
import plotly.express as px
from analytics_engine import analyse_dataset, make_summary, build_forecast, answer_data_question
from deck_generator import create_pitch_deck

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
.stApp{{background:{bg};color:{fg}}}
.hero{{padding:28px;border:1px solid {accent};border-radius:22px;background:linear-gradient(120deg,{bg},{accent}22);margin-bottom:18px}}
.hero h1,.hero p{{color:{fg}}}
div[data-testid="stMetric"]{{background:{accent}12;border:1px solid {accent}66;padding:14px;border-radius:15px}}
div[data-testid="stTabs"] button{{font-weight:650}}
</style>""",unsafe_allow_html=True)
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
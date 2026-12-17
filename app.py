import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from datetime import datetime
from io import BytesIO

st.set_page_config(page_title="WAMRA OPX | Intelligence", page_icon="◈", layout="wide", initial_sidebar_state="expanded")

# ---------- Brand styling ----------
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700;800&family=Manrope:wght@500;600;700;800&display=swap');
html, body, [class*="css"] {font-family:'DM Sans',sans-serif;}
.stApp {background:linear-gradient(135deg,#f5f7fb 0%,#eef2f8 100%);}
[data-testid="stSidebar"] {background:linear-gradient(180deg,#10151f 0%,#1d2635 100%);}
[data-testid="stSidebar"] * {color:#f5f7fb !important;}
[data-testid="stSidebar"] .stRadio label {padding:7px 10px;border-radius:9px;}
.hero {background:linear-gradient(115deg,#111827 0%,#202b3c 58%,#9a762e 100%);padding:28px 32px;border-radius:20px;color:white;margin-bottom:20px;box-shadow:0 12px 30px rgba(15,23,42,.15);}
.hero h1 {font-family:Manrope,sans-serif;font-size:32px;font-weight:800;margin:0;color:#fff;}
.hero p {color:#e8edf5;margin:7px 0 0 0;font-size:14px;}
.goldline {height:4px;width:76px;background:#d5ad55;border-radius:10px;margin:15px 0 0;}
.kpi {background:white;border:1px solid #e5eaf1;border-radius:16px;padding:17px 18px;box-shadow:0 5px 18px rgba(30,41,59,.05);min-height:105px;}
.kpi .label {font-size:12px;color:#64748b;font-weight:700;text-transform:uppercase;letter-spacing:.06em;}
.kpi .value {font-family:Manrope,sans-serif;font-size:26px;color:#172033;font-weight:800;margin-top:5px;}
.kpi .hint {font-size:11px;color:#94a3b8;margin-top:2px;}
.section {font-family:Manrope,sans-serif;font-size:20px;font-weight:800;color:#172033;margin:16px 0 8px;}
.smallnote {color:#64748b;font-size:12px;}
div[data-testid="stMetric"] {background:white;padding:14px 16px;border:1px solid #e5eaf1;border-radius:14px;box-shadow:0 4px 15px rgba(30,41,59,.04);}
.stButton>button, .stDownloadButton>button {border-radius:10px;border:0;background:#b28a3d;color:white;font-weight:700;}
.stButton>button:hover,.stDownloadButton>button:hover {background:#8d6b2d;color:white;}
div[data-testid="stDataFrame"] {border-radius:12px;overflow:hidden;}
</style>
""", unsafe_allow_html=True)

SECTORS = {
"Mining & Minerals": ["ore","tonnes","grade","recovery","carat","equipment","downtime","haul","drill","blast","safety","cost"],
"Manufacturing & Industrial": ["production","output","units","defect","scrap","waste","downtime","yield","cycle","machine","quality"],
"Retail & Wholesale": ["sales","revenue","units_sold","quantity","stock","inventory","margin","returns","orders","basket"],
"Financial Services & Insurance": ["loans","deposits","revenue","claims","premium","default","arrears","transactions","customers","cost"],
"Banking & Microfinance": ["loans","deposits","transactions","default","arrears","customers","revenue","turnaround","service"],
"Agriculture & Agribusiness": ["yield","hectares","harvest","livestock","feed","water","fertilizer","production","loss"],
"Energy & Utilities": ["generation","consumption","outage","loss","reliability","availability","water","electricity","billing"],
"Construction & Engineering": ["projects","budget","actual_cost","schedule","completion","variation","defect","safety","labour"],
"Transport & Logistics": ["deliveries","distance","fuel","fleet","utilisation","on_time","lead_time","loads","maintenance"],
"Healthcare & Pharmaceuticals": ["patients","waiting","beds","occupancy","readmission","medication","stockout","procedures"],
"Education & Training": ["enrolment","attendance","completion","pass_rate","retention","learners","courses","training"],
"Hospitality & Tourism": ["occupancy","rooms","bookings","revenue","guests","cancellations","average_rate","satisfaction"],
"Public Sector & NGOs": ["cases","beneficiaries","budget","expenditure","service_time","projects","outputs","outcomes"],
"ICT & Telecommunications": ["uptime","incidents","tickets","resolution","subscribers","churn","bandwidth","availability"],
"Professional & Business Services": ["clients","projects","billable","utilisation","hours","revenue","turnaround","satisfaction"],
"Other / Cross-sector": ["revenue","cost","volume","quality","time","customer","output","waste"]
}
ALIASES = {
"Date":["date","period","month","day","timestamp","week"],
"Revenue":["revenue","sales","turnover","income","premium","fees"],
"Cost":["cost","expense","expenditure","spend","budget_actual"],
"Quantity / Output":["quantity","units","output","volume","tonnes","production","orders","deliveries"],
"Defects / Losses":["defect","scrap","waste","loss","reject","claim"],
"Time / Duration":["time","duration","lead_time","waiting","turnaround","cycle"],
"Customer / Case":["customer","client","patient","beneficiary","case","account"],
"Category":["category","sector","department","product","service","branch","site","location","process"],
"Status":["status","result","outcome","state"]
}
def match_col(columns, words):
    for c in columns:
        cl = str(c).lower().replace(" ","_")
        if any(w in cl for w in words): return c
    return None
def fmt(v):
    try:
        if pd.isna(v): return "—"
        if abs(float(v)) >= 1_000_000: return f"{float(v)/1_000_000:,.2f}M"
        if abs(float(v)) >= 10_000: return f"{float(v):,.0f}"
        return f"{float(v):,.2f}"
    except Exception: return str(v)
def read_file(file):
    name=file.name.lower()
    if name.endswith((".xlsx",".xls")): return pd.read_excel(file)
    if name.endswith(".json"): return pd.read_json(file)
    return pd.read_csv(file)
def safe_csv(df): return df.to_csv(index=False).encode("utf-8-sig")

# ---------- Sidebar ----------
with st.sidebar:
    st.markdown("## ◈ WAMRA OPX")
    st.caption("OPERATIONAL PERFORMANCE & INTELLIGENCE")
    st.markdown("---")
    page = st.radio("WORKSPACE", ["Executive Overview","Sector Analytics","Explore Your Data","Operational Improvement","Data Quality","Reports & Exports","About WAMRA OPX"])
    st.markdown("---")
    st.caption("Empowering Organisations to Evolve")
    st.caption("Strategy  •  Operational Excellence  •  Mining & Metallurgy")

# ---------- Header ----------
st.markdown("""
<div class="hero">
  <div style="font-size:12px;letter-spacing:.18em;font-weight:800;color:#e3c477;">WAMRA  /  OPERATIONAL EXCELLENCE</div>
  <h1>OPX Intelligence Platform</h1>
  <p>One analytics workspace. Multiple sectors. Better operational decisions.</p>
  <div class="goldline"></div>
</div>""", unsafe_allow_html=True)

with st.container():
    a,b,c = st.columns([1.5,1,1])
    with a:
        sector = st.selectbox("Select your industry / sector", list(SECTORS.keys()), index=0)
    with b:
        organisation = st.text_input("Organisation", placeholder="Enter organisation name")
    with c:
        reporting_period = st.text_input("Reporting period", placeholder="e.g. Dec 2026")
uploaded = st.file_uploader("Upload operational data (CSV or Excel)", type=["csv","xlsx","xls","json"], help="Upload a transaction, production, service, finance, HR, quality, maintenance or other operational dataset.")
if uploaded:
    try:
        df = read_file(uploaded)
        st.session_state["wamra_df"] = df
        st.session_state["wamra_filename"] = uploaded.name
    except Exception as e:
        st.error(f"Could not read the uploaded file: {e}")
        st.stop()
elif "wamra_df" not in st.session_state:
    st.info("Start by uploading your organisation's data. A sample dataset is available below to explore the interface.")
    sample = pd.DataFrame({
        "Date":pd.date_range("2026-01-01",periods=12,freq="MS"),
        "Department":["Operations","Sales","Operations","Finance"]*3,
        "Revenue":[120000,135000,128000,142000,150000,147000,161000,158000,170000,176000,181000,190000],
        "Cost":[84000,90000,88000,94000,97000,96000,101000,103000,108000,110000,112000,115000],
        "Output":[950,1010,990,1050,1110,1090,1160,1140,1210,1240,1280,1320],
        "Defects":[38,35,42,31,30,34,28,29,26,25,24,22],
        "Customer_Satisfaction":[78,80,79,81,82,81,83,84,84,85,86,87]
    })
    if st.button("Load sample data to explore"):
        st.session_state["wamra_df"] = sample
        st.session_state["wamra_filename"] = "WAMRA_sample_data.csv"
if "wamra_df" not in st.session_state:
    st.markdown("### What OPX can analyse")
    cols=st.columns(4)
    for col,(t,d) in zip(cols,[("Operations","Output, productivity, downtime"),("Finance","Revenue, cost, margins"),("Quality","Defects, waste, compliance"),("Customers","Service, satisfaction, demand")]):
        with col: st.markdown(f"<div class='kpi'><div class='label'>{t}</div><div class='hint'>{d}</div></div>",unsafe_allow_html=True)
    st.stop()

df = st.session_state["wamra_df"].copy()
df.columns=[str(c).strip() for c in df.columns]
numeric=df.select_dtypes(include=np.number)
date_col=match_col(df.columns,["date","period","month","timestamp","week"])
rev_col=match_col(df.columns,["revenue","sales","turnover","income","fees","premium"])
cost_col=match_col(df.columns,["cost","expense","expenditure","spend"])
output_col=match_col(df.columns,["output","production","quantity","units","tonnes","orders","deliveries"])
loss_col=match_col(df.columns,["defect","scrap","waste","reject","loss"])
category_col=match_col(df.columns,["department","category","sector","branch","site","location","product","service"])
missing_pct=(df.isna().sum().sum()/max(1,df.size))*100
duplicates=int(df.duplicated().sum())
margin=None
if rev_col and cost_col:
    margin=pd.to_numeric(df[rev_col],errors="coerce").sum()-pd.to_numeric(df[cost_col],errors="coerce").sum()

def metric_card(col, label, value, hint=""):
    col.markdown(f"<div class='kpi'><div class='label'>{label}</div><div class='value'>{value}</div><div class='hint'>{hint}</div></div>",unsafe_allow_html=True)

if page=="Executive Overview":
    st.markdown("<div class='section'>Executive snapshot</div>",unsafe_allow_html=True)
    st.caption(f"{organisation or 'Organisation not specified'}  •  {sector}  •  {reporting_period or 'Reporting period not specified'}  •  {len(df):,} records")
    k=st.columns(4)
    metric_card(k[0],"Records",f"{len(df):,}","Rows in the uploaded dataset")
    metric_card(k[1],"Data fields",f"{len(df.columns):,}","Columns available for analysis")
    metric_card(k[2],"Missing data",f"{missing_pct:.1f}%","Completeness screening")
    metric_card(k[3],"Duplicate rows",f"{duplicates:,}","Exact duplicate records")
    if margin is not None:
        st.markdown("<div class='section'>Financial performance indicators</div>",unsafe_allow_html=True)
        x=st.columns(3)
        metric_card(x[0],"Total revenue",fmt(pd.to_numeric(df[rev_col],errors="coerce").sum()))
        metric_card(x[1],"Total cost",fmt(pd.to_numeric(df[cost_col],errors="coerce").sum()))
        metric_card(x[2],"Revenue less cost",fmt(margin),"Simple difference; not necessarily accounting profit")
    l,r=st.columns([1.2,1])
    with l:
        st.markdown("<div class='section'>Dataset preview</div>",unsafe_allow_html=True)
        st.dataframe(df.head(12),use_container_width=True,hide_index=True)
    with r:
        st.markdown("<div class='section'>Data composition</div>",unsafe_allow_html=True)
        types=df.dtypes.astype(str).value_counts().rename_axis("Type").reset_index(name="Fields")
        st.plotly_chart(px.pie(types,names="Type",values="Fields",hole=.58,title="Field types"),use_container_width=True)
    if date_col and not numeric.empty:
        st.markdown("<div class='section'>Performance over time</div>",unsafe_allow_html=True)
        metric=st.selectbox("Choose a measure",list(numeric.columns))
        temp=df[[date_col,metric]].copy()
        temp[date_col]=pd.to_datetime(temp[date_col],errors="coerce")
        temp[metric]=pd.to_numeric(temp[metric],errors="coerce")
        temp=temp.dropna().sort_values(date_col)
        if not temp.empty:
            agg=temp.groupby(date_col,as_index=False)[metric].sum()
            st.plotly_chart(px.line(agg,x=date_col,y=metric,markers=True,title=f"{metric} trend"),use_container_width=True)

elif page=="Sector Analytics":
    st.markdown("<div class='section'>Sector-specific performance view</div>",unsafe_allow_html=True)
    st.write(f"Selected sector: **{sector}**. OPX uses the same flexible data engine across sectors and highlights fields relevant to this industry.")
    words=SECTORS[sector]
    relevant=[c for c in df.columns if any(w in str(c).lower().replace(" ","_") for w in words)]
    st.markdown("**Potential sector-relevant fields detected**")
    if relevant: st.write(", ".join(map(str,relevant)))
    else: st.warning("No obvious sector-specific column names were detected. Rename columns clearly or use Explore Your Data to select fields manually.")
    st.markdown("<div class='section'>Suggested measures for this sector</div>",unsafe_allow_html=True)
    suggestions={
    "Mining & Minerals":"Ore throughput • Head grade • Recovery • Equipment availability • Cost per tonne • Safety incidents",
    "Manufacturing & Industrial":"Production volume • First-pass yield • Scrap rate • OEE • Downtime • Unit cost",
    "Retail & Wholesale":"Sales • Gross margin • Stock turnover • Stockout rate • Basket size • Returns",
    "Financial Services & Insurance":"Revenue • Cost-to-income • Claims ratio • Loan arrears • Default rate • Customer retention",
    "Banking & Microfinance":"Deposit growth • Loan book • Non-performing loans • Turnaround time • Digital transaction share",
    "Agriculture & Agribusiness":"Yield per hectare • Input cost • Harvest loss • Water productivity • Livestock productivity",
    "Energy & Utilities":"Generation • Technical losses • Outage duration • Availability • Collection efficiency • Cost per unit",
    "Construction & Engineering":"Schedule variance • Cost variance • Project completion • Rework • Safety • Change orders",
    "Transport & Logistics":"On-time delivery • Fuel per km • Fleet utilisation • Cost per delivery • Vehicle downtime",
    "Healthcare & Pharmaceuticals":"Waiting time • Bed occupancy • Readmissions • Medicine availability • Cost per patient",
    "Education & Training":"Attendance • Completion • Pass rate • Learner retention • Cost per learner • Training effectiveness",
    "Hospitality & Tourism":"Occupancy • Average daily rate • Revenue per available room • Guest satisfaction • Cancellation rate",
    "Public Sector & NGOs":"Budget execution • Service turnaround • Beneficiary reach • Project delivery • Outcome achievement",
    "ICT & Telecommunications":"Network availability • Mean time to repair • Ticket resolution • Churn • Revenue per user",
    "Professional & Business Services":"Billable utilisation • Project margin • Client retention • Delivery timeliness • Rework",
    "Other / Cross-sector":"Revenue • Cost • Productivity • Quality • Timeliness • Customer outcomes"}
    st.info(suggestions[sector])
    if relevant:
        sub=df[relevant].copy()
        st.dataframe(sub.describe(include="all").T,use_container_width=True)
    st.caption("KPI definitions and targets should be agreed with each organisation; sector benchmarks are not assumed.")

elif page=="Explore Your Data":
    st.markdown("<div class='section'>Explore, filter and visualise</div>",unsafe_allow_html=True)
    st.dataframe(df,use_container_width=True,hide_index=True)
    if not numeric.empty:
        c1,c2=st.columns(2)
        with c1: xvar=st.selectbox("Horizontal grouping / category",list(df.columns),index=list(df.columns).index(category_col) if category_col else 0)
        with c2: yvar=st.selectbox("Numeric measure",list(numeric.columns))
        chart_type=st.selectbox("Chart type",["Bar","Line","Histogram","Box"])
        try:
            if chart_type=="Bar":
                g=df.groupby(xvar,dropna=False)[yvar].sum().reset_index().head(40)
                fig=px.bar(g,x=xvar,y=yvar,color=yvar,title=f"{yvar} by {xvar}")
            elif chart_type=="Line":
                if xvar==date_col:
                    t=df.copy();t[xvar]=pd.to_datetime(t[xvar],errors="coerce");g=t.groupby(xvar,as_index=False)[yvar].sum()
                else:g=df.groupby(xvar,as_index=False)[yvar].sum().head(100)
                fig=px.line(g,x=xvar,y=yvar,markers=True,title=f"{yvar} trend")
            elif chart_type=="Histogram": fig=px.histogram(df,x=yvar,title=f"Distribution of {yvar}")
            else: fig=px.box(df,x=xvar,y=yvar,title=f"{yvar} spread by {xvar}")
            st.plotly_chart(fig,use_container_width=True)
        except Exception as e: st.warning(f"Could not build that chart: {e}")
        st.markdown("**Numeric summary**")
        st.dataframe(numeric.describe().T,use_container_width=True)

elif page=="Operational Improvement":
    st.markdown("<div class='section'>Operational improvement workspace</div>",unsafe_allow_html=True)
    st.write("Use this workspace to screen performance issues and structure improvement work. Statistical flags are prompts for investigation, not proof of root cause.")
    if loss_col:
        vals=pd.to_numeric(df[loss_col],errors="coerce").dropna()
        if len(vals):
            st.metric(f"Total {loss_col}",fmt(vals.sum()))
            st.metric(f"Average {loss_col}",fmt(vals.mean()))
            pareto=df.groupby(category_col)[loss_col].sum().sort_values(ascending=False).reset_index() if category_col else None
            if pareto is not None:
                pareto[loss_col]=pd.to_numeric(pareto[loss_col],errors="coerce")
                st.plotly_chart(px.bar(pareto,x=category_col,y=loss_col,title=f"{loss_col} by {category_col}",color=loss_col),use_container_width=True)
    if output_col and loss_col:
        out=pd.to_numeric(df[output_col],errors="coerce").sum()
        loss=pd.to_numeric(df[loss_col],errors="coerce").sum()
        if out+loss>0: st.metric("Indicative good-output ratio",f"{(out/(out+loss))*100:.1f}%","Only valid if output and loss use compatible units and definitions")
    st.markdown("**Improvement project charter starter**")
    with st.form("charter"):
        title=st.text_input("Problem / opportunity")
        baseline=st.text_input("Baseline performance")
        target=st.text_input("Target performance")
        owner=st.text_input("Project owner")
        due=st.date_input("Target completion date")
        submitted=st.form_submit_button("Generate charter summary")
    if submitted:
        st.success("Improvement charter captured below.")
        charter=pd.DataFrame([{"Sector":sector,"Problem":title,"Baseline":baseline,"Target":target,"Owner":owner,"Due date":str(due)}])
        st.dataframe(charter,use_container_width=True)
        st.download_button("Download charter CSV",safe_csv(charter),"wamra_improvement_charter.csv","text/csv")

elif page=="Data Quality":
    st.markdown("<div class='section'>Data quality and readiness</div>",unsafe_allow_html=True)
    quality=pd.DataFrame({"Field":df.columns,"Data type":[str(x) for x in df.dtypes],"Missing":df.isna().sum().values,"Missing %":(df.isna().mean()*100).round(1).values,"Unique values":df.nunique(dropna=True).values})
    q1,q2,q3=st.columns(3)
    q1.metric("Missing cells",f"{int(df.isna().sum().sum()):,}")
    q2.metric("Duplicate rows",f"{duplicates:,}")
    q3.metric("Completeness",f"{100-missing_pct:.1f}%")
    st.dataframe(quality,use_container_width=True,hide_index=True)
    st.markdown("**Screening observations**")
    if missing_pct>5: st.warning(f"{missing_pct:.1f}% of cells are missing. Review completeness and missing-data patterns.")
    else: st.success("Overall missing-cell rate is 5% or less. Check field-level gaps before analysis.")
    if duplicates: st.warning(f"{duplicates} exact duplicate rows detected. Confirm whether they are legitimate repeated records.")
    for col in numeric.columns:
        s=pd.to_numeric(df[col],errors="coerce").dropna()
        if len(s)>=5 and s.std()>0:
            n=int(((s-s.mean()).abs()>3*s.std()).sum())
            if n: st.warning(f"{col}: {n} potential extreme value(s) beyond 3 standard deviations. Investigate, do not automatically delete.")
    st.caption("A clean dataset is not necessarily an accurate dataset. Validate definitions, source systems and business rules.")

elif page=="Reports & Exports":
    st.markdown("<div class='section'>Management outputs</div>",unsafe_allow_html=True)
    st.write("Download the analysed dataset and a concise data-readiness summary for further reporting in Excel or Power BI.")
    report=f"""# WAMRA OPX — Data Analysis Summary\n\n- Organisation: {organisation or 'Not specified'}\n- Sector: {sector}\n- Reporting period: {reporting_period or 'Not specified'}\n- Source file: {st.session_state.get('wamra_filename','Uploaded dataset')}\n- Records: {len(df)}\n- Fields: {len(df.columns)}\n- Missing cells: {int(df.isna().sum().sum())} ({missing_pct:.1f}%)\n- Duplicate rows: {duplicates}\n\n## Available numeric fields\n{', '.join(map(str,numeric.columns)) if len(numeric.columns) else 'None detected'}\n\n## Interpretation note\nThis output is a descriptive screening report. Confirm calculations, field definitions, data quality and operational context before using results for management decisions.\n"""
    st.download_button("Download analysed data (CSV)",safe_csv(df),"wamra_opx_analysed_data.csv","text/csv")
    st.download_button("Download management summary (TXT)",report.encode("utf-8"),"wamra_opx_management_summary.txt","text/plain")
    if not numeric.empty:
        st.download_button("Download numeric summary (CSV)",safe_csv(numeric.describe().T.reset_index()),"wamra_opx_numeric_summary.csv","text/csv")
    st.markdown("**Power BI workflow**")
    st.markdown("1. Download the analysed CSV.  2. Open Power BI Desktop.  3. Select **Get data → Text/CSV**.  4. Load the file and build visuals using the organisation's agreed KPI definitions.")

elif page=="About WAMRA OPX":
    st.markdown("<div class='section'>A cross-sector operational intelligence platform</div>",unsafe_allow_html=True)
    st.write("WAMRA OPX is designed as a flexible analytics workspace for organisations across Botswana and beyond. It is not restricted to one industry or one data structure.")
    st.markdown("**Sectors supported**")
    for s in SECTORS: st.write("• "+s)
    st.markdown("**Core capabilities**")
    st.write("• Upload CSV, Excel and JSON operational datasets")
    st.write("• Executive snapshots, sector-specific KPI prompts and interactive charts")
    st.write("• Data quality profiling and screening flags")
    st.write("• Operational improvement charter starter")
    st.write("• CSV and management summary exports for Power BI workflows")
    st.warning("This is an analytics starter platform, not a validated enterprise system. It does not automatically connect to ERP, POS, banking, SCADA, HR or other source systems. Use secure, authorised and appropriately anonymised data. Cloud-hosted storage and access controls should be added before handling confidential client information.")
st.markdown("---")
st.markdown("<div style='text-align:center;color:#718096;font-size:11px;'>WAMRA OPX • Empowering Organisations to Evolve • Strategy | Operational Excellence | Mining & Metallurgy</div>",unsafe_allow_html=True)

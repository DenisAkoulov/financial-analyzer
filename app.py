"""
Financial Statement Analyzer - Professional Dashboard
"""

import streamlit as st
import plotly.graph_objects as go
import plotly.express as px
import pandas as pd
from analyzer import calculate_ratios, get_ratio_info
from extractor import extract_financial_data
from exporter import export_to_excel

# ── Page config ──────────────────────────────────────────────────────────────
st.set_page_config(page_title="Financial Statement Analyzer", page_icon="📊", layout="wide")

# ── Custom CSS ────────────────────────────────────────────────────────────────
st.markdown("""
<style>
    /* Main background */
    .stApp { background-color: #0B1426; color: #C8D6E5; }

    /* Header */
    .header-card {
        background: linear-gradient(135deg, #0D2137 0%, #0F3460 60%, #1A4A7A 100%);
        padding: 2.5rem 3rem;
        border-radius: 8px;
        margin-bottom: 2rem;
        border-left: 4px solid #4A8FD9;
        box-shadow: 0 4px 20px rgba(0,0,0,0.4);
    }
    .header-card h1 { color: #E8EDF3; font-size: 1.9rem; margin: 0; font-weight: 600; letter-spacing: -0.5px; }
    .header-card p  { color: #8FA8C8; margin: 0.5rem 0 0; font-size: 0.95rem; }

    /* Section headers */
    .section-header {
        color: #C8D6E5;
        font-size: 0.85rem;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 2.5px;
        border-left: 3px solid #4A8FD9;
        padding-left: 0.8rem;
        margin: 2rem 0 1.2rem;
    }

    /* Ratio cards */
    .ratio-good { background:#0A2416; border:2px solid #34A853; border-radius:8px; padding:1.2rem; text-align:center; }
    .ratio-ok   { background:#261E00; border:2px solid #F5A623; border-radius:8px; padding:1.2rem; text-align:center; }
    .ratio-bad  { background:#2A0A0A; border:2px solid #E53935; border-radius:8px; padding:1.2rem; text-align:center; }
    .ratio-name { color:#B0C4DE; font-size:0.72rem; font-weight:600; text-transform:uppercase; letter-spacing:1px; margin-bottom:0.6rem; }
    .ratio-val  { font-size:1.8rem; font-weight:700; margin:0.3rem 0; color:#FFFFFF; }
    .ratio-bench { font-size:0.7rem; color:#90A8C0; margin-top:0.4rem; font-weight:500; }

    /* Insight cards */
    .insight-good { background:#0A2416; border:1px solid #34A853; border-left:4px solid #34A853; border-radius:6px; padding:1rem 1.2rem; margin:0.7rem 0; color:#D4EDD9; line-height:1.7; }
    .insight-ok   { background:#261E00; border:1px solid #F5A623; border-left:4px solid #F5A623; border-radius:6px; padding:1rem 1.2rem; margin:0.7rem 0; color:#F5E6C8; line-height:1.7; }
    .insight-bad  { background:#2A0A0A; border:1px solid #E53935; border-left:4px solid #E53935; border-radius:6px; padding:1rem 1.2rem; margin:0.7rem 0; color:#F5C6C6; line-height:1.7; }

    /* Score card */
    .score-card {
        background: #0D1F35;
        border: 2px solid #2A4A6A;
        border-radius: 10px;
        padding: 1.5rem 2rem;
        text-align: center;
        margin-bottom: 1.5rem;
    }
    .score-label { color: #A8C0D8; font-size: 0.8rem; font-weight:600; text-transform: uppercase; letter-spacing: 1.5px; }
    .score-value { color: #FFFFFF; font-size: 2.5rem; font-weight: 700; margin: 0.3rem 0; }

    /* Mobile responsive */
    @media (max-width: 768px) {
        .header-card { padding: 1.5rem; }
        .header-card h1 { font-size: 1.4rem; }
        .ratio-val { font-size: 1.4rem; }
        .score-value { font-size: 1.8rem; }
        div[data-testid="column"] { min-width: 140px; }
    }

    /* Inputs */
    .stNumberInput input { background:#0F1E2E !important; color:#C8D6E5 !important; border-color:#1E3A5A !important; border-radius:4px !important; }
    .stTextInput input   { background:#0F1E2E !important; color:#C8D6E5 !important; border-color:#1E3A5A !important; border-radius:4px !important; }
    div[data-testid="metric-container"] { background:#0F1E2E; border:1px solid #1E3A5A; border-radius:6px; padding:1rem; }

    /* Labels - make all visible */
    label, .stTextInput label, .stNumberInput label,
    .stSelectbox label, .stRadio label,
    div[data-testid="stWidgetLabel"] p,
    div[data-testid="stWidgetLabel"] { color:#D0DCE8 !important; font-weight:500 !important; }
    .stRadio > label { color:#D0DCE8 !important; }
    p, .stMarkdown p { color:#C8D6E5 !important; }
    small, .stCaption { color:#8FA8C8 !important; }

    /* Button */
    .stButton>button {
        background: #1557A9 !important; color:#E8EDF3 !important;
        border:none !important; border-radius:6px !important;
        font-weight:600 !important; font-size:1rem !important;
        padding:0.75rem !important; letter-spacing:0.3px !important;
    }
    .stButton>button:hover { background:#1A6EC7 !important; }

    /* Tabs */
    .stTabs [data-baseweb="tab"] { color:#8FA8C8 !important; font-size:0.85rem !important; }
    .stTabs [aria-selected="true"] { color:#4A8FD9 !important; border-bottom-color:#4A8FD9 !important; }

    /* Divider */
    hr { border-color: #1E3A5A !important; }

    /* Download button */
    .stDownloadButton>button { background:#0D2137 !important; border:1px solid #4A8FD9 !important; color:#4A8FD9 !important; border-radius:6px !important; }

    /* Footer */
    .pro-footer {
        text-align: center;
        color: #3A5A7A;
        font-size: 0.75rem;
        letter-spacing: 1px;
        text-transform: uppercase;
        padding: 2rem 0 1rem;
        border-top: 1px solid #1E3A5A;
        margin-top: 3rem;
    }

    #MainMenu, footer { visibility: hidden; }
</style>
""", unsafe_allow_html=True)

# ── Header ────────────────────────────────────────────────────────────────────
st.markdown("""
<div class="header-card">
    <h1>Financial Statement Analyzer</h1>
    <p>Upload a financial report PDF or enter data manually to get instant ratio analysis, visualizations and Excel export</p>
</div>
""", unsafe_allow_html=True)

# ── Meta inputs ───────────────────────────────────────────────────────────────
c1, c2, c3, c4 = st.columns(4)
company_name = c1.text_input("Company Name", placeholder="e.g. Teva")
report_year  = c2.text_input("Report Year", value="2024")
unit_label   = c3.selectbox("Unit", ["Millions ($M)", "Thousands ($K)", "Billions ($B)"])
currency     = c4.selectbox("Currency", ["USD $", "ILS ₪", "EUR €"])

FIELD_LABELS = {
    "revenue":             "Revenue / הכנסות",
    "gross_profit":        "Gross Profit / רווח גולמי",
    "ebit":                "EBIT / רווח תפעולי",
    "interest_expense":    "Interest Expense / הוצאות ריבית",
    "net_income":          "Net Income / רווח נקי",
    "current_assets":      "Current Assets / נכסים שוטפים",
    "inventory":           "Inventory / מלאי",
    "total_assets":        "Total Assets / סך נכסים",
    "current_liabilities": "Current Liabilities / התחייבויות שוטפות",
    "total_debt":          "Total Liabilities / סך התחייבויות",
    "total_equity":        "Total Equity / הון עצמי",
    "cash":                "Cash & Equivalents / מזומנים",
    "long_term_debt":      "Long-Term Debt / חוב לזמן ארוך",
}

st.divider()

# ── Input mode ────────────────────────────────────────────────────────────────
input_mode = st.radio("**Input Method:**", ["📎 Upload PDF", "✏️ Manual Entry"], horizontal=True)

base_data = {f: None for f in FIELD_LABELS}

if input_mode == "📎 Upload PDF":
    uploaded_file = st.file_uploader("Upload financial statement PDF", type=["pdf"])
    if not uploaded_file:
        st.info("Upload a PDF to begin analysis.")
        st.stop()

    file_id = uploaded_file.file_id
    if st.session_state.get("file_id") != file_id:
        with st.spinner("Analyzing document... (OCR may take ~60 seconds for image PDFs)"):
            extracted, raw_text, _, used_ocr = extract_financial_data(uploaded_file)
        st.session_state.update({"file_id": file_id, "extracted": extracted,
                                  "raw_text": raw_text, "used_ocr": used_ocr})

    base_data = st.session_state["extracted"]
    used_ocr  = st.session_state["used_ocr"]
    raw_text  = st.session_state["raw_text"]

    badge = "OCR Mode" if used_ocr else "Text Mode"
    found = sum(1 for v in base_data.values() if v is not None)
    col_a, col_b, col_c = st.columns(3)
    col_a.success(f"{badge} — Document processed")
    col_b.info(f"{found}/{len(FIELD_LABELS)} fields extracted automatically")
    col_c.warning("Review and correct values below")

    with st.expander("View extracted raw text"):
        st.text_area("", raw_text[:4000] if raw_text else "No text found.", height=160)

# ── Data entry form ───────────────────────────────────────────────────────────
st.markdown('<div class="section-header">Financial Data</div>', unsafe_allow_html=True)
st.caption(f"Values in **{unit_label}** · {currency} · {report_year}")

edited_data = {}
col1, col2 = st.columns(2)
items = list(FIELD_LABELS.items())

for i, (field, label) in enumerate(items):
    col = col1 if i < 7 else col2
    with col:
        raw_val = base_data.get(field)
        icon = "●" if raw_val else "○"
        val = st.number_input(f"{icon} {label}", value=float(raw_val) if raw_val else 0.0,
                              step=0.1, format="%.1f", key=f"inp_{field}")
        edited_data[field] = val if val != 0.0 else None

# ── Calculate button ──────────────────────────────────────────────────────────
st.divider()
if st.button("Calculate Financial Ratios", type="primary", use_container_width=True):
    ratios = calculate_ratios(edited_data)
    if not ratios:
        st.error("Not enough data to calculate ratios. Please fill in more fields.")
    else:
        st.session_state["ratios"]      = ratios
        st.session_state["edited_data"] = dict(edited_data)

if "ratios" not in st.session_state:
    st.stop()

ratios      = st.session_state["ratios"]
edited_data = st.session_state.get("edited_data", edited_data)
info        = get_ratio_info()

# ── RESULTS ───────────────────────────────────────────────────────────────────
title = f"{company_name} — {report_year}" if company_name else f"Analysis {report_year}"
st.markdown(f'<div class="section-header">Results: {title}</div>', unsafe_allow_html=True)

# Benchmarks & thresholds for coloring
def ratio_class(name, val):
    good = {"Current Ratio":(1.5,99),"Quick Ratio":(1,99),"Net Profit Margin (%)":(10,99),
            "Gross Profit Margin (%)":(30,99),"ROE (%)":(15,99),"ROA (%)":(5,99),
            "Operating Margin (%)":(10,99),"Interest Coverage":(2,99),"Asset Turnover":(0.5,99)}
    bad  = {"Debt/Equity":(0,2.5),"Debt/Assets":(0,0.6)}
    ok   = {"Current Ratio":(1,1.5),"Quick Ratio":(0.7,1),"Net Profit Margin (%)":(5,10),
            "Gross Profit Margin (%)":(20,30),"ROE (%)":(8,15),"ROA (%)":(2,5),
            "Operating Margin (%)":(5,10),"Interest Coverage":(1.5,2),"Asset Turnover":(0.3,0.5)}
    if name in good and good[name][0] <= val: return "ratio-good","#34A853"
    if name in bad  and val <= bad[name][1]:  return "ratio-good","#34A853"
    if name in ok   and ok[name][0] <= val <= ok[name][1]: return "ratio-ok","#FBBC05"
    return "ratio-bad","#EA4335"

BENCHMARKS = {
    "Current Ratio":"> 1.5","Quick Ratio":"> 1.0","Net Profit Margin (%)":"> 10%",
    "Gross Profit Margin (%)":"> 30%","ROE (%)":"> 15%","ROA (%)":"> 5%",
    "Operating Margin (%)":"> 10%","Debt/Equity":"< 2.5","Debt/Assets":"< 0.6",
    "Interest Coverage":"> 2.0","Asset Turnover":"> 0.5"
}

# Group by category
cats = {}
for name, val in ratios.items():
    cat = info.get(name, ("Other",""))[0]
    cats.setdefault(cat, []).append((name, val))

for cat, items_list in cats.items():
    cat_labels = {"נזילות":"Liquidity","רווחיות":"Profitability","מינוף":"Leverage","יעילות":"Efficiency"}
    display_cat = cat_labels.get(cat, cat)
    st.markdown(f'<div class="section-header">{display_cat}</div>', unsafe_allow_html=True)
    cols = st.columns(len(items_list))
    for j, (name, val) in enumerate(items_list):
        css_class, color = ratio_class(name, val)
        bench = BENCHMARKS.get(name, "")
        expl  = info.get(name, ("",""))[1]
        cols[j].markdown(f"""
        <div class="{css_class}">
            <div class="ratio-name">{name}</div>
            <div class="ratio-val">{val}</div>
            <div class="ratio-bench">Benchmark: {bench}</div>
            <div class="ratio-bench" style="margin-top:4px">{expl}</div>
        </div>""", unsafe_allow_html=True)

# ── Financial Health Score ────────────────────────────────────────────────────
st.divider()
st.markdown('<div class="section-header">Financial Health Score</div>', unsafe_allow_html=True)

green_count  = sum(1 for name, val in ratios.items() if ratio_class(name, val)[0] == "ratio-good")
yellow_count = sum(1 for name, val in ratios.items() if ratio_class(name, val)[0] == "ratio-ok")
red_count    = sum(1 for name, val in ratios.items() if ratio_class(name, val)[0] == "ratio-bad")
total        = len(ratios)
score        = round((green_count * 100 + yellow_count * 50) / total) if total > 0 else 0

score_color = "#34A853" if score >= 70 else "#FBBC05" if score >= 40 else "#EA4335"
score_label = "Strong" if score >= 70 else "Moderate" if score >= 40 else "Needs Attention"

sc1, sc2, sc3, sc4 = st.columns(4)
sc1.markdown(f'<div class="score-card"><div class="score-label">Health Score</div><div class="score-value" style="color:{score_color}">{score}/100</div><div class="score-label">{score_label}</div></div>', unsafe_allow_html=True)
sc2.markdown(f'<div class="score-card"><div class="score-label">Strong Ratios</div><div class="score-value" style="color:#34A853">{green_count}</div></div>', unsafe_allow_html=True)
sc3.markdown(f'<div class="score-card"><div class="score-label">Moderate</div><div class="score-value" style="color:#FBBC05">{yellow_count}</div></div>', unsafe_allow_html=True)
sc4.markdown(f'<div class="score-card"><div class="score-label">Weak Ratios</div><div class="score-value" style="color:#EA4335">{red_count}</div></div>', unsafe_allow_html=True)

st.divider()

# ── Charts ────────────────────────────────────────────────────────────────────
st.markdown('<div class="section-header">Charts & Visualizations</div>', unsafe_allow_html=True)

ratio_df = pd.DataFrame([
    {"Ratio": n, "Value": v, "Category": info.get(n,("",""))[0]}
    for n, v in ratios.items()
])

tab1, tab2, tab3, tab4 = st.tabs(["Overview", "Gauges", "P&L Waterfall", "Balance Sheet"])

PLOT_BG = "#0F1E2E"
PAPER_BG = "#0B1426"
FONT_COLOR = "#C8D6E5"

with tab1:
    fig = px.bar(ratio_df, x="Ratio", y="Value", color="Category", text="Value",
                 template="plotly_dark",
                 color_discrete_map={"נזילות":"#4A8FD9","רווחיות":"#34A853","מינוף":"#FBBC05","יעילות":"#A78BFA"},
                 title=f"Financial Ratios Overview — {title}")
    fig.update_traces(texttemplate="%{text:.2f}", textposition="outside")
    fig.update_layout(xaxis_tickangle=-30, height=480,
                      plot_bgcolor=PLOT_BG, paper_bgcolor=PAPER_BG, font_color=FONT_COLOR,
                      title_font_size=14, showlegend=True,
                      xaxis=dict(gridcolor="#1E3A5A"), yaxis=dict(gridcolor="#1E3A5A"))
    st.plotly_chart(fig, use_container_width=True)

with tab2:
    gauge_metrics = [m for m in ["ROE (%)","ROA (%)","Current Ratio","Debt/Equity"] if m in ratios]
    if gauge_metrics:
        gcols = st.columns(min(len(gauge_metrics), 2))
        configs = {
            "ROE (%)":      (0,30,10,[[0,8,"#EA4335"],[8,15,"#FBBC05"],[15,30,"#34A853"]]),
            "ROA (%)":      (0,15,5, [[0,2,"#EA4335"],[2,5,"#FBBC05"],[5,15,"#34A853"]]),
            "Current Ratio":(0,4,1.5,[[0,1,"#EA4335"],[1,1.5,"#FBBC05"],[1.5,4,"#34A853"]]),
            "Debt/Equity":  (0,5,2,  [[0,1,"#34A853"],[1,2.5,"#FBBC05"],[2.5,5,"#EA4335"]]),
        }
        for i, metric in enumerate(gauge_metrics[:4]):
            if metric not in configs: continue
            ref = configs[metric][2]
            steps_data = configs[metric][3]
            fig_g = go.Figure(go.Indicator(
                mode="gauge+number+delta",
                value=ratios[metric],
                title={"text": metric, "font": {"color":FONT_COLOR,"size":13}},
                delta={"reference": ref, "valueformat":".1f"},
                number={"font":{"color":"#4A8FD9","size":30}},
                gauge={
                    "axis": {"range":[configs[metric][0], configs[metric][1]],"tickcolor":"#5A7A9A"},
                    "bar":  {"color":"#4A8FD9","thickness":0.25},
                    "steps": [{"range":s[:2],"color":s[2]} for s in steps_data],
                    "threshold":{"line":{"color":"#C8D6E5","width":2},"value":ref},
                    "bgcolor":PLOT_BG,
                }
            ))
            fig_g.update_layout(height=280, paper_bgcolor=PAPER_BG, font_color=FONT_COLOR,
                                 margin=dict(t=60,b=20,l=20,r=20))
            gcols[i % 2].plotly_chart(fig_g, use_container_width=True)

with tab3:
    if all(edited_data.get(k) for k in ["revenue","gross_profit","net_income"]):
        rev  = edited_data["revenue"]
        gp   = edited_data["gross_profit"]
        ni   = edited_data["net_income"]
        cogs = rev - gp
        opex = gp - ni
        fig_wf = go.Figure(go.Waterfall(
            orientation="v",
            measure=["absolute","relative","relative","total"],
            x=["Revenue","Cost of Goods Sold","Operating Expenses","Net Income"],
            y=[rev, -cogs, -opex, ni],
            text=[f"{rev:,.0f}", f"-{cogs:,.0f}", f"-{opex:,.0f}", f"{ni:,.0f}"],
            textposition="outside",
            connector={"line":{"color":"#4A8FD9","width":2}},
            increasing={"marker":{"color":"#34A853"}},
            decreasing={"marker":{"color":"#EA4335"}},
            totals={"marker":{"color":"#4A8FD9"}},
        ))
        fig_wf.update_layout(title="P&L Waterfall", height=450, template="plotly_dark",
                              paper_bgcolor=PAPER_BG, plot_bgcolor=PLOT_BG,
                              font_color=FONT_COLOR, title_font_size=14,
                              yaxis=dict(gridcolor="#1E3A5A"))
        st.plotly_chart(fig_wf, use_container_width=True)
    else:
        st.info("Enter Revenue, Gross Profit and Net Income to see the P&L Waterfall.")

with tab4:
    bs_items = {"Current Assets": edited_data.get("current_assets"),
                "Non-Current Assets": (edited_data.get("total_assets") or 0) - (edited_data.get("current_assets") or 0),
                "Current Liabilities": edited_data.get("current_liabilities"),
                "Non-Current Liabilities": (edited_data.get("total_debt") or 0) - (edited_data.get("current_liabilities") or 0),
                "Total Equity": edited_data.get("total_equity")}
    bs_items = {k: v for k, v in bs_items.items() if v and v > 0}
    if len(bs_items) >= 2:
        c_left, c_right = st.columns(2)
        assets = {k:v for k,v in bs_items.items() if "Asset" in k}
        liab   = {k:v for k,v in bs_items.items() if k not in assets}
        if assets:
            fig_a = px.pie(names=list(assets.keys()), values=list(assets.values()),
                           title="Assets Composition", template="plotly_dark",
                           color_discrete_sequence=["#4A8FD9","#1A4A7A"])
            fig_a.update_layout(paper_bgcolor=PAPER_BG, font_color=FONT_COLOR)
            c_left.plotly_chart(fig_a, use_container_width=True)
        if liab:
            fig_l = px.pie(names=list(liab.keys()), values=list(liab.values()),
                           title="Liabilities & Equity", template="plotly_dark",
                           color_discrete_sequence=["#EA4335","#FBBC05","#34A853"])
            fig_l.update_layout(paper_bgcolor=PAPER_BG, font_color=FONT_COLOR)
            c_right.plotly_chart(fig_l, use_container_width=True)
    else:
        st.info("Enter balance sheet data to see composition charts.")

# ── Analytical Insights ───────────────────────────────────────────────────────
st.divider()
st.markdown('<div class="section-header">Analytical Insights</div>', unsafe_allow_html=True)

insights = []

# Liquidity
if "Current Ratio" in ratios:
    cr = ratios["Current Ratio"]
    ca = edited_data.get("current_assets")
    cl = edited_data.get("current_liabilities")
    wc_str = ""
    if ca and cl:
        wc = ca - cl
        wc_str = f" Working capital stands at {wc:,.1f}, providing a {'cushion' if wc > 0 else 'deficit'} against short-term obligations."
    if cr >= 1.5:
        insights.append(("good", f"<b>Liquidity — Strong.</b> A current ratio of {cr}x comfortably exceeds the 1.5x threshold, suggesting the company can meet near-term obligations without stress.{wc_str} Sustained liquidity at this level typically affords management flexibility in capital allocation."))
    elif cr >= 1:
        insights.append(("ok", f"<b>Liquidity — Borderline.</b> A current ratio of {cr}x sits between adequacy and risk.{wc_str} While technically solvent in the short term, any deterioration in receivables or inventory turnover could compress the buffer materially. Quarterly monitoring is warranted."))
    else:
        insights.append(("bad", f"<b>Liquidity — Elevated Risk.</b> A current ratio of {cr}x below 1.0 means current liabilities exceed current assets.{wc_str} This is a meaningful near-term solvency concern; the company may need to draw on credit facilities or accelerate asset monetization."))

# Gross Margin / Pricing Power
if "Gross Profit Margin (%)" in ratios:
    gpm = ratios["Gross Profit Margin (%)"]
    if gpm >= 50:
        insights.append(("good", f"<b>Gross Margin — Pricing Power.</b> A gross margin of {gpm}% reflects strong structural pricing power and low direct cost exposure. Margins at this level are characteristic of software, pharmaceuticals, or premium consumer brands. This provides a meaningful buffer to absorb operating expense growth."))
    elif gpm >= 30:
        insights.append(("good", f"<b>Gross Margin — Healthy.</b> At {gpm}%, gross profitability is solid and broadly in line with industrials and diversified manufacturers. The company retains meaningful gross dollars to cover SG&A and R&D before reaching the operating income line."))
    elif gpm >= 20:
        insights.append(("ok", f"<b>Gross Margin — Moderate.</b> A gross margin of {gpm}% is serviceable but indicates limited pricing power relative to input costs. Companies in this range are typically more exposed to commodity cycles or competitive pricing pressure. Monitoring cost-of-revenue trends is advisable."))
    else:
        insights.append(("bad", f"<b>Gross Margin — Thin.</b> At {gpm}%, gross margins are narrow, leaving little room to cover fixed operating expenses. This is common in commodity distribution or low-value-add manufacturing, but requires tight cost discipline. Any revenue shortfall could translate quickly to operating losses."))

# ROE
if "ROE (%)" in ratios:
    roe = ratios["ROE (%)"]
    if roe >= 15:
        insights.append(("good", f"<b>Return on Equity — Excellent.</b> ROE of {roe}% substantially exceeds the 15% benchmark widely used by equity investors as a proxy for value creation. This level of return, if sustained, implies the business is compounding shareholder capital at an above-cost-of-equity rate. Verify that leverage is not the primary driver."))
    elif roe >= 8:
        insights.append(("ok", f"<b>Return on Equity — Moderate.</b> At {roe}%, ROE is acceptable but below the level that typically commands a premium valuation multiple. There may be room to improve through margin expansion, asset efficiency, or modest financial leverage, provided debt capacity exists."))
    else:
        insights.append(("bad", f"<b>Return on Equity — Below Threshold.</b> ROE of {roe}% is below the 8% floor for adequate capital returns. Unless the company is in an investment phase with near-term earnings visibility, this level suggests the business is not earning its cost of equity. Management should identify specific levers — pricing, cost reduction, or capital structure — to improve returns."))

# Debt / Leverage
if "Debt/Equity" in ratios:
    de = ratios["Debt/Equity"]
    if de <= 1:
        insights.append(("good", f"<b>Leverage — Conservative.</b> A debt-to-equity ratio of {de}x reflects a balance sheet that relies predominantly on equity financing. This provides substantial financial flexibility and resilience through economic cycles, though the company may be foregoing the tax shield and return amplification benefits of moderate leverage."))
    elif de <= 2.5:
        insights.append(("ok", f"<b>Leverage — Moderate.</b> A D/E of {de}x is within the range many lenders and analysts consider manageable for investment-grade credits, but warrants scrutiny of debt maturity profile and interest coverage. Rising rates or earnings weakness could tighten covenants."))
    else:
        insights.append(("bad", f"<b>Leverage — Elevated.</b> At {de}x, the capital structure is heavily debt-financed. Servicing obligations at this leverage level consume a material portion of operating cash flow, reducing strategic flexibility. The company should prioritize deleveraging or demonstrate strong and stable EBITDA generation to justify this capital structure."))

# Net Profit Margin
if "Net Profit Margin (%)" in ratios:
    npm = ratios["Net Profit Margin (%)"]
    if npm >= 10:
        insights.append(("good", f"<b>Net Margin — Strong.</b> Retaining {npm} cents on every revenue dollar at the net income line is indicative of well-managed operating expenses, financing costs, and tax efficiency. This profitability level sustains reinvestment capacity without dependence on external capital."))
    elif npm >= 5:
        insights.append(("ok", f"<b>Net Margin — Average.</b> A net margin of {npm}% is broadly in line with many capital-intensive sectors. While not exceptional, it is sufficient to support organic growth and dividend commitments at moderate payout ratios. Management focus on cost containment and pricing could push margins into the double-digit range."))
    else:
        insights.append(("bad", f"<b>Net Margin — Thin.</b> At {npm}%, the company converts only a fraction of revenue to profit. This leaves little margin for error — a modest revenue shortfall or cost overrun can swing the business to a net loss. A granular review of the cost structure, pricing strategy, and below-the-line items is recommended."))

# Interest Coverage
if "Interest Coverage" in ratios:
    ic = ratios["Interest Coverage"]
    if ic >= 3:
        insights.append(("good", f"<b>Debt Service — Comfortable.</b> Interest coverage of {ic}x means operating earnings are three or more times the interest obligation, a level that most credit analysts consider healthy. The company has meaningful headroom before debt covenants would typically be triggered."))
    elif ic >= 1.5:
        insights.append(("ok", f"<b>Debt Service — Tight.</b> Coverage of {ic}x provides a limited buffer. A 30%+ decline in EBIT would bring coverage near 1.0x, a level that signals potential covenant pressure. This ratio should be tracked against loan agreement minimums on at least a quarterly basis."))
    else:
        insights.append(("bad", f"<b>Debt Service — Concerning.</b> At {ic}x, operating earnings barely cover interest expense. This is a red flag for credit risk — any earnings erosion could render the company unable to service debt from operations, necessitating asset sales, refinancing, or equity issuance."))

# EBITDA estimation
if edited_data.get("ebit"):
    ebit_val = edited_data["ebit"]
    insights.append(("ok", f"<b>EBITDA Note.</b> Reported EBIT is {ebit_val:,.1f}. A full EBITDA figure is not available from the extracted data as depreciation and amortization (D&A) were not separately disclosed. For capital-intensive businesses, EBITDA can differ materially from EBIT; investors should source D&A from the cash flow statement footnotes to derive an accurate EBITDA and EV/EBITDA multiple."))

if not insights:
    st.info("Fill in more financial data to generate analytical insights.")
else:
    for kind, text in insights:
        st.markdown(f'<div class="insight-{kind}">{text}</div>', unsafe_allow_html=True)

# ── Excel Export ──────────────────────────────────────────────────────────────
st.divider()
st.markdown('<div class="section-header">Export</div>', unsafe_allow_html=True)

excel_bytes = export_to_excel(
    company_name or "Company", report_year,
    edited_data, ratios, info, unit_label, currency
)
st.download_button(
    label="Download Full Excel Report",
    data=excel_bytes,
    file_name=f"financial_analysis_{company_name or 'report'}_{report_year}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    use_container_width=True,
)

# ── Footer ────────────────────────────────────────────────────────────────────
st.markdown('<div class="pro-footer">Powered by Financial Statement Analyzer</div>', unsafe_allow_html=True)


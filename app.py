"""
SwimSafer NYC — Live Assessment Dashboard (Streamlit)
=====================================================
Upload your SwimSafer Excel file or connect to Google Sheets
to get a live, interactive dashboard of assessment results.

Run:  streamlit run app.py
"""

import streamlit as st
import plotly.graph_objects as go
import plotly.express as px
from plotly.subplots import make_subplots
import openpyxl
from openpyxl import load_workbook
from datetime import datetime
from collections import defaultdict
import tempfile, os, io

# ──────────────────────────────────────────────
# PAGE CONFIG
# ──────────────────────────────────────────────
st.set_page_config(
    page_title="SwimSafer NYC Dashboard",
    page_icon="🏊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ──────────────────────────────────────────────
# CUSTOM THEME / CSS
# ──────────────────────────────────────────────
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&family=JetBrains+Mono:wght@400;600&display=swap');

    /* Global */
    .stApp { background-color: #050a18; }
    html, body, [class*="css"] { font-family: 'DM Sans', sans-serif; }

    /* Sidebar */
    section[data-testid="stSidebar"] {
        background: #0c1528;
        border-right: 1px solid #1c3054;
    }
    section[data-testid="stSidebar"] .stMarkdown p,
    section[data-testid="stSidebar"] label {
        color: #7a8ba8 !important;
    }

    /* Hide default streamlit branding */
    #MainMenu, footer, header { visibility: hidden; }

    /* Tabs */
    .stTabs [data-baseweb="tab-list"] {
        gap: 4px;
        background: #0c1528;
        border-radius: 12px;
        padding: 5px;
        border: 1px solid #1c3054;
    }
    .stTabs [data-baseweb="tab"] {
        border-radius: 8px;
        padding: 10px 24px;
        font-weight: 600;
        color: #7a8ba8;
        background: transparent;
    }
    .stTabs [aria-selected="true"] {
        background: #4d8eff !important;
        color: white !important;
        box-shadow: 0 2px 12px rgba(77,142,255,0.3);
    }

    /* Metric cards */
    [data-testid="stMetric"] {
        background: #111d35;
        border: 1px solid #1c3054;
        border-radius: 14px;
        padding: 18px 22px;
        transition: all 0.3s;
    }
    [data-testid="stMetric"]:hover {
        border-color: #264060;
        box-shadow: 0 4px 24px rgba(0,0,0,0.3);
    }
    [data-testid="stMetric"] label {
        color: #7a8ba8 !important;
        font-size: 11px !important;
        text-transform: uppercase;
        letter-spacing: 1.2px;
        font-weight: 500 !important;
    }
    [data-testid="stMetric"] [data-testid="stMetricValue"] {
        font-family: 'JetBrains Mono', monospace !important;
        font-size: 30px !important;
        font-weight: 700 !important;
    }
    [data-testid="stMetricDelta"] {
        font-family: 'JetBrains Mono', monospace !important;
    }

    /* Dataframes */
    .stDataFrame { border-radius: 12px; overflow: hidden; }

    /* Headings */
    h1, h2, h3 { color: #e8edf5 !important; letter-spacing: -0.5px; }
    .hero-title {
        font-size: 32px; font-weight: 700; letter-spacing: -1px;
        color: #e8edf5; margin: 0;
    }
    .hero-sub { font-size: 14px; color: #7a8ba8; margin-top: 4px; }
    .section-label {
        font-size: 12px; color: #4d8eff; text-transform: uppercase;
        letter-spacing: 1.5px; font-weight: 600; margin-bottom: 8px;
    }

    /* Card containers */
    .chart-card {
        background: #111d35;
        border: 1px solid #1c3054;
        border-radius: 16px;
        padding: 24px;
        margin-bottom: 18px;
    }

    /* Divider */
    hr { border-color: #1c3054 !important; }

    /* File uploader */
    [data-testid="stFileUploader"] {
        border: 2px dashed #1c3054 !important;
        border-radius: 14px !important;
        background: #0c1528 !important;
    }

    /* Hide fullscreen buttons on charts */
    .modebar { display: none !important; }
</style>
""", unsafe_allow_html=True)

# ──────────────────────────────────────────────
# PLOTLY THEME
# ──────────────────────────────────────────────
PLOTLY_LAYOUT = dict(
    paper_bgcolor="rgba(0,0,0,0)",
    plot_bgcolor="rgba(0,0,0,0)",
    font=dict(family="DM Sans", color="#7a8ba8", size=12),
    margin=dict(t=20, r=20, b=40, l=55),
    xaxis=dict(gridcolor="#1c3054", linecolor="#1c3054", zeroline=False),
    yaxis=dict(gridcolor="#1c3054", linecolor="#1c3054", zeroline=False),
    legend=dict(font=dict(color="#e8edf5")),
    hoverlabel=dict(bgcolor="#111d35", bordercolor="#1c3054", font=dict(family="DM Sans", color="#e8edf5")),
)

COLORS = dict(
    pass_="#00d68f", fail="#ff4d6a", accent="#4d8eff",
    purple="#a78bfa", amber="#fbbf24", cyan="#22d3ee", pink="#f472b6",
)
REASON_COLORS = ["#4d8eff","#a78bfa","#f472b6","#fbbf24","#22d3ee","#ff4d6a","#00d68f","#ff8c42","#6366f1","#e11d48","#14b8a6"]
LOC_COLORS = ["#22d3ee","#4d8eff","#a78bfa","#f472b6","#fbbf24","#00d68f","#94a3b8"]

STAGE_LABELS = {1:"Stage 1", 2:"Stage 2", 3:"Stage 3", 4:"Stage 4 Bronze", 5:"Stage 5 Silver", 6:"Stage 6 Gold"}

# ──────────────────────────────────────────────
# DATA LOADING
# ──────────────────────────────────────────────
@st.cache_data(show_spinner=False)
def load_data(file_bytes):
    """Parse the SwimSafer Excel file and return all computed data."""

    # Write bytes to temp file (openpyxl needs a file path)
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
        tmp.write(file_bytes)
        tmp_path = tmp.name

    try:
        # ── Results (data_only=True to resolve ArrayFormulas) ──
        wb = load_workbook(tmp_path, data_only=True)
        ws = wb["Results (Replacable)"]
        records = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            name, participant, assessor, quiz, physical, stage, date_val = (
                row[0], row[1], row[2], row[3], row[4], row[5], row[6]
            )
            if not participant or not stage:
                continue
            dt = date_val if isinstance(date_val, datetime) else None
            q = quiz == "Competent" if quiz else None
            p = physical == "Competent" if physical else None
            passed = (q and p) if (q is not None and p is not None) else None

            stage_num = None
            for i in range(1, 7):
                if f"Stage {i}" in str(stage):
                    stage_num = i
                    break

            records.append(dict(
                assessment=name, participant=participant, assessor=assessor,
                quiz=quiz, physical=physical, stage=stage,
                stage_num=stage_num, date=dt, passed=passed,
            ))
        wb.close()

        # ── Failure reasons (normal mode) ──
        wb2 = load_workbook(tmp_path)
        failures = []
        for sn in range(1, 7):
            sheet = f"Stage {sn}"
            if sheet not in wb2.sheetnames:
                continue
            ws2 = wb2[sheet]
            for row in ws2.iter_rows(min_row=2, values_only=True):
                if len(row) >= 7:
                    nm, st, reason = row[4], row[5], row[6]
                    comments = row[7] if len(row) > 7 else None
                    if nm and reason:
                        failures.append(dict(
                            name=str(nm), stage_num=sn,
                            reason=str(reason),
                            comments=str(comments) if comments else "",
                        ))
        wb2.close()
    finally:
        os.unlink(tmp_path)

    # ── Summary per stage ──
    summary = {}
    for s in range(1, 7):
        sr = [r for r in records if r["stage_num"] == s]
        t = len(sr)
        pa = sum(1 for r in sr if r["passed"] is True)
        fa = sum(1 for r in sr if r["passed"] is False)
        summary[s] = dict(total=t, passed=pa, failed=fa, other=t - pa - fa)

    # ── Timeline (monthly) ──
    monthly = defaultdict(lambda: dict(total=0, passed=0, failed=0))
    for r in records:
        if r["date"]:
            k = r["date"].strftime("%Y-%m")
            monthly[k]["total"] += 1
            if r["passed"] is True:
                monthly[k]["passed"] += 1
            elif r["passed"] is False:
                monthly[k]["failed"] += 1
    timeline = dict(sorted(monthly.items()))

    # ── Failure grouping ──
    fail_by_stage = defaultdict(lambda: defaultdict(int))
    fail_names = defaultdict(list)
    for f in failures:
        fail_by_stage[f["stage_num"]][f["reason"]] += 1
        fail_names[f["stage_num"]].append(f)
    fail_summary = {s: sorted(reasons.items(), key=lambda x: -x[1])
                    for s, reasons in sorted(fail_by_stage.items())}

    # ── Locations (clean) ──
    loc_map = [
        ("HBB", "Heartbeat Bedok"), ("BB", "Bukit Batok"), ("JB", "Jurong"),
        ("LGT", "Lengkong Tiga"), ("YCK", "Yio Chu Kang"), ("YS", "Yishun"),
    ]
    raw_locs = defaultdict(int)
    for r in records:
        if r["assessment"]:
            prefix = r["assessment"].split("-")[0] if "-" in str(r["assessment"]) else "Other"
            raw_locs[prefix] += 1
    clean_locs = {}
    for k, v in raw_locs.items():
        ku = k.strip().upper().replace(" ", "")
        matched = False
        for prefix, name in loc_map:
            if prefix in ku:
                clean_locs[name] = clean_locs.get(name, 0) + v
                matched = True
                break
        if not matched:
            clean_locs["Other"] = clean_locs.get("Other", 0) + v
    locations = dict(sorted(clean_locs.items(), key=lambda x: -x[1]))

    # ── Assessors ──
    agg = defaultdict(lambda: dict(total=0, passed=0, failed=0))
    for r in records:
        if r["assessor"]:
            agg[r["assessor"]]["total"] += 1
            if r["passed"] is True:
                agg[r["assessor"]]["passed"] += 1
            elif r["passed"] is False:
                agg[r["assessor"]]["failed"] += 1
    assessors = [dict(name=k, **v) for k, v in sorted(agg.items(), key=lambda x: -x[1]["total"])[:15]]

    dates = [r["date"] for r in records if r["date"]]

    return dict(
        records=records, failures=failures,
        summary=summary, timeline=timeline,
        fail_summary=fail_summary, fail_names=dict(fail_names),
        locations=locations, assessors=assessors,
        date_min=min(dates) if dates else None,
        date_max=max(dates) if dates else None,
        total=len(records),
    )


# ──────────────────────────────────────────────
# SIDEBAR
# ──────────────────────────────────────────────
with st.sidebar:
    st.markdown("### 🏊 SwimSafer NYC")
    st.markdown("---")
    st.markdown('<p class="section-label">Data Source</p>', unsafe_allow_html=True)

    upload = st.file_uploader(
        "Upload SwimSafer Excel",
        type=["xlsx"],
        help="Upload your SwimSafer_NYC .xlsx file to refresh the dashboard.",
    )

    st.markdown("---")
    st.markdown(
        '<p style="color:#4a5d7a;font-size:11px">'
        '💡 Upload a new file anytime to refresh all charts and tables instantly.</p>',
        unsafe_allow_html=True,
    )

    if upload:
        st.success(f"✅ Loaded: {upload.name}", icon="📄")
        st.markdown(
            f'<p style="color:#7a8ba8;font-size:12px">Size: {upload.size/1024:.0f} KB</p>',
            unsafe_allow_html=True,
        )

# ──────────────────────────────────────────────
# MAIN CONTENT
# ──────────────────────────────────────────────
if not upload:
    # Landing / empty state
    st.markdown("")
    st.markdown("")
    col_l, col_c, col_r = st.columns([1, 2, 1])
    with col_c:
        st.markdown(
            '<div style="text-align:center;padding:80px 0">'
            '<div style="font-size:64px;margin-bottom:20px">🏊</div>'
            '<p class="hero-title">SwimSafer NYC Dashboard</p>'
            '<p class="hero-sub" style="margin-top:12px">'
            'Upload your SwimSafer Excel file in the sidebar to get started.<br>'
            'The dashboard will update live with every new upload.</p>'
            '</div>',
            unsafe_allow_html=True,
        )
    st.stop()

# ── Load & parse data ──
with st.spinner("Processing assessment data..."):
    data = load_data(upload.getvalue())

S = data["summary"]
T = data["timeline"]
total = data["total"]
total_p = sum(v["passed"] for v in S.values())
total_f = sum(v["failed"] for v in S.values())
opr = round(total_p / total * 100, 1) if total else 0

# ── Hero header ──
h_left, h_right = st.columns([3, 1])
with h_left:
    st.markdown(
        '<p class="hero-title">🏊 SwimSafer NYC Dashboard</p>'
        f'<p class="hero-sub">'
        f'{data["date_min"].strftime("%d %b %Y") if data["date_min"] else "N/A"} — '
        f'{data["date_max"].strftime("%d %b %Y") if data["date_max"] else "N/A"}'
        f'</p>',
        unsafe_allow_html=True,
    )
with h_right:
    st.markdown(
        '<div style="text-align:right;padding-top:8px">'
        '<span style="padding:8px 16px;border-radius:20px;font-size:12px;font-weight:600;'
        'background:rgba(77,142,255,0.1);border:1px solid rgba(77,142,255,0.3);color:#4d8eff;'
        'letter-spacing:0.5px">LIVE TRACKER</span></div>',
        unsafe_allow_html=True,
    )

st.markdown("")

# ── KPI row ──
k1, k2, k3, k4, k5 = st.columns(5)
k1.metric("Total Assessments", f"{total:,}")
k2.metric("Pass Rate", f"{opr}%")
k3.metric("Passed", f"{total_p:,}")
k4.metric("Failed", f"{total_f:,}")
k5.metric("Locations", f"{len(data['locations'])}")

st.markdown("")

# ──────────────────────────────────────────────
# TABS
# ──────────────────────────────────────────────
tab_overview, tab_timeline, tab_locations, tab_failures, tab_assessors = st.tabs(
    ["📊 Overview", "📈 Timeline", "📍 Locations", "⚠️ Failure Analysis", "👤 Assessors"]
)

# ═══════════════════════════════════════════════
# TAB: OVERVIEW
# ═══════════════════════════════════════════════
with tab_overview:
    c1, c2 = st.columns(2)

    with c1:
        st.markdown('<p class="section-label">Pass vs Fail by Stage</p>', unsafe_allow_html=True)
        fig = go.Figure()
        stages = [STAGE_LABELS[s] for s in range(1, 7)]
        fig.add_trace(go.Bar(x=stages, y=[S[s]["passed"] for s in range(1, 7)],
                             name="Passed", marker_color=COLORS["pass_"]))
        fig.add_trace(go.Bar(x=stages, y=[S[s]["failed"] for s in range(1, 7)],
                             name="Failed", marker_color=COLORS["fail"]))
        fig.update_layout(**PLOTLY_LAYOUT, barmode="group", bargap=0.3, height=380)
        st.plotly_chart(fig, use_container_width=True)

    with c2:
        st.markdown('<p class="section-label">Pass Rate by Stage</p>', unsafe_allow_html=True)
        rates = [round(S[s]["passed"] / S[s]["total"] * 100, 1) if S[s]["total"] else 0 for s in range(1, 7)]
        colors = [COLORS["pass_"] if r >= 80 else COLORS["amber"] if r >= 70 else COLORS["fail"] for r in rates]
        fig2 = go.Figure(go.Bar(
            x=stages, y=rates, marker_color=colors,
            text=[f"{r}%" for r in rates], textposition="outside",
            textfont=dict(color="#e8edf5", size=14, family="JetBrains Mono"),
        ))
        fig2.update_layout(**PLOTLY_LAYOUT, height=380, showlegend=False,
                           yaxis=dict(**PLOTLY_LAYOUT["yaxis"], range=[0, 105], ticksuffix="%"))
        st.plotly_chart(fig2, use_container_width=True)

    # Stage breakdown table
    st.markdown('<p class="section-label">Stage Breakdown</p>', unsafe_allow_html=True)
    table_data = []
    for s in range(1, 7):
        d = S[s]
        pr = round(d["passed"] / d["total"] * 100, 1) if d["total"] else 0
        fr = round(d["failed"] / d["total"] * 100, 1) if d["total"] else 0
        table_data.append({
            "Stage": STAGE_LABELS[s],
            "Total": f"{d['total']:,}",
            "Passed ✅": f"{d['passed']:,}",
            "Failed ❌": f"{d['failed']:,}",
            "Pass Rate": f"{pr}%",
            "Fail Rate": f"{fr}%",
        })
    st.dataframe(table_data, use_container_width=True, hide_index=True)


# ═══════════════════════════════════════════════
# TAB: TIMELINE
# ═══════════════════════════════════════════════
with tab_timeline:
    months = list(T.keys())
    t_passed = [T[m]["passed"] for m in months]
    t_failed = [T[m]["failed"] for m in months]
    t_total = [T[m]["total"] for m in months]
    t_rate = [round(T[m]["passed"] / T[m]["total"] * 100, 1) if T[m]["total"] else 0 for m in months]

    st.markdown('<p class="section-label">Monthly Assessment Volume</p>', unsafe_allow_html=True)
    fig_tl = go.Figure()
    fig_tl.add_trace(go.Bar(x=months, y=t_passed, name="Passed", marker_color=COLORS["pass_"]))
    fig_tl.add_trace(go.Bar(x=months, y=t_failed, name="Failed", marker_color=COLORS["fail"]))
    fig_tl.update_layout(**PLOTLY_LAYOUT, barmode="stack", height=360)
    st.plotly_chart(fig_tl, use_container_width=True)

    c_tl1, c_tl2 = st.columns(2)
    with c_tl1:
        st.markdown('<p class="section-label">Pass Rate Trend</p>', unsafe_allow_html=True)
        fig_line = go.Figure(go.Scatter(
            x=months, y=t_rate, mode="lines+markers",
            line=dict(color=COLORS["accent"], width=3, shape="spline"),
            marker=dict(size=9, color=COLORS["accent"], line=dict(color="#050a18", width=2)),
            fill="tozeroy", fillcolor="rgba(77,142,255,0.06)",
        ))
        fig_line.update_layout(**PLOTLY_LAYOUT, height=320, showlegend=False,
                               yaxis=dict(**PLOTLY_LAYOUT["yaxis"], range=[0, 105], ticksuffix="%"))
        st.plotly_chart(fig_line, use_container_width=True)

    with c_tl2:
        st.markdown('<p class="section-label">Monthly Totals</p>', unsafe_allow_html=True)
        fig_tot = go.Figure(go.Bar(
            x=months, y=t_total,
            marker_color="rgba(77,142,255,0.5)",
            text=[f"{v:,}" for v in t_total], textposition="outside",
            textfont=dict(color="#7a8ba8", size=10, family="JetBrains Mono"),
        ))
        fig_tot.update_layout(**PLOTLY_LAYOUT, height=320, showlegend=False)
        st.plotly_chart(fig_tot, use_container_width=True)


# ═══════════════════════════════════════════════
# TAB: LOCATIONS
# ═══════════════════════════════════════════════
with tab_locations:
    locs = data["locations"]
    loc_names = list(locs.keys())
    loc_vals = list(locs.values())

    c_loc1, c_loc2 = st.columns(2)
    with c_loc1:
        st.markdown('<p class="section-label">Assessments by Location</p>', unsafe_allow_html=True)
        fig_loc = go.Figure(go.Bar(
            y=loc_names[::-1], x=loc_vals[::-1], orientation="h",
            marker_color=LOC_COLORS[:len(loc_names)][::-1],
            text=[f"{v:,}" for v in loc_vals[::-1]], textposition="outside",
            textfont=dict(color="#e8edf5", size=12, family="JetBrains Mono"),
        ))
        fig_loc.update_layout(**PLOTLY_LAYOUT, height=360,
                              margin=dict(**PLOTLY_LAYOUT["margin"], l=140), showlegend=False)
        st.plotly_chart(fig_loc, use_container_width=True)

    with c_loc2:
        st.markdown('<p class="section-label">Distribution</p>', unsafe_allow_html=True)
        fig_loc_pie = go.Figure(go.Pie(
            labels=loc_names, values=loc_vals, hole=0.5,
            marker=dict(colors=LOC_COLORS[:len(loc_names)]),
            textinfo="label+percent",
            textfont=dict(color="#e8edf5", size=11),
        ))
        fig_loc_pie.update_layout(**PLOTLY_LAYOUT, height=380, showlegend=False)
        st.plotly_chart(fig_loc_pie, use_container_width=True)


# ═══════════════════════════════════════════════
# TAB: FAILURE ANALYSIS
# ═══════════════════════════════════════════════
with tab_failures:
    fs = data["fail_summary"]
    fn = data["fail_names"]
    available = sorted(fs.keys())

    if not available:
        st.info("No detailed failure reasons have been recorded yet.", icon="ℹ️")
    else:
        st.markdown('<p class="section-label">Select Stage</p>', unsafe_allow_html=True)
        stage_cols = st.columns(6)
        selected_stage = None
        for i, s in enumerate(range(1, 7)):
            with stage_cols[i]:
                disabled = s not in available
                label = f"Stage {s}" + (" 🔒" if disabled else "")
                if st.button(label, key=f"fail_s{s}", disabled=disabled, use_container_width=True):
                    st.session_state["fail_stage"] = s

        sel = st.session_state.get("fail_stage", available[0] if available else None)

        if sel and sel in fs:
            reasons = fs[sel]
            reason_labels = [r[0] for r in reasons]
            reason_counts = [r[1] for r in reasons]
            short_labels = [r[:55] + "..." if len(r) > 55 else r for r in reason_labels]

            c_f1, c_f2 = st.columns(2)
            with c_f1:
                st.markdown(f'<p class="section-label">Stage {sel} — Failure Reasons</p>', unsafe_allow_html=True)
                fig_fb = go.Figure(go.Bar(
                    y=short_labels[::-1], x=reason_counts[::-1], orientation="h",
                    marker_color=[REASON_COLORS[i % len(REASON_COLORS)] for i in range(len(reasons))][::-1],
                    text=reason_counts[::-1], textposition="outside",
                    textfont=dict(color="#e8edf5", size=12, family="JetBrains Mono"),
                    hovertext=reason_labels[::-1],
                ))
                fig_fb.update_layout(**PLOTLY_LAYOUT,
                                     height=max(340, len(reasons) * 44),
                                     margin=dict(**PLOTLY_LAYOUT["margin"], l=280),
                                     showlegend=False)
                st.plotly_chart(fig_fb, use_container_width=True)

            with c_f2:
                st.markdown(f'<p class="section-label">Reason Distribution</p>', unsafe_allow_html=True)
                fig_fp = go.Figure(go.Pie(
                    labels=short_labels, values=reason_counts,
                    marker=dict(colors=[REASON_COLORS[i % len(REASON_COLORS)] for i in range(len(reasons))]),
                    textinfo="percent",
                    textfont=dict(color="#e8edf5", size=11),
                    hovertext=reason_labels,
                ))
                fig_fp.update_layout(**PLOTLY_LAYOUT, height=400,
                                     legend=dict(font=dict(size=10, color="#7a8ba8")))
                st.plotly_chart(fig_fp, use_container_width=True)

            # Individual records table
            if sel in fn and fn[sel]:
                st.markdown(f'<p class="section-label">Individual Failure Records — Stage {sel}</p>', unsafe_allow_html=True)
                table = [{"Participant": e["name"], "Reason": e["reason"], "Comments": e["comments"]}
                         for e in fn[sel]]
                st.dataframe(table, use_container_width=True, hide_index=True)
        else:
            st.info("Select a stage above to view failure breakdown.", icon="👆")


# ═══════════════════════════════════════════════
# TAB: ASSESSORS
# ═══════════════════════════════════════════════
with tab_assessors:
    assessors = data["assessors"]
    a_names = [a["name"] for a in assessors[:12]]
    a_passed = [a["passed"] for a in assessors[:12]]
    a_failed = [a["failed"] for a in assessors[:12]]

    st.markdown('<p class="section-label">Assessor Volume (Top 12)</p>', unsafe_allow_html=True)
    fig_a = go.Figure()
    fig_a.add_trace(go.Bar(x=a_names, y=a_passed, name="Passed", marker_color=COLORS["pass_"]))
    fig_a.add_trace(go.Bar(x=a_names, y=a_failed, name="Failed", marker_color=COLORS["fail"]))
    fig_a.update_layout(**PLOTLY_LAYOUT, barmode="stack", height=380,
                        xaxis=dict(**PLOTLY_LAYOUT["xaxis"], tickangle=-30))
    st.plotly_chart(fig_a, use_container_width=True)

    st.markdown('<p class="section-label">Assessor Performance</p>', unsafe_allow_html=True)
    a_table = []
    for a in assessors[:12]:
        pr = round(a["passed"] / a["total"] * 100, 1) if a["total"] else 0
        a_table.append({
            "Assessor": a["name"],
            "Total": f"{a['total']:,}",
            "Passed ✅": f"{a['passed']:,}",
            "Failed ❌": f"{a['failed']:,}",
            "Pass Rate": f"{pr}%",
        })
    st.dataframe(a_table, use_container_width=True, hide_index=True)


# ── Footer ──
st.markdown("---")
st.markdown(
    '<p style="text-align:center;font-size:11px;color:#4a5d7a">'
    'SwimSafer NYC Assessment Tracker — Powered by Streamlit</p>',
    unsafe_allow_html=True,
)

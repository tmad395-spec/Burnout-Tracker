"""
Burnout Tracker
Run with:  streamlit run app.py
"""

import io
import os
import time
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# ----------------------------------------------------------------- CONFIG
st.set_page_config(
    page_title="Burnout Tracker",
    page_icon="🔥",
    layout="wide",
    initial_sidebar_state="expanded",
)

ALERT_COLORS = {
    "CRITICAL": "#D64545",
    "SEVERE":   "#E8843C",
    "MODERATE": "#E8C13C",
    "WATCH":    "#E8D97A",
    "OK":       "#4CAF7D",
    "N/A":      "#B7B7B7",
}
ALERT_ORDER = ["CRITICAL", "SEVERE", "MODERATE", "WATCH", "OK", "N/A"]

CSS = """
<style>
.stApp { background-color: #0E1117; }
.metric-card {
    background: #171B24;
    border: 1px solid #262B36;
    border-radius: 12px;
    padding: 18px 20px;
    text-align: center;
}
.metric-card h1 { margin: 0; font-size: 2.4rem; }
.metric-card p { margin: 4px 0 0 0; color: #9AA3B2; font-size: 0.85rem; text-transform: uppercase; letter-spacing: 0.05em;}
.alert-card {
    border-radius: 10px;
    padding: 14px 18px;
    margin-bottom: 10px;
    border-left: 6px solid;
}
.alert-title { font-weight: 700; font-size: 1.05rem; margin-bottom: 2px; }
.alert-sub { font-size: 0.88rem; opacity: 0.92; }
.section-title {
    font-size: 1.3rem; font-weight: 700; margin-top: 1.2rem; margin-bottom: 0.4rem;
    border-bottom: 2px solid #262B36; padding-bottom: 6px;
}
.badge {
    display:inline-block; padding: 2px 10px; border-radius: 999px;
    font-size: 0.75rem; font-weight: 700; color: #10131A;
}
.small-note { color: #9AA3B2; font-size: 0.82rem; }
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)


# ----------------------------------------------------------------- DATA LOADING
@st.cache_data(show_spinner=False)
def load_workbook(file_bytes: bytes):
    xls = pd.ExcelFile(io.BytesIO(file_bytes), engine="openpyxl")

    def sheet(name, skiprows=0):
        return pd.read_excel(xls, sheet_name=name, skiprows=skiprows)

    data = {}
    data["summary"] = sheet("Summary", skiprows=2)
    data["tracker"] = sheet("Burnout Tracker", skiprows=0)
    data["workload"] = sheet("Workload Indicator", skiprows=3)
    data["daily_notif"] = sheet("Daily Skill Notifications", skiprows=4)
    data["daily_raw"] = sheet("Daily Task Data (FAKE)", skiprows=3)
    data["additional"] = sheet("Additional Data (FAKE)", skiprows=3)
    data["save_rates"] = sheet("Agent Save Rates", skiprows=0)

    for key in ("tracker", "workload", "daily_notif", "daily_raw", "additional", "save_rates"):
        data[key] = data[key].dropna(how="all")
    data["summary"] = data["summary"].dropna(subset=["Agent"])

    # drop stray "Unnamed: N" columns picked up from hidden helper cells
    for key in data:
        data[key] = data[key].loc[:, ~data[key].columns.astype(str).str.startswith("Unnamed")]

    return data


def badge_html(alert: str) -> str:
    color = ALERT_COLORS.get(str(alert), "#666")
    text_color = "#10131A" if alert not in ("CRITICAL",) else "#FFFFFF"
    return f'<span class="badge" style="background:{color};color:{text_color};">{alert}</span>'


def _styler_map(styler, func, subset):
    """Compatibility shim: pandas >=2.1 renamed Styler.applymap to Styler.map."""
    if hasattr(styler, "map"):
        return styler.map(func, subset=subset)
    return styler.applymap(func, subset=subset)


def style_alert_col(df: pd.DataFrame, col: str):
    def _color(v):
        c = ALERT_COLORS.get(str(v), "")
        text = "#FFFFFF" if v == "CRITICAL" else "#10131A"
        return f"background-color: {c}; color: {text}; font-weight: 600;" if c else ""
    return _styler_map(df.style, _color, [col])


# ----------------------------------------------------------------- SIDEBAR / SOURCE FILE
st.sidebar.title("🔥 Burnout Tracker")

DEFAULT_PATH = os.path.join(os.path.dirname(__file__), "agent_save_rates_tracker.xlsx")

st.sidebar.markdown("**Live workbook path**")
live_path = st.sidebar.text_input(
    "File path on this computer",
    value=DEFAULT_PATH,
    help=(
        "Point this at the real workbook — a local file, or a folder that syncs with "
        "OneDrive/SharePoint, or a mapped network drive. Every time you click Refresh, "
        "the app re-reads whatever is currently saved at this path — no re-upload needed."
    ),
)
refresh = st.sidebar.button("🔄 Refresh data", use_container_width=True)
auto_refresh = st.sidebar.checkbox("Auto-refresh every 60s", value=False)

with st.sidebar.expander("Or upload a file instead"):
    uploaded = st.file_uploader("Upload workbook (.xlsx)", type=["xlsx"], label_visibility="collapsed")

if uploaded is not None:
    file_bytes = uploaded.read()
    source_label = f"uploaded file: {uploaded.name}"
elif live_path and os.path.exists(live_path):
    with open(live_path, "rb") as f:
        file_bytes = f.read()
    mtime = time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(os.path.getmtime(live_path)))
    source_label = f"live file: {live_path}"
    st.sidebar.caption(f"File last modified: {mtime}")
else:
    st.sidebar.error(f"Can't find a file at:\n{live_path}\n\nCheck the path, or upload a file instead.")
    st.stop()

if refresh:
    load_workbook.clear()

data = load_workbook(file_bytes)

if auto_refresh and uploaded is None:
    st.sidebar.caption(f"Auto-refreshing… last checked {time.strftime('%H:%M:%S')}")
    time.sleep(60)
    load_workbook.clear()
    st.rerun()

page = st.sidebar.radio(
    "View",
    ["🏠 Home", "📆 Overall Tracking", "🗓️ Daily Tracking"],
)
st.sidebar.markdown("---")
st.sidebar.markdown(
    '<span class="small-note">Attendance, Handle Time, Tasks Handled, and Daily Skill data are '
    'demo/fabricated figures. Save Rate & Productivity are your real uploaded data.</span>',
    unsafe_allow_html=True,
)


# =================================================================== HOME
if page == "🏠 Home":
    st.title("Burnout Tracker — Command Center")
    st.caption("Live read on who needs attention right now, and why.")

    summary = data["summary"].copy()
    tracker = data["tracker"].copy()
    daily = data["daily_notif"].copy()

    n_agents = summary["Agent"].nunique()
    n_critical = (summary["Overall Alert"] == "CRITICAL").sum()
    n_severe = (summary["Overall Alert"] == "SEVERE").sum()
    n_watch_plus = summary["Overall Alert"].isin(["WATCH", "MODERATE", "SEVERE", "CRITICAL"]).sum()
    n_daily_alerts = daily[~daily["Alert"].isin(["OK", "N/A"])].shape[0] if "Alert" in daily else 0

    c1, c2, c3, c4, c5 = st.columns(5)
    for col, label, value, color in [
        (c1, "Agents Tracked", n_agents, "#5B8DEF"),
        (c2, "Critical", n_critical, ALERT_COLORS["CRITICAL"]),
        (c3, "Severe", n_severe, ALERT_COLORS["SEVERE"]),
        (c4, "Watch or Worse", n_watch_plus, ALERT_COLORS["WATCH"]),
        (c5, "Today's Skill Alerts", n_daily_alerts, "#8B5BEF"),
    ]:
        col.markdown(
            f'<div class="metric-card"><h1 style="color:{color}">{value}</h1>'
            f'<p>{label}</p></div>',
            unsafe_allow_html=True,
        )

    st.markdown('<div class="section-title">🚨 Critical Alerts — Overall Burnout</div>', unsafe_allow_html=True)
    critical_rows = summary[summary["Overall Alert"] == "CRITICAL"]
    if critical_rows.empty:
        st.success("No agents are currently at CRITICAL overall burnout risk.")
    else:
        for _, row in critical_rows.iterrows():
            st.markdown(
                f'<div class="alert-card" style="background:#2A1414; border-color:{ALERT_COLORS["CRITICAL"]};">'
                f'<div class="alert-title" style="color:{ALERT_COLORS["CRITICAL"]}">🔴 {row["Agent"]} — CRITICAL</div>'
                f'<div class="alert-sub">{row["Flagged Metrics"]}</div></div>',
                unsafe_allow_html=True,
            )

    st.markdown('<div class="section-title">🗓️ Critical — Today\'s Skill-Area Struggles</div>', unsafe_allow_html=True)
    daily_critical = daily[daily["Alert"] == "CRITICAL"] if "Alert" in daily else pd.DataFrame()
    if daily_critical.empty:
        st.success("No task type is showing a CRITICAL same-day gap right now.")
    else:
        for _, row in daily_critical.iterrows():
            gap_pct = f'{row["Gap vs Own Day"]*100:.1f}%'
            st.markdown(
                f'<div class="alert-card" style="background:#2A1414; border-color:{ALERT_COLORS["CRITICAL"]};">'
                f'<div class="alert-title" style="color:{ALERT_COLORS["CRITICAL"]}">🔴 {row["Agent"]} — {row["Task Type"]}</div>'
                f'<div class="alert-sub">{gap_pct} below their own day\'s average — consider rerouting or coaching on this task type.</div></div>',
                unsafe_allow_html=True,
            )

    st.markdown('<div class="section-title">Overall Alert by Agent</div>', unsafe_allow_html=True)
    order_map = {a: i for i, a in enumerate(ALERT_ORDER)}
    summary["_order"] = summary["Overall Alert"].map(order_map)
    plot_df = summary.sort_values("_order")
    fig = go.Figure()
    fig.add_trace(go.Bar(
        x=plot_df["Agent"],
        y=[5 - order_map[a] for a in plot_df["Overall Alert"]],
        marker_color=[ALERT_COLORS.get(a, "#666") for a in plot_df["Overall Alert"]],
        text=plot_df["Overall Alert"],
        textposition="outside",
        hovertext=plot_df["Flagged Metrics"],
        hoverinfo="text",
    ))
    fig.update_layout(
        template="plotly_dark",
        yaxis=dict(showticklabels=False, title=""),
        xaxis=dict(title=""),
        height=380,
        margin=dict(t=10, b=10),
        showlegend=False,
    )
    st.plotly_chart(fig, use_container_width=True)


# =================================================================== OVERALL TRACKING
elif page == "📆 Overall Tracking":
    st.title("📆 Overall Tracking")
    st.caption("Month-over-month view: current month vs. each agent's own rolling baseline.")

    tab1, tab2, tab3 = st.tabs(["📊 Burnout Detail", "📈 Workload Indicator", "🗂️ Raw Data"])

    with tab1:
        tracker = data["tracker"].copy()

        agents = sorted(tracker["Agent"].dropna().unique())
        pick = st.multiselect("Filter by agent", agents, default=agents)
        filtered = tracker[tracker["Agent"].isin(pick)]

        st.markdown('<div class="section-title">Adverse Change by Metric</div>', unsafe_allow_html=True)
        chart_df = filtered.copy()
        chart_df = chart_df[chart_df["Adverse Change"].apply(lambda v: isinstance(v, (int, float)) and not pd.isna(v))]
        if not chart_df.empty:
            fig2 = px.bar(
                chart_df, x="Metric", y="Adverse Change", color="Alert", facet_col="Agent", facet_col_wrap=4,
                color_discrete_map=ALERT_COLORS, height=550,
            )
            fig2.update_layout(template="plotly_dark", margin=dict(t=40))
            fig2.update_xaxes(tickangle=45)
            st.plotly_chart(fig2, use_container_width=True)
        else:
            st.info("No numeric data to chart for this selection.")

        st.markdown('<div class="section-title">Detail Table</div>', unsafe_allow_html=True)
        st.dataframe(style_alert_col(filtered, "Alert"), use_container_width=True, height=420)

    with tab2:
        st.caption("Tracked separately from burnout — a rise can mean strong output OR a growing load, not necessarily burnout.")
        workload = data["workload"].copy()

        fig4 = go.Figure()
        fig4.add_trace(go.Bar(name="Baseline", x=workload["Agent"], y=workload["Baseline Tasks Handled"], marker_color="#5B8DEF"))
        fig4.add_trace(go.Bar(name="Current", x=workload["Agent"], y=workload["Current Tasks Handled"], marker_color="#8B5BEF"))
        fig4.update_layout(template="plotly_dark", barmode="group", height=420, margin=dict(t=10))
        st.plotly_chart(fig4, use_container_width=True)

        dir_colors = {"Rising workload": "#E8843C", "Declining workload": "#5B8DEF", "Stable": "#4CAF7D", "N/A": "#B7B7B7"}

        def _dir_color(v):
            c = dir_colors.get(str(v), "")
            return f"background-color: {c}; color: #10131A; font-weight:600;" if c else ""

        st.markdown('<div class="section-title">Detail</div>', unsafe_allow_html=True)
        st.dataframe(_styler_map(workload.style, _dir_color, ["Direction"]), use_container_width=True, height=340)

    with tab3:
        st.caption("Source data behind the monthly tabs. Save Rate/Productivity is real; the rest is demo data.")
        with st.expander("Agent Save Rates (real data)", expanded=True):
            st.dataframe(data["save_rates"], use_container_width=True, height=320)
        with st.expander("Additional Data — Attendance / Handle Time / Tasks (FAKE)"):
            st.dataframe(data["additional"], use_container_width=True, height=320)


# =================================================================== DAILY TRACKING
elif page == "🗓️ Daily Tracking":
    st.title("🗓️ Daily Tracking")
    st.caption("Same-day comparisons only — never mixed with the monthly baseline view above.")

    tab1, tab2 = st.tabs(["🚨 Skill Alerts", "🗂️ Raw Data"])

    with tab1:
        daily = data["daily_notif"].copy()

        n_alerts = daily[~daily["Alert"].isin(["OK", "N/A"])].shape[0]
        st.markdown(
            f'<div class="metric-card" style="max-width:260px;"><h1 style="color:{ALERT_COLORS["CRITICAL"]}">{n_alerts}</h1>'
            f'<p>Alerts Today</p></div>', unsafe_allow_html=True
        )

        st.markdown('<div class="section-title">Gap vs. Own Day Average — Heatmap</div>', unsafe_allow_html=True)
        pivot = daily.pivot_table(index="Agent", columns="Task Type", values="Gap vs Own Day", aggfunc="first")
        fig3 = px.imshow(
            pivot, color_continuous_scale=["#4CAF7D", "#E8D97A", "#E8843C", "#D64545"],
            aspect="auto", labels=dict(color="Gap"),
        )
        fig3.update_layout(template="plotly_dark", height=400, margin=dict(t=10))
        st.plotly_chart(fig3, use_container_width=True)

        st.markdown('<div class="section-title">Full Notification Table</div>', unsafe_allow_html=True)
        st.dataframe(style_alert_col(daily, "Alert"), use_container_width=True, height=420)

    with tab2:
        st.caption("Daily task-type data behind the Skill Alerts tab. All fabricated demo data.")
        with st.expander("Daily Task Data by Cohort (FAKE)", expanded=True):
            st.dataframe(data["daily_raw"], use_container_width=True, height=400)

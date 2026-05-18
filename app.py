"""
Server Room Temperature Monitor
Streamlit dashboard for RC-5 temperature data logger exports.

Supports multiple .xlsx files in the Data/ folder — older files provide
historical context; all are combined and deduplicated automatically.

Run:
    streamlit run app.py
"""

import re
import streamlit as st
import pandas as pd
import altair as alt
from pathlib import Path

# ─────────────────────────────────────────────
# Page configuration
# ─────────────────────────────────────────────
st.set_page_config(
    page_title="Server Room Temperature Monitor",
    page_icon="🌡️",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ─────────────────────────────────────────────
# Constants
# ─────────────────────────────────────────────
DATA_DIR = Path(__file__).parent / "Data"
DAY_ORDER = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]


# ─────────────────────────────────────────────
# Data loading helpers
# ─────────────────────────────────────────────
def _parse_alarm_thresholds(xl_file: Path) -> dict:
    """
    Read the Summary sheet of a logger file and extract alarm thresholds.
    Returns a dict with keys 'high' and 'low' (floats, with sensible defaults).
    """
    thresholds = {"high": 25.0, "low": 0.0}
    try:
        df_summary = pd.read_excel(xl_file, sheet_name="Summary", header=None)
        for _, row in df_summary.iterrows():
            cell = str(row.iloc[0]) if pd.notna(row.iloc[0]) else ""
            # Match patterns like "H1: Above:    25.0°C" or "L1: Below:    0.0°C"
            m_high = re.search(r"H\d.*?:\s*([\d.]+)", cell)
            m_low  = re.search(r"L\d.*?:\s*([\d.]+)", cell)
            if m_high:
                thresholds["high"] = float(m_high.group(1))
            if m_low:
                thresholds["low"] = float(m_low.group(1))
    except Exception:
        pass
    return thresholds


def _parse_device_info(xl_file: Path) -> dict:
    """Extract model, S/N, and logging interval from the Summary sheet."""
    info = {"model": "RC-5", "sn": "—", "interval": "15m"}
    try:
        df_summary = pd.read_excel(xl_file, sheet_name="Summary", header=None)
        for _, row in df_summary.iterrows():
            label = str(row.iloc[0]) if pd.notna(row.iloc[0]) else ""
            val   = str(row.iloc[1]) if len(row) > 1 and pd.notna(row.iloc[1]) else ""
            if label.strip() == "Model":
                info["model"] = val.strip()
            elif label.strip() == "S/N":
                info["sn"] = val.strip()
            elif label.strip() == "Logging Interval":
                info["interval"] = val.strip()
    except Exception:
        pass
    return info


@st.cache_data(show_spinner="Loading temperature data…")
def load_all_data(data_dir: str) -> pd.DataFrame:
    """
    Scan *data_dir* for .xlsx files sorted by filename (oldest first),
    read the 'List' sheet from each, and return a combined, deduplicated
    DataFrame with derived time columns.
    """
    files = sorted(Path(data_dir).glob("*.xlsx"))
    if not files:
        return pd.DataFrame()

    frames = []
    for f in files:
        try:
            df = pd.read_excel(
                f,
                sheet_name="List",
                header=0,
                usecols=[0, 1, 2],
                engine="openpyxl",
            )
            df.columns = ["No", "Time", "Temperature"]
            df = df.dropna(subset=["Time"])
            # Normalise temperature (strip any stray °C suffix)
            df["Temperature"] = (
                df["Temperature"]
                .astype(str)
                .str.replace("°C", "", regex=False)
                .str.strip()
            )
            df["Temperature"] = pd.to_numeric(df["Temperature"], errors="coerce")
            df["SourceFile"] = f.name
            frames.append(df)
        except Exception as e:
            st.warning(f"⚠️ Could not read **{f.name}**: {e}")

    if not frames:
        return pd.DataFrame()

    combined = pd.concat(frames, ignore_index=True)
    combined["Time"] = pd.to_datetime(combined["Time"], errors="coerce")
    combined = (
        combined
        .dropna(subset=["Time", "Temperature"])
        .drop_duplicates(subset=["Time"])
        .sort_values("Time")
        .reset_index(drop=True)
    )

    # Derived time features
    iso = combined["Time"].dt.isocalendar()
    combined["Year"]         = iso.year.astype(int)
    combined["ISOWeek"]      = iso.week.astype(int)
    combined["YearWeek"]     = combined["Time"].dt.strftime("%G-W%V")   # ISO year-week
    combined["DayOfWeek"]    = combined["Time"].dt.day_name()
    combined["DayOfWeekNum"] = combined["Time"].dt.dayofweek            # 0=Monday
    combined["Hour"]         = combined["Time"].dt.hour
    combined["Date"]         = combined["Time"].dt.date

    return combined


# ─────────────────────────────────────────────
# Load data
# ─────────────────────────────────────────────
df_all = load_all_data(str(DATA_DIR))

if df_all.empty:
    st.error(
        "No data found. Make sure your `.xlsx` logger files are in the `Data/` folder "
        "next to this script, and that `openpyxl` is installed in your virtual environment."
    )
    st.stop()

# Device info & alarm thresholds from the most-recent file
latest_file = sorted(DATA_DIR.glob("*.xlsx"))[-1]
device_info   = _parse_device_info(latest_file)
auto_thresholds = _parse_alarm_thresholds(latest_file)


# ─────────────────────────────────────────────
# Sidebar — filters & settings
# ─────────────────────────────────────────────
with st.sidebar:
    st.title("🌡️ Server Room Monitor")
    st.caption(
        f"**Device:** {device_info['model']}  |  "
        f"**S/N:** {device_info['sn']}  |  "
        f"**Interval:** {device_info['interval']}"
    )

    if st.button("🔄 Refresh Data", use_container_width=True, help="Clear the cache and reload data files"):
        load_all_data.clear()
        st.rerun()

    st.divider()

    # ── Week selector ──────────────────────────
    st.subheader("📅 Week")
    all_weeks = sorted(df_all["YearWeek"].unique())

    def _week_label(w: str) -> str:
        subset = df_all[df_all["YearWeek"] == w]
        start  = subset["Time"].min().strftime("%#d %b")
        end    = subset["Time"].max().strftime("%#d %b %Y")
        return f"{w}  ({start} – {end})"

    selected_week = st.selectbox(
        "Select week",
        options=all_weeks,
        index=len(all_weeks) - 1,       # default: most recent week
        format_func=_week_label,
        label_visibility="collapsed",
    )

    # ── Day-of-week selector ───────────────────
    st.subheader("📆 Day of Week")
    days_in_week = [
        d for d in DAY_ORDER
        if d in df_all[df_all["YearWeek"] == selected_week]["DayOfWeek"].unique()
    ]
    selected_days = st.multiselect(
        "Select day(s)",
        options=days_in_week,
        default=days_in_week,
        label_visibility="collapsed",
    )

    # ── Alarm thresholds ──────────────────────
    st.divider()
    st.subheader("⚠️ Alarm Thresholds")
    high_alarm = st.number_input(
        "High alarm (°C)", value=30.0, step=0.5, format="%.1f",
        help="Temperatures above this indicate server stress (logger hardware alarm is separate at 25 °C)"
    )
    low_alarm = st.number_input(
        "Low alarm (°C)", value=auto_thresholds["low"], step=0.5, format="%.1f"
    )

    st.divider()
    data_range_str = (
        f"{df_all['Time'].min().strftime('%d %b %Y')} – "
        f"{df_all['Time'].max().strftime('%d %b %Y')}"
    )
    st.caption(f"**All data:** {data_range_str}")
    st.caption(f"**Total readings:** {len(df_all):,}")
    st.caption(f"**Weeks on record:** {len(all_weeks)}")
    source_files = df_all["SourceFile"].unique()
    st.caption(f"**Source files:** {len(source_files)}")


# ─────────────────────────────────────────────
# Filter to selection
# ─────────────────────────────────────────────
df_week = df_all[df_all["YearWeek"] == selected_week]
df_filtered = (
    df_week[df_week["DayOfWeek"].isin(selected_days)]
    if selected_days
    else df_week.iloc[0:0]   # empty if no days selected
)


# ─────────────────────────────────────────────
# Main page
# ─────────────────────────────────────────────
st.title(f"🌡️ Server Room Temperature — {_week_label(selected_week)}")

if df_filtered.empty:
    st.info("No data for the current selection. Choose at least one day in the sidebar.")
    st.stop()


# ── KPI row ───────────────────────────────────
kpi1, kpi2, kpi3, kpi4, kpi5, kpi6 = st.columns(6)

all_time_mean = df_all["Temperature"].mean()
all_time_min  = df_all["Temperature"].min()
all_time_max  = df_all["Temperature"].max()

sel_mean = df_filtered["Temperature"].mean()
sel_min  = df_filtered["Temperature"].min()
sel_max  = df_filtered["Temperature"].max()

alarm_count = int(
    ((df_filtered["Temperature"] > high_alarm) | (df_filtered["Temperature"] < low_alarm)).sum()
)

kpi1.metric("Readings",    f"{len(df_filtered):,}")
kpi2.metric("Min Temp",    f"{sel_min:.1f} °C",
            delta=f"{sel_min - all_time_min:+.1f} vs all-time", delta_color="off")
kpi3.metric("Max Temp",    f"{sel_max:.1f} °C",
            delta=f"{sel_max - all_time_max:+.1f} vs all-time", delta_color="off")
kpi4.metric("Mean Temp",   f"{sel_mean:.1f} °C",
            delta=f"{sel_mean - all_time_mean:+.1f} vs all-time", delta_color="inverse")
kpi5.metric("Alarm Breaches", alarm_count)
kpi6.metric("All-time Mean",  f"{all_time_mean:.1f} °C")

st.divider()


# ── 1. Temperature line chart ─────────────────
st.subheader("Temperature Over Time")

# Colour each day differently, add alarm rule lines
color_scale = alt.Color(
    "DayOfWeek:N",
    sort=DAY_ORDER,
    legend=alt.Legend(title="Day", orient="bottom", columns=7),
)

line_chart = (
    alt.Chart(df_filtered)
    .mark_line(strokeWidth=1.5)
    .encode(
        x=alt.X("Time:T", title="Date / Time",
                axis=alt.Axis(format="%a %d %b\n%H:%M", labelAngle=-30)),
        y=alt.Y("Temperature:Q", title="Temperature (°C)",
                scale=alt.Scale(zero=False)),
        color=color_scale,
        tooltip=[
            alt.Tooltip("Time:T", format="%a %d %b %H:%M", title="Time"),
            alt.Tooltip("Temperature:Q", format=".1f", title="Temp (°C)"),
            alt.Tooltip("DayOfWeek:N", title="Day"),
        ],
    )
)

alarm_pts = df_filtered[
    (df_filtered["Temperature"] > high_alarm) | (df_filtered["Temperature"] < low_alarm)
]
alarm_scatter = (
    alt.Chart(alarm_pts)
    .mark_point(color="red", size=40, shape="circle")
    .encode(
        x="Time:T",
        y="Temperature:Q",
        tooltip=[
            alt.Tooltip("Time:T", format="%a %d %b %H:%M", title="Time"),
            alt.Tooltip("Temperature:Q", format=".1f", title="Temp (°C)"),
        ],
    )
)

high_rule = (
    alt.Chart(pd.DataFrame({"y": [high_alarm]}))
    .mark_rule(color="red", strokeDash=[6, 3], strokeWidth=1.5)
    .encode(y=alt.Y("y:Q"), tooltip=alt.value(f"High alarm: {high_alarm} °C"))
)
low_rule = (
    alt.Chart(pd.DataFrame({"y": [low_alarm]}))
    .mark_rule(color="steelblue", strokeDash=[6, 3], strokeWidth=1.5)
    .encode(y=alt.Y("y:Q"), tooltip=alt.value(f"Low alarm: {low_alarm} °C"))
)

main_chart = (
    (line_chart + alarm_scatter + high_rule + low_rule)
    .properties(height=340)
    .interactive()
)
st.altair_chart(main_chart, use_container_width=True)


# ── 2. Daily summary  +  Hourly average ───────
col_left, col_right = st.columns([3, 2])

with col_left:
    st.subheader("Daily Min / Mean / Max")

    daily = (
        df_filtered
        .groupby(["Date", "DayOfWeek", "DayOfWeekNum"], as_index=False)
        .agg(Min=("Temperature", "min"),
             Mean=("Temperature", "mean"),
             Max=("Temperature", "max"),
             Readings=("Temperature", "count"))
    )
    daily["Mean"] = daily["Mean"].round(2)
    daily["DateStr"] = daily.apply(
        lambda r: f"{r['DayOfWeek'][:3]} {r['Date'].strftime('%d %b')}", axis=1
    )
    daily_sort = daily.sort_values("DayOfWeekNum")["DateStr"].tolist()

    daily_long = daily.melt(
        id_vars=["DateStr", "DayOfWeek", "Readings"],
        value_vars=["Min", "Mean", "Max"],
        var_name="Stat",
        value_name="Temp",
    )

    daily_chart = (
        alt.Chart(daily_long)
        .mark_bar(opacity=0.85)
        .encode(
            x=alt.X("DateStr:O", sort=daily_sort, title="Day"),
            y=alt.Y("Temp:Q", title="Temperature (°C)", scale=alt.Scale(zero=False)),
            xOffset=alt.XOffset("Stat:N", sort=["Min", "Mean", "Max"]),
            color=alt.Color(
                "Stat:N",
                sort=["Min", "Mean", "Max"],
                scale=alt.Scale(
                    domain=["Min", "Mean", "Max"],
                    range=["#5B9BD5", "#70AD47", "#ED7D31"],
                ),
                legend=alt.Legend(title="Stat", orient="bottom"),
            ),
            tooltip=[
                alt.Tooltip("DateStr:O", title="Date"),
                alt.Tooltip("Stat:N"),
                alt.Tooltip("Temp:Q", format=".1f", title="Temp (°C)"),
                alt.Tooltip("Readings:Q", title="Readings"),
            ],
        )
        .properties(height=280)
    )
    st.altair_chart(daily_chart, use_container_width=True)

with col_right:
    st.subheader("Hourly Average")

    hourly = (
        df_filtered
        .groupby("Hour", as_index=False)["Temperature"]
        .mean()
        .rename(columns={"Temperature": "AvgTemp"})
    )
    hourly["AvgTemp"] = hourly["AvgTemp"].round(2)
    hourly["Label"] = hourly["Hour"].apply(lambda h: f"{h:02d}:00")

    hourly_chart = (
        alt.Chart(hourly)
        .mark_bar(color="#5B9BD5")
        .encode(
            x=alt.X("Hour:O", title="Hour of Day",
                    axis=alt.Axis(labelExpr="datum.value + ':00'")),
            y=alt.Y("AvgTemp:Q", title="Avg Temp (°C)", scale=alt.Scale(zero=False)),
            tooltip=[
                alt.Tooltip("Label:N", title="Hour"),
                alt.Tooltip("AvgTemp:Q", format=".1f", title="Avg Temp (°C)"),
            ],
        )
        .properties(height=280)
    )
    # Add alarm threshold lines
    hourly_high = (
        alt.Chart(pd.DataFrame({"y": [high_alarm]}))
        .mark_rule(color="red", strokeDash=[5, 3])
        .encode(y="y:Q")
    )
    hourly_low = (
        alt.Chart(pd.DataFrame({"y": [low_alarm]}))
        .mark_rule(color="steelblue", strokeDash=[5, 3])
        .encode(y="y:Q")
    )
    st.altair_chart((hourly_chart + hourly_high + hourly_low), use_container_width=True)


# ── 3. Hour × Day heatmap ─────────────────────
st.subheader("Hour × Day Heatmap (Mean Temperature)")

heatmap_df = (
    df_filtered
    .groupby(["DayOfWeek", "DayOfWeekNum", "Hour"], as_index=False)["Temperature"]
    .mean()
    .rename(columns={"Temperature": "AvgTemp"})
)
heatmap_df["AvgTemp"] = heatmap_df["AvgTemp"].round(1)

heatmap = (
    alt.Chart(heatmap_df)
    .mark_rect()
    .encode(
        x=alt.X("Hour:O", title="Hour of Day",
                axis=alt.Axis(labelExpr="datum.value + ':00'", labelAngle=0)),
        y=alt.Y("DayOfWeek:O", title=None,
                sort=DAY_ORDER),
        color=alt.Color(
            "AvgTemp:Q",
            title="Avg Temp (°C)",
            scale=alt.Scale(scheme="orangered"),
            legend=None,
        ),
        tooltip=[
            alt.Tooltip("DayOfWeek:N", title="Day"),
            alt.Tooltip("Hour:O", title="Hour"),
            alt.Tooltip("AvgTemp:Q", format=".1f", title="Avg Temp (°C)"),
        ],
    )
    .properties(height=220)
)
text_overlay = (
    alt.Chart(heatmap_df)
    .mark_text(fontSize=9, fontWeight="bold")
    .encode(
        x=alt.X("Hour:O"),
        y=alt.Y("DayOfWeek:O", sort=DAY_ORDER),
        text=alt.Text("AvgTemp:Q", format=".1f"),
        color=alt.condition(
            alt.datum.AvgTemp > (heatmap_df["AvgTemp"].max() * 0.7),
            alt.value("white"),
            alt.value("black"),
        ),
    )
)
st.altair_chart((heatmap + text_overlay).properties(height=220), use_container_width=True)


# ── 4. Historical weekly trend ────────────────
st.subheader("📈 Historical Weekly Trend")

weekly = (
    df_all
    .groupby("YearWeek", as_index=False)["Temperature"]
    .agg(Mean="mean", Min="min", Max="max")
)
weekly["Mean"] = weekly["Mean"].round(2)
weekly["Selected"] = weekly["YearWeek"] == selected_week

trend_band = (
    alt.Chart(weekly)
    .mark_area(opacity=0.15, color="#1f77b4")
    .encode(
        x=alt.X("YearWeek:O", title="ISO Week",
                axis=alt.Axis(labelAngle=-45)),
        y=alt.Y("Min:Q", title="Temperature (°C)", scale=alt.Scale(zero=False)),
        y2=alt.Y2("Max:Q"),
    )
)
trend_line = (
    alt.Chart(weekly)
    .mark_line(color="#1f77b4", strokeWidth=2)
    .encode(
        x="YearWeek:O",
        y=alt.Y("Mean:Q", scale=alt.Scale(zero=False)),
        tooltip=[
            alt.Tooltip("YearWeek:O", title="Week"),
            alt.Tooltip("Mean:Q", format=".1f", title="Mean Temp (°C)"),
            alt.Tooltip("Min:Q",  format=".1f", title="Min (°C)"),
            alt.Tooltip("Max:Q",  format=".1f", title="Max (°C)"),
        ],
    )
)
selected_rule = (
    alt.Chart(weekly[weekly["Selected"]])
    .mark_rule(color="orange", strokeWidth=2.5)
    .encode(x="YearWeek:O", tooltip=alt.value("Selected week"))
)
trend_pts = (
    alt.Chart(weekly)
    .mark_point(filled=True, size=50)
    .encode(
        x="YearWeek:O",
        y="Mean:Q",
        color=alt.condition(
            alt.datum.Selected,
            alt.value("orange"),
            alt.value("#1f77b4"),
        ),
        tooltip=[
            alt.Tooltip("YearWeek:O", title="Week"),
            alt.Tooltip("Mean:Q", format=".1f", title="Mean Temp (°C)"),
        ],
    )
)

# Annotation: AC timer fixed (~9 Mar 2026 = ISO week 2026-W11)
AC_FIX_WEEK = "2026-W11"
ac_fix_df = pd.DataFrame({"YearWeek": [AC_FIX_WEEK]})

ac_fix_rule = (
    alt.Chart(ac_fix_df)
    .mark_rule(color="#2ecc71", strokeWidth=2, strokeDash=[4, 3])
    .encode(
        x=alt.X("YearWeek:O"),
        tooltip=alt.value("AC timer fixed — 9 Mar 2026"),
    )
)
# Label sitting just above the band
ac_fix_label = (
    alt.Chart(ac_fix_df)
    .mark_text(
        text="AC timer fixed",
        align="left",
        dx=6,
        dy=-8,
        color="#2ecc71",
        fontSize=11,
        fontWeight="bold",
    )
    .encode(
        x=alt.X("YearWeek:O"),
        y=alt.value(10),   # fixed pixel position near the top of the chart
    )
)

history_chart = (
    (trend_band + trend_line + trend_pts + selected_rule + ac_fix_rule + ac_fix_label)
    .properties(height=240)
    .interactive()
)
st.altair_chart(history_chart, use_container_width=True)

# ── 5. Raw data expander ──────────────────────
with st.expander("🔍 Raw data for selected period"):
    display_df = df_filtered[["Time", "DayOfWeek", "Hour", "Temperature", "SourceFile"]].copy()
    display_df["Time"] = display_df["Time"].dt.strftime("%Y-%m-%d %H:%M")
    display_df["Temperature"] = display_df["Temperature"].round(1)
    st.dataframe(
        display_df.rename(columns={
            "Time": "Timestamp",
            "DayOfWeek": "Day",
            "Hour": "Hour",
            "Temperature": "Temp (°C)",
            "SourceFile": "Source File",
        }),
        use_container_width=True,
        hide_index=True,
    )

# Footer
st.caption(
    "💡 Use the sidebar to change week or day filters. "
    "Red dots on the line chart indicate alarm threshold breaches. "
    "The orange vertical line on the history chart marks the selected week."
)

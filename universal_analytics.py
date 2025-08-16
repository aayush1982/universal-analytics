# universal_analytics.py
# Streamlit app to upload Package data + Labour (DLR) data (with exactly two columns: Date & Labour)
# and reproduce the analytics you described.
# - Flexible mapping for Package data
# - DLR auto-detected as Date + Labour
# - Monthly & cumulative charts
# - Last-3-month productivity, predicted completion date
# - Downloadable HTML plots + merged monthly CSV

import io
import math
import pandas as pd
import numpy as np
import streamlit as st
import plotly.graph_objects as go
import plotly.express as px
from dateutil.relativedelta import relativedelta

st.set_page_config(page_title="Universal construction Data Analytics", layout="wide")
st.title("Universal construction Data Analytics")

# ----------------------------- Helpers -----------------------------
@st.cache_data(show_spinner=False)
def read_any_excel(file, sheet=None):
    """Read a single sheet reliably. If sheet is None/blank, read the first sheet.
    NOTE: pd.read_excel(sheet_name=None) returns a dict; we avoid that here."""
    if sheet:
        return pd.read_excel(file, sheet_name=sheet)
    else:
        return pd.read_excel(file, sheet_name=0)


def coerce_numeric(df: pd.DataFrame, cols):
    for c in cols:
        if c and c in df.columns:
            df[c] = pd.to_numeric(
                df[c].astype(str).str.replace(",", "", regex=False).str.strip(),
                errors='coerce'
            )
    return df


def guess_col(options, candidates):
    """Pick the first column in options that matches any candidate substring (case-insensitive)."""
    low = {c.lower(): c for c in options}
    for cand in candidates:
        for key, orig in low.items():
            if cand.lower() in key:
                return orig
    return None


def monthify(df: pd.DataFrame, date_col: str):
    df = df.copy()
    df[date_col] = pd.to_datetime(df[date_col], errors='coerce')
    df = df.dropna(subset=[date_col])
    df['Month'] = df[date_col].dt.to_period('M').dt.strftime('%Y-%m')
    return df


# ----------------------------- Sidebar: Uploads -----------------------------
with st.sidebar:
    st.header("1) Upload Data")
    pkg_file = st.file_uploader("Package data (Excel)", type=["xlsx", "xls"], key="pkg_upload")
    dlr_file = st.file_uploader("DLR (Date & Labour) (Excel)", type=["xlsx", "xls"], key="dlr_upload")

    st.header("2) Sheets (optional)")
    pkg_sheet = st.text_input("Package sheet (blank = first)", value="")
    dlr_sheet = st.text_input("DLR sheet (blank = first)", value="")

# Early exit if files missing
if not pkg_file or not dlr_file:
    st.info("Upload both Package and DLR Excel files to begin.")
    st.stop()

# ----------------------------- Load -----------------------------
try:
    pkg_df = read_any_excel(pkg_file, sheet=pkg_sheet.strip() or None)
except Exception as e:
    st.error(f"Failed to read Package file: {e}")
    st.stop()

try:
    dlr_df = read_any_excel(dlr_file, sheet=dlr_sheet.strip() or None)
except Exception as e:
    st.error(f"Failed to read DLR file: {e}")
    st.stop()

st.success("Files loaded.")

# ----------------------------- Column Mapping: Package -----------------------------
st.sidebar.header("3) Map Package Columns")
pkg_cols = pkg_df.columns.tolist()

# Smart guesses for common names
pkg_date_guess   = guess_col(pkg_cols, ["erection date", "date"])  # date for erected qty/weight
pkg_wt_guess     = guess_col(pkg_cols, ["erection weight", "weight erected", "weight (kg)"])
pkg_qty_guess    = guess_col(pkg_cols, ["erection qty", "erected qty", "qty erected"])
pkg_scope_wt_g   = guess_col(pkg_cols, ["total weight", "scope weight", "weight kg", "total wt"])  # scope
pkg_scope_qty_g  = guess_col(pkg_cols, ["total qty", "scope qty", "qty total"]) 

c1, c2 = st.sidebar.columns(2)
with c1:
    pkg_date_col = st.selectbox("Erection Date", [""] + pkg_cols, index=(pkg_cols.index(pkg_date_guess) + 1) if pkg_date_guess in pkg_cols else 0, key="pkg_date")
    pkg_wt_col   = st.selectbox("Erection Weight (KG)", [""] + pkg_cols, index=(pkg_cols.index(pkg_wt_guess) + 1) if pkg_wt_guess in pkg_cols else 0, key="pkg_wt")
    pkg_qty_col  = st.selectbox("Erection Qty (Nos)", [""] + pkg_cols, index=(pkg_cols.index(pkg_qty_guess) + 1) if pkg_qty_guess in pkg_cols else 0, key="pkg_qty")
with c2:
    pkg_scope_wt_col  = st.selectbox("Total Scope Weight (KG)", [""] + pkg_cols, index=(pkg_cols.index(pkg_scope_wt_g) + 1) if pkg_scope_wt_g in pkg_cols else 0, key="pkg_scope_wt")
    pkg_scope_qty_col = st.selectbox("Total Scope Qty (Nos)", [""] + pkg_cols, index=(pkg_cols.index(pkg_scope_qty_g) + 1) if pkg_scope_qty_g in pkg_cols else 0, key="pkg_scope_qty")

# Validate minimal columns
required_pkg = [pkg_date_col, pkg_wt_col]
if not all(required_pkg):
    st.error("At minimum, map 'Erection Date' and 'Erection Weight (KG)' in Package data.")
    st.stop()

# ----------------------------- Package: Clean & Prepare -----------------------------
pkg_df = pkg_df.copy()

# Numeric coercion for mapped numeric fields
pkg_df = coerce_numeric(pkg_df, [pkg_wt_col, pkg_qty_col, pkg_scope_wt_col, pkg_scope_qty_col])

# Convert to Month
pkg_df = monthify(pkg_df, pkg_date_col)

# Derived columns
pkg_df['Erection Weight MT'] = (pkg_df[pkg_wt_col] if pkg_wt_col else 0) / 1000
pkg_df['Erection Qty'] = pkg_df[pkg_qty_col] if (pkg_qty_col and pkg_qty_col in pkg_df.columns) else 0

# Monthly aggregation (erected)
mon_agg = pkg_df.groupby('Month', as_index=False).agg({
    'Erection Weight MT': 'sum',
    'Erection Qty': 'sum'
})

# Scope totals
total_scope_weight_mt = float(pkg_df[pkg_scope_wt_col].sum() / 1000) if pkg_scope_wt_col else float('nan')
total_scope_qty = float(pkg_df[pkg_scope_qty_col].sum()) if pkg_scope_qty_col else float('nan')

# Completed totals
total_completed_weight_mt = float(pkg_df['Erection Weight MT'].sum())
total_completed_qty = float(pkg_df['Erection Qty'].sum())

# ----------------------------- DLR: Auto-detect Date & Labour -----------------------------
# Expect exactly two columns: Date, Labour (case-insensitive)
dlr_cols = [c.strip() for c in dlr_df.columns.tolist()]
dlr_date_col = next((c for c in dlr_cols if "date" in c.lower()), None)
if not dlr_date_col:
    st.error("DLR file must have a 'Date' column.")
    st.stop()

other_cols = [c for c in dlr_cols if c != dlr_date_col]
if len(other_cols) != 1:
    st.error("DLR file must have exactly one non-Date column for Labour.")
    st.stop()

labour_col = other_cols[0]

# Normalize + numeric
_dl = dlr_df.rename(columns={dlr_date_col: "Date", labour_col: "Labour"}).copy()
_dl["Date"] = pd.to_datetime(_dl["Date"], errors="coerce")
_dl["Labour"] = pd.to_numeric(_dl["Labour"], errors="coerce").fillna(0).astype(float)
_dl = _dl.dropna(subset=["Date"])  # drop rows where Date could not be parsed

# Monthly average labour
_dl["Month"] = _dl["Date"].dt.to_period("M").dt.strftime("%Y-%m")
dlr_mon = _dl.groupby("Month", as_index=False)["Labour"].mean(numeric_only=True)

# ----------------------------- Merge & Derived Metrics -----------------------------
merged = pd.merge(mon_agg, dlr_mon, on='Month', how='left').sort_values('Month').reset_index(drop=True)
merged['Labour Count'] = merged['Labour'].fillna(0)

# Exclude current month for productivity-based prediction
current_month = pd.Timestamp.today().strftime('%Y-%m')
merged_full_months = merged[merged['Month'] != current_month].copy()
if merged_full_months.empty:
    merged_full_months = merged.copy()

# Monthly productivity (MT per labour)
merged_full_months['Monthly Productivity'] = merged_full_months.apply(
    lambda r: (r['Erection Weight MT'] / r['Labour Count']) if r['Labour Count'] and r['Labour Count'] > 0 else float('nan'),
    axis=1
)
last3_prod = merged_full_months['Monthly Productivity'].dropna().tail(3)
last3_prod_val = float(last3_prod.mean()) if not last3_prod.empty else float('nan')
last3_avg_mt = float(merged_full_months['Erection Weight MT'].dropna().tail(3).mean()) if not merged_full_months.empty else float('nan')

# Predict completion date
remaining_mt = (total_scope_weight_mt - total_completed_weight_mt) if not math.isnan(total_scope_weight_mt) else float('nan')
if not (math.isnan(remaining_mt) or math.isnan(last3_prod_val)) and last3_prod_val > 0:
    last3_labour_avg = merged_full_months['Labour Count'].dropna().tail(3).mean()
    man_months_needed = remaining_mt / last3_prod_val
    calendar_months = (man_months_needed / last3_labour_avg) if (last3_labour_avg and last3_labour_avg > 0) else float('nan')
    last_month_dt = pd.to_datetime(merged_full_months['Month'].max() or current_month, format='%Y-%m', errors='coerce')
    predicted_completion_dt = last_month_dt + relativedelta(months=+int(round(calendar_months))) if not math.isnan(calendar_months) else pd.NaT
    predicted_completion_str = predicted_completion_dt.strftime('%Y-%m') if pd.notna(predicted_completion_dt) else None
else:
    predicted_completion_str = None

# ----------------------------- KPIs -----------------------------
kp1, kp2, kp3, kp4 = st.columns(4)
with kp1:
    st.metric("Completed / Scope (MT)", f"{total_completed_weight_mt:.2f} / {0 if math.isnan(total_scope_weight_mt) else total_scope_weight_mt:.2f}")
with kp2:
    st.metric("Completed / Scope (Nos)", f"{int(total_completed_qty)} / {0 if math.isnan(total_scope_qty) else int(total_scope_qty)}")
with kp3:
    st.metric("Last 3 mo Avg MT", f"{0 if math.isnan(last3_avg_mt) else last3_avg_mt:.2f}")
with kp4:
    st.metric("Last 3 mo Productivity (MT/Lab)", f"{0 if math.isnan(last3_prod_val) else last3_prod_val:.2f}")

if predicted_completion_str:
    st.info(f"Predicted completion (based on last 3 full months): **{predicted_completion_str}**")

# ----------------------------- Controls -----------------------------
st.subheader("Chart Options")
cA, cB, cC = st.columns([1,1,1])
with cA:
    period = st.selectbox("Period", ["Last 6 Months", "Last 12 Months", "All Time"], index=1)
with cB:
    bar_color = st.color_picker("Bar Color", "#1f77b4")
with cC:
    show_values = st.checkbox("Show bar values", value=True)

# Period filter
def filter_period(df, month_col='Month', period_sel="All Time"):
    if df.empty:
        return df
    df = df.copy()
    df['__dt'] = pd.to_datetime(df[month_col] + "-01", errors='coerce')
    maxd = df['__dt'].max()
    if pd.isna(maxd):
        return df.drop(columns=['__dt'])
    if period_sel == "Last 6 Months":
        start = maxd - pd.DateOffset(months=6)
    elif period_sel == "Last 12 Months":
        start = maxd - pd.DateOffset(months=12)
    else:
        start = df['__dt'].min()
    out = df[(df['__dt'] >= start) & (df['__dt'] <= maxd)].drop(columns=['__dt'])
    return out

f_merged = filter_period(merged, 'Month', period)

# ----------------------------- Plot 1: Monthly (bar) + labour (line) -----------------------------
fig1 = go.Figure()
fig1.add_trace(go.Bar(
    x=f_merged['Month'],
    y=f_merged['Erection Weight MT'],
    text=[f"{v:.2f} MT" for v in f_merged['Erection Weight MT']] if show_values else None,
    textposition='inside',
    marker_color=bar_color,
    name="Erection Weight (MT)",
    yaxis='y1'
))

fig1.add_trace(go.Scatter(
    x=f_merged['Month'],
    y=f_merged['Labour Count'],
    mode='lines+markers+text',
    text=[f"{int(v) if pd.notna(v) else 0}" for v in f_merged['Labour Count']],
    textposition='top center',
    name='Average No. of Labourers',
    yaxis='y2',
    line=dict(width=3, dash='dash'),
))

# Predicted completion marker
if predicted_completion_str:
    fig1.add_shape(type='line', x0=predicted_completion_str, x1=predicted_completion_str, y0=0, y1=1, xref='x', yref='paper', line=dict(color='green', dash='dash'))
    fig1.add_annotation(x=predicted_completion_str, y=1, xref='x', yref='paper', text='Predicted Completion', showarrow=False, yanchor='bottom', font=dict(color='green'))

fig1.update_layout(
    title="Monthly Erection Weight vs Labour",
    xaxis=dict(title='Month'),
    yaxis=dict(title='Erection Weight (MT)', showgrid=False),
    yaxis2=dict(title='Average No. of Labourers', overlaying='y', side='right', showgrid=False),
    template='plotly_white'
)

st.plotly_chart(fig1, use_container_width=True)
st.download_button("Download Monthly Plot (HTML)", fig1.to_html(full_html=False), file_name="monthly_erection_vs_labour.html", mime="text/html", key="dl_plot1")

# ----------------------------- Plot 2: Cumulative -----------------------------
f2 = f_merged.copy()
f2['Cum Weight MT'] = f2['Erection Weight MT'].cumsum()
f2['Cum Labour'] = f2['Labour Count'].fillna(0).cumsum()

fig2 = go.Figure()
fig2.add_trace(go.Bar(
    x=f2['Month'],
    y=f2['Cum Weight MT'],
    text=[f"{v:.2f} MT" for v in f2['Cum Weight MT']] if show_values else None,
    textposition='inside',
    marker_color=bar_color,
    name='Cumulative Erection Weight (MT)',
    yaxis='y1'
))
fig2.add_trace(go.Scatter(
    x=f2['Month'],
    y=f2['Cum Labour'],
    mode='lines+markers+text',
    text=[f"{int(v)}" for v in f2['Cum Labour']],
    textposition='top center',
    name='Cumulative Labour',
    yaxis='y2'
))
fig2.update_layout(
    title='Cumulative Erection Weight & Labour',
    xaxis=dict(title='Month'),
    yaxis=dict(title='Cumulative Erection Weight (MT)', showgrid=False),
    yaxis2=dict(title='Cumulative Labour', overlaying='y', side='right', showgrid=False),
    template='plotly_white'
)

st.plotly_chart(fig2, use_container_width=True)
st.download_button("Download Cumulative Plot (HTML)", fig2.to_html(full_html=False), file_name="cumulative_erection_vs_labour.html", mime="text/html", key="dl_plot2")

# ----------------------------- Plot 3: Cumulative Productivity -----------------------------
cp = f_merged.copy()
cp['Cum Weight MT'] = cp['Erection Weight MT'].cumsum()
cp['Cum Labour'] = cp['Labour Count'].fillna(0).cumsum()
cp['Cum Productivity'] = cp.apply(lambda r: (r['Cum Weight MT'] / r['Cum Labour']) if r['Cum Labour'] > 0 else float('nan'), axis=1)

fig3 = px.line(cp, x='Month', y='Cum Productivity', title='Cumulative Productivity (MT per Labour)')
fig3.update_traces(mode='lines+markers')
fig3.update_layout(xaxis_title='Month', yaxis_title='Cumulative Productivity (MT/Labour)', template='plotly_white')

st.plotly_chart(fig3, use_container_width=True)
st.download_button("Download Productivity Plot (HTML)", fig3.to_html(full_html=False), file_name="cumulative_productivity.html", mime="text/html", key="dl_plot3")

# ----------------------------- Data Views & Export -----------------------------
with st.expander("View: Monthly Aggregated Data", expanded=False):
    st.dataframe(merged, use_container_width=True)

csv_buf = io.StringIO()
merged.to_csv(csv_buf, index=False)
st.download_button("Download Merged Monthly CSV", csv_buf.getvalue(), file_name="merged_monthly.csv", mime="text/csv", key="dl_csv")

# ----------------------------- Tips -----------------------------
st.caption(
    """
    Notes:
    - DLR file must contain exactly two columns: **Date** and **Labour** (any case). The app auto-detects them.
    - Package file must include at least an **Erection Date** and **Erection Weight (KG)** column. Qty/Scope columns are optional but recommended.
    - Current month is excluded from productivity-based prediction to avoid partial-month bias.
    """
)

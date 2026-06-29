from __future__ import annotations

from pathlib import Path
import base64
from typing import Dict, List, Optional, Tuple
import re
import time

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# =========================================================
# NEXTCARE COMBINED DASHBOARD
# - Task 1: Claims Performance Overview
# - Task 1: Data Validity & Claim Value Distribution
# - Task 2: Helpline Performance Overview
# =========================================================

APP_DIR = Path(__file__).parent
DATA_DIR = APP_DIR / "data"
CLAIMS_FILE = DATA_DIR / "claims" / "latest_claims.xlsx"
HELPLINE_FILE = DATA_DIR / "helpline" / "latest_helpline.xlsx"
LOGO_FILE = APP_DIR / "assets" / "nextcare_logo.png"

COLORS = {
    # Coolors palette: https://coolors.co/213471-b3bbce-3d4f84-eff0f4-71a2a4
    "navy_dark": "#213471",   # primary title / sidebar dark
    "muted": "#B3BBCE",       # soft secondary blue-gray
    "navy": "#3D4F84",        # KPI cards / secondary navy
    "bg": "#EFF0F4",          # main app background
    "card": "#EFF0F4",        # chart/card background
    "teal": "#71A2A4",        # chart bars/lines
    "teal_dark": "#71A2A4",
    "text": "#213471",
    "danger": "#213471",
    "shadow": "rgba(33, 52, 113, 0.18)",
}

st.set_page_config(
    page_title="Nextcare Combined Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ------------------------- CSS --------------------------
st.markdown(
    f"""
    <style>
        html, body, .stApp, [data-testid="stAppViewContainer"] {{
            background: {COLORS['bg']} !important;
            color: {COLORS['text']} !important;
        }}
        [data-testid="stHeader"] {{
            background: rgba(239,240,244,0.90) !important;
        }}
        [data-testid="stSidebar"] {{
            background: linear-gradient(180deg, {COLORS['navy_dark']} 0%, {COLORS['navy']} 100%) !important;
        }}
        [data-testid="stSidebar"] * {{
            color: {COLORS['bg']} !important;
        }}
        .block-container {{
            padding-top: 1.0rem;
            padding-bottom: 2rem;
            max-width: 1500px;
        }}
        .top-title {{
            text-align: center;
            font-weight: 800;
            color: {COLORS['navy_dark']};
            background: linear-gradient(180deg, {COLORS['bg']} 0%, {COLORS['muted']} 100%);
            border: 1px solid {COLORS['muted']};
            box-shadow: 3px 3px 8px {COLORS['shadow']};
            border-radius: 12px;
            padding: 10px 18px;
            margin-top: 4px;
            margin-bottom: 14px;
            font-size: 28px;
        }}
        .logo-box {{
            background: {COLORS['bg']};
            border: 1px solid {COLORS['muted']};
            border-radius: 14px;
            box-shadow: 3px 3px 8px {COLORS['shadow']};
            padding: 8px 14px;
            min-height: 82px;
            display: flex;
            align-items: center;
            justify-content: center;
            overflow: hidden;
            margin-bottom: 14px;
        }}
        .logo-img {{
            max-width: 100%;
            max-height: 72px;
            object-fit: contain;
            display: block;
        }}
        .logo-text {{
            font-size: clamp(34px, 4vw, 54px);
            line-height: 0.9;
            font-weight: 900;
            letter-spacing: -3px;
            color: {COLORS['navy_dark']};
            white-space: nowrap;
        }}
        .logo-plus {{
            color: {COLORS['teal']};
        }}
        .metric-card {{
            background: {COLORS['navy']};
            border-radius: 0px;
            box-shadow: 2px 2px 8px {COLORS['shadow']};
            padding: 13px 10px 16px 10px;
            min-height: 100px;
            border: 1px solid {COLORS['navy_dark']};
        }}
        .metric-label {{
            color: {COLORS['bg']};
            font-weight: 800;
            font-size: 14px;
            text-align: center;
            margin-bottom: 8px;
            line-height: 1.15;
        }}
        .metric-value {{
            color: {COLORS['bg']};
            font-weight: 900;
            font-size: 30px;
            text-align: center;
            line-height: 1.15;
        }}
        .visual-card {{
            background: {COLORS['card']};
            border: 1px solid {COLORS['muted']};
            box-shadow: 3px 3px 8px {COLORS['shadow']};
            border-radius: 0px;
            padding: 8px 12px 4px 12px;
            margin-bottom: 14px;
        }}
        .section-note {{
            background: {COLORS['bg']};
            border-left: 5px solid {COLORS['teal']};
            border-top: 1px solid {COLORS['muted']};
            border-right: 1px solid {COLORS['muted']};
            border-bottom: 1px solid {COLORS['muted']};
            padding: 10px 14px;
            border-radius: 8px;
            margin-bottom: 12px;
            color: {COLORS['navy_dark']};
        }}
        div[data-testid="stDataFrame"] {{
            box-shadow: 3px 3px 8px {COLORS['shadow']};
        }}
        .small-caption {{
            color: {COLORS['navy']};
            font-size: 13px;
        }}
        h1, h2, h3, h4, h5, h6, p, label, .stMarkdown {{
            color: {COLORS['navy_dark']} !important;
        }}
        [data-testid="stFileUploaderDropzone"] {{
            background: {COLORS['bg']} !important;
            border: 1px solid {COLORS['muted']} !important;
            color: {COLORS['navy_dark']} !important;
        }}
        [data-testid="stFileUploaderDropzone"] * {{
            color: {COLORS['navy_dark']} !important;
        }}
        .stButton > button {{
            background: {COLORS['navy_dark']} !important;
            color: {COLORS['bg']} !important;
            border: 1px solid {COLORS['navy_dark']} !important;
        }}
    </style>
    """,
    unsafe_allow_html=True,
)

# ---------------------- Helpers -------------------------

def logo_and_title(title: str) -> None:
    c1, c2, c3 = st.columns([1.35, 2.2, 0.85])
    with c1:
        if LOGO_FILE.exists():
            suffix = LOGO_FILE.suffix.lower().replace(".", "") or "png"
            if suffix == "jpg":
                suffix = "jpeg"
            encoded_logo = base64.b64encode(LOGO_FILE.read_bytes()).decode("utf-8")
            st.markdown(
                f"""
                <div class="logo-box">
                    <img class="logo-img" src="data:image/{suffix};base64,{encoded_logo}" alt="nextcare logo">
                </div>
                """,
                unsafe_allow_html=True,
            )
        else:
            st.markdown(
                '<div class="logo-box"><div class="logo-text">next<span class="logo-plus">+</span>care</div></div>',
                unsafe_allow_html=True,
            )
    with c2:
        st.markdown(f'<div class="top-title">{title}</div>', unsafe_allow_html=True)
    with c3:
        st.write("")


def metric_card(label: str, value: str) -> None:
    st.markdown(
        f"""
        <div class="metric-card">
            <div class="metric-label">{label}</div>
            <div class="metric-value">{value}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def chart_container(fig: go.Figure, height: int = 360, use_container_width: bool = True) -> None:
    fig.update_layout(
        paper_bgcolor=COLORS["card"],
        plot_bgcolor=COLORS["card"],
        font=dict(color=COLORS["navy_dark"], size=12),
        margin=dict(l=40, r=30, t=55, b=45),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        height=height,
    )
    fig.update_xaxes(gridcolor="rgba(31,41,55,0.11)", zeroline=False)
    fig.update_yaxes(gridcolor="rgba(31,41,55,0.11)", zeroline=False)
    st.plotly_chart(fig, use_container_width=use_container_width, config={"displayModeBar": False})


def fmt_number(value: float, decimals: int = 0) -> str:
    if pd.isna(value):
        return "0"
    value = float(value)
    abs_val = abs(value)
    if abs_val >= 1_000_000:
        return f"{value/1_000_000:.{decimals}f}M"
    if abs_val >= 1_000:
        return f"{value/1_000:.{decimals}f}K"
    return f"{value:,.{decimals}f}"


def fmt_money(value: float) -> str:
    if pd.isna(value):
        return "0"
    value = float(value)
    if abs(value) >= 1_000_000:
        return f"{value/1_000_000:.2f}M"
    if abs(value) >= 1_000:
        return f"{value/1_000:.1f}K"
    return f"{value:,.2f}"


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip().replace("\\", " ").replace("/", " ") for c in df.columns]
    df.columns = [re.sub(r"\s+", " ", c).strip() for c in df.columns]
    return df


def find_col(df: pd.DataFrame, candidates: List[str], contains: Optional[List[str]] = None) -> Optional[str]:
    cols = list(df.columns)
    lower_map = {c.lower().strip(): c for c in cols}
    for cand in candidates:
        key = cand.lower().strip()
        if key in lower_map:
            return lower_map[key]
    if contains:
        for c in cols:
            cl = c.lower()
            if all(token.lower() in cl for token in contains):
                return c
    return None


def to_numeric(series: pd.Series) -> pd.Series:
    if series is None:
        return pd.Series(dtype="float")
    return pd.to_numeric(
        series.astype(str)
        .str.replace(",", "", regex=False)
        .str.replace("AED", "", case=False, regex=False)
        .str.strip(),
        errors="coerce",
    )


def parse_gst_datetime(series: pd.Series) -> pd.Series:
    """Parse strings like 'Mon Jan 09 00:00:33 GST 2023'."""
    s = series.astype(str).str.replace("GST", "", regex=False).str.replace(r"\s+", " ", regex=True).str.strip()
    parsed = pd.to_datetime(s, format="%a %b %d %H:%M:%S %Y", errors="coerce")
    if parsed.notna().sum() == 0:
        parsed = pd.to_datetime(s, errors="coerce")
    return parsed


def uwy_label(dt: pd.Timestamp) -> Optional[str]:
    if pd.isna(dt):
        return None
    year = dt.year if dt.month >= 11 else dt.year - 1
    return f"UWY {year}/{str(year + 1)[-2:]}"


def time_band(hour: float) -> str:
    if pd.isna(hour):
        return "Unknown"
    h = int(hour)
    if 0 <= h < 6:
        return "Night"
    if 6 <= h < 12:
        return "Morning"
    if 12 <= h < 18:
        return "Afternoon"
    return "Evening"


def read_excel_all_sheets(file_path_or_buffer) -> Dict[str, pd.DataFrame]:
    xls = pd.ExcelFile(file_path_or_buffer)
    return {sheet: normalize_columns(pd.read_excel(file_path_or_buffer, sheet_name=sheet)) for sheet in xls.sheet_names}


# ---------------------- Data Loading --------------------
@st.cache_data(show_spinner=False)
def load_claims_workbook(path: str) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    sheets = read_excel_all_sheets(path)

    claims = None
    providers = pd.DataFrame()
    members = pd.DataFrame()
    policy = pd.DataFrame()

    for name, df in sheets.items():
        cols = set(df.columns)
        if {"Claim_Number", "Claim Value AED"}.issubset(cols):
            claims = df
        elif {"Provider_ID", "ProviderType"}.issubset(cols):
            providers = df
        elif {"Member_ID", "DOB"}.issubset(cols) or {"Member_ID", "Gender"}.issubset(cols):
            members = df
        elif {"Policy Number", "Product_Code", "Member_ID"}.issubset(cols):
            policy = df

    # Fallback to known sheet names from the assignment workbook
    claims = claims if claims is not None else sheets.get("Table1", pd.DataFrame())
    providers = providers if not providers.empty else sheets.get("Table2", pd.DataFrame())
    members = members if not members.empty else sheets.get("Table3", pd.DataFrame())
    policy = policy if not policy.empty else sheets.get("Table4", pd.DataFrame())

    if claims.empty:
        return pd.DataFrame(), providers, members, policy

    claims = claims.copy()
    claims["Claim Value AED"] = to_numeric(claims["Claim Value AED"])

    date_col = find_col(claims, ["AdmissionDate", "Admission Date"], contains=["admission"])
    if date_col:
        claims["AdmissionDate"] = pd.to_datetime(claims[date_col], errors="coerce")
        claims["Admission Date Only"] = claims["AdmissionDate"].dt.date
        claims["Month Number"] = claims["AdmissionDate"].dt.month
        claims["Month Name"] = claims["AdmissionDate"].dt.strftime("%b")
        claims["Year Month"] = claims["AdmissionDate"].dt.strftime("%Y-%m")
        claims["UWY"] = claims["AdmissionDate"].apply(uwy_label)
    else:
        claims["AdmissionDate"] = pd.NaT
        claims["UWY"] = "Unknown"

    # Merge provider type if present, so filters and charts are easy
    if not providers.empty and {"Provider_ID", "ProviderType"}.issubset(providers.columns):
        claims = claims.merge(
            providers[["Provider_ID", "ProviderType"]].drop_duplicates(),
            how="left",
            on="Provider_ID",
        )
    else:
        claims["ProviderType"] = claims.get("ProviderType", "Unknown")

    # Merge policy category if it only exists in policy table
    if "Policy_Category" not in claims.columns and not policy.empty:
        key_cols = [c for c in ["Policy Number", "Sub Policy Number", "Product_Code", "Member_ID", "Policy_Category"] if c in policy.columns]
        if "Member_ID" in key_cols and "Policy_Category" in key_cols:
            claims = claims.merge(policy[key_cols].drop_duplicates(), how="left", on="Member_ID")

    # Standardize missing columns used in filters
    for col in ["Policy_Category", "Claim Type", "Emergency", "Status", "ProviderType", "Product_Code", "Provider_ID", "Member_ID", "Claim_Number"]:
        if col not in claims.columns:
            claims[col] = "Unknown"

    return claims, providers, members, policy


@st.cache_data(show_spinner=False)
def load_helpline_workbook(path: str) -> pd.DataFrame:
    suffix = Path(path).suffix.lower()
    if suffix == ".csv":
        df = pd.read_csv(path)
    else:
        sheets = read_excel_all_sheets(path)
        df = sheets.get("dataTable")
        if df is None:
            # Pick first sheet that looks like helpline data
            df = next(iter(sheets.values()))
    df = normalize_columns(df)

    start_col = find_col(df, ["Start Time", "Start Time2023 GST.2", "Start Time2023 GST 2"], contains=["start", "time"])
    end_col = find_col(df, ["End Time"], contains=["end", "time"])
    disp_col = find_col(df, ["Contact Disposition", "Contact\\Disposition", "Contact Disposition"], contains=["contact", "disposition"])
    session_col = find_col(df, ["Node ID - Session ID - Sequence Number", "Session ID"], contains=["session"])
    app_col = find_col(df, ["Application Name"], contains=["application"])
    queue_col = find_col(df, ["Queue Name"], contains=["queue", "name"])

    # Rename required columns to clean names
    rename = {}
    if start_col: rename[start_col] = "Start Time"
    if end_col: rename[end_col] = "End Time"
    if disp_col: rename[disp_col] = "Contact Disposition"
    if session_col: rename[session_col] = "Session ID"
    if app_col: rename[app_col] = "Application Name"
    if queue_col: rename[queue_col] = "Queue Name"
    df = df.rename(columns=rename)

    for col in ["Queue Time", "Talk Time", "Hold Time", "Work Time"]:
        if col in df.columns:
            df[col] = to_numeric(df[col]).fillna(0)
        else:
            df[col] = 0

    if "Start Time" in df.columns:
        df["Start DateTime"] = parse_gst_datetime(df["Start Time"])
    else:
        df["Start DateTime"] = pd.NaT

    if "End Time" in df.columns:
        df["End DateTime"] = parse_gst_datetime(df["End Time"])
    else:
        df["End DateTime"] = pd.NaT

    df["Start Date"] = df["Start DateTime"].dt.date
    df["Start Hour"] = df["Start DateTime"].dt.hour
    df["Start Hour Label"] = df["Start Hour"].apply(lambda x: f"{int(x):02d}:00" if pd.notna(x) else "Unknown")
    df["Time Band"] = df["Start Hour"].apply(time_band)

    if "Contact Disposition" in df.columns:
        disp = pd.to_numeric(df["Contact Disposition"], errors="coerce")
        df["Call Status"] = np.select(
            [disp.eq(1), disp.eq(2)],
            ["Abandoned", "Handled"],
            default="Other",
        )
    elif "Call Status" not in df.columns:
        df["Call Status"] = "Unknown"

    for col in ["Session ID", "Application Name", "Queue Name"]:
        if col not in df.columns:
            df[col] = "Unknown"

    return df


# ---------------------- Upload Page ---------------------
def save_uploaded_file(uploaded_file, target_path: Path, progress_label: str) -> None:
    target_path.parent.mkdir(parents=True, exist_ok=True)
    progress = st.progress(0, text=f"Preparing {progress_label}...")
    for pct in [10, 25, 45, 65, 85]:
        time.sleep(0.05)
        progress.progress(pct, text=f"Uploading {progress_label}... {pct}%")
    with open(target_path, "wb") as f:
        f.write(uploaded_file.getbuffer())
    progress.progress(100, text=f"{progress_label} uploaded successfully.")
    time.sleep(0.15)


def data_upload_page() -> None:
    logo_and_title("Data Upload & Refresh Center")
    st.markdown(
        '<div class="section-note">Upload new Excel files here. The app saves them locally and all dashboard pages refresh automatically.</div>',
        unsafe_allow_html=True,
    )

    col1, col2 = st.columns(2)
    with col1:
        st.subheader("Task 1 Claims Workbook")
        st.caption("Expected sheets from your assessment file: Table1 claims, Table2 providers, Table3 members, Table4 policy.")
        claims_upload = st.file_uploader("Upload claims Excel", type=["xlsx", "xls"], key="claims_upload")
        if CLAIMS_FILE.exists():
            st.success(f"Current claims file: {CLAIMS_FILE.name}")
    with col2:
        st.subheader("Task 2 Helpline Workbook")
        st.caption("Expected sheet: dataTable. Time fields are interpreted as seconds by default in the dashboard.")
        helpline_upload = st.file_uploader("Upload helpline Excel/CSV", type=["xlsx", "xls", "csv"], key="helpline_upload")
        if HELPLINE_FILE.exists():
            st.success(f"Current helpline file: {HELPLINE_FILE.name}")

    st.divider()
    if st.button("Save uploaded files and refresh dashboards", type="primary", use_container_width=True):
        if claims_upload is None and helpline_upload is None:
            st.warning("Please upload at least one file first.")
        else:
            if claims_upload is not None:
                save_uploaded_file(claims_upload, CLAIMS_FILE, "claims workbook")
            if helpline_upload is not None:
                save_uploaded_file(helpline_upload, HELPLINE_FILE, "helpline workbook")
            st.cache_data.clear()
            st.success("Data updated. Go to any dashboard page from the left menu.")

    st.markdown("### Suggested folder structure")
    st.code(
        """
nextcare_streamlit_dashboard/
├── app.py
├── requirements.txt
├── .streamlit/
│   └── config.toml
├── assets/
│   └── nextcare_logo.png          # optional exact logo image
└── data/
    ├── claims/
    │   └── latest_claims.xlsx     # saved by upload page
    └── helpline/
        └── latest_helpline.xlsx   # saved by upload page
        """.strip(),
        language="text",
    )


def get_claims_data() -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    if not CLAIMS_FILE.exists():
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame()
    return load_claims_workbook(str(CLAIMS_FILE))


def get_helpline_data() -> pd.DataFrame:
    if not HELPLINE_FILE.exists():
        return pd.DataFrame()
    return load_helpline_workbook(str(HELPLINE_FILE))


# ---------------------- Claim Filters -------------------
def apply_claim_filters(claims: pd.DataFrame) -> pd.DataFrame:
    st.sidebar.markdown("### Claims Filters")
    df = claims.copy()

    def multi_filter(label: str, col: str):
        nonlocal df
        vals = sorted([v for v in df[col].dropna().unique().tolist() if str(v) != "nan"])
        selected = st.sidebar.multiselect(label, vals, default=[])
        if selected:
            df = df[df[col].isin(selected)]

    for label, col in [
        ("UWY", "UWY"),
        ("Policy Category", "Policy_Category"),
        ("Claim Type", "Claim Type"),
        ("Emergency", "Emergency"),
        ("Provider Type", "ProviderType"),
        ("Status", "Status"),
    ]:
        if col in df.columns:
            multi_filter(label, col)

    if "AdmissionDate" in df.columns and df["AdmissionDate"].notna().any():
        min_date = df["AdmissionDate"].min().date()
        max_date = df["AdmissionDate"].max().date()
        selected_dates = st.sidebar.date_input("Admission Date", value=(min_date, max_date), min_value=min_date, max_value=max_date)
        if isinstance(selected_dates, tuple) and len(selected_dates) == 2:
            start, end = selected_dates
            df = df[(df["AdmissionDate"].dt.date >= start) & (df["AdmissionDate"].dt.date <= end)]

    return df


# ---------------------- Claims Overview -----------------
def claims_overview_page() -> None:
    claims, providers, members, policy = get_claims_data()
    if claims.empty:
        logo_and_title("Claims Performance Overview")
        st.warning("No claims data found. Open the Data Upload page and upload the Task 1 claims workbook.")
        return

    df = apply_claim_filters(claims)
    logo_and_title("Claims Performance Overview")

    claim_no_col = "Claim_Number"
    total_claims = df[claim_no_col].nunique() if claim_no_col in df.columns else len(df)
    total_claim_value = df["Claim Value AED"].sum()
    unique_members = df["Member_ID"].nunique() if "Member_ID" in df.columns else 0
    eligible_members = policy["Member_ID"].nunique() if not policy.empty and "Member_ID" in policy.columns else unique_members
    claims_per_member = total_claims / unique_members if unique_members else 0
    avg_claim_value = total_claim_value / total_claims if total_claims else 0
    utr = unique_members / eligible_members if eligible_members else 0

    kpis = st.columns(5)
    with kpis[0]: metric_card("Total Count Claims", fmt_number(total_claims, 0))
    with kpis[1]: metric_card("Total Claim Value", fmt_money(total_claim_value))
    with kpis[2]: metric_card("Claims Per Member", fmt_number(claims_per_member, 0))
    with kpis[3]: metric_card("AVG Claim Value", fmt_number(avg_claim_value, 2))
    with kpis[4]: metric_card("UTR", f"{utr:.2%}")

    left, right = st.columns([1, 1.15])
    with left:
        uwy_summary = df.groupby("UWY", as_index=False).agg({claim_no_col: "nunique"}).rename(columns={claim_no_col: "Total Count Claims"})
        fig = px.bar(
            uwy_summary,
            x="UWY",
            y="Total Count Claims",
            title="Claims Comparison by UWY",
            text_auto=True,
            color_discrete_sequence=[COLORS["teal"]],
        )
        chart_container(fig, height=335)
    with right:
        top_providers = (
            df.groupby("ProviderType", as_index=False)["Claim Value AED"].sum()
            .sort_values("Claim Value AED", ascending=True)
            .tail(8)
        )
        fig = px.bar(
            top_providers,
            x="Claim Value AED",
            y="ProviderType",
            orientation="h",
            title="Top Providers by Claim Value",
            text="Claim Value AED",
            color_discrete_sequence=[COLORS["teal"]],
        )
        fig.update_traces(texttemplate="%{text:,.0f}", textposition="outside")
        chart_container(fig, height=335)

    if "Month Number" in df.columns:
        trend = df.groupby("Month Number", as_index=False).agg(
            Total_Count_Claims=(claim_no_col, "nunique"),
            Total_Claim_Value_AED=("Claim Value AED", "sum"),
        ).sort_values("Month Number")
        fig = go.Figure()
        fig.add_trace(go.Scatter(
            x=trend["Month Number"], y=trend["Total_Count_Claims"], mode="lines+markers",
            name="Total Count Claims", line=dict(color=COLORS["teal"], width=4)
        ))
        fig.add_trace(go.Scatter(
            x=trend["Month Number"], y=trend["Total_Claim_Value_AED"], mode="lines+markers",
            name="Total Claim Value AED", yaxis="y2", line=dict(color=COLORS["navy_dark"], width=3)
        ))
        fig.update_layout(
            title="Monthly Claims Trend",
            yaxis=dict(title="Total Count Claims"),
            yaxis2=dict(title="Total Claim Value AED", overlaying="y", side="right"),
        )
        chart_container(fig, height=390)


# ---------------------- Claims Validity -----------------
def claims_validity_page() -> None:
    claims, _, _, _ = get_claims_data()
    if claims.empty:
        logo_and_title("Data Validity & Claim Value Distribution")
        st.warning("No claims data found. Open the Data Upload page and upload the Task 1 claims workbook.")
        return

    numeric_cols = [c for c in claims.columns if pd.api.types.is_numeric_dtype(claims[c])]
    preferred = [c for c in ["Claim Value AED", "Length of Stay", "Processing TAT", "Submission Delay"] if c in numeric_cols]
    metric_options = preferred + [c for c in numeric_cols if c not in preferred]

    st.sidebar.markdown("### Validity Filters")
    metric = st.sidebar.selectbox("Metric name", metric_options, index=0 if "Claim Value AED" in metric_options else 0)
    df = claims.copy()
    if "UWY" in df.columns:
        uwy = st.sidebar.multiselect("UWY", sorted(df["UWY"].dropna().unique().tolist()))
        if uwy:
            df = df[df["UWY"].isin(uwy)]

    logo_and_title("Data Validity & Claim Value Distribution")

    values = pd.to_numeric(df[metric], errors="coerce").dropna()
    mean_v = values.mean() if len(values) else 0
    median_v = values.median() if len(values) else 0
    std_v = values.std() if len(values) > 1 else 0
    q1 = values.quantile(0.25) if len(values) else 0
    q3 = values.quantile(0.75) if len(values) else 0
    iqr = q3 - q1
    lower = q1 - 1.5 * iqr
    upper = q3 + 1.5 * iqr
    outlier_mask = (pd.to_numeric(df[metric], errors="coerce") < lower) | (pd.to_numeric(df[metric], errors="coerce") > upper)
    outlier_pct = outlier_mask.mean() if len(df) else 0

    kpis = st.columns(4)
    with kpis[0]: metric_card("Mean", fmt_number(mean_v, 2))
    with kpis[1]: metric_card("Median", fmt_number(median_v, 2))
    with kpis[2]: metric_card("Outlier %", f"{outlier_pct:.2%}")
    with kpis[3]: metric_card("Standard Deviation", fmt_number(std_v, 2))

    left, right = st.columns(2)
    with left:
        fig = px.histogram(
            df,
            x=metric,
            nbins=60,
            title="Full distribution histogram",
            color_discrete_sequence=[COLORS["teal"]],
        )
        chart_container(fig, height=335)
    with right:
        normal_df = df.loc[~outlier_mask].copy()
        fig = px.histogram(
            normal_df,
            x=metric,
            nbins=20,
            title="Normal distribution",
            color_discrete_sequence=[COLORS["teal"]],
        )
        chart_container(fig, height=335)

    outliers = df.loc[outlier_mask].copy()
    outliers["Metric Value"] = pd.to_numeric(outliers[metric], errors="coerce")
    show_cols = [c for c in ["Claim_Number", "Metric Value", "Provider_ID", "Member_ID", "Product_Code", "Emergency", "Status"] if c in outliers.columns]
    st.markdown("### Outlier Claim Records")
    st.dataframe(
        outliers.sort_values("Metric Value", ascending=False)[show_cols].head(50),
        use_container_width=True,
        hide_index=True,
    )
    st.caption(f"IQR boundaries for {metric}: lower = {lower:,.2f}, upper = {upper:,.2f}")


# ---------------------- Helpline Filters ----------------
def apply_helpline_filters(helpline: pd.DataFrame) -> pd.DataFrame:
    st.sidebar.markdown("### Helpline Filters")
    df = helpline.copy()

    def multi_filter(label: str, col: str):
        nonlocal df
        vals = sorted([v for v in df[col].dropna().unique().tolist() if str(v) != "nan"])
        selected = st.sidebar.multiselect(label, vals, default=[])
        if selected:
            df = df[df[col].isin(selected)]

    for label, col in [
        ("Application Name", "Application Name"),
        ("Queue Name", "Queue Name"),
        ("Call Status", "Call Status"),
        ("Time Band", "Time Band"),
    ]:
        if col in df.columns:
            multi_filter(label, col)

    if "Start Date" in df.columns and df["Start Date"].notna().any():
        min_date = min(df["Start Date"].dropna())
        max_date = max(df["Start Date"].dropna())
        selected_dates = st.sidebar.date_input("Start Date", value=(min_date, max_date), min_value=min_date, max_value=max_date)
        if isinstance(selected_dates, tuple) and len(selected_dates) == 2:
            start, end = selected_dates
            df = df[(df["Start Date"] >= start) & (df["Start Date"] <= end)]

    return df


# ---------------------- Helpline Overview ---------------
def helpline_overview_page() -> None:
    helpline = get_helpline_data()
    if helpline.empty:
        logo_and_title("Helpline Performance Overview")
        st.warning("No helpline data found. Open the Data Upload page and upload the Task 2 helpline workbook.")
        return

    seconds_to_minutes = st.sidebar.toggle("Convert time fields from seconds to minutes", value=True)
    df = apply_helpline_filters(helpline)
    logo_and_title("Helpline Performance Overview")

    session_count = df["Session ID"].nunique() if "Session ID" in df.columns else len(df)
    handled = df.loc[df["Call Status"].eq("Handled"), "Session ID"].nunique() if "Session ID" in df.columns else (df["Call Status"].eq("Handled")).sum()
    abandoned = df.loc[df["Call Status"].eq("Abandoned"), "Session ID"].nunique() if "Session ID" in df.columns else (df["Call Status"].eq("Abandoned")).sum()
    handle_rate = handled / session_count if session_count else 0
    abandon_rate = abandoned / session_count if session_count else 0
    div = 60 if seconds_to_minutes else 1
    time_suffix = "(min)" if seconds_to_minutes else ""
    avg_queue = df["Queue Time"].mean() / div if len(df) else 0
    avg_talk = df["Talk Time"].mean() / div if len(df) else 0

    kpis = st.columns(7)
    with kpis[0]: metric_card("Total Sessions", fmt_number(session_count, 0))
    with kpis[1]: metric_card("Abandonment Rate %", f"{abandon_rate:.2%}")
    with kpis[2]: metric_card("Handled Calls", fmt_number(handled, 0))
    with kpis[3]: metric_card("Abandoned Calls", fmt_number(abandoned, 0))
    with kpis[4]: metric_card("Handle Rate %", f"{handle_rate:.2%}")
    with kpis[5]: metric_card(f"Avg Queue Time {time_suffix}", fmt_number(avg_queue, 2))
    with kpis[6]: metric_card(f"Avg Talk Time {time_suffix}", fmt_number(avg_talk, 2))

    left, right = st.columns(2)
    with left:
        app_summary = df.groupby("Application Name", as_index=False).agg(Total_Sessions=("Session ID", "nunique")).sort_values("Total_Sessions", ascending=False)
        fig = px.bar(
            app_summary,
            x="Application Name",
            y="Total_Sessions",
            title="Sessions by Application Name",
            text_auto=True,
            color_discrete_sequence=[COLORS["teal"]],
        )
        chart_container(fig, height=355)

    with right:
        queue_summary = df.groupby("Queue Name", as_index=False).agg(Total_Sessions=("Session ID", "nunique")).sort_values("Total_Sessions", ascending=True)
        fig = px.bar(
            queue_summary,
            x="Total_Sessions",
            y="Queue Name",
            orientation="h",
            title="Queue Load by Total Sessions",
            text="Total_Sessions",
            color="Queue Name",
            color_discrete_sequence=[COLORS["teal"], COLORS["muted"], COLORS["navy_dark"], COLORS["navy"]],
        )
        fig.update_traces(texttemplate="%{text:,.0f}", textposition="outside", showlegend=False)
        chart_container(fig, height=355)

    trend = (
        df.dropna(subset=["Start Hour"])
        .groupby("Start Hour", as_index=False)
        .agg(Total_Sessions=("Session ID", "nunique"))
        .sort_values("Start Hour")
    )
    fig = px.line(
        trend,
        x="Start Hour",
        y="Total_Sessions",
        title="Queue Load Trend by Hour",
        markers=True,
        color_discrete_sequence=[COLORS["teal"]],
    )
    fig.update_traces(line=dict(width=4))
    chart_container(fig, height=390)

    q1, q2 = st.columns(2)
    with q1:
        queue_time = df.groupby("Queue Name", as_index=False).agg(Avg_Queue_Time=("Queue Time", "mean"))
        queue_time["Avg_Queue_Time"] = queue_time["Avg_Queue_Time"] / div
        queue_time = queue_time.sort_values("Avg_Queue_Time", ascending=True)
        fig = px.bar(
            queue_time,
            x="Avg_Queue_Time",
            y="Queue Name",
            orientation="h",
            title=f"Avg Queue Time by Queue {time_suffix}",
            text="Avg_Queue_Time",
            color_discrete_sequence=[COLORS["teal"]],
        )
        fig.update_traces(texttemplate="%{text:.2f}", textposition="outside")
        chart_container(fig, height=330)
    with q2:
        status_queue = df.groupby(["Queue Name", "Call Status"], as_index=False).agg(Total_Sessions=("Session ID", "nunique"))
        fig = px.bar(
            status_queue,
            x="Total_Sessions",
            y="Queue Name",
            color="Call Status",
            orientation="h",
            title="Handled vs Abandoned by Queue",
            color_discrete_map={"Handled": COLORS["teal"], "Abandoned": COLORS["navy_dark"], "Other": COLORS["muted"]},
        )
        chart_container(fig, height=330)


# ---------------------- Main Navigation -----------------
def main() -> None:
    st.sidebar.markdown("# next+care")
    st.sidebar.caption("Combined Streamlit Dashboard")
    page = st.sidebar.radio(
        "Pages",
        [
            "Data Upload & Refresh",
            "Claims Performance Overview",
            "Data Validity & Claim Distribution",
            "Helpline Performance Overview",
        ],
        index=1 if CLAIMS_FILE.exists() else 0,
    )

    if page == "Data Upload & Refresh":
        data_upload_page()
    elif page == "Claims Performance Overview":
        claims_overview_page()
    elif page == "Data Validity & Claim Distribution":
        claims_validity_page()
    elif page == "Helpline Performance Overview":
        helpline_overview_page()


if __name__ == "__main__":
    main()

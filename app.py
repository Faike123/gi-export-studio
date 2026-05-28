from __future__ import annotations

import pandas as pd
import streamlit as st

from src.import_engine import (
    get_samp_for_schedules,
    import_ags_bytes,
    import_flowfinity_zip_bytes,
    import_samp_dataframe,
)
from src.schedule_engine import (
    blank_template_excel_bytes,
    build_all_grids,
    grids_to_excel_bytes,
    make_example_source,
    populated_excel_bytes,
)



def show_light_table(df: pd.DataFrame, height: int = 420, max_rows: int = 250) -> None:
    """Render dataframe as a light IGNE styled HTML preview instead of Streamlit's dark canvas."""
    if df is None or df.empty:
        st.info("No rows to display.")
        return

    preview = df.head(max_rows).copy()
    html_table = preview.to_html(index=False, escape=False, classes="igne-table")

    st.markdown(
        f"""
        <div class="table-card">
            <div class="table-scroll" style="max-height:{height}px;">
                {html_table}
            </div>
            <div class="table-note">Showing {len(preview)} of {len(df)} rows</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


st.set_page_config(
    page_title="GI Export Studio",
    page_icon="🟩",
    layout="wide",
)


st.markdown(
    """
    <style>
    .stApp {
        background: #F8F5EA;
        color: #13261B;
    }

    .hero {
        background: linear-gradient(90deg, #003F23, #006B3F);
        color: white;
        padding: 1.3rem 1.5rem;
        border-radius: 16px;
        margin-bottom: 1rem;
        border-bottom: 6px solid #FBB800;
    }

    .card {
        background: #FFFFFF;
        border-left: 8px solid #FBB800;
        padding: 1rem;
        border-radius: 12px;
        box-shadow: 0 1px 4px rgba(0,0,0,0.08);
        margin-bottom: 1rem;
    }

    .small-green {
        color: #003F23;
        font-weight: 700;
    }
    
    /* Make all labels visible */
    label, .stRadio label, .stSelectbox label, .stFileUploader label,
    div[data-testid="stWidgetLabel"] label,
    div[data-testid="stMarkdownContainer"] p {
        color: #13261B !important;
    }

    /* General button styling */
    .stButton > button,
    .stDownloadButton > button {
        background: #003F23 !important;
        color: #FFFFFF !important;
        border: 1px solid #003F23 !important;
        border-radius: 12px !important;
        font-weight: 700 !important;
        min-height: 48px !important;
    }

    .stButton > button:hover,
    .stDownloadButton > button:hover {
        background: #006B3F !important;
        color: #FFFFFF !important;
        border: 1px solid #006B3F !important;
    }

    .stButton > button:focus,
    .stDownloadButton > button:focus {
        color: #FFFFFF !important;
        border: 1px solid #FBB800 !important;
        box-shadow: 0 0 0 1px #FBB800 !important;
    }

    /* Disabled buttons should still be readable */
    .stButton > button:disabled,
    .stDownloadButton > button:disabled,
    .stButton > button[disabled],
    .stDownloadButton > button[disabled] {
        background: #DCE4D8 !important;
        color: #13261B !important;
        border: 1px solid #BFCABD !important;
        opacity: 1 !important;
        cursor: not-allowed !important;
    }

    /* Selectbox text and label visibility */
    .stSelectbox label,
    .stDownloadButton label,
    .stButton label {
        color: #13261B !important;
        font-weight: 700 !important;
    }

    div[data-baseweb="select"] > div {
        background: #1E2230 !important;
        color: #FFFFFF !important;
        border-radius: 12px !important;
    }

    div[data-baseweb="select"] * {
        color: #FFFFFF !important;
    }

    /* Radio text visibility */
    div[role="radiogroup"] label,
    div[role="radiogroup"] p {
        color: #13261B !important;
    }

    
    /* Sidebar brand and navigator */
    section[data-testid="stSidebar"] {
        background: #24252E !important;
    }

    section[data-testid="stSidebar"] * {
        color: #F8F5EA !important;
    }

    .side-brand {
        display: flex;
        gap: 0.8rem;
        align-items: center;
        padding: 0.8rem 0.2rem 1.2rem 0.2rem;
        border-bottom: 1px solid rgba(248,245,234,0.18);
        margin-bottom: 1rem;
    }

    .side-logo {
        width: 46px;
        height: 46px;
        border-radius: 14px;
        background: linear-gradient(135deg, #003F23, #006B3F);
        border-bottom: 4px solid #FBB800;
        display: flex;
        align-items: center;
        justify-content: center;
        color: white !important;
        font-weight: 900;
        font-size: 1.1rem;
    }

    .side-title {
        font-size: 1.02rem;
        font-weight: 900;
        color: #FFFFFF !important;
        line-height: 1.1;
    }

    .side-subtitle {
        font-size: 0.78rem;
        color: #DCE4D8 !important;
        margin-top: 0.2rem;
    }

    .nav-box {
        display: flex;
        flex-direction: column;
        gap: 0.45rem;
        margin-bottom: 1.2rem;
    }

    .nav-box a {
        text-decoration: none !important;
        background: rgba(255,255,255,0.06);
        border: 1px solid rgba(255,255,255,0.12);
        border-left: 5px solid #FBB800;
        color: #FFFFFF !important;
        padding: 0.65rem 0.75rem;
        border-radius: 10px;
        font-weight: 800;
        display: block;
    }

    .nav-box a:hover {
        background: #003F23;
        color: #FFFFFF !important;
    }

    .side-note {
        background: rgba(255,255,255,0.06);
        border: 1px solid rgba(255,255,255,0.12);
        border-left: 5px solid #FBB800;
        padding: 0.75rem;
        border-radius: 10px;
        margin-top: 0.7rem;
        line-height: 1.45;
    }

    .side-note,
    .side-note * {
        color: #FFFFFF !important;
    }

    .side-note.muted,
    .side-note.muted * {
        color: #DCE4D8 !important;
        font-size: 0.85rem;
    }

    /* Force readable buttons everywhere */
    .stButton > button,
    .stDownloadButton > button {
        background: #003F23 !important;
        color: #FFFFFF !important;
        border: 1px solid #006B3F !important;
        border-radius: 12px !important;
        font-weight: 850 !important;
        min-height: 48px !important;
        opacity: 1 !important;
    }

    .stButton > button *,
    .stDownloadButton > button * {
        color: #FFFFFF !important;
        opacity: 1 !important;
    }

    .stButton > button:hover,
    .stDownloadButton > button:hover {
        background: #006B3F !important;
        color: #FFFFFF !important;
        border-color: #FBB800 !important;
    }

    .stButton > button:disabled,
    .stDownloadButton > button:disabled,
    .stButton > button[disabled],
    .stDownloadButton > button[disabled] {
        background: #E8E5DA !important;
        color: #13261B !important;
        border: 1px solid #C9C4B8 !important;
        opacity: 1 !important;
    }

    .stButton > button:disabled *,
    .stDownloadButton > button:disabled *,
    .stButton > button[disabled] *,
    .stDownloadButton > button[disabled] * {
        color: #13261B !important;
        opacity: 1 !important;
    }

    /* Main labels */
    label,
    div[data-testid="stWidgetLabel"] *,
    .stSelectbox label,
    .stRadio label,
    .stFileUploader label {
        color: #13261B !important;
        font-weight: 800 !important;
    }

    /* Tabs */
    button[data-baseweb="tab"] {
        color: #13261B !important;
        font-weight: 800 !important;
    }

    button[data-baseweb="tab"] * {
        color: #13261B !important;
    }

    button[data-baseweb="tab"][aria-selected="true"] {
        border-bottom: 4px solid #FBB800 !important;
    }

    /* Selectbox */
    div[data-baseweb="select"] > div {
        background: #FFFFFF !important;
        color: #13261B !important;
        border: 1px solid #DCE4D8 !important;
        border-radius: 12px !important;
    }

    div[data-baseweb="select"] * {
        color: #13261B !important;
    }

    
    /* FINAL VISIBILITY PATCH */

    /* Main app base */
    .stApp {
        background: #F8F5EA !important;
        color: #13261B !important;
    }

    /* Sidebar */
    section[data-testid="stSidebar"] {
        background: #24252E !important;
    }

    section[data-testid="stSidebar"] h1,
    section[data-testid="stSidebar"] h2,
    section[data-testid="stSidebar"] h3,
    section[data-testid="stSidebar"] p,
    section[data-testid="stSidebar"] span,
    section[data-testid="stSidebar"] div {
        color: #F8F5EA !important;
    }

    /* Buttons */
    div.stButton > button,
    div.stDownloadButton > button,
    section[data-testid="stSidebar"] div.stButton > button,
    section[data-testid="stSidebar"] div.stDownloadButton > button {
        background-color: #006B3F !important;
        color: #FFFFFF !important;
        border: 1px solid #FBB800 !important;
        border-radius: 12px !important;
        font-weight: 800 !important;
        opacity: 1 !important;
        min-height: 48px !important;
    }

    div.stButton > button *,
    div.stDownloadButton > button *,
    section[data-testid="stSidebar"] div.stButton > button *,
    section[data-testid="stSidebar"] div.stDownloadButton > button * {
        color: #FFFFFF !important;
        fill: #FFFFFF !important;
        opacity: 1 !important;
        font-weight: 800 !important;
    }

    div.stButton > button:hover,
    div.stDownloadButton > button:hover {
        background-color: #003F23 !important;
        color: #FFFFFF !important;
        border-color: #FBB800 !important;
    }

    div.stButton > button:disabled,
    div.stDownloadButton > button:disabled,
    div.stButton > button[disabled],
    div.stDownloadButton > button[disabled] {
        background-color: #E8E5DA !important;
        color: #13261B !important;
        border: 1px solid #BFCABD !important;
        opacity: 1 !important;
    }

    div.stButton > button:disabled *,
    div.stDownloadButton > button:disabled *,
    div.stButton > button[disabled] *,
    div.stDownloadButton > button[disabled] * {
        color: #13261B !important;
        fill: #13261B !important;
        opacity: 1 !important;
    }

    /* Selectbox */
    div[data-baseweb="select"] > div {
        background: #FFFFFF !important;
        color: #13261B !important;
        border: 1px solid #DCE4D8 !important;
        border-radius: 12px !important;
    }

    div[data-baseweb="select"] * {
        color: #13261B !important;
        fill: #13261B !important;
    }

    /* Labels */
    label,
    div[data-testid="stWidgetLabel"] *,
    .stRadio label,
    .stSelectbox label,
    .stFileUploader label {
        color: #13261B !important;
        font-weight: 800 !important;
    }

    /* Tabs */
    button[data-baseweb="tab"] *,
    button[data-baseweb="tab"] {
        color: #13261B !important;
        font-weight: 800 !important;
    }

    button[data-baseweb="tab"][aria-selected="true"] {
        border-bottom: 4px solid #FBB800 !important;
    }

    /* Dataframe outer shell */
    div[data-testid="stDataFrame"] {
        background: #FFFFFF !important;
        border: 1px solid #DCE4D8 !important;
        border-radius: 12px !important;
        overflow: hidden !important;
    }

    /* Dataframe cells, canvas and grid areas */
    div[data-testid="stDataFrame"] div,
    div[data-testid="stDataFrame"] span,
    div[data-testid="stDataFrame"] canvas {
        color: #13261B !important;
    }

    /* Streamlit dataframe toolbar */
    div[data-testid="stDataFrame"] [role="button"] {
        color: #13261B !important;
    }

    /* Try to force light dataframe container */
    div[data-testid="stDataFrame"] > div {
        background: #FFFFFF !important;
    }

    /* Tables from st.table or dataframe fallback */
    table {
        background: #FFFFFF !important;
        color: #13261B !important;
        border-collapse: collapse !important;
    }

    thead tr th {
        background: #006B3F !important;
        color: #FFFFFF !important;
        font-weight: 800 !important;
        border: 1px solid #DCE4D8 !important;
    }

    tbody tr td {
        background: #FFFFFF !important;
        color: #13261B !important;
        border: 1px solid #DCE4D8 !important;
    }

    tbody tr:nth-child(even) td {
        background: #F3F7F1 !important;
    }

    
    /* OLD FF TO AGS STYLE BASE */
    :root {
        --igne-green-dark: #003F23;
        --igne-green: #006B3F;
        --igne-green-2: #0A5A37;
        --igne-green-pale: #EAF2E9;
        --igne-green-soft: #F3F7F1;
        --igne-gold: #FBB800;
        --igne-gold-dark: #D99A00;
        --igne-cream: #F8F5EA;
        --igne-card: #FFFFFF;
        --igne-border: #DCE4D8;
        --igne-text: #13261B;
        --igne-muted: #5B675F;
    }

    .stApp {
        background:
            radial-gradient(circle at top right, rgba(251,184,0,0.10), transparent 32%),
            linear-gradient(180deg, #F8F5EA 0%, #F3F7F1 44%, #FFFFFF 100%) !important;
        color: var(--igne-text) !important;
    }

    h1, h2, h3 {
        color: var(--igne-green-dark) !important;
        letter-spacing: -0.025em;
    }

    section[data-testid="stSidebar"] {
        background:
            linear-gradient(180deg, #003F23 0%, #004E2E 55%, #002B18 100%) !important;
        border-right: 6px solid var(--igne-gold) !important;
    }

    section[data-testid="stSidebar"] h1,
    section[data-testid="stSidebar"] h2,
    section[data-testid="stSidebar"] h3,
    section[data-testid="stSidebar"] label,
    section[data-testid="stSidebar"] p,
    section[data-testid="stSidebar"] span,
    section[data-testid="stSidebar"] div {
        color: #FFFFFF !important;
    }

    .hero {
        background: rgba(255,255,255,0.88) !important;
        border: 1px solid var(--igne-border) !important;
        border-left: 7px solid var(--igne-gold) !important;
        color: var(--igne-text) !important;
        box-shadow: 0 8px 24px rgba(0,63,35,0.06) !important;
    }

    .hero h1 {
        color: var(--igne-green-dark) !important;
    }

    .hero p {
        color: var(--igne-muted) !important;
    }

    .card {
        background: rgba(255,255,255,0.92) !important;
        border: 1px solid var(--igne-border) !important;
        border-left: 6px solid var(--igne-gold) !important;
        color: var(--igne-text) !important;
        box-shadow: 0 7px 18px rgba(0,63,35,0.05) !important;
    }

    .stDownloadButton > button {
        background: var(--igne-gold) !important;
        color: #13261B !important;
        border: 1px solid var(--igne-gold-dark) !important;
        border-radius: 10px !important;
        font-weight: 900 !important;
        opacity: 1 !important;
    }

    .stDownloadButton > button *,
    .stDownloadButton > button p,
    .stDownloadButton > button span {
        color: #13261B !important;
        opacity: 1 !important;
        font-weight: 900 !important;
    }

    .stDownloadButton > button:hover {
        background: #E5A900 !important;
        color: #13261B !important;
        border-color: #C89100 !important;
    }

    .stButton > button {
        background: var(--igne-green-dark) !important;
        color: #FFFFFF !important;
        border: 1px solid var(--igne-green-dark) !important;
        border-radius: 10px !important;
        font-weight: 850 !important;
        opacity: 1 !important;
    }

    .stButton > button *,
    .stButton > button p,
    .stButton > button span {
        color: #FFFFFF !important;
        opacity: 1 !important;
    }

    .stButton > button:disabled,
    .stDownloadButton > button:disabled {
        background: #E8E5DA !important;
        color: #13261B !important;
        border: 1px solid #C9C4B8 !important;
        opacity: 1 !important;
    }

    .stButton > button:disabled *,
    .stDownloadButton > button:disabled * {
        color: #13261B !important;
        opacity: 1 !important;
    }

    button[data-baseweb="tab"],
    button[data-baseweb="tab"] *,
    [data-testid="stTabs"] button,
    [data-testid="stTabs"] button * {
        color: #44524A !important;
        font-weight: 800 !important;
    }

    button[data-baseweb="tab"][aria-selected="true"],
    button[data-baseweb="tab"][aria-selected="true"] *,
    [data-testid="stTabs"] button[aria-selected="true"],
    [data-testid="stTabs"] button[aria-selected="true"] * {
        color: #003F23 !important;
        font-weight: 900 !important;
    }

    /* LIGHT TABLE PREVIEW */
    .table-card {
        background: #FFFFFF !important;
        border: 1px solid var(--igne-border) !important;
        border-radius: 14px !important;
        box-shadow: 0 7px 18px rgba(0,63,35,0.05) !important;
        overflow: hidden !important;
        margin: 0.6rem 0 1.1rem 0 !important;
    }

    .table-scroll {
        overflow: auto !important;
        background: #FFFFFF !important;
    }

    table.igne-table {
        width: 100% !important;
        border-collapse: separate !important;
        border-spacing: 0 !important;
        background: #FFFFFF !important;
        color: #13261B !important;
        font-size: 0.86rem !important;
    }

    table.igne-table thead th {
        position: sticky !important;
        top: 0 !important;
        background: #006B3F !important;
        color: #FFFFFF !important;
        border-bottom: 3px solid #FBB800 !important;
        border-right: 1px solid rgba(255,255,255,0.20) !important;
        padding: 0.65rem 0.75rem !important;
        text-align: left !important;
        font-weight: 900 !important;
        white-space: nowrap !important;
        z-index: 2 !important;
    }

    table.igne-table tbody td {
        background: #FFFFFF !important;
        color: #13261B !important;
        border-bottom: 1px solid #DCE4D8 !important;
        border-right: 1px solid #DCE4D8 !important;
        padding: 0.55rem 0.75rem !important;
        white-space: nowrap !important;
    }

    table.igne-table tbody tr:nth-child(even) td {
        background: #F3F7F1 !important;
    }

    table.igne-table tbody tr:hover td {
        background: #FFF6D6 !important;
    }

    .table-note {
        background: #F8F5EA !important;
        color: #5B675F !important;
        border-top: 1px solid #DCE4D8 !important;
        padding: 0.45rem 0.75rem !important;
        font-size: 0.78rem !important;
        font-weight: 700 !important;
    }

    </style>
    """,
    unsafe_allow_html=True,
)


st.markdown(
    """
    <div class="hero">
        <h1>GI Export Studio</h1>
        <p>Import Flowfinity ZIP, AGS, or SAMP data. Preview AGS groups. Export AGS and testing schedules.</p>
    </div>
    """,
    unsafe_allow_html=True,
)


st.markdown(
    """
    <div class="card">
        <b>Workflow:</b> master import first, then preview, then export.<br>
        Schedule grids use master sample columns first, then test columns ticked with <b>x</b>.
    </div>
    """,
    unsafe_allow_html=True,
)


with st.sidebar:
    st.markdown(
        """
        <div class="side-brand">
            <div class="side-logo">GI</div>
            <div>
                <div class="side-title">GI Export Studio</div>
                <div class="side-subtitle">AGS and schedule exports</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown("### Navigator")

    st.markdown(
        """
        <div class="nav-box">
            <a href="#1-master-data-import">1. Master import</a>
            <a href="#2-preview-imported-data">2. Preview data</a>
            <a href="#3-preview-schedules">3. Preview schedules</a>
            <a href="#4-exports">4. Exports</a>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown("### Quick downloads")

    st.download_button(
        label="Blank schedule workbook",
        data=blank_template_excel_bytes(),
        file_name="igne_blank_schedule_workbook.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

    example_df = make_example_source()

    st.download_button(
        label="Example SAMP CSV",
        data=example_df.to_csv(index=False).encode("utf-8"),
        file_name="example_samp_register.csv",
        mime="text/csv",
        use_container_width=True,
    )

    st.markdown("---")

    st.markdown(
        """
        <div class="side-note">
            <b>Schedule rule</b><br>
            One sample per row.<br>
            Test columns are ticked with <b>x</b>.
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown(
        """
        <div class="side-note muted">
            Current build supports AGS preview, SAMP import and schedule matrix export.
            Flowfinity ZIP wiring depends on the copied converter engine.
        </div>
        """,
        unsafe_allow_html=True,
    )


st.subheader("1. Master data import")

input_type = st.radio(
    "Input type",
    [
        "Flowfinity ZIP",
        "AGS file",
        "SAMP CSV or Excel",
    ],
    horizontal=True,
)


if input_type == "Flowfinity ZIP":
    uploaded = st.file_uploader(
        "Upload Flowfinity ZIP",
        type=["zip"],
    )

elif input_type == "AGS file":
    uploaded = st.file_uploader(
        "Upload AGS file",
        type=["ags", "txt", "csv"],
    )

else:
    uploaded = st.file_uploader(
        "Upload SAMP style CSV or Excel",
        type=["csv", "xlsx", "xls"],
    )


def read_table_file(file) -> pd.DataFrame:
    name = file.name.lower()

    if name.endswith(".csv"):
        return pd.read_csv(file)

    return pd.read_excel(file)


dataset = None

if uploaded is None:
    st.info("Upload a Flowfinity ZIP, AGS file, or SAMP style table.")

else:
    try:
        file_bytes = uploaded.getvalue()

        if input_type == "Flowfinity ZIP":
            dataset = import_flowfinity_zip_bytes(file_bytes)

        elif input_type == "AGS file":
            dataset = import_ags_bytes(file_bytes)

        else:
            df = read_table_file(uploaded)
            dataset = import_samp_dataframe(df)

    except Exception as exc:
        st.error(f"Import failed: {exc}")
        st.stop()


if dataset is None:
    st.subheader("Target workbook structure")

    st.table(
        pd.DataFrame(
            [
                {
                    "Sheet": "01 GTS Geotechnical",
                    "Top block": "Rows 1 to 5 metadata",
                    "Main table": "Starts row 7",
                    "Logic": "Master sample columns plus geotechnical test ticks",
                },
                {
                    "Sheet": "02 ETS Environmental",
                    "Top block": "Rows 1 to 5 metadata",
                    "Main table": "Starts row 7",
                    "Logic": "Master sample columns plus environmental test ticks",
                },
                {
                    "Sheet": "03 WTS Water",
                    "Top block": "Rows 1 to 5 metadata",
                    "Main table": "Starts row 7",
                    "Logic": "Water field values plus water lab test ticks",
                },
                {
                    "Sheet": "04 RTS Rock",
                    "Top block": "Rows 1 to 5 metadata",
                    "Main table": "Starts row 7",
                    "Logic": "Rock values plus rock test ticks",
                },
            ]
        )
    )

    st.stop()


st.success(f"Imported source: {dataset.source_type}")

summary = dataset.summary or {}

metric_cols = st.columns(4)
metric_cols[0].metric("Groups", summary.get("groups", len(dataset.groups)))
metric_cols[1].metric("SAMP rows", len(dataset.groups.get("SAMP", pd.DataFrame())))
metric_cols[2].metric("LOCA rows", len(dataset.groups.get("LOCA", pd.DataFrame())))
metric_cols[3].metric("Source", dataset.source_type)


st.subheader("2. Preview imported data")

preview_tab_names = ["AGS Groups", "SAMP Register", "Issues"]
preview_tabs = st.tabs(preview_tab_names)

with preview_tabs[0]:
    if dataset.groups:
        group_name = st.selectbox(
            "Select group",
            list(dataset.groups.keys()),
            index=list(dataset.groups.keys()).index("SAMP") if "SAMP" in dataset.groups else 0,
        )
        show_light_table(dataset.groups[group_name])
    else:
        st.info("No AGS style groups available.")

with preview_tabs[1]:
    samp_df = get_samp_for_schedules(dataset)

    if samp_df.empty:
        st.warning("No SAMP group found. Schedule export needs SAMP rows.")
    else:
        show_light_table(samp_df)

with preview_tabs[2]:
    issues = dataset.issues or []

    if not issues:
        st.info("No issues reported.")
    else:
        issue_rows = []

        for issue in issues:
            issue_rows.append(
                {
                    "Severity": getattr(issue, "severity", ""),
                    "Group": getattr(issue, "group", ""),
                    "File": getattr(issue, "file", ""),
                    "Location": getattr(issue, "location", ""),
                    "Message": getattr(issue, "message", str(issue)),
                }
            )

        show_light_table(pd.DataFrame(issue_rows))


st.subheader("3. Preview schedules")

samp_df = get_samp_for_schedules(dataset)

if samp_df.empty:
    st.warning("No SAMP data available for schedule generation.")
    grids = {}

else:
    grids = build_all_grids(samp_df)

    schedule_tabs = st.tabs(list(grids.keys()))

    for tab, name in zip(schedule_tabs, grids.keys()):
        with tab:
            df = grids[name]
            st.markdown(f'<span class="small-green">Rows: {len(df)}</span>', unsafe_allow_html=True)
            show_light_table(df)


st.subheader("4. Exports")

export_cols = st.columns(3)

with export_cols[0]:
    if dataset.ags_text:
        st.download_button(
            label="Download AGS",
            data=dataset.ags_text.encode("utf-8"),
            file_name="export.ags",
            mime="text/plain",
        )
    else:
        st.button("Download AGS", disabled=True, help="AGS export is available from Flowfinity ZIP or AGS input.")

with export_cols[1]:
    if grids:
        st.download_button(
            label="Download all schedules",
            data=grids_to_excel_bytes(grids),
            file_name="igne_all_testing_schedules.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.button("Download all schedules", disabled=True)

with export_cols[2]:
    if grids:
        schedule_name = st.selectbox(
            "Single schedule",
            list(grids.keys()),
        )
        st.download_button(
            label="Download selected schedule",
            data=grids_to_excel_bytes({schedule_name: grids[schedule_name]}),
            file_name=f"{schedule_name.replace(' ', '_')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.button("Download selected schedule", disabled=True)

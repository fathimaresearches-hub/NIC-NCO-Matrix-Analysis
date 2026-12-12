
import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from io import BytesIO
from pathlib import Path

# --------------------------------------------------
# PAGE CONFIGURATION
# --------------------------------------------------

st.set_page_config(
    page_title="NIC–NCO Matrix Analytics",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)


# --------------------------------------------------
# INSTITUTIONAL DESIGN SYSTEM
# --------------------------------------------------

st.markdown("""
<style>

/* Main background */
.stApp {
    background-color: #F2F5F8;
}

/* Main content width */
.block-container {
    max-width: 1500px;
    padding-top: 2rem;
    padding-bottom: 3rem;
}

/* Typography */
h1, h2, h3 {
    color: #17365D !important;
    font-weight: 650 !important;
}

/* Metric cards */
[data-testid="stMetric"] {
    background: #FFFFFF;
    padding: 22px;
    border-radius: 12px;
    border: 1px solid #E2E8F0;
    box-shadow: 0 3px 12px rgba(20,45,70,0.05);
}

/* Metric labels */
[data-testid="stMetricLabel"] {
    color: #607286;
    font-size: 14px;
}

/* Metric values */
[data-testid="stMetricValue"] {
    color: #17365D;
    font-weight: 700;
}

/* Sidebar */
[data-testid="stSidebar"] {
    background-color: #102B46;
}

[data-testid="stSidebar"] * {
    color: #FFFFFF;
}

/* Tabs */
.stTabs [data-baseweb="tab"] {
    font-weight: 600;
    font-size: 14px;
    padding: 12px 16px;
}

.stTabs [aria-selected="true"] {
    color: #17365D;
    border-bottom: 3px solid #356B94;
}

/* Tables */
[data-testid="stDataFrame"] {
    border: 1px solid #E2E8F0;
    border-radius: 10px;
}

/* Buttons */
.stButton button,
.stDownloadButton button {
    background-color: #17365D;
    color: #FFFFFF;
    border-radius: 8px;
    border: 1px solid #17365D;
    font-weight: 600;
}

.stButton button:hover,
.stDownloadButton button:hover {
    background-color: #315B82;
    color: #FFFFFF;
}

/* Expanders */
[data-testid="stExpander"] {
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 10px;
}

/* Footer */
.portal-footer {
    text-align: center;
    padding: 22px;
    margin-top: 30px;
    color: #718096;
    font-size: 12px;
    border-top: 1px solid #DCE4EC;
}

/* REMOVE SIDEBAR COMPLETELY */
[data-testid="stSidebar"] {
    display: none !important;
}

/* REMOVE SIDEBAR COLLAPSE CONTROL */
[data-testid="collapsedControl"] {
    display: none !important;
}

/* FULL-WIDTH MAIN CONTENT */
.block-container {
    max-width: 1600px;
    padding-left: 3rem;
    padding-right: 3rem;
    padding-top: 2rem;
}


</style>
""", unsafe_allow_html=True)



# --------------------------------------------------
# INSTITUTIONAL HEADER - HIGH CONTRAST
# --------------------------------------------------

st.html("""
<div style="
    background: linear-gradient(120deg, #102B46, #244B70);
    padding: 38px 40px;
    border-radius: 14px;
    margin-bottom: 24px;
    box-shadow: 0 5px 18px rgba(16,43,70,0.15);
">

    <div style="
        color: #FFFFFF !important;
        font-size: 14px;
        letter-spacing: 2.5px;
        font-weight: 700;
        margin-bottom: 12px;
    ">
        INDUSTRIAL & OCCUPATIONAL CLASSIFICATION
    </div>

    <h1 style="
        color: #FFFFFF !important;
        font-size: 38px;
        font-weight: 750;
        margin: 0 0 12px 0;
        line-height: 1.25;
    ">
        NIC–NCO Matrix Analysis
    </h1>

    <p style="
        color: #EAF2FA !important;
        font-size: 17px;
        font-weight: 400;
        margin: 0;
        line-height: 1.6;
    ">
        Interactive Industrial and Occupational
        Classification Analysis Portal - Usual principal activity particulars of household members based on EU-2011
    </p>

</div>
""")



# --------------------------------------------------
# DATA LOADING FUNCTIONS
# --------------------------------------------------

@st.cache_data(show_spinner="Loading, did you know - Estimates place India’s green job potential at over 44 lakh jobs by 2030 across clean energy and green hydrogen targets, and 35 million green jobs by 2047")
def load_excel_data(file_bytes):

    excel = pd.ExcelFile(BytesIO(file_bytes))

    return {
        sheet: pd.read_excel(
            excel,
            sheet_name=sheet,
            index_col=0
        )
        for sheet in excel.sheet_names
    }


def clean_matrix(matrix):

    matrix = matrix.copy()

    matrix.index = matrix.index.astype(str)
    matrix.columns = matrix.columns.astype(str)

    matrix = matrix.drop(
        index="Total",
        columns="Total",
        errors="ignore"
    )

    matrix = matrix.apply(
        pd.to_numeric,
        errors="coerce"
    ).fillna(0)

    return matrix


def section_title(title, description):

    st.header(title)
    st.caption(description)


# --------------------------------------------------
# LOAD ANALYSIS FILES AUTOMATICALLY
# --------------------------------------------------

 
# --------------------------------------------------
# AUTOMATIC EXCEL FILE PATHS
# --------------------------------------------------

BASE_DIR = Path(__file__).resolve().parent

DATA_DIR = BASE_DIR / "data"

STAGE1_PATH = (
    DATA_DIR /
    "Stage_1_NIC_NCO_Analysis_EU2011_B51.xlsx"
)

STAGE2_PATH = (
    DATA_DIR /
    "Stage_2_NIC_NCO_Analysis_EU2011_B51.xlsx"
)



try:

    if not STAGE1_PATH.exists():
        raise FileNotFoundError(
            f"Stage 1 file not found: {STAGE1_PATH}"
        )

    if not STAGE2_PATH.exists():
        raise FileNotFoundError(
            f"Stage 2 file not found: {STAGE2_PATH}"
        )

    # Read Excel files
    stage1_bytes = STAGE1_PATH.read_bytes()
    stage2_bytes = STAGE2_PATH.read_bytes()

    stage1 = load_excel_data(stage1_bytes)
    stage2 = load_excel_data(stage2_bytes)

    # Find worksheets
    def get_sheet(data, expected):

        for name, sheet_data in data.items():

            cleaned_name = (
                name.strip()
                .rstrip(".")
                .strip()
                .replace(" ", "_")
                .casefold()
            )

            if cleaned_name == expected.casefold():
                return sheet_data

        raise ValueError(
            f"Missing worksheet: {expected}. "
            f"Available sheets: {list(data.keys())}"
        )

    # Stage 1 data
    summary = get_sheet(stage1, "Missing_Data")

    nic_frequency = get_sheet(
        stage1, "NIC_Frequency"
    )

    nco_frequency = get_sheet(
        stage1, "NCO_Frequency"
    )

    # Stage 2 data
    matrix_counts = clean_matrix(
        get_sheet(stage2, "10x10_Frequency")
    )

    matrix_percent = clean_matrix(
        get_sheet(stage2, "10x10_Percentage")
    )

    # Category order
    nic_order = list("0123456789")
    nco_order = list("123456789X")

    # NIC as columns and NCO as rows
    
# NIC as rows and NCO as columns

    matrix_counts = matrix_counts.reindex(
        index=nic_order,
        columns=nco_order,
        fill_value=0
    )
    
    matrix_percent = matrix_percent.reindex(
        index=nic_order,
        columns=nco_order,
        fill_value=0
    )
    
    # Matrix display labels
    matrix_counts.index.name = "Matrix NIC_NCO"
    matrix_counts.columns.name = "Matrix NIC_NCO / NCO_Division"
    
    matrix_percent.index.name = "Matrix NIC_NCO"
    matrix_percent.columns.name = "Matrix NIC_NCO / NCO_Division"


except Exception as e:

    st.error(
        f"Unable to load analysis files: {e}"
    )

    st.stop()

   
# --------------------------------------------------
# EXTRACT SUMMARY VALUES
# --------------------------------------------------

nic_valid = int(summary.loc["Valid Entries", "NIC"])
nco_valid = int(summary.loc["Valid Entries", "NCO"])

nic_missing = int(summary.loc["Missing Entries", "NIC"])
nco_missing = int(summary.loc["Missing Entries", "NCO"])

nic_invalid = int(summary.loc["Invalid Entries", "NIC"])
nco_invalid = int(summary.loc["Invalid Entries", "NCO"])

total_rows = int(summary.loc["Total Rows", "NIC"])

matrix_total = int(matrix_counts.values.sum())




# --------------------------------------------------
# INSTITUTIONAL WEBSITE NAVIGATION
# --------------------------------------------------

overview_tab, stage1_tab, stage2_tab, heatmap_tab = st.tabs([

    ":material/dashboard: Overview",

    ":material/analytics: Data Quality & Frequency",

    ":material/grid_on: Cross-classification Matrix",

    ":material/heatmap: Interactive Heatmaps",

    #":material/download: Downloads"

])




# ==================================================
# OVERVIEW
# ==================================================

with overview_tab:

    section_title(
        "Overview",
        "Summary of analysis of usual principal activity particulars of household members based on EU-2011 dataset"
    )

    col1, col2, col3, col4 = st.columns(4)

    col1.metric(
        "Total Observations",
        f"{total_rows:,}"
    )

    col2.metric(
        "Valid NIC Entries",
        f"{nic_valid:,}"
    )

    col3.metric(
        "Valid NCO Entries",
        f"{nco_valid:,}"
    )

    col4.metric(
        "Matrix Observations",
        f"{matrix_total:,}"
    )

    st.divider()

    st.subheader("Data Quality at a Glance")

    quality_data = pd.DataFrame({
        "Classification": ["NIC", "NCO"],
        "Valid": [nic_valid, nco_valid],
        "Missing": [nic_missing, nco_missing],
        "Invalid": [nic_invalid, nco_invalid]
    })

    quality_long = quality_data.melt(
        id_vars="Classification",
        var_name="Data Status",
        value_name="Frequency"
    )

    fig = px.bar(
        quality_long,
        x="Classification",
        y="Frequency",
        color="Data Status",
        barmode="group",
        text_auto=True,
        color_discrete_map={
            "Valid": "#27864B",
            "Missing": "#E5A33D",
            "Invalid": "#C94C4C"
        },
        title="NIC and NCO Data Quality"
    )

    fig.update_layout(
        template="plotly_white",
        height=420
    )

    st.plotly_chart(
        fig,
        use_container_width=True
    )

    #st.markdown("""
    #**Analytical framework**

    #- Stage 1: Data cleaning and Section (level 1) frequency analysis.
    #- Stage 2: NIC–NCO cross-classification matrix.
    #- Stage 3: Frequency and percentage heatmaps.
    #""")


# ==================================================
# STAGE 1: DATA ANALYSIS
# ==================================================

with stage1_tab:

    section_title(
        "Stage 1 – NIC and NCO Data Analysis",
        "Data quality, missing values, NIC's section and NCO's division distributions."
    )

    st.subheader("Missing and Invalid Data")

    st.dataframe(
        summary,
        use_container_width=True
    )

    
    st.subheader("NIC's Section Distribution (Level-1)")

    nic_display = nic_frequency.reset_index()

    nic_display.columns = [
        "NIC_Section",
        "Frequency",
        "Percentage"
    ]

    # Remove X from NIC display only
    nic_display = nic_display[
        nic_display["NIC_Section"].astype(str).str.strip().str.upper() != "X"
    ].copy()

    col1, col2 = st.columns(2)

    with col1:
        st.dataframe(
            nic_display,
            use_container_width=True,
            hide_index=True
        )

    with col2:
        fig = px.bar(
            nic_display,
            x="NIC_Section",
            y="Frequency",
            color="Frequency",
            color_continuous_scale="Blues",
            text="Frequency",
            title="NIC Frequency"
        )

        fig.update_layout(
            template="plotly_white"
        )

        st.plotly_chart(
            fig,
            use_container_width=True
        )


    
    st.subheader("NCO's Division Distribution (Level-1)")

    nco_display = nco_frequency.reset_index()

    nco_display.columns = [
        "NCO_Division",
        "Frequency",
        "Percentage"
    ]

    # Remove 0 from NCO display only
    nco_display = nco_display[
        nco_display["NCO_Division"].astype(str).str.strip() != "0"
    ].copy()

    col1, col2 = st.columns(2)

    with col1:
        st.dataframe(
            nco_display,
            use_container_width=True,
            hide_index=True
        )

    with col2:
        fig = px.bar(
            nco_display,
            x="NCO_Division",
            y="Frequency",
            color="Frequency",
            color_continuous_scale="Oranges",
            text="Frequency",
            title="NCO Frequency"
        )

        fig.update_layout(
            template="plotly_white"
        )

        st.plotly_chart(
            fig,
            use_container_width=True
        )



# ==================================================
# STAGE 2: MATRIX
# ==================================================

with stage2_tab:

    section_title(
        "Stage 2 – NIC–NCO Cross-classification",
        "A 10 × 10 matrix showing the relationship between "
        "NIC and NCO first-digit categories."
    )
    st.info(
    "NIC Sections ↓ (Rows)     |     "
    "NCO Divisions → (Columns)"
)

    matrix_choice = st.radio(
        "Select matrix:",
        ["Frequency", "Percentage"],
        horizontal=True
    )

    
# Matrix orientation explanation
st.markdown("""
<div style="
    background-color: #17365D;
    color: white;
    padding: 12px 18px;
    border-radius: 8px;
    margin-bottom: 12px;
    font-size: 15px;
    font-weight: 600;
">
    #↔ Columns: NIC Sections &nbsp;&nbsp; | &nbsp;&nbsp;
    #↕ Rows: NCO Divisions
</div>
""", unsafe_allow_html=True)

if matrix_choice == "Frequency":

    st.dataframe(
        matrix_counts,
        use_container_width=True
    )

else:

    st.dataframe(
        matrix_percent.style.format("{:.2f}%"),
        use_container_width=True
    )



# ==================================================
# STAGE 3: HEATMAPS
# ==================================================

with heatmap_tab:

    section_title(
        "Stage 3 – Heatmap Visualisation",
        "Explore the concentration and distribution of "
        "NIC–NCO classification combinations."
    )

    heatmap_choice = st.selectbox(
        "Choose visualisation:",
        ["Frequency Heatmap", "Percentage Heatmap"]
    )

    if heatmap_choice == "Frequency Heatmap":

        z = matrix_counts.values

        colors = "YlGnBu"

        title = "NIC–NCO Frequency Heatmap"

        colorbar_title = "Frequency"

        text_values = np.vectorize(
            lambda x: f"{int(x):,}"
        )(z)

    else:

        z = matrix_percent.values

        colors = "YlOrRd"

        title = "NIC–NCO Percentage Heatmap"

        colorbar_title = "Percentage (%)"

        text_values = np.vectorize(
            lambda x: f"{x:.1f}%"
        )(z)

    
    fig = go.Figure(
        data=go.Heatmap(
            z=z,
            x=nco_order,
            y=nic_order,
            text=text_values,
            texttemplate="%{text}",
            colorscale=colors,
            colorbar={
                "title": colorbar_title
            },
            hovertemplate=(
                "NIC_Section: %{y}<br>"
                "NCO_Division: %{x}<br>"
                "Value: %{z}<extra></extra>"
            )
        )
    )


    fig.update_layout(
        title=title,
        template="plotly_white",
        height=700,
        xaxis_title="NCO_Division",
        yaxis_title="NIC_Section",
        yaxis={
            "autorange": "reversed"
        }
    )

    st.plotly_chart(
        fig,
        use_container_width=True
    )

    st.download_button(
        "Download Heatmap as HTML",
        data=fig.to_html(
            full_html=True,
            include_plotlyjs=True
        ),
        file_name="NIC_NCO_Heatmap.html",
        mime="text/html"
    )

    
st.divider()

st.caption(
    "NIC–NCO Matrix Analysis | Interactive Data Analysis Portal"
)

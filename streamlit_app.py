
import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from io import BytesIO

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
# CUSTOM DESIGN
# --------------------------------------------------

st.markdown("""
<style>

.main {
    background-color: #F5F7FA;
}

.block-container {
    padding-top: 2rem;
    padding-bottom: 2rem;
    max-width: 1450px;
}

[data-testid="stMetric"] {
    background: white;
    padding: 18px;
    border-radius: 10px;
    border-left: 4px solid #315B82;
    box-shadow: 0 2px 8px rgba(0,0,0,0.04);
}

h1, h2, h3 {
    color: #17365D;
}

.stTabs [data-baseweb="tab"] {
    font-weight: 600;
}

.stTabs [aria-selected="true"] {
    color: #17365D;
}

</style>
""", unsafe_allow_html=True)



# --------------------------------------------------
# HEADER
# --------------------------------------------------

st.markdown("""
<div style="
    background: linear-gradient(110deg, #17365D, #315B82);
    padding: 28px 30px;
    border-radius: 12px;
    color: white;
    margin-bottom: 20px;
">

    <div style="display:flex;align-items:center;gap:15px;">

        <div style="
            font-size:42px;
            color:white;
        ">
            ▦
        </div>

        <div>
            <h1 style="
                color:white;
                margin:0;
                font-size:30px;
            ">
                NIC–NCO Matrix Analysis
            </h1>

            <p style="
                color:#DCE6F1;
                margin:7px 0 0 0;
                font-size:16px;
            ">
                Interactive Data Analysis Portal
            </p>
        </div>

    </div>

</div>
""", unsafe_allow_html=True)

st.markdown("""
Explore NIC 2008 and NCO 2004 classification
through data quality analysis, frequency distributions,
cross-classification matrices and interactive heatmaps.
""")

st.divider()


# --------------------------------------------------
# SIDEBAR: UPLOAD ANALYSIS OUTPUTS
# --------------------------------------------------

st.sidebar.title("Project Data")

st.sidebar.markdown(
    "Upload the Excel outputs generated from your Google Colab notebook."
)

stage1_file = st.sidebar.file_uploader(
    "Stage 1 – NIC/NCO Analysis",
    type=["xlsx"],
    key="stage1"
)

stage2_file = st.sidebar.file_uploader(
    "Stage 2 – NIC/NCO Matrix",
    type=["xlsx"],
    key="stage2"
)

st.sidebar.divider()

st.sidebar.caption(
    "This website uses the aggregated analysis outputs. "
    "The original survey dataset is not required."
)

# --------------------------------------------------
# DATA LOADING FUNCTIONS
# --------------------------------------------------

@st.cache_data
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
# CHECK FILE UPLOADS
# --------------------------------------------------

if stage1_file is None or stage2_file is None:

    st.info(
        "Please upload both Excel analysis files "
        "using the sidebar to open the dashboard."
    )

    st.markdown("### Expected files")

    st.markdown("""
    1. `Stage_1_NIC_NCO_Analysis.xlsx`
    2. `Stage_2_NIC_NCO_Matrix.xlsx`

    You can download both files from your existing
    Google Colab notebook.
    """)

    st.stop()


# --------------------------------------------------
# LOAD DATA
# --------------------------------------------------

try:

    stage1 = load_excel_data(
        stage1_file.getvalue()
    )

    stage2 = load_excel_data(
        stage2_file.getvalue()
    )

    required_stage1 = [
        "Missing_Data",
        "NIC_Frequency",
        "NCO_Frequency"
    ]

    required_stage2 = [
        "10x10_Frequency",
        "10x10_Percentage"
    ]

    for sheet in required_stage1:

        if sheet not in stage1:
            raise ValueError(
                f"Missing Stage 1 sheet: {sheet}"
            )

    for sheet in required_stage2:

        if sheet not in stage2:
            raise ValueError(
                f"Missing Stage 2 sheet: {sheet}"
            )

    summary = stage1["Missing_Data"]

    nic_frequency = stage1["NIC_Frequency"]
    nco_frequency = stage1["NCO_Frequency"]

    matrix_counts = clean_matrix(
        stage2["10x10_Frequency"]
    )

    matrix_percent = clean_matrix(
        stage2["10x10_Percentage"]
    )

    # Preserve the required classification order

    nic_order = list("0123456789")
    nco_order = list("123456789X")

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

except Exception as e:

    st.error(f"Unable to load the analysis files: {e}")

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
# WEBSITE NAVIGATION
# --------------------------------------------------

overview_tab, stage1_tab, stage2_tab, heatmap_tab, downloads_tab = st.tabs([

    "⌂  Overview",

    "▤  Data Quality & Frequency",

    "▦  Cross-classification Matrix",

    "▧  Interactive Heatmaps",

    "⇩  Downloads"

])



# ==================================================
# OVERVIEW
# ==================================================

with overview_tab:

    section_title(
        "Project Overview",
        "Summary of NIC 2008 and NCO 2004 classification analysis."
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

    st.markdown("""
    **Analytical framework**

    - Stage 1: Data cleaning and first-digit frequency analysis.
    - Stage 2: NIC–NCO cross-classification matrix.
    - Stage 3: Frequency and percentage heatmaps.
    """)


# ==================================================
# STAGE 1: DATA ANALYSIS
# ==================================================

with stage1_tab:

    section_title(
        "Stage 1 – NIC and NCO Data Analysis",
        "Data quality, missing values and first-digit distributions."
    )

    st.subheader("Missing and Invalid Data")

    st.dataframe(
        summary,
        use_container_width=True
    )

    st.subheader("NIC First-digit Distribution")

    nic_display = nic_frequency.reset_index()
    nic_display.columns = [
        "First Digit",
        "Frequency",
        "Percentage"
    ]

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
            x="First Digit",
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

    st.divider()

    st.subheader("NCO First-digit Distribution")

    nco_display = nco_frequency.reset_index()
    nco_display.columns = [
        "First Digit",
        "Frequency",
        "Percentage"
    ]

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
            x="First Digit",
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

    matrix_choice = st.radio(
        "Select matrix:",
        ["Frequency", "Percentage"],
        horizontal=True
    )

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
                "NIC: %{y}<br>"
                "NCO: %{x}<br>"
                "Value: %{z}<extra></extra>"
            )
        )
    )

    fig.update_layout(
        title=title,
        template="plotly_white",
        height=700,
        xaxis_title="NCO First Digit",
        yaxis_title="NIC First Digit",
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


# ==================================================
# DOWNLOADS
# ==================================================

with downloads_tab:

    section_title(
        "Download Analysis Outputs",
        "Download the NIC–NCO classification analysis "
        "and cross-classification results."
    )

    st.markdown("### Stage 1 – Data Quality & Frequency")

    st.write(
        "Download the original Excel workbook containing "
        "cleaned data, missing-data summary and frequency distributions."
    )

    st.download_button(
        label="Download Stage 1 Excel Analysis",
        data=stage1_file.getvalue(),
        file_name="NIC_NCO_Stage_1_Analysis.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    st.divider()

    st.markdown("### Stage 2 – Cross-classification Matrix")

    st.write(
        "Download the frequency and percentage matrices "
        "in a single Excel workbook."
    )

    matrix_buffer = BytesIO()

    with pd.ExcelWriter(
        matrix_buffer,
        engine="openpyxl"
    ) as writer:

        matrix_counts.to_excel(
            writer,
            sheet_name="10x10_Frequency"
        )

        matrix_percent.to_excel(
            writer,
            sheet_name="10x10_Percentage"
        )

    matrix_buffer.seek(0)

    st.download_button(
        label="Download NIC–NCO Matrix Excel",
        data=matrix_buffer.getvalue(),
        file_name="NIC_NCO_Stage_2_Matrix.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    st.divider()

    st.markdown("### Individual Matrix Downloads")

    col1, col2 = st.columns(2)

    with col1:

        st.download_button(
            label="Download Frequency Matrix (CSV)",
            data=matrix_counts.to_csv().encode("utf-8"),
            file_name="NIC_NCO_Frequency_Matrix.csv",
            mime="text/csv"
        )

    with col2:

        st.download_button(
            label="Download Percentage Matrix (CSV)",
            data=matrix_percent.to_csv().encode("utf-8"),
            file_name="NIC_NCO_Percentage_Matrix.csv",
            mime="text/csv"
        )

    st.divider()

    st.markdown("### Stage 3 – Heatmap")

    st.write(
        "Explore the interactive heatmaps in the "
        "Interactive Heatmaps section. You can download "
        "the visualisation as an interactive HTML file there."
    )


    
st.divider()

st.caption(
    "NIC–NCO Matrix Analysis | Interactive Data Analysis Portal"
)
)

# =========================================================
# GideonStats - Statistical Analysis and Research Reporting
# Updated with comprehensive diagnostics, effect sizes, post-hocs,
# robust inference, complete logistic evaluation, and the
# Comprehensive Research Report Generator.
# =========================================================

import streamlit as st
import pandas as pd
import numpy as np
import pyreadstat
import matplotlib.pyplot as plt
import seaborn as sns
import folium
from streamlit_folium import st_folium
import json
import urllib.request
from shapely.geometry import shape, Point
from folium.plugins import MarkerCluster
from libpysal.weights import KNN
from esda.moran import Moran, Moran_Local
from pyproj import Transformer, Geod
import io
import docx
import hashlib
import platform
from datetime import datetime
from difflib import SequenceMatcher

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

from reportlab.lib.pagesizes import letter
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    Image as RLImage, PageBreak
)

from scipy import stats
from scipy.stats import t as t_dist, norm

import statsmodels.api as sm
import statsmodels.formula.api as smf
from statsmodels.stats.outliers_influence import variance_inflation_factor
from statsmodels.stats.diagnostic import het_breuschpagan, het_white
from statsmodels.stats.multicomp import pairwise_tukeyhsd
import statsmodels.graphics.gofplots as smg

from sklearn.metrics import (
    mean_squared_error, r2_score, confusion_matrix,
    roc_curve, auc, accuracy_score, precision_recall_fscore_support
)

from lifelines import KaplanMeierFitter, CoxPHFitter
from lifelines.statistics import (
    logrank_test,
    multivariate_logrank_test,
    proportional_hazard_test
)
from sklearn.neighbors import NearestNeighbors


@st.cache_data(show_spinner=False)
def load_country_boundaries():
    """
    Load global country boundaries, including maritime EEZs.
    """

    url = (
        "https://zenodo.org/records/15012370/"
        "files/countries.json?download=1"
    )

    try:
        with urllib.request.urlopen(url, timeout=180) as response:
            geojson_data = json.loads(
                response.read().decode("utf-8")
            )

        country_boundaries = []

        if isinstance(geojson_data, list):
            features = geojson_data

        elif isinstance(geojson_data, dict):
            features = geojson_data.get("features", [])

        else:
            raise ValueError(
                "Unexpected geographical boundary data format."
            )

        country_boundaries = []

        for feature in features:
            properties = feature.get("properties", {})
            geometry_data = feature.get("geometry")

            country_name = (
                properties.get("name")
                or properties.get("NAME")
                or properties.get("ADMIN")
                or properties.get("COUNTRY")
                or properties.get("SOVEREIGNT")
                or properties.get("ISO_TER1")
                or properties.get("ISO_SOV1")
            )

            if country_name and geometry_data:
                country_boundaries.append({
                    "country": country_name,
                    "geometry": shape(geometry_data)
                })

        if not country_boundaries:
            raise ValueError(
                "No country boundary features were loaded."
            )

        return country_boundaries

    except Exception as e:
        raise RuntimeError(
            f"Unable to load country and EEZ boundaries: {e}"
        )


def identify_country(latitude, longitude, country_boundaries):
    """
    Identify the country containing a coordinate.
    """

    point = Point(longitude, latitude)

    for country in country_boundaries:
        if country["geometry"].covers(point):
            return country["country"]

    return "Unidentified"


# =========================================================
# HELPER FUNCTIONS FOR FIGURES, STATE HASHING & REGISTRY
# =========================================================

def fig_to_png_bytes(fig):
    """Converts a Matplotlib figure into high-DPI PNG bytes for report embedding."""
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=180, bbox_inches="tight")
    buf.seek(0)
    return buf.getvalue()


def compute_dataset_state_hash(df, upload_sig, source_label):
    """Generates a deterministic hash reflecting the uploaded file, source choice, and current cleaning state."""
    try:
        df_bytes = pd.util.hash_pandas_object(df, index=True).values.tobytes()
        cols_bytes = "|".join([f"{c}:{t}" for c, t in zip(df.columns, df.dtypes)]).encode("utf-8")
        raw = f"{upload_sig}|{source_label}|{df.shape}".encode("utf-8") + cols_bytes + df_bytes
        return hashlib.md5(raw).hexdigest()
    except Exception:
        fallback = f"{upload_sig}|{source_label}|{df.shape}|{list(df.columns)}".encode("utf-8")
        return hashlib.md5(fallback).hexdigest()


def ensure_registry_state():
    """Initializes central results registry structures in Streamlit session state."""
    if "analysis_registry" not in st.session_state:
        st.session_state["analysis_registry"] = {}
    if "registry_order" not in st.session_state:
        st.session_state["registry_order"] = []


def register_completed_analysis(
    analysis_id,
    analysis_name,
    category,
    dataset_sig,
    state_hash,
    source_label,
    variables,
    sample_size,
    methods,
    metrics=None,
    tables=None,
    figures=None,
    interpretation="",
    diagnostics=None,
    repro_code=""
):
    """
    Stores a successfully executed analysis into the central registry.
    - Deduplicates reruns of the exact same analysis specification (`analysis_id`).
    - Tags each record with `dataset_sig` and `state_hash` so stale results are detected.
    """
    ensure_registry_state()
    record = {
        "analysis_id": analysis_id,
        "analysis_name": analysis_name,
        "category": category,
        "dataset_sig": dataset_sig,
        "state_hash": state_hash,
        "source_label": source_label,
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "variables": variables,
        "sample_size": sample_size,
        "methods": methods,
        "metrics": metrics or {},
        "tables": tables or [],       # List of dicts: {"title": str, "df": pd.DataFrame}
        "figures": figures or [],     # List of dicts: {"caption": str, "bytes": bytes}
        "interpretation": interpretation,
        "diagnostics": diagnostics or {},
        "repro_code": repro_code
    }
    st.session_state["analysis_registry"][analysis_id] = record
    if analysis_id not in st.session_state["registry_order"]:
        st.session_state["registry_order"].append(analysis_id)


def get_dataset_registry_records(dataset_sig, current_state_hash):
    """
    Returns (active_records, stale_records) for the current uploaded dataset.
    Records from other uploaded files are excluded completely.
    """
    ensure_registry_state()
    active = []
    stale = []
    for aid in st.session_state["registry_order"]:
        rec = st.session_state["analysis_registry"].get(aid)
        if not rec or rec.get("dataset_sig") != dataset_sig:
            continue
        if rec.get("state_hash") == current_state_hash:
            active.append(rec)
        else:
            stale.append(rec)
    return active, stale


# =========================================================
# LEGACY WORD REPORT FUNCTION (PRESERVED FOR COMPATIBILITY)
# =========================================================

def create_word_report(data, analysis_results=None):
    report = Document()

    heading = report.add_heading(
        "GideonStats - Statistical Analysis Report", 0
    )
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER

    report.add_heading("1. Dataset Overview", level=1)
    report.add_paragraph(f"Observations: {data.shape[0]}")
    report.add_paragraph(f"Variables: {data.shape[1]}")
    report.add_paragraph(
        f"Total missing values: {int(data.isna().sum().sum())}"
    )

    report.add_heading("2. Variable Information", level=1)

    table = report.add_table(rows=1, cols=4)
    table.style = "Table Grid"

    headers = ["Variable", "Data Type", "Missing Values", "Unique Values"]

    for i, header in enumerate(headers):
        table.rows[0].cells[i].text = header

    for column in data.columns:
        cells = table.add_row().cells
        cells[0].text = str(column)
        cells[1].text = str(data[column].dtype)
        cells[2].text = str(data[column].isna().sum())
        cells[3].text = str(data[column].nunique())

    numeric_data = data.select_dtypes(include=np.number)

    if not numeric_data.empty:
        report.add_heading("3. Descriptive Statistics", level=1)

        summary = numeric_data.describe().T

        summary_table = report.add_table(rows=1, cols=7)
        summary_table.style = "Table Grid"

        headers = [
            "Variable", "Count", "Mean", "Std",
            "Minimum", "Median", "Maximum"
        ]

        for i, header in enumerate(headers):
            summary_table.rows[0].cells[i].text = header

        for variable, row in summary.iterrows():
            cells = summary_table.add_row().cells

            values = [
                variable,
                row["count"],
                row["mean"],
                row["std"],
                row["min"],
                row["50%"],
                row["max"]
            ]

            for i, value in enumerate(values):
                cells[i].text = str(round(value, 3)) if i > 0 else str(value)

    if analysis_results:
        report.add_heading("4. Inferential Statistical Results", level=1)

        for result_item in analysis_results:
            report.add_heading(
                result_item["analysis"], level=2
            )

            report.add_paragraph(
                f"Outcome variable: {result_item['outcome']}"
            )
            report.add_paragraph(
                f"Grouping variable: {result_item['group']}"
            )
            report.add_paragraph(
                f"Group 1 ({result_item['group_1']}): "
                f"N = {result_item['n1']}, "
                f"Mean = {result_item['mean1']:.3f}"
            )
            report.add_paragraph(
                f"Group 2 ({result_item['group_2']}): "
                f"N = {result_item['n2']}, "
                f"Mean = {result_item['mean2']:.3f}"
            )
            report.add_paragraph(
                f"Test statistic: t({result_item['df']:.2f}) "
                f"= {result_item['t']:.4f}"
            )
            report.add_paragraph(
                f"P-value: {result_item['p']:.6f}"
            )
            report.add_paragraph(
                f"Mean difference: "
                f"{result_item['mean_difference']:.4f}"
            )
            report.add_paragraph(
                f"95% Confidence Interval: "
                f"[{result_item['ci_lower']:.4f}, "
                f"{result_item['ci_upper']:.4f}]"
            )
            report.add_paragraph(
                f"Interpretation: {result_item['conclusion']}"
            )

    if "latest_ts_results" in st.session_state:
        ts_res = st.session_state["latest_ts_results"]

        report.add_heading("Time-Series Analysis & Forecasting", level=1)
        report.add_paragraph(
            f"Temporal modeling and forecasting were conducted on target variable '{ts_res['target']}' "
            f"using the {ts_res['model']} specification."
        )

        report.add_heading("In-Sample Accuracy Metrics", level=2)
        table = report.add_table(rows=4, cols=2)
        table.style = 'Table Grid'
        metrics_data = [
            ("Evaluation Metric", "Statistic Value"),
            ("Root Mean Squared Error (RMSE)", f"{ts_res['rmse']:.4f}"),
            ("Mean Absolute Error (MAE)", f"{ts_res['mae']:.4f}"),
            ("Mean Absolute Percentage Error (MAPE)", f"{ts_res['mape']:.2f}%")
        ]
        for i, row_data in enumerate(metrics_data):
            row = table.rows[i]
            row.cells[0].text = row_data[0]
            row.cells[1].text = row_data[1]

        report.add_paragraph().paragraph_format.space_after = docx.shared.Pt(12)

        report.add_heading(f"Generated Forecast Summary ({ts_res['model']})", level=2)
        fc_df = ts_res["forecast_df"]
        fc_table = report.add_table(rows=len(fc_df) + 1, cols=4)
        fc_table.style = 'Table Grid'

        headers = ["Period", "Forecasted Value", "Lower 95% CI", "Upper 95% CI"]
        for j, h in enumerate(headers):
            fc_table.rows[0].cells[j].text = h

        for idx, row_item in fc_df.iterrows():
            row = fc_table.rows[idx + 1]
            row.cells[0].text = str(row_item["Period"].strftime('%Y-%m-%d') if hasattr(row_item["Period"], 'strftime') else row_item["Period"])
            row.cells[1].text = f"{row_item['Forecasted Value']:.4f}"
            row.cells[2].text = f"{row_item['Lower 95% CI']:.4f}"
            row.cells[3].text = f"{row_item['Upper 95% CI']:.4f}"

    report.add_paragraph("Generated by GideonStats")

    buffer = io.BytesIO()
    report.save(buffer)
    buffer.seek(0)

    return buffer


# =========================================================
# COMPREHENSIVE RESEARCH REPORT ENGINE (WORD & PDF)
# =========================================================

def _add_docx_page_number(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls('w'))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def _add_docx_toc_field(paragraph):
    run = paragraph.add_run()
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> TOC \o "1-3" \h \z \u </w:instrText>' % nsdecls('w'))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def _style_docx_table(table, df):
    table.style = "Table Grid"
    df_disp = df.copy()
    if df_disp.index.name is not None or not isinstance(df_disp.index, pd.RangeIndex):
        df_disp = df_disp.reset_index()

    cols = list(df_disp.columns)
    for j, col_name in enumerate(cols):
        cell = table.rows[0].cells[j]
        cell.text = str(col_name)
        shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="1F4E78"/>')
        cell._tc.get_or_add_tcPr().append(shading)
        for p in cell.paragraphs:
            for r in p.runs:
                r.font.bold = True
                r.font.color.rgb = RGBColor(255, 255, 255)
                r.font.size = Pt(9.5)

    for idx, (_, row) in enumerate(df_disp.iterrows()):
        row_cells = table.add_row().cells
        for j, val in enumerate(row):
            if isinstance(val, float):
                txt = f"{val:.4f}" if not np.isnan(val) else "NA"
            else:
                txt = str(val)
            row_cells[j].text = txt
            if idx % 2 == 1:
                shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F2F6FA"/>')
                row_cells[j]._tc.get_or_add_tcPr().append(shading)
            for p in row_cells[j].paragraphs:
                for r in p.runs:
                    r.font.size = Pt(9)


def build_comprehensive_docx(data, dataset_name, source_label, selected_records, config):
    """Builds an editable, formatted Word (.docx) research report strictly from selected executed analyses."""
    doc = Document()

    # Configure margins & base typography
    for section in doc.sections:
        section.top_margin = Inches(0.9)
        section.bottom_margin = Inches(0.9)
        section.left_margin = Inches(0.9)
        section.right_margin = Inches(0.9)

        header = section.header
        hp = header.paragraphs[0]
        hp.text = f"{config['title']} | GideonStats"
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        for r in hp.runs:
            r.font.size = Pt(8.5)
            r.font.color.rgb = RGBColor(110, 110, 110)

        footer = section.footer
        fp = footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("Generated by GideonStats Statistical Reporting Engine  |  Page ")
        r1.font.size = Pt(8.5)
        r1.font.color.rgb = RGBColor(110, 110, 110)
        _add_docx_page_number(fp.add_run())

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(11)

    # Cover Page
    doc.add_paragraph().paragraph_format.space_before = Pt(48)
    p_type = doc.add_paragraph(config["report_type"].upper())
    p_type.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in p_type.runs:
        r.font.size = Pt(11)
        r.font.bold = True
        r.font.color.rgb = RGBColor(31, 78, 120)

    p_title = doc.add_heading(config["title"], level=0)
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph().paragraph_format.space_before = Pt(18)
    meta_lines = []
    if config.get("author", "").strip():
        meta_lines.append(f"Prepared by: {config['author'].strip()}")
    if config.get("institution", "").strip():
        meta_lines.append(f"Institution / Organisation: {config['institution'].strip()}")
    meta_lines.append(f"Dataset File: {dataset_name}")
    meta_lines.append(f"Active Dataset State: {source_label} ({data.shape[0]} observations, {data.shape[1]} variables)")
    meta_lines.append(f"Included Completed Analyses: {len(selected_records)}")
    meta_lines.append(f"Report Date: {datetime.now().strftime('%B %d, %Y at %H:%M:%S')}")

    for line in meta_lines:
        mp = doc.add_paragraph(line)
        mp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        mp.paragraph_format.space_after = Pt(4)

    doc.add_page_break()

    # Table of Contents Page
    doc.add_heading("Table of Contents", level=1)
    p_toc_note = doc.add_paragraph("(Right-click and select 'Update Field' in Microsoft Word to refresh page numbers.)")
    for r in p_toc_note.runs:
        r.font.italic = True
        r.font.size = Pt(9)
        r.font.color.rgb = RGBColor(100, 100, 100)
    p_toc = doc.add_paragraph()
    _add_docx_toc_field(p_toc)

    doc.add_paragraph("Included Sections Overview:", style="List Bullet")
    for idx, rec in enumerate(selected_records, start=1):
        doc.add_paragraph(f"{idx}. {rec['analysis_name']} ({rec['category']})", style="List Bullet")

    doc.add_page_break()

    rtype = config["report_type"]
    table_counter = 1
    figure_counter = 1

    # Section 1: Dataset Description / Executive Overview
    if rtype == "Academic Research Report":
        doc.add_heading("1. Executive Summary", level=1)
        doc.add_paragraph(
            f"This report documents {len(selected_records)} empirical statistical procedure(s) executed in GideonStats "
            f"on '{dataset_name}' ({source_label}, N = {data.shape[0]} observations across {data.shape[1]} variables). "
            f"Only analyses explicitly run and verified by the analyst are reported below."
        )

        doc.add_heading("2. Dataset Description", level=1)
        doc.add_paragraph(
            f"The evaluated dataset comprises {data.shape[0]} rows and {data.shape[1]} variables, "
            f"with {int(data.isna().sum().sum())} missing cells overall."
        )
        cleaning_log = st.session_state.get("cleaning_log", [])
        if source_label == "Cleaned dataset" and cleaning_log:
            doc.add_heading("2.1 Data Preparation & Cleaning Log", level=2)
            for step in cleaning_log:
                doc.add_paragraph(step, style="List Bullet")

        doc.add_heading("3. Statistical Methodology", level=1)
        methods_used = []
        for rec in selected_records:
            m_desc = f"{rec['analysis_name']} ({rec['methods']})"
            if m_desc not in methods_used:
                methods_used.append(m_desc)
        for m_desc in methods_used:
            doc.add_paragraph(m_desc, style="List Bullet")

        results_heading_num = "4"
        doc.add_heading(f"{results_heading_num}. Empirical Results & Interpretations", level=1)

    elif rtype == "Executive Statistical Report":
        doc.add_heading("1. Executive Overview", level=1)
        doc.add_paragraph(
            f"Dataset: '{dataset_name}' ({source_label}) | Sample Size: {data.shape[0]} rows, {data.shape[1]} variables | "
            f"Completed Procedures Summarised: {len(selected_records)}."
        )
        results_heading_num = "2"
        doc.add_heading(f"{results_heading_num}. Key Statistical Findings", level=1)

    else:  # Comprehensive Statistical Report
        doc.add_heading("1. Dataset Summary", level=1)
        doc.add_paragraph(
            f"Source File: {dataset_name} | Working State: {source_label} | "
            f"Observations: {data.shape[0]} | Variables: {data.shape[1]} | "
            f"Total Missing Cells: {int(data.isna().sum().sum())}."
        )
        cleaning_log = st.session_state.get("cleaning_log", [])
        if source_label == "Cleaned dataset" and cleaning_log:
            doc.add_heading("1.1 Applied Data Cleaning Operations", level=2)
            for step in cleaning_log:
                doc.add_paragraph(step, style="List Bullet")

        results_heading_num = "2"
        doc.add_heading(f"{results_heading_num}. Completed Statistical Analyses", level=1)

    # Dynamic Analysis Sections (Strictly user-selected completed analyses)
    for idx, rec in enumerate(selected_records, start=1):
        doc.add_heading(f"{results_heading_num}.{idx} {rec['analysis_name']}", level=2)

        meta_p = doc.add_paragraph()
        r_meta = meta_p.add_run(
            f"Category: {rec['category']}  |  Executed: {rec['timestamp']}  |  "
            f"Variables: {', '.join(rec['variables'])}  |  Sample Size: {rec['sample_size']}"
        )
        r_meta.font.size = Pt(9.5)
        r_meta.font.italic = True
        r_meta.font.color.rgb = RGBColor(80, 80, 80)

        doc.add_paragraph(f"Statistical Method: {rec['methods']}")

        # Key Metrics Summary
        if rec.get("metrics"):
            doc.add_heading("Key Test Statistics & Parameter Estimates", level=3)
            for mk, mv in rec["metrics"].items():
                doc.add_paragraph(f"{mk}: {mv}", style="List Bullet")

        # Statistical Tables
        if config.get("include_tables", True) and rec.get("tables"):
            for tbl_obj in rec["tables"]:
                df_tbl = tbl_obj["df"]
                if isinstance(df_tbl, pd.DataFrame) and not df_tbl.empty:
                    cap_p = doc.add_paragraph()
                    cap_r = cap_p.add_run(f"Table {table_counter}: {tbl_obj['title']}")
                    cap_r.font.bold = True
                    cap_r.font.size = Pt(10)
                    table_counter += 1

                    df_render = df_tbl.copy()
                    if df_render.index.name is not None or not isinstance(df_render.index, pd.RangeIndex):
                        df_render = df_render.reset_index()
                    w_table = doc.add_table(rows=1, cols=len(df_render.columns))
                    _style_docx_table(w_table, df_tbl)
                    doc.add_paragraph().paragraph_format.space_after = Pt(6)

        # Charts and Figures
        if config.get("include_graphs", True) and rec.get("figures"):
            for fig_obj in rec["figures"]:
                img_bytes = fig_obj.get("bytes")
                if img_bytes:
                    img_stream = io.BytesIO(img_bytes)
                    p_img = doc.add_paragraph()
                    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_img.add_run().add_picture(img_stream, width=Inches(5.6))

                    cap_f = doc.add_paragraph()
                    cap_f.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    cap_fr = cap_f.add_run(f"Figure {figure_counter}: {fig_obj['caption']}")
                    cap_fr.font.italic = True
                    cap_fr.font.size = Pt(9.5)
                    figure_counter += 1

        # Diagnostics
        if rec.get("diagnostics"):
            doc.add_heading("Model & Assumption Diagnostics", level=3)
            for dk, dv in rec["diagnostics"].items():
                doc.add_paragraph(f"{dk}: {dv}", style="List Bullet")

        # Interpretation
        if config.get("include_interpretations", True) and rec.get("interpretation"):
            doc.add_heading("Statistical Interpretation", level=3)
            doc.add_paragraph(rec["interpretation"])

    # Closing Synthesis & Methodological Scope (Strictly grounded in executed procedures)
    next_sec = int(results_heading_num) + 1
    if rtype == "Academic Research Report":
        doc.add_heading(f"{next_sec}. Discussion, Methodological Scope & Limitations", level=1)
        doc.add_paragraph(
            "All statistical findings above reflect exact calculations on complete observations for each specified procedure. "
            "Inferences apply strictly to the analyzed dataset variables and sample coverage; causal conclusions are not "
            "warranted from observational associations alone without controlled experimental assignment."
        )
        next_sec += 1
    elif rtype == "Executive Statistical Report":
        doc.add_heading(f"{next_sec}. Analytical Summary & Evidence Scope", level=1)
        doc.add_paragraph(
            "The findings compiled in this executive brief represent verified outputs from the selected statistical "
            "procedures executed on the active dataset. Decision-making should weigh both statistical significance "
            "(p-values) and practical magnitude (effect sizes, confidence intervals, and model fit)."
        )
        next_sec += 1
    else:
        doc.add_heading(f"{next_sec}. Summary & Methodological Notes", level=1)
        doc.add_paragraph(
            "Every statistic, table, and figure in this document corresponds directly to an analysis executed in GideonStats "
            "on the active dataset state. No unexecuted tests or synthetic estimates were generated."
        )
        next_sec += 1

    # Appendices (Reproducibility & Software Metadata)
    if config.get("include_appendices", True):
        doc.add_heading(f"{next_sec}. Appendix: Reproducibility & Software Environment", level=1)
        doc.add_paragraph(
            f"Software: GideonStats (Python {platform.python_version()}, "
            f"pandas {pd.__version__}, numpy {np.__version__}, scipy {stats.__name__}, statsmodels {sm.__version__})"
        )
        doc.add_paragraph(f"Active Dataset Signature: {st.session_state.get('active_upload_signature', 'N/A')}")
        for idx, rec in enumerate(selected_records, start=1):
            if rec.get("repro_code"):
                doc.add_heading(f"Appendix A.{idx}: Reproducible Code — {rec['analysis_name']}", level=2)
                code_p = doc.add_paragraph()
                code_r = code_p.add_run(rec["repro_code"])
                code_r.font.name = "Consolas"
                code_r.font.size = Pt(8.5)

    out_buf = io.BytesIO()
    doc.save(out_buf)
    out_buf.seek(0)
    return out_buf


def build_comprehensive_pdf(data, dataset_name, source_label, selected_records, config):
    """Builds a print-ready PDF report via ReportLab strictly from selected executed analyses."""
    out_buf = io.BytesIO()
    pdf_doc = SimpleDocTemplate(
        out_buf,
        pagesize=letter,
        rightMargin=0.75 * inch,
        leftMargin=0.75 * inch,
        topMargin=0.8 * inch,
        bottomMargin=0.8 * inch,
        title=config["title"]
    )

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "GS_Title", parent=styles["Title"], fontSize=20, leading=24,
        textColor=colors.HexColor("#1F4E78"), spaceAfter=12
    )
    subtitle_style = ParagraphStyle(
        "GS_Subtitle", parent=styles["Normal"], fontSize=11, leading=15,
        alignment=1, textColor=colors.HexColor("#444444"), spaceAfter=6
    )
    h1_style = ParagraphStyle(
        "GS_H1", parent=styles["Heading1"], fontSize=14, leading=18,
        textColor=colors.HexColor("#1F4E78"), spaceBefore=14, spaceAfter=6
    )
    h2_style = ParagraphStyle(
        "GS_H2", parent=styles["Heading2"], fontSize=12, leading=15,
        textColor=colors.HexColor("#2E75B6"), spaceBefore=10, spaceAfter=4
    )
    h3_style = ParagraphStyle(
        "GS_H3", parent=styles["Heading3"], fontSize=10.5, leading=13,
        textColor=colors.HexColor("#333333"), spaceBefore=6, spaceAfter=3
    )
    body_style = ParagraphStyle(
        "GS_Body", parent=styles["Normal"], fontSize=10, leading=14, spaceAfter=6
    )
    caption_style = ParagraphStyle(
        "GS_Caption", parent=styles["Normal"], fontSize=9, leading=12,
        textColor=colors.HexColor("#555555"), spaceBefore=4, spaceAfter=4
    )
    code_style = ParagraphStyle(
        "GS_Code", parent=styles["Code"], fontSize=8, leading=10,
        backColor=colors.HexColor("#F5F5F5"), spaceBefore=4, spaceAfter=8
    )

    def _esc(text):
        return (
            str(text)
            .replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
        )

    story = []
    story.append(Spacer(1, 0.8 * inch))
    story.append(Paragraph(_esc(config["report_type"].upper()), subtitle_style))
    story.append(Paragraph(_esc(config["title"]), title_style))
    story.append(Spacer(1, 0.2 * inch))

    if config.get("author", "").strip():
        story.append(Paragraph(f"<b>Author:</b> {_esc(config['author'].strip())}", subtitle_style))
    if config.get("institution", "").strip():
        story.append(Paragraph(f"<b>Institution / Organisation:</b> {_esc(config['institution'].strip())}", subtitle_style))
    story.append(Paragraph(f"<b>Dataset:</b> {_esc(dataset_name)} ({_esc(source_label)})", subtitle_style))
    story.append(Paragraph(f"<b>Dimensions:</b> {data.shape[0]} observations, {data.shape[1]} variables", subtitle_style))
    story.append(Paragraph(f"<b>Generated:</b> {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}", subtitle_style))
    story.append(PageBreak())

    # Contents Summary
    story.append(Paragraph("Report Contents", h1_style))
    for idx, rec in enumerate(selected_records, start=1):
        story.append(Paragraph(f"{idx}. {_esc(rec['analysis_name'])} ({_esc(rec['category'])})", body_style))
    story.append(Spacer(1, 0.15 * inch))

    rtype = config["report_type"]
    table_counter = 1
    figure_counter = 1

    if rtype == "Academic Research Report":
        story.append(Paragraph("1. Executive Summary & Dataset Description", h1_style))
        story.append(Paragraph(
            f"This report presents {len(selected_records)} completed statistical analysis procedure(s) executed on "
            f"'{_esc(dataset_name)}' ({_esc(source_label)}, N = {data.shape[0]} observations, {data.shape[1]} variables, "
            f"{int(data.isna().sum().sum())} missing values).",
            body_style
        ))
        sec_num = "2"
        story.append(Paragraph(f"{sec_num}. Empirical Results & Interpretations", h1_style))
    elif rtype == "Executive Statistical Report":
        story.append(Paragraph("1. Executive Overview", h1_style))
        story.append(Paragraph(
            f"Active Dataset: '{_esc(dataset_name)}' ({_esc(source_label)}) | N = {data.shape[0]} | "
            f"Variables = {data.shape[1]} | Completed Procedures = {len(selected_records)}.",
            body_style
        ))
        sec_num = "2"
        story.append(Paragraph(f"{sec_num}. Key Findings", h1_style))
    else:
        story.append(Paragraph("1. Dataset Summary", h1_style))
        story.append(Paragraph(
            f"File: '{_esc(dataset_name)}' | State: {_esc(source_label)} | Observations: {data.shape[0]} | "
            f"Variables: {data.shape[1]} | Missing Values: {int(data.isna().sum().sum())}.",
            body_style
        ))
        sec_num = "2"
        story.append(Paragraph(f"{sec_num}. Completed Statistical Analyses", h1_style))

    for idx, rec in enumerate(selected_records, start=1):
        story.append(Paragraph(f"{sec_num}.{idx} {_esc(rec['analysis_name'])}", h2_style))
        story.append(Paragraph(
            f"<i>Category: {_esc(rec['category'])} | Executed: {_esc(rec['timestamp'])} | "
            f"Variables: {_esc(', '.join(rec['variables']))} | Sample Size: {_esc(rec['sample_size'])}</i>",
            caption_style
        ))
        story.append(Paragraph(f"<b>Method:</b> {_esc(rec['methods'])}", body_style))

        if rec.get("metrics"):
            story.append(Paragraph("Key Statistics & Estimates", h3_style))
            for mk, mv in rec["metrics"].items():
                story.append(Paragraph(f"&bull; <b>{_esc(mk)}:</b> {_esc(mv)}", body_style))

        if config.get("include_tables", True) and rec.get("tables"):
            for tbl_obj in rec["tables"]:
                df_tbl = tbl_obj["df"]
                if isinstance(df_tbl, pd.DataFrame) and not df_tbl.empty:
                    story.append(Paragraph(f"<b>Table {table_counter}: {_esc(tbl_obj['title'])}</b>", caption_style))
                    table_counter += 1

                    df_disp = df_tbl.copy()
                    if df_disp.index.name is not None or not isinstance(df_disp.index, pd.RangeIndex):
                        df_disp = df_disp.reset_index()

                    # Limit columns to max 8 so PDF table fits cleanly within margins
                    df_disp = df_disp.iloc[:40, :8]
                    t_data = [[_esc(c) for c in df_disp.columns]]
                    for _, r_vals in df_disp.iterrows():
                        row_str = []
                        for val in r_vals:
                            if isinstance(val, float):
                                row_str.append(f"{val:.4f}" if not np.isnan(val) else "NA")
                            else:
                                row_str.append(_esc(str(val))[:38])
                        t_data.append(row_str)

                    col_w = (6.8 * inch) / max(len(df_disp.columns), 1)
                    rl_table = Table(t_data, colWidths=[col_w] * len(df_disp.columns), repeatRows=1)
                    rl_table.setStyle(TableStyle([
                        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
                        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                        ("FONTSIZE", (0, 0), (-1, -1), 7.5),
                        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CCCCCC")),
                        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F2F6FA")]),
                        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                        ("LEFTPADDING", (0, 0), (-1, -1), 4),
                        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                    ]))
                    story.append(rl_table)
                    story.append(Spacer(1, 0.1 * inch))

        if config.get("include_graphs", True) and rec.get("figures"):
            for fig_obj in rec["figures"]:
                img_bytes = fig_obj.get("bytes")
                if img_bytes:
                    rl_img = RLImage(io.BytesIO(img_bytes), width=5.4 * inch, height=3.1 * inch, kind="proportional")
                    story.append(rl_img)
                    story.append(Paragraph(f"<i>Figure {figure_counter}: {_esc(fig_obj['caption'])}</i>", caption_style))
                    figure_counter += 1

        if rec.get("diagnostics"):
            story.append(Paragraph("Diagnostics", h3_style))
            for dk, dv in rec["diagnostics"].items():
                story.append(Paragraph(f"&bull; <b>{_esc(dk)}:</b> {_esc(dv)}", body_style))

        if config.get("include_interpretations", True) and rec.get("interpretation"):
            story.append(Paragraph("Interpretation", h3_style))
            story.append(Paragraph(_esc(rec["interpretation"]), body_style))

    if config.get("include_appendices", True):
        story.append(Paragraph(f"{int(sec_num) + 1}. Appendix: Reproducibility & Environment", h1_style))
        story.append(Paragraph(
            f"Software: GideonStats | Python {platform.python_version()} | pandas {pd.__version__} | "
            f"numpy {np.__version__} | statsmodels {sm.__version__}",
            body_style
        ))
        for idx, rec in enumerate(selected_records, start=1):
            if rec.get("repro_code"):
                story.append(Paragraph(f"<b>Appendix A.{idx}: {_esc(rec['analysis_name'])}</b>", caption_style))
                story.append(Paragraph(_esc(rec["repro_code"]).replace("\n", "<br/>"), code_style))

    def _add_pdf_page_num(canvas, doc_obj):
        canvas.saveState()
        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(colors.grey)
        canvas.drawCentredString(letter[0] / 2.0, 0.45 * inch, f"GideonStats Research Report  |  Page {doc_obj.page}")
        canvas.restoreState()

    pdf_doc.build(story, onFirstPage=_add_pdf_page_num, onLaterPages=_add_pdf_page_num)
    out_buf.seek(0)
    return out_buf


# =========================================================
# STREAMLIT APPLICATION CONFIGURATION & NAVIGATION
# =========================================================

st.set_page_config(
    page_title="GideonStats",
    page_icon="📊",
    layout="wide"
)

ensure_registry_state()

st.sidebar.title("GideonStats Navigation")
nav_section = st.sidebar.radio(
    "Go to",
    [
        "Statistical Analysis Workspace",
        "Comprehensive Research Report"
    ],
    key="gideonstats_nav_menu"
)

if st.session_state.get("active_upload_signature"):
    _sig = st.session_state["active_upload_signature"]
    _src = st.session_state.get("current_analysis_source", "Cleaned dataset")
    _df_cur = st.session_state.get("cleaned_data") if _src == "Cleaned dataset" else st.session_state.get("original_data")
    if _df_cur is not None:
        _cur_hash = compute_dataset_state_hash(_df_cur, _sig, _src)
        _act_list, _stale_list = get_dataset_registry_records(_sig, _cur_hash)
        st.sidebar.divider()
        st.sidebar.metric("Completed Analyses (Active)", len(_act_list))
        if _stale_list:
            st.sidebar.warning(f"{len(_stale_list)} stale result(s) from prior dataset state.")

st.title("GideonStats")
st.subheader("Statistical Analysis and Research Reporting")

uploaded_file = st.file_uploader(
    "Upload Excel, CSV or SPSS dataset",
    type=["csv", "xlsx", "xls", "sav"]
)


def format_p_value(p):
    if p < 0.001:
        return "p < 0.001"
    else:
        return f"p = {p:.4f}"


def conclusion(p):
    if p < 0.05:
        return (
            "The result is statistically significant at "
            "the 5% significance level."
        )
    return (
        "The result is not statistically significant at "
        "the 5% significance level."
    )


def shapiro_result(values):
    values = pd.Series(values).dropna()

    if 3 <= len(values) <= 5000 and values.nunique() > 1:
        result = stats.shapiro(values)
        return f"W = {result.statistic:.4f}, {format_p_value(result.pvalue)}"

    return "Not evaluated (requires 3–5000 observations with variation)."


def welch_df(x, y):
    vx = np.var(x, ddof=1)
    vy = np.var(y, ddof=1)
    nx, ny = len(x), len(y)

    numerator = (vx / nx + vy / ny) ** 2
    denominator = (
        (vx / nx) ** 2 / (nx - 1) +
        (vy / ny) ** 2 / (ny - 1)
    )

    return numerator / denominator


def survival_p_interpretation(p_value):
    if p_value < 0.001:
        return "The result is highly statistically significant (p < 0.001)."
    elif p_value < 0.05:
        return f"The result is statistically significant ({format_p_value(p_value)})."
    else:
        return f"The result is not statistically significant ({format_p_value(p_value)})."


def interpret_hazard_ratio(hr):
    if hr > 1:
        return f"The predictor is associated with a {((hr - 1) * 100):.2f}% increase in hazard."
    elif hr < 1:
        return f"The predictor is associated with a {((1 - hr) * 100):.2f}% decrease in hazard."
    else:
        return "The predictor shows no estimated change in hazard."


def games_howell(data_df, outcome_col, group_col):
    """Calculates Games-Howell post-hoc test for unequal variances."""
    groups = data_df[group_col].dropna().unique()
    group_data = [data_df[data_df[group_col] == g][outcome_col].dropna().values for g in groups]

    comparisons = []
    k = len(groups)

    for i in range(k):
        for j in range(i + 1, k):
            g1, g2 = groups[i], groups[j]
            x1, x2 = group_data[i], group_data[j]

            n1, n2 = len(x1), len(x2)
            m1, m2 = np.mean(x1), np.mean(x2)
            v1, v2 = np.var(x1, ddof=1), np.var(x2, ddof=1)

            mean_diff = m1 - m2
            se = np.sqrt(v1/n1 + v2/n2)

            df = (v1/n1 + v2/n2)**2 / (((v1/n1)**2 / (n1 - 1)) + ((v2/n2)**2 / (n2 - 1)))

            t_val = mean_diff / se
            p_val = 2 * (1 - t_dist.cdf(abs(t_val), df))

            num_comparisons = k * (k - 1) / 2
            p_adj = min(1.0, p_val * num_comparisons)

            critical = t_dist.ppf(1 - 0.05 / (2 * num_comparisons), df) if num_comparisons > 0 else 1.96
            ci_lower = mean_diff - critical * se
            ci_upper = mean_diff + critical * se

            comparisons.append({
                "Group 1": str(g1),
                "Group 2": str(g2),
                "Mean Difference": mean_diff,
                "Std. Error": se,
                "t-statistic": t_val,
                "df": df,
                "p-value": p_val,
                "p-adjusted": p_adj,
                "CI Lower": ci_lower,
                "CI Upper": ci_upper
            })

    return pd.DataFrame(comparisons)


def render_comprehensive_report_ui(data, uploaded_filename, upload_signature, current_state_hash, analysis_source):
    """Renders the Comprehensive Research Report Generator interface."""
    st.header("Comprehensive Research Report Generator")
    st.caption(
        "Compiles only the statistical analyses you have actually executed on the active dataset state "
        "into an editable Microsoft Word (.docx) or print-ready PDF (.pdf) research document."
    )

    active_records, stale_records = get_dataset_registry_records(upload_signature, current_state_hash)

    if stale_records:
        st.warning(
            f"⚠️ {len(stale_records)} earlier analysis result(s) were performed before recent data cleaning "
            f"or dataset source switching and are marked as stale so they will not be silently mixed with current results."
        )
        with st.expander("View Stale Analyses (Excluded from Active Report)", expanded=False):
            for srec in stale_records:
                st.write(f"- **{srec['analysis_name']}** ({srec['category']}) — executed at {srec['timestamp']} on `{srec['source_label']}`")
            if st.button("Clear Stale Results from Session", key="clear_stale_registry_btn"):
                for srec in stale_records:
                    aid = srec["analysis_id"]
                    st.session_state["analysis_registry"].pop(aid, None)
                    if aid in st.session_state["registry_order"]:
                        st.session_state["registry_order"].remove(aid)
                st.rerun()

    if not active_records:
        st.info(
            "No completed analyses have been recorded yet for the current dataset state. "
            "Please open the **Statistical Analysis Workspace**, run one or more procedures "
            "(e.g., Descriptive Statistics, Normality Tests, Inferential Tests, Regression, Survival Analysis, or Time-Series Modeling), "
            "and return here to compile your report."
        )
        return

    st.subheader("1. Select Completed Analyses to Include")
    col_sel1, col_sel2 = st.columns([1, 1])
    with col_sel1:
        if st.button("Select All Completed Analyses", key="btn_select_all_analyses"):
            for rec in active_records:
                st.session_state[f"chk_reg_{rec['analysis_id']}"] = True
    with col_sel2:
        if st.button("Deselect All", key="btn_deselect_all_analyses"):
            for rec in active_records:
                st.session_state[f"chk_reg_{rec['analysis_id']}"] = False

    selected_records = []

    for rec in active_records:
        chk_key = f"chk_reg_v2_{rec['analysis_id']}"

        if chk_key not in st.session_state:
            st.session_state[chk_key] = False
        label = (
            f"**{rec['analysis_name']}** — Category: `{rec['category']}` | "
            f"Variables: `{', '.join(rec['variables'])}` | N = {rec['sample_size']} | "
            f"Run: {rec['timestamp']}"
        )
        if st.checkbox(label, key=chk_key):
            selected_records.append(rec)

    st.divider()
    st.subheader("2. Report Metadata & Structure Configuration")

    c_meta1, c_meta2 = st.columns(2)
    with c_meta1:
        report_title = st.text_input(
            "Report Title",
            value=f"Statistical Analysis Report: {uploaded_filename}",
            key="crg_report_title"
        )
        author_name = st.text_input(
            "Author Name (optional)",
            value="",
            key="crg_author_name"
        )
    with c_meta2:
        institution_name = st.text_input(
            "Institution or Organisation (optional)",
            value="",
            key="crg_institution_name"
        )
        report_type = st.selectbox(
            "Report Type",
            [
                "Comprehensive Statistical Report",
                "Academic Research Report",
                "Executive Statistical Report"
            ],
            key="crg_report_type"
        )

    st.subheader("3. Content Inclusion Options")
    c_opt1, c_opt2, c_opt3, c_opt4 = st.columns(4)
    inc_tables = c_opt1.checkbox("Include Statistical Tables", value=True, key="crg_inc_tables")
    inc_graphs = c_opt2.checkbox("Include Graphs & Figures", value=True, key="crg_inc_graphs")
    inc_interp = c_opt3.checkbox("Include Interpretations", value=True, key="crg_inc_interp")
    inc_appendices = c_opt4.checkbox("Include Reproducibility Appendix", value=True, key="crg_inc_appendices")

    if not selected_records:
        st.warning("Select at least one completed analysis above to preview and generate the report.")
        return

    report_config = {
        "title": report_title.strip() or "GideonStats Research Report",
        "author": author_name,
        "institution": institution_name,
        "report_type": report_type,
        "include_tables": inc_tables,
        "include_graphs": inc_graphs,
        "include_interpretations": inc_interp,
        "include_appendices": inc_appendices
    }

    # Live Preview
    with st.expander("4. Live Report Preview", expanded=True):
        st.markdown(f"### {report_config['title']}")
        meta_preview = [f"**Format:** {report_type}", f"**Dataset:** {uploaded_filename} ({analysis_source})"]
        if author_name.strip():
            meta_preview.append(f"**Author:** {author_name.strip()}")
        if institution_name.strip():
            meta_preview.append(f"**Institution:** {institution_name.strip()}")
        st.write(" | ".join(meta_preview))
        st.divider()

        for idx, rec in enumerate(selected_records, start=1):
            st.markdown(f"#### {idx}. {rec['analysis_name']} ({rec['category']})")
            st.caption(f"Executed: {rec['timestamp']} | Variables: {', '.join(rec['variables'])} | Sample Size: {rec['sample_size']}")
            if rec.get("metrics"):
                for mk, mv in rec["metrics"].items():
                    st.write(f"- **{mk}:** {mv}")
            if inc_tables and rec.get("tables"):
                for tbl in rec["tables"]:
                    st.write(f"**{tbl['title']}**")
                    st.dataframe(tbl["df"], use_container_width=True)
            if inc_graphs and rec.get("figures"):
                for fig_item in rec["figures"]:
                    st.image(fig_item["bytes"], caption=fig_item["caption"], use_container_width=False)
            if inc_interp and rec.get("interpretation"):
                st.info(rec["interpretation"])

    # Generate & Download
    st.subheader("5. Generate & Download Final Report")
    if st.button("Compile Word (.docx) and PDF (.pdf) Reports", type="primary", key="crg_generate_btn"):
        try:
            with st.spinner("Compiling formatted Word and PDF research reports..."):
                docx_bytes = build_comprehensive_docx(
                    data=data,
                    dataset_name=uploaded_filename,
                    source_label=analysis_source,
                    selected_records=selected_records,
                    config=report_config
                )
                pdf_bytes = build_comprehensive_pdf(
                    data=data,
                    dataset_name=uploaded_filename,
                    source_label=analysis_source,
                    selected_records=selected_records,
                    config=report_config
                )
                st.session_state["compiled_report_docx"] = docx_bytes.getvalue()
                st.session_state["compiled_report_pdf"] = pdf_bytes.getvalue()
                st.session_state["compiled_report_prefix"] = report_type.replace(" ", "_")
            st.success("Report compiled successfully! Download your editable Word document or print-ready PDF below.")
        except Exception as rep_err:
            st.error(f"Error generating report: {rep_err}")

    if "compiled_report_docx" in st.session_state and "compiled_report_pdf" in st.session_state:
        prefix = st.session_state.get("compiled_report_prefix", "GideonStats_Report")
        dl1, dl2 = st.columns(2)
        with dl1:
            st.download_button(
                label="📄 Download Editable Word Report (.docx)",
                data=st.session_state["compiled_report_docx"],
                file_name=f"GideonStats_{prefix}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                key="dl_comp_docx"
            )
        with dl2:
            st.download_button(
                label="📑 Download Print-Ready PDF Report (.pdf)",
                data=st.session_state["compiled_report_pdf"],
                file_name=f"GideonStats_{prefix}.pdf",
                mime="application/pdf",
                key="dl_comp_pdf"
            )


# =========================================================
# MAIN APPLICATION WORKFLOW
# =========================================================

if uploaded_file is not None:

    try:
        filename = uploaded_file.name.lower()

        if filename.endswith(".csv"):
            data = pd.read_csv(uploaded_file)

        elif filename.endswith((".xlsx", ".xls")):
            data = pd.read_excel(uploaded_file)

        else:
            data, metadata = pyreadstat.read_sav(uploaded_file)

        st.success("Dataset uploaded successfully.")

        # ---------------------------------------------------------
        # DATA CLEANING AND PREPARATION
        # Keep the uploaded original separate from the working copy.
        # ---------------------------------------------------------
        upload_signature = hashlib.md5(uploaded_file.getvalue()).hexdigest()

        if st.session_state.get("active_upload_signature") != upload_signature:
            st.session_state["active_upload_signature"] = upload_signature
            st.session_state["original_data"] = data.copy(deep=True)
            st.session_state["cleaned_data"] = data.copy(deep=True)
            st.session_state["cleaning_log"] = []
            st.session_state.pop("compiled_report_docx", None)
            st.session_state.pop("compiled_report_pdf", None)

        if "cleaned_data" not in st.session_state:
            st.session_state["original_data"] = data.copy(deep=True)
            st.session_state["cleaned_data"] = data.copy(deep=True)
            st.session_state["cleaning_log"] = []

        if nav_section == "Comprehensive Research Report":
            analysis_source = st.radio(
                "Active dataset version for report",
                ["Cleaned dataset", "Original uploaded dataset"],
                horizontal=True,
                key="analysis_source_" + upload_signature[:10]
            )
            st.session_state["current_analysis_source"] = analysis_source
            active_df = (
                st.session_state["cleaned_data"].copy(deep=True)
                if analysis_source == "Cleaned dataset"
                else st.session_state["original_data"].copy(deep=True)
            )
            current_state_hash = compute_dataset_state_hash(active_df, upload_signature, analysis_source)
            render_comprehensive_report_ui(
                data=active_df,
                uploaded_filename=uploaded_file.name,
                upload_signature=upload_signature,
                current_state_hash=current_state_hash,
                analysis_source=analysis_source
            )
        else:
            with st.expander("Data Cleaning & Preparation", expanded=False):
                st.caption(
                    "Review data quality, apply automatic or manual cleaning, "
                    "and keep the original uploaded dataset unchanged."
                )

                auto_tab, manual_tab, history_tab = st.tabs(
                    ["Automatic Cleaning", "Manual Cleaning", "Cleaning History & Export"]
                )

                with auto_tab:
                    st.subheader("Automatic Data Cleaning")
                    st.write(
                        "Choose the operations GideonStats should perform. "
                        "Potential outliers are reported, not automatically deleted."
                    )

                    auto_trim = st.checkbox(
                        "Trim leading/trailing spaces & clean column names",
                        value=True,
                        key="auto_trim_text"
                    )
                    auto_missing = st.checkbox(
                        "Recognise common missing-value labels (NA, N/A, NULL, Missing, empty cells)",
                        value=True,
                        key="auto_missing_labels"
                    )
                    auto_duplicates = st.checkbox(
                        "Remove exact & near-duplicate rows",
                        value=True,
                        key="auto_remove_duplicates"
                    )
                    auto_currency = st.checkbox(
                        "Clean numbers stored as text / currency (remove $, commas)",
                        value=True,
                        key="auto_clean_currency"
                    )
                    auto_gender = st.checkbox(
                        "Standardise Gender categories (Male/Female/M/F)",
                        value=True,
                        key="auto_standardize_gender"
                    )
                    auto_dates = st.checkbox(
                        "Parse mixed date formats into standard datetime",
                        value=True,
                        key="auto_parse_dates"
                    )
                    auto_outliers = st.checkbox(
                        "Clean impossible values (e.g. Age < 0 or Age > 120)",
                        value=True,
                        key="auto_clean_impossible"
                    )
                    auto_impute = st.checkbox(
                        "Fill missing values (numeric: median; categorical: most frequent value)",
                        value=False,
                        key="auto_fill_missing"
                    )
                    auto_detect_numeric = st.checkbox(
                        "Detect and convert numeric-looking text columns (and identify text-stored numeric variables)",
                        value=True,
                        key="auto_detect_numeric_text"
                    )

                    if st.button("Apply selected automatic cleaning", key="apply_auto_cleaning"):
                        cleaned = st.session_state["cleaned_data"].copy(deep=True)
                        changes = []

                        if auto_trim:
                            old_cols = cleaned.columns.tolist()
                            cleaned.columns = [str(c).strip() for c in cleaned.columns]
                            if old_cols != cleaned.columns.tolist():
                                changes.append("Cleaned and trimmed column names.")

                        if auto_trim or auto_missing:
                            for column in cleaned.columns:
                                if (
                                    pd.api.types.is_object_dtype(cleaned[column])
                                    or pd.api.types.is_string_dtype(cleaned[column])
                                ):
                                    before_missing = int(cleaned[column].isna().sum())

                                    def clean_text_value(value):
                                        if pd.isna(value):
                                            return np.nan
                                        if not isinstance(value, str):
                                            value = str(value)
                                        value = value.strip() if auto_trim else value
                                        if auto_missing and value.casefold() in {
                                            "", "na", "n/a", "null", "none", "missing", "?"
                                        }:
                                            return np.nan
                                        return value

                                    cleaned[column] = cleaned[column].map(clean_text_value)
                                    after_missing = int(cleaned[column].isna().sum())
                                    if auto_trim:
                                        low_col = column.lower()
                                        if any(k in low_col for k in ["name", "city", "membership"]):
                                            cleaned[column] = cleaned[column].apply(
                                                lambda v: " ".join(v.split()).title() if isinstance(v, str) else v
                                            )
                                    if after_missing > before_missing:
                                        changes.append(
                                            f"Recognised {after_missing - before_missing} "
                                            f"additional missing values in '{column}'."
                                        )

                        if auto_currency:
                            for column in cleaned.columns:
                                low_col = column.lower()
                                if any(k in low_col for k in ["spend", "price", "amount", "cost", "salary", "revenue", "survival"]):
                                    series = cleaned[column]
                                    if pd.api.types.is_object_dtype(series) or pd.api.types.is_string_dtype(series):
                                        cleaned[column] = (
                                            series.astype(str)
                                            .str.replace("$", "", regex=False)
                                            .str.replace(",", "", regex=False)
                                            .str.strip()
                                        )
                                        cleaned[column] = pd.to_numeric(cleaned[column], errors="coerce")
                                        changes.append(f"Cleaned currency/text-stored numbers and converted '{column}' to numeric.")

                        if auto_gender:
                            for column in cleaned.columns:
                                if "gender" in column.lower():
                                    def map_gender(val):
                                        if pd.isna(val):
                                            return np.nan
                                        v = str(val).strip().casefold()
                                        if v in ["male", "m"]:
                                            return "Male"
                                        elif v in ["female", "f"]:
                                            return "Female"
                                        return str(val).strip().title()
                                    cleaned[column] = cleaned[column].apply(map_gender)
                                    changes.append(f"Standardised categorical values in '{column}'.")

                        if auto_dates:
                            for column in cleaned.columns:
                                low_col = column.lower()
                                if any(exclude in low_col for exclude in ["survival", "duration", "days", "hours"]):
                                    continue
                                if any(k in low_col for k in ["date", "time", "dob", "joined"]):
                                    try:
                                        parsed_dates = pd.to_datetime(cleaned[column], errors="coerce", format="mixed")
                                        if parsed_dates.notna().sum() > 0:
                                            cleaned[column] = parsed_dates
                                            changes.append(f"Parsed mixed date formats in '{column}' to datetime.")
                                    except Exception:
                                        pass

                        if auto_outliers:
                            for column in cleaned.columns:
                                if "age" in column.lower():
                                    series = pd.to_numeric(cleaned[column], errors="coerce")
                                    invalid_mask = (series < 0) | (series > 120)
                                    if invalid_mask.sum() > 0:
                                        cleaned.loc[invalid_mask, column] = np.nan
                                        changes.append(f"Set {int(invalid_mask.sum())} impossible values in '{column}' to missing.")

                        if auto_detect_numeric:
                            numeric_name_hints = {
                                "age", "hours", "hour", "score", "allowance", "salary",
                                "income", "weight", "height", "amount", "quantity", "price",
                                "distance", "duration", "time", "mark", "marks", "grade", "rating", "spend"
                            }
                            identifier_name_hints = {
                                "id", "code", "phone", "telephone", "zip", "postal",
                                "respondent", "account", "registration", "matric"
                            }
                            for column in cleaned.columns:
                                series = cleaned[column]
                                if not (
                                    pd.api.types.is_object_dtype(series)
                                    or pd.api.types.is_string_dtype(series)
                                ):
                                    continue

                                name_parts = set(str(column).strip().lower().replace("-", "_").split("_"))
                                if name_parts & identifier_name_hints:
                                    continue

                                non_missing = series.dropna()
                                if non_missing.empty:
                                    continue

                                converted = pd.to_numeric(series, errors="coerce")
                                convertible_count = int(converted.notna().sum())
                                conversion_share = convertible_count / len(non_missing)
                                unique_numeric = int(converted.nunique(dropna=True))
                                has_measurement_hint = bool(name_parts & numeric_name_hints)

                                if conversion_share >= 0.80 and (
                                    has_measurement_hint or unique_numeric >= 5
                                ):
                                    newly_missing = int(converted.isna().sum()) - int(series.isna().sum())
                                    cleaned[column] = converted
                                    changes.append(
                                        f"Detected text-stored numeric column '{column}' and converted to numeric; "
                                        f"{max(newly_missing, 0)} invalid value(s) became missing."
                                    )

                        if auto_duplicates:
                            before_dup = len(cleaned)
                            cleaned = cleaned.drop_duplicates().copy()
                            id_cols = [c for c in cleaned.columns if "id" in c.lower()]
                            if id_cols:
                                cleaned = cleaned.drop_duplicates(subset=id_cols, keep="first").copy()
                            removed_count = before_dup - len(cleaned)
                            changes.append(f"Removed {removed_count} duplicate or near-duplicate row(s).")

                        if auto_impute:
                            imputed_total = 0
                            for column in cleaned.columns:
                                missing_count = int(cleaned[column].isna().sum())
                                if missing_count == 0:
                                    continue

                                if pd.api.types.is_numeric_dtype(cleaned[column]):
                                    fill_value = cleaned[column].median()
                                else:
                                    modes = cleaned[column].mode(dropna=True)
                                    fill_value = modes.iloc[0] if not modes.empty else np.nan

                                if pd.notna(fill_value):
                                    cleaned[column] = cleaned[column].fillna(fill_value)
                                    imputed_total += missing_count
                                    changes.append(
                                        f"Filled {missing_count} missing value(s) in "
                                        f"'{column}' using {fill_value}."
                                    )
                            if imputed_total == 0:
                                changes.append("No missing values could be imputed.")

                        if not changes:
                            changes.append("Automatic cleaning was run; no selected changes were needed.")

                        st.session_state["cleaned_data"] = cleaned
                        st.session_state["cleaning_log"].extend(
                            ["Automatic cleaning: " + item for item in changes]
                        )
                        st.success("Automatic cleaning completed. Review the updated preview below.")

                with manual_tab:
                    st.subheader("Manual Data Cleaning")
                    manual_data = st.session_state["cleaned_data"]
                    if manual_data.shape[1] == 0:
                        st.warning("No variables remain in the working dataset.")
                    else:
                        manual_column = st.selectbox(
                            "Select variable",
                            manual_data.columns.tolist(),
                            key="manual_clean_column"
                        )
                        manual_action = st.selectbox(
                            "Choose a cleaning operation",
                            [
                                "Rename variable",
                                "Convert variable to numeric",
                                "Convert variable to datetime",
                                "Standardise text values (trim spaces)",
                                "Fill missing values",
                                "Remove rows missing this variable",
                                "Recode a category",
                                "Drop variable"
                            ],
                            key="manual_clean_action"
                        )

                        manual_value = None
                        manual_strategy = None
                        old_category = None

                        if manual_action == "Rename variable":
                            manual_value = st.text_input(
                                "New variable name",
                                value=str(manual_column),
                                key="manual_new_variable_name"
                            )
                        elif manual_action == "Fill missing values":
                            if pd.api.types.is_numeric_dtype(manual_data[manual_column]):
                                manual_strategy = st.selectbox(
                                    "Fill strategy",
                                    ["Median", "Mean", "Constant"],
                                    key="manual_numeric_fill_strategy"
                                )
                            else:
                                manual_strategy = st.selectbox(
                                    "Fill strategy",
                                    ["Most frequent value (mode)", "Constant"],
                                    key="manual_category_fill_strategy"
                                )
                            if manual_strategy == "Constant":
                                manual_value = st.text_input(
                                    "Value to use for missing observations",
                                    key="manual_fill_constant"
                                )
                        elif manual_action == "Recode a category":
                            categories = manual_data[manual_column].dropna().astype(str).unique().tolist()
                            if categories:
                                old_category = st.selectbox(
                                    "Existing category to replace",
                                    categories,
                                    key="manual_old_category"
                                )
                                manual_value = st.text_input(
                                    "New category label",
                                    key="manual_new_category"
                                )
                            else:
                                st.info("This variable has no observed categories to recode.")

                        if st.button("Apply manual cleaning", key="apply_manual_cleaning"):
                            cleaned = st.session_state["cleaned_data"].copy(deep=True)
                            message = None

                            if manual_action == "Rename variable":
                                new_name = str(manual_value).strip() if manual_value is not None else ""
                                if not new_name:
                                    st.error("Enter a non-empty variable name.")
                                elif new_name != manual_column and new_name in cleaned.columns:
                                    st.error("That variable name already exists.")
                                else:
                                    cleaned = cleaned.rename(columns={manual_column: new_name})
                                    message = f"Renamed variable '{manual_column}' to '{new_name}'."

                            elif manual_action == "Convert variable to numeric":
                                before_missing = int(cleaned[manual_column].isna().sum())
                                converted = pd.to_numeric(cleaned[manual_column], errors="coerce")
                                new_missing = int(converted.isna().sum()) - before_missing
                                cleaned[manual_column] = converted
                                message = (
                                    f"Converted '{manual_column}' to numeric; "
                                    f"{max(new_missing, 0)} value(s) could not be converted and are now missing."
                                )

                            elif manual_action == "Convert variable to datetime":
                                before_missing = int(cleaned[manual_column].isna().sum())
                                converted = pd.to_datetime(cleaned[manual_column], errors="coerce", format="mixed")
                                new_missing = int(converted.isna().sum()) - before_missing
                                cleaned[manual_column] = converted
                                message = (
                                    f"Converted '{manual_column}' to datetime; "
                                    f"{max(new_missing, 0)} value(s) could not be converted and are now missing."
                                )

                            elif manual_action == "Standardise text values (trim spaces)":
                                if (
                                    pd.api.types.is_object_dtype(cleaned[manual_column])
                                    or pd.api.types.is_string_dtype(cleaned[manual_column])
                                ):
                                    cleaned[manual_column] = cleaned[manual_column].map(
                                        lambda value: value.strip() if isinstance(value, str) else value
                                    )
                                    message = f"Trimmed text values in '{manual_column}'."
                                else:
                                    st.error("This operation applies to text variables.")

                            elif manual_action == "Fill missing values":
                                missing_count = int(cleaned[manual_column].isna().sum())
                                if manual_strategy == "Median":
                                    fill_value = cleaned[manual_column].median()
                                elif manual_strategy == "Mean":
                                    fill_value = cleaned[manual_column].mean()
                                elif manual_strategy == "Most frequent value (mode)":
                                    modes = cleaned[manual_column].mode(dropna=True)
                                    fill_value = modes.iloc[0] if not modes.empty else np.nan
                                else:
                                    fill_value = manual_value

                                if pd.isna(fill_value) or fill_value == "":
                                    st.error("A valid fill value could not be determined or was not supplied.")
                                else:
                                    cleaned[manual_column] = cleaned[manual_column].fillna(fill_value)
                                    message = (
                                        f"Filled {missing_count} missing value(s) in "
                                        f"'{manual_column}' using {fill_value}."
                                    )

                            elif manual_action == "Remove rows missing this variable":
                                before_rows = len(cleaned)
                                cleaned = cleaned.dropna(subset=[manual_column]).copy()
                                message = (
                                    f"Removed {before_rows - len(cleaned)} row(s) missing "
                                    f"'{manual_column}'."
                                )

                            elif manual_action == "Recode a category":
                                if manual_value is None or not str(manual_value).strip():
                                    st.error("Enter a new category label.")
                                else:
                                    mask = cleaned[manual_column].astype(str) == str(old_category)
                                    changed_count = int(mask.sum())
                                    cleaned.loc[mask, manual_column] = str(manual_value).strip()
                                    message = (
                                        f"Recoded {changed_count} occurrence(s) of "
                                        f"'{old_category}' in '{manual_column}'."
                                    )

                            elif manual_action == "Drop variable":
                                if cleaned.shape[1] <= 1:
                                    st.error("At least one variable must remain in the dataset.")
                                else:
                                    cleaned = cleaned.drop(columns=[manual_column])
                                    message = f"Dropped variable '{manual_column}'."

                            if message:
                                st.session_state["cleaned_data"] = cleaned
                                st.session_state["cleaning_log"].append("Manual cleaning: " + message)
                                st.success(message)

                with history_tab:
                    st.subheader("Cleaning History")
                    if st.session_state["cleaning_log"]:
                        for number, entry in enumerate(st.session_state["cleaning_log"], start=1):
                            st.write(f"{number}. {entry}")
                    else:
                        st.info("No cleaning operations have been applied yet.")

                    st.subheader("Export Working Dataset")
                    export_data = st.session_state["cleaned_data"].copy(deep=True)
                    for entry in st.session_state.get("cleaning_log", []):
                        prefix = "Manual cleaning: Converted "
                        if entry.startswith(prefix) and "' to numeric;" in entry:
                            variable_name = entry[len(prefix):].split("'", 2)[1]
                            if variable_name in export_data.columns:
                                export_data[variable_name] = pd.to_numeric(
                                    export_data[variable_name], errors="coerce"
                                )

                    st.write(
                        f"Working dataset: {export_data.shape[0]} rows × "
                        f"{export_data.shape[1]} variables"
                    )
                    csv_bytes = export_data.to_csv(index=False, na_rep="").encode("utf-8")
                    st.download_button(
                        "Download cleaned dataset (CSV)",
                        data=csv_bytes,
                        file_name="gideonstats_cleaned_data.csv",
                        mime="text/csv",
                        key="download_cleaned_csv"
                    )

                    excel_buffer = io.BytesIO()
                    with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
                        export_data.to_excel(writer, index=False, sheet_name="Cleaned Data")
                    st.download_button(
                        "Download cleaned dataset (Excel)",
                        data=excel_buffer.getvalue(),
                        file_name="gideonstats_cleaned_data.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="download_cleaned_excel"
                    )

                    if st.button("Reset to original uploaded dataset", key="reset_cleaned_dataset"):
                        st.session_state["cleaned_data"] = st.session_state["original_data"].copy(deep=True)
                        st.session_state["cleaning_log"] = []
                        st.success("Working dataset reset to the original uploaded data.")

            with st.expander("Potential Outlier Screening", expanded=False):
                current_cleaned = st.session_state["cleaned_data"]
                numeric_for_outliers = current_cleaned.select_dtypes(include=np.number)

                if not numeric_for_outliers.empty:
                    outlier_rows = []
                    detailed_outliers = []

                    for column in numeric_for_outliers.columns:
                        values = numeric_for_outliers[column].dropna()

                        if len(values) < 4:
                            outlier_rows.append({
                                "Variable": column,
                                "Potential outliers": 0,
                                "Lower fence": "Insufficient data",
                                "Upper fence": "Insufficient data"
                            })
                            continue

                        q1 = values.quantile(0.25)
                        q3 = values.quantile(0.75)
                        iqr = q3 - q1

                        lower_fence = q1 - 1.5 * iqr
                        upper_fence = q3 + 1.5 * iqr

                        if iqr == 0:
                            flagged = values.iloc[0:0]
                        else:
                            flagged = values[
                                (values < lower_fence) |
                                (values > upper_fence)
                            ]

                        outlier_rows.append({
                            "Variable": column,
                            "Potential outliers": len(flagged),
                            "Lower fence": round(lower_fence, 3),
                            "Upper fence": round(upper_fence, 3)
                        })

                        for row_index, outlier_value in flagged.items():
                            record = {
                                "Variable": column,
                                "Dataset row": list(st.session_state.cleaned_data.index).index(row_index) + 1,
                                "Outlier value": outlier_value
                            }

                            if "Respondent_ID" in current_cleaned.columns:
                                record["Respondent_ID"] = current_cleaned.loc[
                                    row_index, "Respondent_ID"
                                ]

                            detailed_outliers.append(record)

                    st.caption(
                        "The 1.5 × IQR rule is a screening rule, not proof that a value is an error."
                    )

                    st.subheader("Outlier Summary")
                    st.dataframe(
                        pd.DataFrame(outlier_rows),
                        use_container_width=True
                    )

                    st.subheader("Identified Potential Outliers")

                    if detailed_outliers:
                        st.dataframe(
                            pd.DataFrame(detailed_outliers),
                            use_container_width=True
                        )
                    else:
                        st.success("No potential outliers were detected.")
                else:
                    st.info("No numeric variables are available for outlier screening.")

            with st.expander("Current Working Dataset Preview", expanded=False):
                st.dataframe(
                    st.session_state["cleaned_data"].head(10),
                    use_container_width=True
                )

            analysis_source = st.radio(
                "Dataset to use for statistical analysis",
                ["Cleaned dataset", "Original uploaded dataset"],
                horizontal=True,
                key="analysis_source_" + upload_signature[:10]
            )
            st.session_state["current_analysis_source"] = analysis_source
            if analysis_source == "Cleaned dataset":
                data = st.session_state["cleaned_data"].copy(deep=True)
            else:
                data = st.session_state["original_data"].copy(deep=True)

            current_state_hash = compute_dataset_state_hash(data, upload_signature, analysis_source)

            analysis_results = []

            numeric = data.select_dtypes(include=np.number)
            categorical = data.select_dtypes(exclude=np.number)

            with st.expander("Dataset Overview", expanded=False):
                c1, c2, c3 = st.columns(3)
                c1.metric("Observations", data.shape[0])
                c2.metric("Variables", data.shape[1])
                c3.metric("Missing values", int(data.isna().sum().sum()))

                st.markdown("### Search and Explore Dataset")

                search_text = st.text_input(
                    "Search across all variables",
                    placeholder="Enter any name, value, category or keyword...",
                    key="dataset_overview_search"
                )

                col1, col2 = st.columns(2)

                with col1:
                    start_row = st.number_input(
                        "Starting row",
                        min_value=1,
                        max_value=max(len(data), 1),
                        value=1,
                        step=1,
                        key="dataset_start_row"
                    )

                with col2:
                    end_row = st.number_input(
                        "Ending row",
                        min_value=1,
                        max_value=max(len(data), 1),
                        value=max(len(data), 1),
                        step=1,
                        key="dataset_end_row"
                    )

                overview_data = data.copy()

                # Search the entire dataset
                if search_text.strip():
                    search_mask = overview_data.astype(str).apply(
                        lambda col: col.str.contains(
                            search_text,
                            case=False,
                            na=False,
                            regex=False
                        )
                    ).any(axis=1)

                    overview_data = overview_data[search_mask]

                # Display selected row range from filtered results
                if start_row > end_row:
                    st.warning(
                        "Starting row cannot be greater than ending row."
                    )
                else:
                    filtered_data = overview_data.iloc[
                        int(start_row) - 1:int(end_row)
                    ]

                    st.caption(
                        f"Found {len(overview_data)} matching records. "
                        f"Displaying {len(filtered_data)} records."
                    )

                    st.dataframe(
                        filtered_data,
                        use_container_width=True,
                        height=500,
                        hide_index=False
                    )

        

            with st.expander("Variable Information", expanded=False):
                variable_info = pd.DataFrame({
                    "Variable": data.columns,
                    "Data Type": data.dtypes.astype(str).values,
                    "Missing": data.isna().sum().values,
                    "Unique Values": data.nunique().values
                })

                st.dataframe(variable_info, use_container_width=True)

            with st.expander("Missing Value Analysis", expanded=False):
                missing = pd.DataFrame({
                    "Variable": data.columns,
                    "Missing Count": data.isna().sum().values,
                    "Missing Percentage": (
                        data.isna().mean().values * 100
                    )
                })

                st.dataframe(missing.round(2), use_container_width=True)

            with st.expander("Descriptive Statistics", expanded=False):
                if not numeric.empty:
                    summary = numeric.describe().T
                    summary["Median"] = numeric.median()
                    summary["Variance"] = numeric.var()

                    st.subheader("Numerical Summary")
                    st.dataframe(summary.round(4), use_container_width=True)

                    st.download_button(
                        "Download numerical summary",
                        summary.to_csv().encode("utf-8"),
                        "numerical_summary.csv",
                        "text/csv"
                    )

                    if st.button("Save Numerical Descriptive Statistics to Report", key="reg_desc_num"):
                        register_completed_analysis(
                            analysis_id="desc_numerical_summary",
                            analysis_name="Descriptive Statistics (Numerical Summary)",
                            category="Descriptive Statistics",
                            dataset_sig=upload_signature,
                            state_hash=current_state_hash,
                            source_label=analysis_source,
                            variables=list(numeric.columns),
                            sample_size=data.shape[0],
                            methods="Parametric & Non-parametric Summary Metrics (Mean, SD, Median, Variance, IQR)",
                            metrics={"Numeric Variables Evaluated": len(numeric.columns)},
                            tables=[{"title": "Numerical Summary Statistics", "df": summary.round(4)}],
                            interpretation=(
                                f"Descriptive statistics were computed across {len(numeric.columns)} numerical variable(s) "
                                f"for N = {data.shape[0]} observations."
                            ),
                            repro_code="summary = numeric.describe().T\nsummary['Median'] = numeric.median()\nsummary['Variance'] = numeric.var()"
                        )
                        st.success("Numerical descriptive statistics saved to Research Report registry.")

                if not categorical.empty:
                    st.subheader("Categorical Frequencies")
                    cat_tables = []

                    for col in categorical.columns:
                        st.write(f"**{col}**")

                        freq = (
                            data[col].value_counts(dropna=False)
                            .rename_axis("Category")
                            .reset_index(name="Frequency")
                        )

                        freq["Percentage"] = (
                            freq["Frequency"] / len(data) * 100
                        )

                        st.dataframe(freq.round(2), use_container_width=True)
                        cat_tables.append({"title": f"Frequency Distribution: {col}", "df": freq.round(2)})

                    if st.button("Save Categorical Frequencies to Report", key="reg_desc_cat"):
                        register_completed_analysis(
                            analysis_id="desc_categorical_freq",
                            analysis_name="Frequency Distributions (Categorical Variables)",
                            category="Descriptive Statistics",
                            dataset_sig=upload_signature,
                            state_hash=current_state_hash,
                            source_label=analysis_source,
                            variables=list(categorical.columns),
                            sample_size=data.shape[0],
                            methods="Tabulated Category Counts & Relative Percentages",
                            metrics={"Categorical Variables Evaluated": len(categorical.columns)},
                            tables=cat_tables,
                            interpretation=(
                                f"Frequency distributions were tabulated across {len(categorical.columns)} categorical variable(s) "
                                f"covering N = {data.shape[0]} observations."
                            ),
                            repro_code="freq = data[col].value_counts(dropna=False).reset_index()"
                        )
                        st.success("Categorical frequencies saved to Research Report registry.")

            with st.expander("Data Visualization", expanded=False):
                if not numeric.empty:
                    selected = st.selectbox(
                        "Select numerical variable",
                        numeric.columns,
                        key="desc_numeric"
                    )

                                           
                    chart = st.selectbox(
                        "Select visualization type",
                        [
                            "Histogram",
                            "Boxplot",
                            "Density Plot",
                            "Violin Plot",
                            "Q-Q Plot",
                            "ECDF Plot",
                            "Frequency Polygon",
                            "Rug Plot",
                            "Strip Plot"
                        ],
                        key="desc_chart"
                    )

                    fig, ax = plt.subplots(figsize=(9, 5))
                    values = numeric[selected].dropna()
                    values = pd.to_numeric(values, errors="coerce").dropna()

                    if chart == "Histogram":
                        ax.hist(values, bins="auto", edgecolor="black")
                        ax.set_ylabel("Frequency")

                    elif chart == "Boxplot":
                        sns.boxplot(x=values, ax=ax)

                    elif chart == "Density Plot":
                        if values.nunique() > 1:
                            sns.kdeplot(x=values, fill=True, ax=ax)
                        else:
                            ax.text(0.5, 0.5, "Insufficient variation for density estimation",
                                    ha="center", va="center")

                    elif chart == "Violin Plot":
                        sns.violinplot(x=values, ax=ax)

                    elif chart == "Q-Q Plot":
                        from scipy import stats
                        stats.probplot(values, dist="norm", plot=ax)
                        ax.set_title("Normal Q-Q Plot")

                    elif chart == "ECDF Plot":
                        sns.ecdfplot(x=values, ax=ax)
                        ax.set_ylabel("Cumulative Probability")

                    elif chart == "Frequency Polygon":
                        counts, bin_edges = np.histogram(values, bins="auto")
                        midpoints = (bin_edges[:-1] + bin_edges[1:]) / 2
                        ax.plot(midpoints, counts, marker="o")
                        ax.set_ylabel("Frequency")

                    elif chart == "Rug Plot":
                        sns.rugplot(x=values, ax=ax)
                        ax.set_yticks([])

                    elif chart == "Strip Plot":
                        sns.stripplot(x=values, ax=ax, jitter=True)

                    ax.set_title(f"{chart}: {selected}")
                    ax.set_xlabel(selected)
                    fig.tight_layout()

                    png_num_chart = fig_to_png_bytes(fig)
                    st.pyplot(fig)
                    plt.close(fig)


                    if st.button("Save Univariate Chart to Report", key="reg_viz_num"):
                        register_completed_analysis(
                            analysis_id=f"viz_num_{chart}_{selected}",
                            analysis_name=f"Data Visualization: {chart} of {selected}",
                            category="Data Visualization",
                            dataset_sig=upload_signature,
                            state_hash=current_state_hash,
                            source_label=analysis_source,
                            variables=[selected],
                            sample_size=len(values),
                            methods=f"Univariate {chart}",
                            metrics={"Valid Observations": len(values)},
                            figures=[{"caption": f"{chart} of {selected} (n = {len(values)})", "bytes": png_num_chart}],
                            interpretation=f"Visual distribution of '{selected}' (n = {len(values)}) displayed using a {chart.lower()}."
                        )
                        st.success("Chart saved to Research Report registry.")

                if not categorical.empty:
                    selected_cat = st.selectbox(
                        "Select categorical variable",
                        categorical.columns,
                        key="desc_cat"
                    )

                    counts = data[selected_cat].value_counts().head(20)

                    fig, ax = plt.subplots(figsize=(9, 5))
                    counts.plot(kind="bar", ax=ax)
                    ax.set_title(f"Frequency Distribution: {selected_cat}")
                    ax.set_ylabel("Frequency")
                    plt.xticks(rotation=45, ha="right")
                    plt.tight_layout()
                    png_cat_chart = fig_to_png_bytes(fig)
                    st.pyplot(fig)
                    plt.close(fig)

                    if st.button("Save Bar Chart to Report", key="reg_viz_cat"):
                        register_completed_analysis(
                            analysis_id=f"viz_cat_bar_{selected_cat}",
                            analysis_name=f"Data Visualization: Bar Chart of {selected_cat}",
                            category="Data Visualization",
                            dataset_sig=upload_signature,
                            state_hash=current_state_hash,
                            source_label=analysis_source,
                            variables=[selected_cat],
                            sample_size=int(data[selected_cat].notna().sum()),
                            methods="Categorical Frequency Bar Chart",
                            figures=[{"caption": f"Frequency Distribution of {selected_cat}", "bytes": png_cat_chart}],
                            interpretation=f"Category frequency distribution visualised for '{selected_cat}'."
                        )
                        st.success("Bar chart saved to Research Report registry.")

                if len(numeric.columns) >= 2:
                    xvar = st.selectbox(
                        "Scatterplot X variable",
                        numeric.columns,
                        key="scatter_x"
                    )

                    y_options = [c for c in numeric.columns if c != xvar]

                    yvar = st.selectbox(
                        "Scatterplot Y variable",
                        y_options,
                        key="scatter_y"
                    )

                    fig, ax = plt.subplots(figsize=(9, 5))
                    plot_data = data[[xvar, yvar]].dropna().reset_index(drop=True)

                    sns.scatterplot(data=plot_data, x=xvar, y=yvar, ax=ax)
                    ax.set_title(f"{yvar} against {xvar}")
                    png_scat_chart = fig_to_png_bytes(fig)
                    st.pyplot(fig)
                    plt.close(fig)

                    if st.button("Save Scatterplot to Report", key="reg_viz_scatter"):
                        register_completed_analysis(
                            analysis_id=f"viz_scatter_{xvar}_vs_{yvar}",
                            analysis_name=f"Data Visualization: Scatterplot ({yvar} vs {xvar})",
                            category="Data Visualization",
                            dataset_sig=upload_signature,
                            state_hash=current_state_hash,
                            source_label=analysis_source,
                            variables=[xvar, yvar],
                            sample_size=len(plot_data),
                            methods="Bivariate Scatterplot",
                            figures=[{"caption": f"Scatterplot of {yvar} against {xvar} (n = {len(plot_data)})", "bytes": png_scat_chart}],
                            interpretation=f"Bivariate scatter relationship plotted between '{xvar}' and '{yvar}' across n = {len(plot_data)} complete pairs."
                        )
                        st.success("Scatterplot saved to Research Report registry.")

            # =========================================================
            # TEST FOR NORMALITY & DISTRIBUTION DIAGNOSTICS
            # =========================================================
            with st.expander("Test for Normality & Distribution Diagnostics", expanded=False):
                st.subheader("1. Procedure & Purpose")
                st.write(
                    "**Normality Diagnostics**: Used to test whether a numerical variable "
                    "follows a normal distribution. This is essential for determining whether "
                    "parametric tests (e.g., t-tests, ANOVA) or non-parametric alternatives are appropriate."
                )

                numeric_cols = data.select_dtypes(include=np.number).columns.tolist()

                if not numeric_cols:
                    st.warning("No numerical variables available in the dataset.")
                else:
                    norm_var = st.selectbox(
                        "Select numerical variable to test",
                        numeric_cols,
                        key="normality_variable"
                    )

                    norm_data = data[norm_var].dropna().astype(float)
                    n_obs = len(norm_data)

                    if n_obs < 3:
                        st.warning("At least 3 observations are required for normality testing.")
                    else:
                        st.subheader("2. Summary Statistics & Skewness/Kurtosis")
                        mean_val = norm_data.mean()
                        median_val = norm_data.median()
                        std_val = norm_data.std(ddof=1)
                        skewness = stats.skew(norm_data)
                        kurt = stats.kurtosis(norm_data)

                        col1, col2, col3, col4 = st.columns(4)
                        col1.metric("Observations (n)", n_obs)
                        col2.metric("Mean", f"{mean_val:.4f}")
                        col3.metric("Skewness", f"{skewness:.4f}")
                        col4.metric("Kurtosis", f"{kurt:.4f}")

                        st.subheader("3. Formal Normality Tests")

                        sw_stat, sw_p = (None, None)
                        if 3 <= n_obs <= 5000 and norm_data.nunique() > 1:
                            sw_stat, sw_p = stats.shapiro(norm_data)
                            sw_res = f"W = {sw_stat:.4f}, p = {sw_p:.4f} ({'Significant departure from normality' if sw_p < 0.05 else 'Consistent with normality'})"
                        else:
                            sw_res = "Not evaluated (Shapiro-Wilk requires 3–5,000 observations with variation)."

                        if n_obs >= 8:
                            dag_stat, dag_p = stats.normaltest(norm_data)
                            dag_res = f"Statistic = {dag_stat:.4f}, p = {dag_p:.4f} ({'Significant departure from normality' if dag_p < 0.05 else 'Consistent with normality'})"
                        else:
                            dag_res = "Not evaluated (requires at least 8 observations)."

                        ks_stat, ks_p = stats.kstest(norm_data, stats.norm(loc=mean_val, scale=std_val).cdf
)
                        ks_res = f"Statistic = {ks_stat:.4f}, p = {ks_p:.4f} ({'Significant departure from normality' if ks_p < 0.05 else 'Consistent with normality'})"

                        tests_df = pd.DataFrame({
                            "Statistical Test": ["Shapiro-Wilk Test", "D'Agostino's K² Test", "Kolmogorov-Smirnov Test"],
                            "Result Details": [sw_res, dag_res, ks_res]
                        })
                        st.dataframe(tests_df, use_container_width=True, hide_index=True)

                        st.subheader("4. Visual Diagnostics (Histogram, Q–Q Plot & Density)")
                        col_plot1, col_plot2 = st.columns(2)

                        with col_plot1:
                            fig_hist, ax_hist = plt.subplots()
                            sns.histplot(norm_data, kde=True, ax=ax_hist, color="skyblue", edgecolor="black")
                            ax_hist.set_title(f"Histogram & KDE: {norm_var}")
                            png_norm_hist = fig_to_png_bytes(fig_hist)
                            st.pyplot(fig_hist)
                            plt.close(fig_hist)

                        with col_plot2:
                            fig_q, ax_q = plt.subplots()
                            smg.qqplot(norm_data, line='45', ax=ax_q, fit=True)
                            ax_q.set_title(f"Normal Q–Q Plot: {norm_var}")
                            png_norm_qq = fig_to_png_bytes(fig_q)
                            st.pyplot(fig_q)
                            plt.close(fig_q)

                        st.subheader("5. Methodological Notes & Interpretation")
                        st.info(
                            "📌 **Statistical Best Practice Notes**:\n\n"
                            "1. **Distribution Focus**: For regression models and t-tests, the normality assumption "
                            "applies primarily to the **model residuals** or group differences, rather than raw univariable distributions.\n\n"
                            "2. **Test Sensitivity**: With larger samples ($n > 300$), formal tests can detect trivial departures from normality. "
                            "Always pair these $p$-values with visual Q-Q plot inspections and skewness/kurtosis metrics."
                        )

                        norm_interp = (
                            f"Normality diagnostics for '{norm_var}' (n = {n_obs}, Mean = {mean_val:.4f}, Median = {median_val:.4f}, "
                            f"Skewness = {skewness:.4f}, Excess Kurtosis = {kurt:.4f}). "
                            + (f"Shapiro-Wilk W = {sw_stat:.4f} ({format_p_value(sw_p)}), indicating {'a statistically significant departure from normality' if sw_p < 0.05 else 'no significant departure from normality'} at alpha = 0.05." if sw_p is not None else "")
                        )

                        register_completed_analysis(
                            analysis_id=f"normality_{norm_var}",
                            analysis_name=f"Normality Diagnostics: {norm_var}",
                            category="Normality & Distribution Diagnostics",
                            dataset_sig=upload_signature,
                            state_hash=current_state_hash,
                            source_label=analysis_source,
                            variables=[norm_var],
                            sample_size=n_obs,
                            methods="Shapiro-Wilk, D'Agostino K-squared, and Kolmogorov-Smirnov Normality Tests",
                            metrics={
                                "Sample Size (n)": n_obs,
                                "Mean": f"{mean_val:.4f}",
                                "Median": f"{median_val:.4f}",
                                "Standard Deviation": f"{std_val:.4f}",
                                "Skewness": f"{skewness:.4f}",
                                "Excess Kurtosis": f"{kurt:.4f}"
                            },
                            tables=[{"title": f"Formal Normality Test Results for {norm_var}", "df": tests_df}],
                            figures=[
                                {"caption": f"Histogram and KDE for {norm_var}", "bytes": png_norm_hist},
                                {"caption": f"Normal Q-Q Plot for {norm_var}", "bytes": png_norm_qq}
                            ],
                            interpretation=norm_interp,
                            repro_code=f"from scipy import stats\nstats.shapiro(data['{norm_var}'].dropna())"
                        )

            # =========================================================
            # NEXT SECTION: INFERENTIAL STATISTICS
            # =========================================================
            with st.expander("Inferential Statistics", expanded=False):
                test = st.selectbox(
                    "Choose statistical procedure",
                    [
                        "One-sample t-test",
                        "Independent Samples t-test",
                        "Paired Samples t-test",
                        "One-way ANOVA (with Post-Hoc)",
                        "Chi-square Test of Independence",
                        "Pearson Correlation",
                        "Spearman Correlation",
                        "Mann–Whitney U Test",
                        "Kruskal–Wallis Test"
                    ]
                )

                st.caption(
                    "Select variables carefully. Statistical tests use "
                    "complete observations for the variables involved."
                )

                # ONE SAMPLE T TEST
                if test == "One-sample t-test":
                    if numeric.empty:
                        st.warning("At least one numerical variable is required.")
                    else:
                        outcome = st.selectbox("Numerical variable", numeric.columns, key="onesample_outcome")
                        hyp_mean = st.number_input("Hypothesized population mean (μ0)", value=0.0, key="onesample_mu")
                        alt_hyp = st.selectbox("Alternative hypothesis", ["two-sided", "greater", "less"], key="onesample_alt")

                        x = data[outcome].dropna().astype(float)
                        n = len(x)

                        if n < 2:
                            st.warning("At least 2 observations are required.")
                        else:
                            result = stats.ttest_1samp(x, popmean=hyp_mean, alternative=alt_hyp)
                            df = n - 1
                            mean_val = x.mean()
                            std_val = x.std(ddof=1)
                            se = std_val / np.sqrt(n)
                            cohens_d = (mean_val - hyp_mean) / std_val if std_val > 0 else 0.0

                            critical = t_dist.ppf(0.975, df)
                            ci_lower = mean_val - critical * se
                            ci_upper = mean_val + critical * se

                            st.subheader("1. Procedure & Purpose")
                            st.write("**One-Sample t-test**: Used to determine whether the sample mean differs significantly from a hypothesized population mean.")

                            st.subheader("2. Summary Statistics")
                            st.write(f"- Sample Size ($n$): {n}")
                            st.write(f"- Sample Mean: {mean_val:.4f}")
                            st.write(f"- Sample Standard Deviation: {std_val:.4f}")
                            st.write(f"- Hypothesized Mean ($\\mu_0$): {hyp_mean}")

                            st.subheader("3. Assumptions & Normality")
                            sw_1s = shapiro_result(x)
                            st.write(f"- Shapiro-Wilk Normality Assessment: {sw_1s}")

                            st.subheader("4. Test Results & Effect Size")
                            st.write(f"- Test Statistic: $t({df}) = {result.statistic:.4f}$")
                            st.write(f"- P-value: {format_p_value(result.pvalue)}")
                            st.write(f"- 95% Confidence Interval: [{ci_lower:.4f}, {ci_upper:.4f}]")
                            st.write(f"- Effect Size (Cohen's $d$): {cohens_d:.4f}")

                            st.subheader("5. Decision & Interpretation")
                            st.info(conclusion(result.pvalue))
                            interp_1s = (
                                f"A one-sample t-test ({alt_hyp}) evaluated whether the mean of '{outcome}' "
                                f"(M = {mean_val:.4f}, SD = {std_val:.4f}, n = {n}) differs from the hypothesized value "
                                f"{hyp_mean}. The test yielded t({df}) = {result.statistic:.4f}, {format_p_value(result.pvalue)}, "
                                f"95% CI [{ci_lower:.4f}, {ci_upper:.4f}], with Cohen's d = {cohens_d:.4f}. {conclusion(result.pvalue)}"
                            )
                            st.write(f"The sample mean of {mean_val:.4f} was tested against $\\mu_0 = {hyp_mean}$. The effect size (Cohen's $d = {cohens_d:.4f}$) indicates the magnitude of the difference.")

                            register_completed_analysis(
                                analysis_id=f"onesample_t_{outcome}_{hyp_mean}_{alt_hyp}",
                                analysis_name=f"One-Sample t-test: {outcome} (μ0 = {hyp_mean})",
                                category="Inferential Statistics",
                                dataset_sig=upload_signature,
                                state_hash=current_state_hash,
                                source_label=analysis_source,
                                variables=[outcome],
                                sample_size=n,
                                methods=f"One-Sample t-test (alternative = '{alt_hyp}')",
                                metrics={
                                    "Sample Size (n)": n,
                                    "Sample Mean": f"{mean_val:.4f}",
                                    "Sample SD": f"{std_val:.4f}",
                                    "Hypothesized Mean (μ0)": f"{hyp_mean}",
                                    "t-statistic": f"{result.statistic:.4f}",
                                    "Degrees of Freedom": df,
                                    "P-value": format_p_value(result.pvalue),
                                    "95% Confidence Interval": f"[{ci_lower:.4f}, {ci_upper:.4f}]",
                                    "Effect Size (Cohen's d)": f"{cohens_d:.4f}"
                                },
                                diagnostics={"Shapiro-Wilk Normality": sw_1s},
                                interpretation=interp_1s,
                                repro_code=f"stats.ttest_1samp(data['{outcome}'].dropna(), popmean={hyp_mean}, alternative='{alt_hyp}')"
                            )

                # INDEPENDENT T TEST
                elif test == "Independent Samples t-test":

                    if numeric.empty or categorical.empty:
                        st.warning("A numerical and categorical variable are required.")

                    else:
                        outcome = st.selectbox(
                            "Numerical outcome variable",
                            numeric.columns
                        )

                        group = st.selectbox(
                            "Grouping variable",
                            categorical.columns
                        )

                        d = data[[outcome, group]].dropna()
                        levels = list(d[group].unique())

                        if len(levels) != 2:
                            st.warning("The grouping variable must have exactly two observed groups.")

                        else:
                            x = d.loc[d[group] == levels[0], outcome].astype(float)
                            y = d.loc[d[group] == levels[1], outcome].astype(float)

                            if min(len(x), len(y)) < 2:
                                st.warning("Each group requires at least two observations.")

                            else:
                                result = stats.ttest_ind(x, y, equal_var=False)
                                df = welch_df(x, y)

                                difference = x.mean() - y.mean()
                                se = np.sqrt(x.var(ddof=1) / len(x) + y.var(ddof=1) / len(y))

                                critical = t_dist.ppf(0.975, df)
                                lower = difference - critical * se
                                upper = difference + critical * se

                                levene = stats.levene(x, y)

                                n1, n2 = len(x), len(y)
                                s1, s2 = x.std(ddof=1), y.std(ddof=1)
                                s_pooled = np.sqrt(((n1 - 1)*s1**2 + (n2 - 1)*s2**2) / (n1 + n2 - 2)) if (n1 + n2 - 2) > 0 else 1.0
                                cohens_d = difference / s_pooled if s_pooled > 0 else 0.0
                                j_corr = 1 - (3 / (4 * (n1 + n2 - 2) - 1)) if (n1 + n2 - 2) > 1 else 1.0
                                hedges_g = cohens_d * j_corr

                                st.subheader("1. Procedure & Purpose")
                                st.write("**Welch's Independent Samples t-test**: Used to compare the means of two independent groups without assuming equal population variances.")

                                st.subheader("2. Summary Statistics")
                                group_table = pd.DataFrame({
                                    "Group": levels,
                                    "N": [n1, n2],
                                    "Mean": [x.mean(), y.mean()],
                                    "SD": [s1, s2]
                                })
                                st.dataframe(group_table.round(4))

                                st.subheader("3. Assumptions & Normality")
                                sw_g1 = shapiro_result(x)
                                sw_g2 = shapiro_result(y)
                                st.write(f"- Shapiro-Wilk, Group 1 ({levels[0]}): {sw_g1}")
                                st.write(f"- Shapiro-Wilk, Group 2 ({levels[1]}): {sw_g2}")
                                st.write(f"- Levene's Test for Homogeneity of Variance: F = {levene.statistic:.4f}, {format_p_value(levene.pvalue)}")

                                st.subheader("4. Test Results & Effect Size")
                                st.write(f"- Test Statistic: $t({df:.2f}) = {result.statistic:.4f}$")
                                st.write(f"- P-value: {format_p_value(result.pvalue)}")
                                st.write(f"- Mean Difference ({levels[0]} - {levels[1]}): {difference:.4f}")
                                st.write(f"- 95% Confidence Interval: [{lower:.4f}, {upper:.4f}]")
                                st.write(f"- Effect Size: Cohen's $d = {cohens_d:.4f}$, Hedges' $g = {hedges_g:.4f}$")

                                st.subheader("5. Decision & Interpretation")
                                st.info(conclusion(result.pvalue))
                                interp_ind = (
                                    f"Welch's independent samples t-test compared '{outcome}' between '{levels[0]}' "
                                    f"(M = {x.mean():.4f}, SD = {s1:.4f}, n = {n1}) and '{levels[1]}' "
                                    f"(M = {y.mean():.4f}, SD = {s2:.4f}, n = {n2}). The mean difference was {difference:.4f} "
                                    f"(95% CI [{lower:.4f}, {upper:.4f}]), t({df:.2f}) = {result.statistic:.4f}, "
                                    f"{format_p_value(result.pvalue)}, Cohen's d = {cohens_d:.4f}, Hedges' g = {hedges_g:.4f}. "
                                    f"{conclusion(result.pvalue)}"
                                )
                                st.write(f"The analysis evaluated whether the mean of '{outcome}' differs between '{levels[0]}' ($M = {x.mean():.3f}$) and '{levels[1]}' ($M = {y.mean():.3f}$). The effect size indicates the standardized magnitude of the observed difference.")

                                analysis_results.append({
                                    "analysis": "Welch Independent Samples t-test",
                                    "outcome": outcome,
                                    "group": group,
                                    "group_1": str(levels[0]),
                                    "group_2": str(levels[1]),
                                    "n1": n1,
                                    "n2": n2,
                                    "mean1": float(x.mean()),
                                    "mean2": float(y.mean()),
                                    "t": float(result.statistic),
                                    "df": float(df),
                                    "p": float(result.pvalue),
                                    "mean_difference": float(difference),
                                    "ci_lower": float(lower),
                                    "ci_upper": float(upper),
                                    "conclusion": conclusion(result.pvalue)
                                })

                                register_completed_analysis(
                                    analysis_id=f"ind_ttest_{outcome}_by_{group}",
                                    analysis_name=f"Welch's Independent Samples t-test: {outcome} by {group}",
                                    category="Inferential Statistics",
                                    dataset_sig=upload_signature,
                                    state_hash=current_state_hash,
                                    source_label=analysis_source,
                                    variables=[outcome, group],
                                    sample_size=n1 + n2,
                                    methods="Welch's Two-Sample t-test (unequal variances assumed)",
                                    metrics={
                                        "Welch's t-statistic": f"{result.statistic:.4f}",
                                        "Degrees of Freedom": f"{df:.2f}",
                                        "P-value": format_p_value(result.pvalue),
                                        f"Mean Difference ({levels[0]} - {levels[1]})": f"{difference:.4f}",
                                        "95% Confidence Interval": f"[{lower:.4f}, {upper:.4f}]",
                                        "Cohen's d": f"{cohens_d:.4f}",
                                        "Hedges' g": f"{hedges_g:.4f}"
                                    },
                                    tables=[{"title": f"Group Descriptive Statistics for {outcome} by {group}", "df": group_table.round(4)}],
                                    diagnostics={
                                        f"Shapiro-Wilk ({levels[0]})": sw_g1,
                                        f"Shapiro-Wilk ({levels[1]})": sw_g2,
                                        "Levene's Test": f"F = {levene.statistic:.4f}, {format_p_value(levene.pvalue)}"
                                    },
                                    interpretation=interp_ind,
                                    repro_code=f"stats.ttest_ind(x, y, equal_var=False)  # Outcome: {outcome}, Group: {group}"
                                )

                # PAIRED T TEST
                elif test == "Paired Samples t-test":

                    if len(numeric.columns) < 2:
                        st.warning("At least two numerical variables are required.")

                    else:
                        first = st.selectbox("First measurement", numeric.columns)
                        second = st.selectbox(
                            "Second measurement",
                            [c for c in numeric.columns if c != first]
                        )

                        d = data[[first, second]].dropna()
                        x = d[first].astype(float)
                        y = d[second].astype(float)

                        if len(d) < 2:
                            st.warning("At least two complete pairs are required.")

                        else:
                            differences = x - y

                            result = stats.ttest_rel(x, y)
                            n = len(differences)
                            df = n - 1
                            se = differences.std(ddof=1) / np.sqrt(n)
                            critical = t_dist.ppf(0.975, df)

                            lower = differences.mean() - critical * se
                            upper = differences.mean() + critical * se
                            cohens_dz = differences.mean() / differences.std(ddof=1) if differences.std(ddof=1) > 0 else 0.0

                            st.subheader("1. Procedure & Purpose")
                            st.write("**Paired Samples t-test**: Used to determine whether the mean difference between two paired or repeated measurements is significantly different from zero.")

                            st.subheader("2. Summary Statistics")
                            st.write(f"- Number of Pairs ($n$): {n}")
                            st.write(f"- Mean ({first}): {x.mean():.4f}")
                            st.write(f"- Mean ({second}): {y.mean():.4f}")
                            st.write(f"- Mean Difference: {differences.mean():.4f} (SD = {differences.std(ddof=1):.4f})")

                            st.subheader("3. Assumptions & Normality")
                            sw_diff = shapiro_result(differences)
                            st.write(f"- Shapiro-Wilk test of paired differences: {sw_diff}")

                            st.subheader("4. Test Results & Effect Size")
                            st.write(f"- Test Statistic: $t({df}) = {result.statistic:.4f}$")
                            st.write(f"- P-value: {format_p_value(result.pvalue)}")
                            st.write(f"- 95% Confidence Interval: [{lower:.4f}, {upper:.4f}]")
                            st.write(f"- Effect Size (Cohen's $d_z$): {cohens_dz:.4f}")

                            st.subheader("5. Decision & Interpretation")
                            st.info(conclusion(result.pvalue))
                            interp_paired = (
                                f"A paired samples t-test compared '{first}' (M = {x.mean():.4f}) and '{second}' "
                                f"(M = {y.mean():.4f}) across n = {n} complete pairs. The mean paired difference was "
                                f"{differences.mean():.4f} (SD = {differences.std(ddof=1):.4f}, 95% CI [{lower:.4f}, {upper:.4f}]), "
                                f"t({df}) = {result.statistic:.4f}, {format_p_value(result.pvalue)}, Cohen's dz = {cohens_dz:.4f}. "
                                f"{conclusion(result.pvalue)}"
                            )
                            st.write(f"Comparing paired observations between '{first}' and '{second}' yielded a mean difference of {differences.mean():.4f}.")

                            analysis_results.append({
                                "analysis": "Paired Samples t-test",
                                "outcome": f"{first} vs {second}",
                                "group": "Paired",
                                "group_1": str(first),
                                "group_2": str(second),
                                "n1": n,
                                "n2": n,
                                "mean1": float(x.mean()),
                                "mean2": float(y.mean()),
                                "t": float(result.statistic),
                                "df": float(df),
                                "p": float(result.pvalue),
                                "mean_difference": float(differences.mean()),
                                "ci_lower": float(lower),
                                "ci_upper": float(upper),
                                "conclusion": conclusion(result.pvalue)
                            })

                            register_completed_analysis(
                                analysis_id=f"paired_ttest_{first}_vs_{second}",
                                analysis_name=f"Paired Samples t-test: {first} vs {second}",
                                category="Inferential Statistics",
                                dataset_sig=upload_signature,
                                state_hash=current_state_hash,
                                source_label=analysis_source,
                                variables=[first, second],
                                sample_size=n,
                                methods="Paired Samples Student's t-test",
                                metrics={
                                    "Number of Pairs (n)": n,
                                    f"Mean ({first})": f"{x.mean():.4f}",
                                    f"Mean ({second})": f"{y.mean():.4f}",
                                    "Mean Difference": f"{differences.mean():.4f}",
                                    "SD of Differences": f"{differences.std(ddof=1):.4f}",
                                    "t-statistic": f"{result.statistic:.4f}",
                                    "Degrees of Freedom": df,
                                    "P-value": format_p_value(result.pvalue),
                                    "95% Confidence Interval": f"[{lower:.4f}, {upper:.4f}]",
                                    "Effect Size (Cohen's dz)": f"{cohens_dz:.4f}"
                                },
                                diagnostics={"Shapiro-Wilk (Paired Differences)": sw_diff},
                                interpretation=interp_paired,
                                repro_code=f"stats.ttest_rel(data['{first}'], data['{second}'], nan_policy='omit')"
                            )

                # ONE WAY ANOVA
                elif test == "One-way ANOVA (with Post-Hoc)":

                    if numeric.empty or categorical.empty:
                        st.warning("A numerical outcome and grouping variable are required.")

                    else:
                        outcome = st.selectbox("Outcome variable", numeric.columns)
                        group = st.selectbox("Grouping variable", categorical.columns)

                        d = data[[outcome, group]].dropna()
                        groups = [
                            g[outcome].astype(float).values
                            for _, g in d.groupby(group)
                        ]

                        names = list(d[group].unique())

                        if len(groups) < 2 or any(len(g) < 2 for g in groups):
                            st.warning("At least two groups with two or more observations each are required.")

                        else:
                            result = stats.f_oneway(*groups)
                            levene = stats.levene(*groups)

                            st.subheader("1. Procedure & Purpose")
                            st.write("**One-way ANOVA**: Used to determine whether there are any statistically significant differences between the means of three or more independent groups.")

                            st.subheader("2. Summary Statistics")
                            table = d.groupby(group)[outcome].agg(
                                ["count", "mean", "std"]
                            )
                            st.dataframe(table.round(4))

                            st.subheader("3. Assumptions & Normality")
                            st.write(f"- Levene's Test for Homogeneity of Variance: F = {levene.statistic:.4f}, {format_p_value(levene.pvalue)}")
                            st.write("Group Shapiro-Wilk results:")
                            sw_notes = []
                            for name, values in zip(names, groups):
                                sw_txt = shapiro_result(values)
                                st.write(f"  - {name}: {sw_txt}")
                                sw_notes.append(f"{name}: {sw_txt}")

                            st.subheader("4. Test Results & Effect Size")
                            df_between = len(groups) - 1
                            df_within = len(d) - len(groups)
                            grand_mean = d[outcome].mean()
                            ss_between = sum(len(g) * (np.mean(g) - grand_mean)**2 for g in groups)
                            ss_total = sum((d[outcome] - grand_mean)**2)
                            ss_within = ss_total - ss_between
                            eta_sq = ss_between / ss_total if ss_total > 0 else 0.0
                            ms_within = ss_within / df_within if df_within > 0 else 0.0
                            omega_sq = (ss_between - df_between * ms_within) / (ss_total + ms_within) if (ss_total + ms_within) > 0 else 0.0

                            st.write(f"- Test Statistic: $F({df_between}, {df_within}) = {result.statistic:.4f}$")
                            st.write(f"- P-value: {format_p_value(result.pvalue)}")
                            st.write(f"- Effect Size: Eta-squared $\\eta^2 = {eta_sq:.4f}$, Omega-squared $\\omega^2 = {omega_sq:.4f}$")

                            st.subheader("5. Decision & Interpretation")
                            st.info(conclusion(result.pvalue))

                            anova_tables = [{"title": f"Group Descriptive Statistics: {outcome} by {group}", "df": table.round(4)}]
                            posthoc_label = "Not executed"

                            st.subheader("Post-Hoc Pairwise Comparisons")
                            if levene.pvalue >= 0.05:
                                st.write("**Tukey HSD Post-Hoc Test (Equal Variances Assumed):**")
                                try:
                                    tukey = pairwise_tukeyhsd(endog=d[outcome].astype(float), groups=d[group].astype(str), alpha=0.05)
                                    tukey_df = pd.DataFrame(data=tukey._results_table.data[1:], columns=tukey._results_table.data[0])
                                    st.dataframe(tukey_df)
                                    anova_tables.append({"title": f"Tukey HSD Post-Hoc Comparisons ({outcome} by {group})", "df": tukey_df})
                                    posthoc_label = "Tukey HSD"
                                except Exception as e:
                                    st.warning(f"Tukey HSD could not be computed: {e}")
                            else:
                                st.warning("Levene's test indicates unequal variances (p < 0.05). Running **Games-Howell Post-Hoc Test**:")
                                try:
                                    gh_df = games_howell(d, outcome, group)
                                    st.dataframe(gh_df.round(4))
                                    anova_tables.append({"title": f"Games-Howell Post-Hoc Comparisons ({outcome} by {group})", "df": gh_df.round(4)})
                                    posthoc_label = "Games-Howell"
                                except Exception as e:
                                    st.warning(f"Games-Howell could not be computed: {e}")

                            interp_anova = (
                                f"A one-way ANOVA evaluated differences in '{outcome}' across {len(groups)} groups of '{group}' "
                                f"(N = {len(d)}). The omnibus test produced F({df_between}, {df_within}) = {result.statistic:.4f}, "
                                f"{format_p_value(result.pvalue)}, with Eta-squared = {eta_sq:.4f} and Omega-squared = {omega_sq:.4f}. "
                                f"Post-hoc pairwise comparisons were evaluated via {posthoc_label}. {conclusion(result.pvalue)}"
                            )

                            register_completed_analysis(
                                analysis_id=f"anova_{outcome}_by_{group}",
                                analysis_name=f"One-Way ANOVA: {outcome} by {group}",
                                category="Inferential Statistics",
                                dataset_sig=upload_signature,
                                state_hash=current_state_hash,
                                source_label=analysis_source,
                                variables=[outcome, group],
                                sample_size=len(d),
                                methods=f"One-Way Analysis of Variance with {posthoc_label} Post-Hoc",
                                metrics={
                                    "F-statistic": f"{result.statistic:.4f}",
                                    "Degrees of Freedom": f"({df_between}, {df_within})",
                                    "P-value": format_p_value(result.pvalue),
                                    "Eta-squared (η²)": f"{eta_sq:.4f}",
                                    "Omega-squared (ω²)": f"{omega_sq:.4f}"
                                },
                                tables=anova_tables,
                                diagnostics={
                                    "Levene's Homogeneity Test": f"F = {levene.statistic:.4f}, {format_p_value(levene.pvalue)}",
                                    "Group Normality (Shapiro-Wilk)": "; ".join(sw_notes)
                                },
                                interpretation=interp_anova,
                                repro_code=f"stats.f_oneway(*groups)  # Outcome: {outcome}, Factor: {group}"
                            )

                # CHI SQUARE
                elif test == "Chi-square Test of Independence":

                    if len(categorical.columns) < 2:
                        st.warning("At least two categorical variables are required.")

                    else:
                        first = st.selectbox("First categorical variable", categorical.columns)
                        second = st.selectbox(
                            "Second categorical variable",
                            [c for c in categorical.columns if c != first]
                        )

                        d = data[[first, second]].dropna()
                        table = pd.crosstab(d[first], d[second])

                        if table.shape[0] < 2 or table.shape[1] < 2:
                            st.warning("Both variables must have at least two observed categories.")

                        else:
                            chi2, p, df, expected = stats.chi2_contingency(table)
                            n_obs = int(table.sum().sum())
                            min_dim = min(table.shape[0] - 1, table.shape[1] - 1)
                            cramers_v = np.sqrt(chi2 / (n_obs * min_dim)) if (n_obs * min_dim) > 0 else 0.0
                            low_exp = int((expected < 5).sum())

                            st.subheader("1. Procedure & Purpose")
                            st.write("**Chi-Square Test of Independence**: Used to determine whether there is a significant association between two categorical variables.")

                            st.subheader("2. Summary Statistics & Contingency Table")
                            st.dataframe(table)

                            st.subheader("3. Assumptions")
                            st.write(f"- Expected cells below 5: {low_exp} of {expected.size}")

                            st.subheader("4. Test Results & Effect Size")
                            st.write(f"- Test Statistic: $\\chi^2({df}) = {chi2:.4f}$")
                            st.write(f"- P-value: {format_p_value(p)}")
                            st.write(f"- Effect Size (Cramér's $V$): {cramers_v:.4f}")

                            st.subheader("5. Decision & Interpretation")
                            st.info(conclusion(p))

                            interp_chi2 = (
                                f"Pearson's Chi-square test of independence examined the association between '{first}' and '{second}' "
                                f"(N = {n_obs}), yielding χ²({df}) = {chi2:.4f}, {format_p_value(p)}, and Cramér's V = {cramers_v:.4f}. "
                                f"{conclusion(p)}"
                            )

                            register_completed_analysis(
                                analysis_id=f"chi2_{first}_by_{second}",
                                analysis_name=f"Chi-Square Test of Independence: {first} × {second}",
                                category="Inferential Statistics",
                                dataset_sig=upload_signature,
                                state_hash=current_state_hash,
                                source_label=analysis_source,
                                variables=[first, second],
                                sample_size=n_obs,
                                methods="Pearson's Chi-Square Contingency Analysis",
                                metrics={
                                    "Chi-Square (χ²)": f"{chi2:.4f}",
                                    "Degrees of Freedom": df,
                                    "P-value": format_p_value(p),
                                    "Cramér's V": f"{cramers_v:.4f}"
                                },
                                tables=[{"title": f"Contingency Table: {first} vs {second}", "df": table}],
                                diagnostics={"Expected Cell Count Check": f"{low_exp} of {expected.size} cells have expected count < 5"},
                                interpretation=interp_chi2,
                                repro_code=f"stats.chi2_contingency(pd.crosstab(data['{first}'], data['{second}']))"
                            )

                # CORRELATION
                elif test in ["Pearson Correlation", "Spearman Correlation"]:

                    if len(numeric.columns) < 2:
                        st.warning("At least two numerical variables are required.")

                    else:
                        first = st.selectbox("First variable", numeric.columns)
                        second = st.selectbox(
                            "Second variable",
                            [c for c in numeric.columns if c != first]
                        )

                        d = data[[first, second]].dropna()
                        x = d[first].astype(float)
                        y = d[second].astype(float)

                        if len(d) < 3 or x.nunique() < 2 or y.nunique() < 2:
                            st.warning("At least three complete observations and variation in both variables are required.")

                        else:
                            if test == "Pearson Correlation":
                                result = stats.pearsonr(x, y)
                                test_label = "Pearson Correlation"
                                coef_label = "r"
                            else:
                                result = stats.spearmanr(x, y)
                                test_label = "Spearman Rank Correlation"
                                coef_label = "Spearman's rho"

                            st.subheader("1. Procedure & Purpose")
                            st.write(f"**{test_label}**: Used to measure the strength and direction of association between two continuous or ordinal variables.")

                            st.subheader("2. Summary Statistics")
                            st.write(f"- Complete Observations ($n$): {len(d)}")

                            st.subheader("3. Test Results & Effect Size")
                            st.write(f"- Correlation Coefficient ({coef_label}): {result.statistic:.4f}")
                            st.write(f"- P-value: {format_p_value(result.pvalue)}")

                            metrics_corr = {
                                "Complete Pairs (n)": len(d),
                                f"Coefficient ({coef_label})": f"{result.statistic:.4f}",
                                "P-value": format_p_value(result.pvalue)
                            }
                            ci_str = ""
                            if test == "Pearson Correlation" and len(d) > 3:
                                r = np.clip(result.statistic, -0.999999, 0.999999)
                                z = np.arctanh(r)
                                margin = 1.96 / np.sqrt(len(d) - 3)
                                ci_low, ci_high = np.tanh(z - margin), np.tanh(z + margin)
                                st.write(f"- Approximate 95% Confidence Interval: [{ci_low:.4f}, {ci_high:.4f}]")
                                metrics_corr["Approximate 95% CI"] = f"[{ci_low:.4f}, {ci_high:.4f}]"
                                ci_str = f" (95% CI [{ci_low:.4f}, {ci_high:.4f}])"

                            st.subheader("4. Decision & Interpretation")
                            st.info(conclusion(result.pvalue))

                            direction = "positive" if result.statistic > 0 else ("negative" if result.statistic < 0 else "zero")
                            interp_corr = (
                                f"{test_label} between '{first}' and '{second}' (n = {len(d)}) revealed a {direction} "
                                f"association ({coef_label} = {result.statistic:.4f}{ci_str}, {format_p_value(result.pvalue)}). "
                                f"{conclusion(result.pvalue)}"
                            )

                            register_completed_analysis(
                                analysis_id=f"corr_{test.split()[0].lower()}_{first}_{second}",
                                analysis_name=f"{test_label}: {first} & {second}",
                                category="Inferential Statistics",
                                dataset_sig=upload_signature,
                                state_hash=current_state_hash,
                                source_label=analysis_source,
                                variables=[first, second],
                                sample_size=len(d),
                                methods=test_label,
                                metrics=metrics_corr,
                                interpretation=interp_corr,
                                repro_code=f"stats.{'pearsonr' if test == 'Pearson Correlation' else 'spearmanr'}(x, y)"
                            )

                # MANN WHITNEY
                elif test == "Mann–Whitney U Test":

                    if numeric.empty or categorical.empty:
                        st.warning("A numerical outcome and grouping variable are required.")

                    else:
                        outcome = st.selectbox("Outcome variable", numeric.columns)
                        group = st.selectbox("Grouping variable", categorical.columns)

                        d = data[[outcome, group]].dropna()
                        levels = list(d[group].unique())

                        if len(levels) != 2:
                            st.warning("The grouping variable must have exactly two observed groups.")

                        else:
                            x = d.loc[d[group] == levels[0], outcome].astype(float)
                            y = d.loc[d[group] == levels[1], outcome].astype(float)

                            n1, n2 = len(x), len(y)
                            if n1 < 1 or n2 < 1:
                                st.warning("Both groups must contain observations.")

                            else:
                                result = stats.mannwhitneyu(x, y, alternative="two-sided")
                                u_stat = result.statistic
                                rank_biserial = 1 - (2 * u_stat) / (n1 * n2)

                                st.subheader("1. Procedure & Purpose")
                                st.write("**Mann–Whitney U Test**: A non-parametric test used to determine whether there are differences between two independent groups when normality assumptions are violated.")

                                st.subheader("2. Summary Statistics")
                                table = pd.DataFrame({
                                    "Group": levels,
                                    "N": [n1, n2],
                                    "Median": [x.median(), y.median()],
                                    "Mean": [x.mean(), y.mean()]
                                })
                                st.dataframe(table.round(4))

                                st.subheader("3. Test Results & Effect Size")
                                st.write(f"- Test Statistic ($U$): {u_stat:.4f}")
                                st.write(f"- P-value: {format_p_value(result.pvalue)}")
                                st.write(f"- Effect Size (Rank-biserial correlation): {rank_biserial:.4f}")

                                st.subheader("4. Decision & Interpretation")
                                st.info(conclusion(result.pvalue))

                                interp_mw = (
                                    f"A two-sided Mann–Whitney U test compared '{outcome}' between '{levels[0]}' "
                                    f"(Median = {x.median():.4f}, n = {n1}) and '{levels[1]}' (Median = {y.median():.4f}, n = {n2}), "
                                    f"yielding U = {u_stat:.4f}, {format_p_value(result.pvalue)}, rank-biserial correlation = {rank_biserial:.4f}. "
                                    f"{conclusion(result.pvalue)}"
                                )

                                register_completed_analysis(
                                    analysis_id=f"mannwhitney_{outcome}_by_{group}",
                                    analysis_name=f"Mann–Whitney U Test: {outcome} by {group}",
                                    category="Inferential Statistics",
                                    dataset_sig=upload_signature,
                                    state_hash=current_state_hash,
                                    source_label=analysis_source,
                                    variables=[outcome, group],
                                    sample_size=n1 + n2,
                                    methods="Two-Sided Mann–Whitney U Non-Parametric Test",
                                    metrics={
                                        "Mann–Whitney U": f"{u_stat:.4f}",
                                        "P-value": format_p_value(result.pvalue),
                                        "Rank-Biserial Correlation": f"{rank_biserial:.4f}"
                                    },
                                    tables=[{"title": f"Group Medians & Means: {outcome} by {group}", "df": table.round(4)}],
                                    interpretation=interp_mw,
                                    repro_code=f"stats.mannwhitneyu(x, y, alternative='two-sided')"
                                )

                # KRUSKAL WALLIS
                elif test == "Kruskal–Wallis Test":

                    if numeric.empty or categorical.empty:
                        st.warning("A numerical outcome and grouping variable are required.")

                    else:
                        outcome = st.selectbox("Outcome variable", numeric.columns)
                        group = st.selectbox("Grouping variable", categorical.columns)

                        d = data[[outcome, group]].dropna()
                        groups = [
                            g[outcome].astype(float).values
                            for _, g in d.groupby(group)
                        ]
                        n_total = len(d)
                        k_groups = len(groups)

                        if k_groups < 2 or any(len(g) < 1 for g in groups):
                            st.warning("At least two groups are required.")

                        else:
                            result = stats.kruskal(*groups)
                            h_stat = result.statistic
                            eps_sq = h_stat / ((n_total**2 - 1) / (n_total + 1)) if (n_total**2 - 1) > 0 else 0.0

                            st.subheader("1. Procedure & Purpose")
                            st.write("**Kruskal–Wallis Test**: A non-parametric alternative to one-way ANOVA used to test whether samples originate from the same distribution across three or more groups.")

                            st.subheader("2. Summary Statistics")
                            table = d.groupby(group)[outcome].agg(
                                ["count", "median", "mean"]
                            )
                            st.dataframe(table.round(4))

                            st.subheader("3. Test Results & Effect Size")
                            st.write(f"- Test Statistic ($H$): {h_stat:.4f}")
                            st.write(f"- Degrees of Freedom: {k_groups - 1}")
                            st.write(f"- P-value: {format_p_value(result.pvalue)}")
                            st.write(f"- Effect Size (Epsilon-squared $\\epsilon^2$): {eps_sq:.4f}")

                            st.subheader("4. Decision & Interpretation")
                            st.info(conclusion(result.pvalue))

                            interp_kw = (
                                f"A Kruskal–Wallis H test compared '{outcome}' across {k_groups} groups of '{group}' "
                                f"(N = {n_total}), producing H({k_groups - 1}) = {h_stat:.4f}, {format_p_value(result.pvalue)}, "
                                f"and Epsilon-squared = {eps_sq:.4f}. {conclusion(result.pvalue)}"
                            )

                            register_completed_analysis(
                                analysis_id=f"kruskal_{outcome}_by_{group}",
                                analysis_name=f"Kruskal–Wallis Test: {outcome} by {group}",
                                category="Inferential Statistics",
                                dataset_sig=upload_signature,
                                state_hash=current_state_hash,
                                source_label=analysis_source,
                                variables=[outcome, group],
                                sample_size=n_total,
                                methods="Kruskal–Wallis One-Way Non-Parametric ANOVA",
                                metrics={
                                    "Kruskal–Wallis H": f"{h_stat:.4f}",
                                    "Degrees of Freedom": k_groups - 1,
                                    "P-value": format_p_value(result.pvalue),
                                    "Epsilon-squared (ε²)": f"{eps_sq:.4f}"
                                },
                                tables=[{"title": f"Group Medians & Means: {outcome} by {group}", "df": table.round(4)}],
                                interpretation=interp_kw,
                                repro_code=f"stats.kruskal(*groups)  # Outcome: {outcome}, Group: {group}"
                            )

                st.success("Selected statistical procedure completed.")
                
            
            # =========================================================
            # TEMPORAL ANALYSIS
            # =========================================================

            with st.expander(
                "Temporal Analysis",
                expanded=False
            ):

                st.subheader("Temporal Distribution and Trend Analysis")

                if data is None or data.empty:
                    st.warning("Please upload a dataset before proceeding.")

                else:
                    all_columns = data.columns.tolist()

                    time_variable = st.selectbox(
                        "Select time variable",
                        all_columns,
                        key="temporal_time_variable"
                    )

                    numeric_variables = data.select_dtypes(
                        include=np.number
                    ).columns.tolist()

                    if not numeric_variables:
                        st.warning(
                            "No numerical variables were found in the dataset."
                        )

                    else:
                        outcome_variable = st.selectbox(
                            "Select numerical outcome variable",
                            numeric_variables,
                            key="temporal_outcome_variable"
                        )

                        time_grouping = st.selectbox(
                            "Select time grouping",
                            [
                                "Yearly",
                                "Quarterly",
                                "Monthly",
                                "Weekly",
                                "Daily"
                            ],
                            key="temporal_grouping"
                        )

                        run_temporal = st.button(
                            "Run Temporal Analysis",
                            key="run_temporal_analysis"
                        )

                        if run_temporal:

                            temporal_data = data[
                                [time_variable, outcome_variable]
                            ].copy()

                            temporal_data[outcome_variable] = pd.to_numeric(
                                temporal_data[outcome_variable],
                                errors="coerce"
                            )

                            # Convert time variable into dates or periods
                            if pd.api.types.is_numeric_dtype(
                                temporal_data[time_variable]
                            ):
                                temporal_data["_time"] = pd.to_numeric(
                                    temporal_data[time_variable],
                                    errors="coerce"
                                )

                                if time_grouping != "Yearly":
                                    st.error(
                                        "Quarterly, monthly, weekly and daily "
                                        "grouping require a date variable. "
                                        "Please select a date column."
                                    )
                                    st.stop()

                                temporal_data["_period"] = (
                                    temporal_data["_time"].astype("Int64")
                                )

                            else:
                                temporal_data["_time"] = pd.to_datetime(
                                    temporal_data[time_variable],
                                    errors="coerce"
                                )

                                frequency_map = {
                                    "Yearly": "Y",
                                    "Quarterly": "Q",
                                    "Monthly": "M",
                                    "Weekly": "W",
                                    "Daily": "D"
                                }

                                temporal_data["_period"] = (
                                    temporal_data["_time"]
                                    .dt.to_period(
                                        frequency_map[time_grouping]
                                    )
                                    .astype(str)
                                )

                            temporal_data = temporal_data.dropna(
                                subset=[
                                    "_period",
                                    outcome_variable
                                ]
                            )

                            if temporal_data.empty:
                                st.warning(
                                    "No valid observations remain after "
                                    "processing the selected variables."
                                )

                            else:
                                # --------------------------------------
                                # 1. Periodic Descriptive Statistics
                                # --------------------------------------

                                st.markdown(
                                    "**1. Periodic Descriptive Statistics**"
                                )

                                temporal_summary = (
                                    temporal_data
                                    .groupby("_period")[outcome_variable]
                                    .agg(
                                        Observations="count",
                                        Total="sum",
                                        Mean="mean",
                                        Median="median",
                                        Standard_Deviation="std",
                                        Minimum="min",
                                        Maximum="max",
                                        Zero_Count=lambda x: (x == 0).sum()
                                    )
                                    .reset_index()
                                )

                                temporal_summary["Zero_Percentage"] = (
                                    temporal_summary["Zero_Count"]
                                    / temporal_summary["Observations"]
                                ) * 100

                                temporal_summary = temporal_summary.rename(
                                    columns={
                                        "_period": "Time Period",
                                        "Zero_Count": "Zero Observations",
                                        "Zero_Percentage": "Zero (%)"
                                    }
                                )

                                st.dataframe(
                                    temporal_summary.round(4),
                                    use_container_width=True
                                )

                                # --------------------------------------
                                # 2. Trend Visualisation
                                # --------------------------------------

                                st.markdown(
                                    "**2. Trend of Outcome Variable**"
                                )

                                fig, ax = plt.subplots(figsize=(10, 5))

                                ax.plot(
                                    temporal_summary["Time Period"].astype(str),
                                    temporal_summary["Mean"],
                                    marker="o"
                                )

                                ax.set_xlabel("Time Period")
                                ax.set_ylabel(
                                    f"Mean {outcome_variable}"
                                )
                                ax.set_title(
                                    f"Mean {outcome_variable} Over Time"
                                )
                                ax.tick_params(
                                    axis="x",
                                    rotation=45
                                )
                                ax.grid(alpha=0.3)

                                # Save graph for Word and PDF reports
                                temporal_trend_buffer = io.BytesIO()

                                fig.savefig(
                                    temporal_trend_buffer,
                                    format="png",
                                    dpi=300,
                                    bbox_inches="tight"
                                )

                                temporal_trend_png = (
                                    temporal_trend_buffer.getvalue()
                                )

                                temporal_trend_buffer.close()

                                st.pyplot(fig)
                                plt.close(fig)
                                # --------------------------------------
                                # 3. Spearman Rank Correlation
                                # --------------------------------------

                                st.markdown(
                                    "**3. Spearman Rank Correlation**"
                                )

                                if len(temporal_summary) >= 3:

                                    trend_data = temporal_summary[
                                        ["Time Period", "Mean"]
                                    ].copy()

                                    trend_data["_numeric_time"] = np.arange(
                                        len(trend_data)
                                    )

                                    spearman_result = stats.spearmanr(
                                        trend_data["_numeric_time"],
                                        trend_data["Mean"]
                                    )

                                    correlation_table = pd.DataFrame({
                                        "Statistic": [
                                            "Spearman Correlation",
                                            "P-value",
                                            "Number of Time Periods"
                                        ],
                                        "Value": [
                                            round(
                                                spearman_result.statistic,
                                                4
                                            ),
                                            format_p_value(
                                                spearman_result.pvalue
                                            ),
                                            len(trend_data)
                                        ]
                                    })

                                    st.dataframe(
                                        correlation_table,
                                        use_container_width=True
                                    )
                                    rho = spearman_result.statistic
                                    p_value = spearman_result.pvalue

                                    # Determine direction
                                    if rho > 0:
                                        direction = "positive"
                                        trend = "increased"
                                    elif rho < 0:
                                        direction = "negative"
                                        trend = "decreased"
                                    else:
                                        direction = "no"
                                        trend = "showed no consistent"

                                    # Determine strength
                                    abs_rho = abs(rho)

                                    if abs_rho < 0.20:
                                        strength = "negligible"
                                    elif abs_rho < 0.40:
                                        strength = "weak"
                                    elif abs_rho < 0.60:
                                        strength = "moderate"
                                    elif abs_rho < 0.80:
                                        strength = "strong"
                                    else:
                                        strength = "very strong"

                                    # Determine statistical significance
                                    if p_value < 0.05:
                                        significance = (
                                            "statistically significant "
                                            "at the 5% significance level"
                                        )
                                    else:
                                        significance = (
                                            "not statistically significant "
                                            "at the 5% significance level"
                                        )

                                    spearman_interpretation = (
                                        f"Spearman's rank correlation revealed "
                                        f"a {strength} {direction} monotonic "
                                        f"association between time and the "
                                        f"period-level mean of {outcome_variable} "
                                        f"(rho = {rho:.4f}, "
                                        f"p = {format_p_value(p_value)}). "
                                        f"This suggests that the period-level "
                                        f"mean generally {trend} over the study "
                                        f"period. The association was "
                                        f"{significance}. The analysis was based "
                                        f"on {len(trend_data)} time periods."
                                    )
                                    register_completed_analysis(
                                        analysis_id=(
                                            f"spearman_temporal_{time_variable}_"
                                            f"{outcome_variable}"
                                        ),
                                        analysis_name=(
                                            f"Temporal Spearman Correlation: "
                                            f"{outcome_variable} over time"
                                        ),
                                        category="Temporal Analysis",
                                        dataset_sig=upload_signature,
                                        state_hash=current_state_hash,
                                        source_label=analysis_source,
                                        variables=[
                                            time_variable,
                                            outcome_variable
                                        ],
                                        sample_size=len(trend_data),
                                        methods=(
                                            "Spearman Rank Correlation "
                                            "using period-level mean values"
                                        ),
                                        metrics={
                                            "Spearman Correlation": (
                                                f"{spearman_result.statistic:.4f}"
                                            ),
                                            "P-value": format_p_value(
                                                spearman_result.pvalue
                                            ),
                                            "Number of Time Periods": (
                                                len(trend_data)
                                            )
                                        },
                                        tables=[{
                                            "title": (
                                                "Temporal Spearman "
                                                "Correlation Results"
                                            ),
                                            
                                            "df": correlation_table
                                        }],
                                        interpretation=spearman_interpretation,
                                        repro_code=(
                                            "stats.spearmanr(time_values, "
                                            "period_mean_values)"
                                        )
                                    )
                                    
                                    st.caption(
                                        "This evaluates the monotonic "
                                        "association between time and the "
                                        "periodic mean of the selected outcome."
                                    )

                                else:
                                    st.info(
                                        "At least three time periods are "
                                        "required for Spearman correlation."
                                    )
            
                                # --------------------------------------
                                # 4. Temporal Linear Regression
                                # --------------------------------------

                                st.markdown(
                                    "**4. Temporal Linear Regression**"
                                )

                                if len(temporal_summary) >= 3:

                                    trend_regression_data = temporal_summary[
                                        ["Time Period", "Mean"]
                                    ].copy()

                                    # Convert time periods to a numerical
                                    # time scale
                                    if pd.api.types.is_numeric_dtype(
                                        trend_regression_data["Time Period"]
                                    ):
                                        trend_regression_data["_time_numeric"] = (
                                            pd.to_numeric(
                                                trend_regression_data["Time Period"],
                                                errors="coerce"
                                            )
                                        )

                                    else:
                                        period_index = pd.PeriodIndex(
                                            trend_regression_data["Time Period"],
                                            freq=frequency_map[time_grouping]
                                        )

                                        trend_regression_data["_time_numeric"] = (
                                            period_index.asi8.astype(float)
                                        )

                                    trend_regression_data["Mean"] = pd.to_numeric(
                                        trend_regression_data["Mean"],
                                        errors="coerce"
                                    )

                                    trend_regression_data = (
                                        trend_regression_data.replace(
                                            [np.inf, -np.inf],
                                            np.nan
                                        ).dropna(
                                            subset=["_time_numeric", "Mean"]
                                        )
                                    )

                                    if len(trend_regression_data) >= 3:

                                        X_trend = sm.add_constant(
                                            trend_regression_data[
                                                ["_time_numeric"]
                                            ]
                                        )

                                        y_trend = trend_regression_data["Mean"]

                                        temporal_model = sm.OLS(
                                            y_trend,
                                            X_trend
                                        ).fit()

                                        slope = temporal_model.params[
                                            "_time_numeric"
                                        ]

                                        slope_ci = temporal_model.conf_int().loc[
                                            "_time_numeric"
                                        ]

                                        st.markdown(
                                            "**Regression Model Results**"
                                        )

                                        temporal_regression_table = pd.DataFrame({
                                            "Statistic": [
                                                "Intercept",
                                                "Time Coefficient (Slope)",
                                                "Standard Error",
                                                "P-value",
                                                "95% CI Lower",
                                                "95% CI Upper",
                                                "R-squared",
                                                "Adjusted R-squared",
                                                "F-statistic",
                                                "AIC",
                                                "BIC",
                                                "Number of Time Periods"
                                            ],
                                            "Value": [
                                                f"{temporal_model.params['const']:.4f}",
                                                f"{slope:.4f}",
                                                f"{temporal_model.bse['_time_numeric']:.4f}",
                                                format_p_value(
                                                    temporal_model.pvalues[
                                                        "_time_numeric"
                                                    ]
                                                ),
                                                f"{slope_ci.iloc[0]:.4f}",
                                                f"{slope_ci.iloc[1]:.4f}",
                                                f"{temporal_model.rsquared:.4f}",
                                                f"{temporal_model.rsquared_adj:.4f}",
                                                f"{temporal_model.fvalue:.4f}",
                                                f"{temporal_model.aic:.2f}",
                                                f"{temporal_model.bic:.2f}",
                                                len(trend_regression_data)
                                            ]
                                        })

                                        st.dataframe(
                                            temporal_regression_table,
                                            use_container_width=True
                                        )

                                        # ----------------------------------
                                        # Regression Trend Plot
                                        # ----------------------------------

                                        st.markdown(
                                            "**Observed and Estimated Temporal Trend**"
                                        )

                                        predicted_values = temporal_model.predict(
                                            X_trend
                                        )

                                        fig, ax = plt.subplots(figsize=(10, 5))

                                        ax.scatter(
                                            trend_regression_data["_time_numeric"],
                                            y_trend,
                                            label="Observed Period Mean"
                                        )

                                        ax.plot(
                                            trend_regression_data["_time_numeric"],
                                            predicted_values,
                                            linestyle="--",
                                            marker="o",
                                            label="Fitted Linear Trend"
                                        )

                                        ax.set_xlabel("Time")
                                        ax.set_ylabel(
                                            f"Mean {outcome_variable}"
                                        )

                                        ax.set_title(
                                            f"Linear Temporal Trend of "
                                            f"{outcome_variable}"
                                        )

                                        ax.legend()
                                        ax.grid(alpha=0.3)

                                        # Save graph for Word and PDF reports
                                        temporal_linear_trend_buffer = io.BytesIO()

                                        fig.savefig(
                                            temporal_linear_trend_buffer,
                                            format="png",
                                            dpi=300,
                                            bbox_inches="tight"
                                        )

                                        temporal_linear_trend_png = (
                                            temporal_linear_trend_buffer.getvalue()
                                        )

                                        temporal_linear_trend_buffer.close()

                                        st.pyplot(fig)
                                        plt.close(fig)
                                        # ----------------------------------
                                        # Interpretation
                                        # ----------------------------------

                                        st.markdown(
                                            "**Interpretation**"
                                        )

                                        if slope > 0:
                                            trend_direction = "increasing"
                                        elif slope < 0:
                                            trend_direction = "decreasing"
                                        else:
                                            trend_direction = "unchanged"

                                        st.write(
                                            f"The estimated temporal trend "
                                            f"is {trend_direction}. The "
                                            f"period-level mean changes by "
                                            f"{slope:.4f} units per time "
                                            f"unit, on average."
                                        )

                                        if temporal_model.pvalues[
                                            "_time_numeric"
                                        ] < 0.05:
                                            st.write(
                                                "The temporal trend is "
                                                "statistically significant "
                                                "at the 5% significance level."
                                            )
                                        else:
                                            st.write(
                                                "There is insufficient "
                                                "statistical evidence of a "
                                                "linear temporal trend at "
                                                "the 5% significance level."
                                            )

                                        st.caption(
                                            "This regression uses aggregated "
                                            "period-level means. Its standard "
                                            "errors do not account for "
                                            "within-field dependence in the "
                                            "original observations. Interpret "
                                            "the result as an aggregate trend, "
                                            "not as a substitute for a "
                                            "mixed-effects model."
                                        )
                                        
                                        register_completed_analysis(
                                            analysis_id=(
                                                f"temporal_regression_"
                                                f"{time_variable}_"
                                                f"{outcome_variable}"
                                            ),
                                            analysis_name=(
                                                f"Temporal Linear Regression: "
                                                f"{outcome_variable} over time"
                                            ),
                                            category="Temporal Analysis",
                                            dataset_sig=upload_signature,
                                            state_hash=current_state_hash,
                                            source_label=analysis_source,
                                            variables=[
                                                time_variable,
                                                outcome_variable
                                            ],
                                            sample_size=len(
                                                trend_regression_data
                                            ),
                                            methods=(
                                                "Ordinary Least Squares "
                                                "Regression on period-level "
                                                "mean values"
                                            ),
                                            metrics={
                                                "Time Coefficient": (
                                                    f"{slope:.4f}"
                                                ),
                                                "Standard Error": (
                                                    f"{temporal_model.bse['_time_numeric']:.4f}"
                                                ),
                                                "P-value": format_p_value(
                                                    temporal_model.pvalues[
                                                        "_time_numeric"
                                                    ]
                                                ),
                                                "R-squared": (
                                                    f"{temporal_model.rsquared:.4f}"
                                                ),
                                                "Adjusted R-squared": (
                                                    f"{temporal_model.rsquared_adj:.4f}"
                                                ),
                                                "AIC": (
                                                    f"{temporal_model.aic:.2f}"
                                                ),
                                                "BIC": (
                                                    f"{temporal_model.bic:.2f}"
                                                )
                                            },
                                            tables=[{
                                                "title": (
                                                    "Temporal Linear "
                                                    "Regression Results"
                                                ),
                                                "df": (
                                                    temporal_regression_table
                                                )
                                            }],
                                            figures=[
                                                {
                                                    "caption": (
                                                        f"Mean {outcome_variable} Over Time"
                                                    ),
                                                    "bytes": temporal_trend_png
                                                },
                                                {
                                                    "caption": (
                                                        f"Linear Temporal Trend of {outcome_variable}"
                                                    ),
                                                    "bytes": temporal_linear_trend_png
                                                }
                                            ],
                                            interpretation=(
                                                f"The estimated temporal trend "
                                                f"is {trend_direction}. The "
                                                f"period-level mean changes by "
                                                f"{slope:.4f} units per time "
                                                f"unit, on average."
                                            ),
                                            repro_code=(
                                                "X = sm.add_constant(time_values)\n"
                                                "model = sm.OLS(period_means, X).fit()\n"
                                                "print(model.summary())"
                                            )
                                        )


                                    else:
                                        st.warning(
                                            "Insufficient valid time periods "
                                            "for temporal regression."
                                        )

                                else:
                                    st.info(
                                        "At least three time periods are "
                                        "required for temporal regression."
                                    )
            # =========================================================
            # GEOGRAPHICAL ANALYSIS
            # =========================================================

            with st.expander(
                "Geographical Analysis",
                expanded=False
            ):

                st.subheader("Geographical Data Validation")

                if data is None or data.empty:
                    st.warning(
                        "Please upload a dataset before proceeding."
                    )

                else:
                    all_columns = data.columns.tolist()

                    st.markdown(
                        "Select the coordinate variables to assess "
                        "the geographical structure of your dataset."
                    )

                    latitude_variable = st.selectbox(
                        "Select Latitude Variable",
                        all_columns,
                        key="geo_latitude_variable"
                    )

                    longitude_variable = st.selectbox(
                        "Select Longitude Variable",
                        all_columns,
                        key="geo_longitude_variable"
                    )

                    site_variable = st.selectbox(
                        "Select Site Identifier (Optional)",
                        ["None"] + all_columns,
                        key="geo_site_variable"
                    )

                    # ------------------------------------------
                    # COORDINATE VALIDATION
                    # ------------------------------------------

                    if latitude_variable == longitude_variable:
                        st.error(
                            "Latitude and longitude must be "
                            "different variables."
                        )

                    else:
                        geo_data = data[
                            [latitude_variable, longitude_variable]
                        ].copy()

                        geo_data["_latitude"] = pd.to_numeric(
                            geo_data[latitude_variable],
                            errors="coerce"
                        )

                        geo_data["_longitude"] = pd.to_numeric(
                            geo_data[longitude_variable],
                            errors="coerce"
                        )

                        valid_coordinates = (
                            geo_data["_latitude"].between(-90, 90)
                            & geo_data["_longitude"].between(-180, 180)
                        )

                        missing_or_invalid = ~valid_coordinates

                        valid_geo_data = geo_data[
                            valid_coordinates
                        ].copy()

                        total_observations = len(geo_data)

                        valid_observations = len(valid_geo_data)

                        invalid_observations = int(
                            missing_or_invalid.sum()
                        )

                        unique_coordinates = (
                            valid_geo_data[
                                ["_latitude", "_longitude"]
                            ]
                            .drop_duplicates()
                            .shape[0]
                        )

                        repeated_coordinate_rows = (
                            valid_observations - unique_coordinates
                        )

                        # ------------------------------------------
                        # VALIDATION SUMMARY
                        # ------------------------------------------

                        st.subheader("Coordinate Validation Summary")

                        col1, col2, col3 = st.columns(3)

                        col1.metric(
                            "Total Observations",
                            total_observations
                        )

                        col2.metric(
                            "Valid Coordinates",
                            valid_observations
                        )

                        col3.metric(
                            "Invalid Coordinates",
                            invalid_observations
                        )

                        col4, col5 = st.columns(2)

                        col4.metric(
                            "Unique Coordinates",
                            unique_coordinates
                        )

                        col5.metric(
                            "Repeated Coordinate Rows",
                            repeated_coordinate_rows
                        )

                        # ------------------------------------------
                        # SITE IDENTIFICATION
                        # ------------------------------------------

                        st.subheader("Site Identification")

                        if site_variable != "None":

                            site_data = data.loc[
                                valid_coordinates,
                                site_variable
                            ]

                            unique_sites = site_data.nunique(
                                dropna=True
                            )

                            repeated_site_rows = (
                                site_data.notna().sum() - unique_sites
                            )

                            st.write(
                                f"Unique site identifiers: **{unique_sites}**"
                            )

                            st.write(
                                f"Repeated site observations: "
                                f"**{repeated_site_rows}**"
                            )
                            # ------------------------------------------
                            # SITE-COORDINATE CONSISTENCY CHECK
                            # ------------------------------------------

                            st.subheader(
                                "Site-Coordinate Consistency Check"
                            )

                            consistency_data = data.loc[
                                valid_coordinates,
                                [
                                    site_variable,
                                    latitude_variable,
                                    longitude_variable
                                ]
                            ].copy()

                            consistency_data["_latitude"] = pd.to_numeric(
                                consistency_data[latitude_variable],
                                errors="coerce"
                            )

                            consistency_data["_longitude"] = pd.to_numeric(
                                consistency_data[longitude_variable],
                                errors="coerce"
                            )

                            consistency_data = consistency_data.dropna(
                                subset=[
                                    site_variable,
                                    "_latitude",
                                    "_longitude"
                                ]
                            )

                            site_coordinate_counts = (
                                consistency_data
                                .groupby(site_variable)
                                .apply(
                                    lambda x: x[
                                        ["_latitude", "_longitude"]
                                    ].drop_duplicates().shape[0]
                                )
                            )

                            sites_with_multiple_coordinates = int(
                                (site_coordinate_counts > 1).sum()
                            )

                            coordinate_site_counts = (
                                consistency_data
                                .groupby(
                                    ["_latitude", "_longitude"]
                                )[site_variable]
                                .nunique()
                            )

                            coordinates_with_multiple_sites = int(
                                (coordinate_site_counts > 1).sum()
                            )

                            col1, col2 = st.columns(2)

                            col1.metric(
                                "Sites with Multiple Coordinates",
                                sites_with_multiple_coordinates
                            )

                            col2.metric(
                                "Coordinates with Multiple Sites",
                                coordinates_with_multiple_sites
                            )

                            st.caption(
                                "These are diagnostic counts. Multiple "
                                "coordinates per field or multiple fields "
                                "at one coordinate may be legitimate."
                            )

                        else:
                            st.info(
                                "No site identifier was selected. "
                                "Unique coordinate pairs will be used "
                                "to identify geographical locations."
                            )
                            
                                                
                        # ==========================================
                        # AUTOMATIC COUNTRY IDENTIFICATION
                        # ==========================================
                        # ==========================================
                        # INTERACTIVE GEOGRAPHICAL MAP
                        # ==========================================

                        st.subheader(
                            "Geographical Country Identification"
                        )

                        try:
                            country_boundaries = load_country_boundaries()

                            country_check_data = data.loc[
                                valid_coordinates
                            ].copy()

                            country_check_data["_latitude"] = pd.to_numeric(
                                country_check_data[latitude_variable],
                                errors="coerce"
                            )

                            country_check_data["_longitude"] = pd.to_numeric(
                                country_check_data[longitude_variable],
                                errors="coerce"
                            )

                            country_check_data = country_check_data.dropna(
                                subset=["_latitude", "_longitude"]
                            )

                            country_check_data["_country"] = (
                                country_check_data.apply(
                                    lambda row: identify_country(
                                        row["_latitude"],
                                        row["_longitude"],
                                        country_boundaries
                                    ),
                                    axis=1
                                )
                            )

                            country_summary = (
                                country_check_data["_country"]
                                .value_counts()
                                .rename_axis("Country")
                                .reset_index(name="Observations")
                            )

                            st.markdown("**Countries Identified**")

                            st.dataframe(
                                country_summary,
                                use_container_width=True
                            )

                            identified_countries = [
                                country
                                for country in country_summary["Country"]
                                if country != "Unidentified"
                            ]

                            st.metric(
                                "Countries Identified",
                                len(identified_countries)
                            )

                            st.metric(
                                "Unidentified Observations",
                                int(
                                    (
                                        country_check_data["_country"]
                                        == "Unidentified"
                                    ).sum()
                                )
                            )

                        except Exception as e:
                            country_check_data = None
                            st.warning(
                                f"Automatic country identification "
                                f"could not be completed: {e}"
                            )


                        st.subheader("Interactive Geographical Map")

                        numeric_columns = data.select_dtypes(
                            include=np.number
                        ).columns.tolist()

                        if not numeric_columns:
                            st.warning(
                                "No numerical variables are available "
                                "for geographical mapping."
                            )

                        else:
                            map_outcome = st.selectbox(
                                "Select variable to display on the map",
                                numeric_columns,
                                key="geo_map_outcome"
                            )

                            aggregation_method = st.selectbox(
                                "Select aggregation method",
                                ["Mean", "Median", "Total", "Maximum"],
                                key="geo_map_aggregation"
                            )

                            group_options = ["None"] + [
                                col for col in data.columns
                                if col not in [
                                    latitude_variable,
                                    longitude_variable
                                ]
                            ]

                            map_group = st.selectbox(
                                "Select grouping variable (Optional)",
                                group_options,
                                key="geo_map_group"
                            )

                            map_data = data.loc[
                                valid_coordinates
                            ].copy()

                            map_data["_latitude"] = pd.to_numeric(
                                map_data[latitude_variable],
                                errors="coerce"
                            )

                            map_data["_longitude"] = pd.to_numeric(
                                map_data[longitude_variable],
                                errors="coerce"
                            )

                            map_data["_map_value"] = pd.to_numeric(
                                map_data[map_outcome],
                                errors="coerce"
                            )

                            map_data = map_data.dropna(
                                subset=[
                                    "_latitude",
                                    "_longitude",
                                    "_map_value"
                                ]
                            )

                            aggregation_functions = {
                                "Mean": "mean",
                                "Median": "median",
                                "Total": "sum",
                                "Maximum": "max"
                            }

                            aggregation = aggregation_functions[
                                aggregation_method
                            ]

                            grouping_columns = [
                                "_latitude",
                                "_longitude"
                            ]

                            if map_group != "None":
                                grouping_columns.append(map_group)

                            map_summary = (
                                map_data
                                .groupby(
                                    grouping_columns,
                                    dropna=False
                                )
                                .agg(
                                    Map_Value=("_map_value", aggregation),
                                    Observations=("_map_value", "size")
                                )
                                .reset_index()
                            )
                            repeated_locations = int(
                                (map_summary["Observations"] > 1).sum()
                            )

                            st.metric(
                                "Locations with Multiple Observations",
                                repeated_locations
                            )
                            st.write(
                                "Total mapped groups:",
                                len(map_summary)
                            )

                            st.write(
                                "Total observations in map:",
                                int(map_summary["Observations"].sum())
                            )

                            st.write(
                                "Maximum observations at one location:",
                                int(map_summary["Observations"].max())
                            )
                            st.write(
                                "Locations with one observation:",
                                int(
                                    (map_summary["Observations"] == 1).sum()
                                )
                            )

                            st.write(
                                "Locations with multiple observations:",
                                int(
                                    (map_summary["Observations"] > 1).sum()
                                )
                            )

                            if not map_summary.empty:

                                center_lat = map_summary[
                                    "_latitude"
                                ].mean()

                                center_lon = map_summary[
                                    "_longitude"
                                ].mean()

                                geo_map = folium.Map(
                                    location=[
                                        center_lat,
                                        center_lon
                                    ],
                                    zoom_start=6,
                                    control_scale=True
                                )

                                marker_cluster = MarkerCluster()
                                marker_cluster.add_to(geo_map)

                                for _, row in map_summary.iterrows():

                                    popup_text = (
                                        f"Latitude: {row['_latitude']:.5f}<br>"
                                        f"Longitude: {row['_longitude']:.5f}<br>"
                                        f"{map_outcome}: "
                                        f"{row['Map_Value']:.4f}<br>"
                                        f"Observations: "
                                        f"{int(row['Observations'])}"
                                    )

                                    if map_group != "None":
                                        popup_text += (
                                            f"<br>{map_group}: "
                                            f"{row[map_group]}"
                                        )

                                    folium.CircleMarker(
                                        location=[
                                            row["_latitude"],
                                            row["_longitude"]
                                        ],
                                        radius=5,
                                        color="blue",
                                        fill=True,
                                        fill_opacity=0.7,
                                        popup=folium.Popup(
                                            popup_text,
                                            max_width=300
                                        ),
                                        tooltip=(
                                            f"{map_outcome}: "
                                            f"{row['Map_Value']:.4f}"
                                        )
                                    ).add_to(marker_cluster)

                                st_folium(
                                    geo_map,
                                    width=None,
                                    height=600,
                                    key="geographical_map"
                                )

                                st.caption(
                                    f"Map displays {len(map_summary)} "
                                    f"aggregated coordinate locations. "
                                    f"Aggregation: {aggregation_method}."
                                )
                                
                                # ==========================================
                                # STATIC MAP FOR COMPREHENSIVE REPORT
                                # ==========================================

                                st.subheader(
                                    "Geographical Map for Research Report"
                                )

                                fig, ax = plt.subplots(figsize=(12, 8))

                                # ------------------------------------------
                                # 1. DRAW IDENTIFIED COUNTRY BOUNDARIES
                                # ------------------------------------------

                                boundary_geometries = [
                                    item["geometry"]
                                    for item in country_boundaries
                                    if item["country"] in identified_countries
                                ]

                                for geometry in boundary_geometries:

                                    if geometry.geom_type == "Polygon":
                                        polygons = [geometry]

                                    elif geometry.geom_type == "MultiPolygon":
                                        polygons = list(geometry.geoms)

                                    else:
                                        polygons = [
                                            part
                                            for part in getattr(
                                                geometry,
                                                "geoms",
                                                []
                                            )
                                            if part.geom_type == "Polygon"
                                        ]

                                    for polygon in polygons:

                                        boundary_x, boundary_y = (
                                            polygon.exterior.xy
                                        )

                                        ax.fill(
                                            boundary_x,
                                            boundary_y,
                                            facecolor="whitesmoke",
                                            edgecolor="black",
                                            linewidth=0.8,
                                            zorder=1
                                        )

                                # ------------------------------------------
                                # 2. OVERLAY FLARE LOCATIONS
                                # ------------------------------------------

                                if map_group != "None":

                                    map_summary["_map_group_label"] = (
                                        map_summary[map_group]
                                        .fillna("Missing")
                                        .astype(str)
                                    )

                                    map_groups = (
                                        map_summary[
                                            "_map_group_label"
                                        ].unique()
                                    )

                                    cmap = plt.colormaps.get_cmap(
                                        "tab20"
                                    ).resampled(len(map_groups))

                                    for i, group_name in enumerate(
                                        map_groups
                                    ):

                                        group_data = map_summary[
                                            map_summary[
                                                "_map_group_label"
                                            ] == group_name
                                        ]

                                        ax.scatter(
                                            group_data["_longitude"],
                                            group_data["_latitude"],
                                            color=cmap(i),
                                            label=group_name,
                                            s=25,
                                            alpha=0.8,
                                            zorder=3
                                        )

                                    ax.legend(
                                        title=map_group,
                                        bbox_to_anchor=(1.02, 1),
                                        loc="upper left"
                                    )

                                else:

                                    ax.scatter(
                                        map_summary["_longitude"],
                                        map_summary["_latitude"],
                                        color="blue",
                                        s=25,
                                        alpha=0.8,
                                        label="Flare Locations",
                                        zorder=3
                                    )

                                    ax.legend()

                                # ------------------------------------------
                                # 3. SET MAP EXTENT
                                # ------------------------------------------

                                if boundary_geometries:

                                    min_x = min(
                                        g.bounds[0]
                                        for g in boundary_geometries
                                    )
                                    min_y = min(
                                        g.bounds[1]
                                        for g in boundary_geometries
                                    )
                                    max_x = max(
                                        g.bounds[2]
                                        for g in boundary_geometries
                                    )
                                    max_y = max(
                                        g.bounds[3]
                                        for g in boundary_geometries
                                    )

                                    min_x = min(
                                        min_x,
                                        map_summary["_longitude"].min()
                                    )
                                    max_x = max(
                                        max_x,
                                        map_summary["_longitude"].max()
                                    )
                                    min_y = min(
                                        min_y,
                                        map_summary["_latitude"].min()
                                    )
                                    max_y = max(
                                        max_y,
                                        map_summary["_latitude"].max()
                                    )

                                    x_padding = max(
                                        (max_x - min_x) * 0.04,
                                        0.2
                                    )
                                    y_padding = max(
                                        (max_y - min_y) * 0.04,
                                        0.2
                                    )

                                    ax.set_xlim(
                                        min_x - x_padding,
                                        max_x + x_padding
                                    )

                                    ax.set_ylim(
                                        min_y - y_padding,
                                        max_y + y_padding
                                    )

                                # ------------------------------------------
                                # 4. MAP LABELS AND FORMATTING
                                # ------------------------------------------

                                ax.set_xlabel("Longitude")
                                ax.set_ylabel("Latitude")

                                ax.set_title(
                                    f"Geographical Distribution of "
                                    f"{map_outcome}\n"
                                    f"Aggregation: {aggregation_method}"
                                )

                                ax.set_aspect("equal", adjustable="datalim")

                                ax.grid(
                                    alpha=0.25,
                                    linestyle="--"
                                )

                                fig.tight_layout()

                                # ------------------------------------------
                                # 5. SAVE MAP FOR COMPREHENSIVE REPORT
                                # ------------------------------------------

                                geo_map_png = io.BytesIO()

                                fig.savefig(
                                    geo_map_png,
                                    format="png",
                                    dpi=300,
                                    bbox_inches="tight"
                                )

                                geo_map_png.seek(0)

                                st.pyplot(fig)
                                plt.close(fig)

                                # ==========================================
                                # GEOGRAPHICAL SUMMARY TABLE
                                # ==========================================

                                if map_group != "None":

                                    geo_summary_table = (
                                        map_summary
                                        .groupby(
                                            "_map_group_label",
                                            dropna=False
                                        )
                                        .agg(
                                            Coordinate_Locations=(
                                                "_latitude",
                                                "size"
                                            ),
                                            Mean_Map_Value=(
                                                "Map_Value",
                                                "mean"
                                            ),
                                            Median_Map_Value=(
                                                "Map_Value",
                                                "median"
                                            ),
                                            Minimum_Map_Value=(
                                                "Map_Value",
                                                "min"
                                            ),
                                            Maximum_Map_Value=(
                                                "Map_Value",
                                                "max"
                                            )
                                        )
                                        .reset_index()
                                        .rename(
                                            columns={
                                                "_map_group_label": map_group
                                            }
                                        )
                                    )

                                else:

                                    geo_summary_table = pd.DataFrame({
                                        "Coordinate Locations": [
                                            len(map_summary)
                                        ],
                                        "Mean Map Value": [
                                            map_summary[
                                                "Map_Value"
                                            ].mean()
                                        ],
                                        "Median Map Value": [
                                            map_summary[
                                                "Map_Value"
                                            ].median()
                                        ],
                                        "Minimum Map Value": [
                                            map_summary[
                                                "Map_Value"
                                            ].min()
                                        ],
                                        "Maximum Map Value": [
                                            map_summary[
                                                "Map_Value"
                                            ].max()
                                        ]
                                    })

                                st.markdown(
                                    "**Geographical Summary**"
                                )

                                st.dataframe(
                                    geo_summary_table,
                                    use_container_width=True
                                )

                                # ==========================================
                                # REGISTER GEOGRAPHICAL ANALYSIS
                                # ==========================================

                                if st.button(
                                    "Add Geographical Analysis to Comprehensive Report",
                                    key="register_geographical_analysis"
                                ):

                                    register_completed_analysis(
                                        analysis_id=(
                                            f"geographical_map_"
                                            f"{map_outcome}_"
                                            f"{aggregation_method}"
                                        ),
                                        analysis_name=(
                                            f"Geographical Distribution of "
                                            f"{map_outcome}"
                                        ),
                                        category="Geographical Analysis",
                                        dataset_sig=upload_signature,
                                        state_hash=current_state_hash,
                                        source_label=analysis_source,
                                        variables=[
                                            latitude_variable,
                                            longitude_variable,
                                            map_outcome
                                        ] + (
                                            [map_group]
                                            if map_group != "None"
                                            else []
                                        ),
                                        sample_size=len(map_data),
                                        methods=(
                                            "Coordinate-based geographical "
                                            "mapping using aggregated "
                                            f"{aggregation_method.lower()} "
                                            "values."
                                        ),
                                        metrics={
                                            "Valid Observations": len(map_data),
                                            "Mapped Coordinate Locations": (
                                                len(map_summary)
                                            ),
                                            "Outcome Variable": map_outcome,
                                            "Aggregation Method": (
                                                aggregation_method
                                            ),
                                            "Grouping Variable": map_group
                                        },
                                        tables=[{
                                            "title": (
                                                "Geographical Summary "
                                                "by Group"
                                            ),
                                            "df": geo_summary_table
                                        }],
                                        figures=[{
                                            "caption": (
                                                f"Geographical Distribution "
                                                f"of {map_outcome} "
                                                f"({aggregation_method})"
                                            ),
                                            "bytes": geo_map_png.getvalue()
                                        }],
                                        interpretation=(
                                            f"The geographical map displays "
                                            f"{len(map_summary)} aggregated "
                                            f"coordinate locations using "
                                            f"the {aggregation_method.lower()} "
                                            f"of {map_outcome}. "
                                            f"The map represents the spatial "
                                            f"distribution of the selected "
                                            f"variable and does not, by itself, "
                                            f"establish spatial clustering "
                                            f"or statistical significance."
                                        ),
                                        repro_code=(
                                            "map_summary = (\n"
                                            "    data.groupby("
                                            "['Latitude', 'Longitude'])\n"
                                            "    ['Flaring Vol (million m3)']\n"
                                            "    .mean()\n"
                                            "    .reset_index()\n"
                                            ")\n"
                                            "# Plot the aggregated "
                                            "coordinate locations."
                                        )
                                    )

                                    st.success(
                                        "Geographical analysis has been "
                                        "registered for the comprehensive "
                                        "report."
                                    )

                            else:
                                st.warning(
                                    "No valid geographical observations "
                                    "are available to display."
                                )
                                
            # =========================================================
            # SPATIAL CLUSTERING ANALYSIS
            # =========================================================

                with st.expander(
                    "Spatial Clustering Analysis",
                    expanded=False
                ):

                    st.subheader("Global Spatial Autocorrelation")

                if data is None or data.empty:

                    st.warning(
                        "Please upload a dataset before proceeding."
                    )

                else:

                    all_columns = data.columns.tolist()

                    numeric_columns = data.select_dtypes(
                        include=np.number
                    ).columns.tolist()

                    col1, col2 = st.columns(2)

                    with col1:
                        spatial_latitude = st.selectbox(
                            "Select latitude variable",
                            all_columns,
                            key="spatial_latitude"
                        )

                    with col2:
                        spatial_longitude = st.selectbox(
                            "Select longitude variable",
                            all_columns,
                            key="spatial_longitude"
                        )

                    if not numeric_columns:

                        st.warning(
                            "No numerical outcome variables "
                            "are available."
                        )

                    else:

                        spatial_outcome = st.selectbox(
                            "Select numerical outcome variable",
                            numeric_columns,
                            key="spatial_outcome"
                        )

                        spatial_k = st.number_input(
                            "Number of nearest neighbours (K)",
                            min_value=2,
                            max_value=20,
                            value=8,
                            step=1,
                            key="spatial_k"
                        )

                        spatial_permutations = st.selectbox(
                            "Number of random permutations",
                            [999, 1999, 4999],
                            index=0,
                            key="spatial_permutations"
                        )

                        run_global_moran = st.button(
                            "Run Global Moran's I",
                            key="run_global_moran"
                        )
                        if "lisa_sensitivity_results" not in st.session_state:
                            st.session_state["lisa_sensitivity_results"] = {}

                        if run_global_moran:

                            try:

                                # --------------------------------------
                                # 1. PREPARE SPATIAL DATA
                                # --------------------------------------

                                spatial_data = data[
                                    [
                                        spatial_latitude,
                                        spatial_longitude,
                                        spatial_outcome
                                    ]
                                ].copy()

                                spatial_data["_latitude"] = pd.to_numeric(
                                    spatial_data[spatial_latitude],
                                    errors="coerce"
                                )

                                spatial_data["_longitude"] = pd.to_numeric(
                                    spatial_data[spatial_longitude],
                                    errors="coerce"
                                )

                                spatial_data["_outcome"] = pd.to_numeric(
                                    spatial_data[spatial_outcome],
                                    errors="coerce"
                                )

                                spatial_data = spatial_data.dropna(
                                    subset=[
                                        "_latitude",
                                        "_longitude",
                                        "_outcome"
                                    ]
                                )

                                spatial_data = spatial_data[
                                    spatial_data["_latitude"].between(-90, 90)
                                    & spatial_data["_longitude"].between(
                                        -180, 180
                                    )
                                ]

                                # --------------------------------------
                                # 2. AGGREGATE BY UNIQUE COORDINATES
                                # --------------------------------------

                                spatial_summary = (
                                    spatial_data
                                    .groupby(
                                        [
                                            "_latitude",
                                            "_longitude"
                                        ],
                                        as_index=False
                                    )
                                    .agg(
                                        Spatial_Value=(
                                            "_outcome",
                                            "mean"
                                        ),
                                        Observations=(
                                            "_outcome",
                                            "size"
                                        )
                                    )
                                )

                                n_locations = len(spatial_summary)

                                if n_locations <= int(spatial_k):

                                    st.error(
                                        "The number of unique coordinate "
                                        "locations must be greater than "
                                        "the selected number of neighbours."
                                    )

                                elif spatial_summary[
                                    "Spatial_Value"
                                ].nunique() < 2:

                                    st.error(
                                        "The selected outcome has no "
                                        "variation across coordinate "
                                        "locations. Moran's I cannot "
                                        "be calculated."
                                    )

                                else:

                                    # ----------------------------------
                                    # 3. PROJECT GEOGRAPHIC COORDINATES
                                    # ----------------------------------

                                    transformer = Transformer.from_crs(
                                        "EPSG:4326",
                                        "EPSG:3857",
                                        always_xy=True
                                    )

                                    projected_x, projected_y = (
                                        transformer.transform(
                                            spatial_summary[
                                                "_longitude"
                                            ].to_numpy(),
                                            spatial_summary[
                                                "_latitude"
                                            ].to_numpy()
                                        )
                                    )

                                    coordinates = np.column_stack(
                                        [
                                            projected_x,
                                            projected_y
                                        ]
                                    )
                                    
                                    # --------------------------------
                                    # GEODESIC NEAREST NEIGHBOUR
                                    # DISTANCE DIAGNOSTIC
                                    # --------------------------------

                                    geod = Geod(ellps="WGS84")

                                    geo_lons = spatial_summary[
                                        "_longitude"
                                    ].to_numpy()

                                    geo_lats = spatial_summary[
                                        "_latitude"
                                    ].to_numpy()

                                    n_locations = len(geo_lons)

                                    geodesic_distances = {
                                        4: [],
                                        8: [],
                                        12: []
                                    }

                                    for i in range(n_locations):

                                        _, _, distances = geod.inv(
                                            np.full(n_locations, geo_lons[i]),
                                            np.full(n_locations, geo_lats[i]),
                                            geo_lons,
                                            geo_lats
                                        )

                                        distances[i] = np.inf

                                        sorted_distances = np.partition(
                                            distances,
                                            11
                                        )

                                        for k in [4, 8, 12]:

                                            geodesic_distances[k].append(
                                                sorted_distances[k - 1] / 1000
                                            )

                                    distance_summary = []

                                    for k in [4, 8, 12]:

                                        kth_distance = np.array(
                                            geodesic_distances[k]
                                        )

                                        distance_summary.append({
                                            "K": k,
                                            "Mean Distance (km)": np.mean(
                                                kth_distance
                                            ),
                                            "Median Distance (km)": np.median(
                                                kth_distance
                                            ),
                                            "25th Percentile (km)": np.percentile(
                                                kth_distance, 25
                                            ),
                                            "75th Percentile (km)": np.percentile(
                                                kth_distance, 75
                                            ),
                                            "Maximum Distance (km)": np.max(
                                                kth_distance
                                            )
                                        })

                                    distance_summary_df = pd.DataFrame(
                                        distance_summary
                                    )

                                    st.markdown(
                                        "### Geodesic Nearest Neighbour "
                                        "Distance Diagnostic"
                                    )

                                    st.write(
                                        "Distances to the 4th, 8th and "
                                        "12th nearest locations calculated "
                                        "using the WGS84 ellipsoid."
                                    )

                                    st.dataframe(
                                        distance_summary_df.round(3),
                                        use_container_width=True,
                                        hide_index=True
                                    )
                                    # ----------------------------------
                                    # 4. CONSTRUCT KNN SPATIAL WEIGHTS
                                    # ----------------------------------

                                    # Construct geodesic KNN weights
                                    from libpysal.weights import W

                                    n_locations = len(spatial_summary)

                                    geod = Geod(ellps="WGS84")

                                    geo_lons = spatial_summary[
                                        "_longitude"
                                    ].to_numpy()

                                    geo_lats = spatial_summary[
                                        "_latitude"
                                    ].to_numpy()

                                    geodesic_neighbors = {}

                                    for i in range(n_locations):

                                        _, _, distances = geod.inv(
                                            np.full(n_locations, geo_lons[i]),
                                            np.full(n_locations, geo_lats[i]),
                                            geo_lons,
                                            geo_lats
                                        )

                                        distances[i] = np.inf

                                        nearest_indices = np.argsort(
                                            distances
                                        )[:int(spatial_k)]

                                        geodesic_neighbors[i] = (
                                            nearest_indices.tolist()
                                        )

                                    spatial_weights = W(
                                        geodesic_neighbors
                                    )

                                    spatial_weights.transform = "R"
                                    # ----------------------------------
                                    # 5. CALCULATE GLOBAL MORAN'S I
                                    # ----------------------------------

                                    moran_result = Moran(
                                        spatial_summary[
                                            "Spatial_Value"
                                        ].to_numpy(),
                                        spatial_weights,
                                        permutations=int(
                                            spatial_permutations
                                        )
                                    )

                                    # ----------------------------------
                                    # 6. DISPLAY RESULTS
                                    # ----------------------------------

                                    st.markdown(
                                        "**Global Moran's I Results**"
                                    )

                                    moran_table = pd.DataFrame({
                                        "Statistic": [
                                            "Number of coordinate locations",
                                            "Moran's I",
                                            "Expected Moran's I",
                                            "Z-score",
                                            "Permutation p-value",
                                            "Spatial neighbours (K)",
                                            "Random permutations"
                                        ],
                                        "Value": [
                                            n_locations,
                                            f"{moran_result.I:.4f}",
                                            f"{moran_result.EI:.4f}",
                                            f"{moran_result.z_sim:.4f}",
                                            f"{moran_result.p_sim:.4f}",
                                            int(spatial_k),
                                            int(spatial_permutations)
                                        ]
                                    })

                                    st.dataframe(
                                        moran_table,
                                        use_container_width=True,
                                        hide_index=True
                                    )

                                    # ----------------------------------
                                    # 7. INTERPRETATION
                                    # ----------------------------------

                                    if moran_result.p_sim < 0.05:

                                        if moran_result.I > moran_result.EI:

                                            moran_interpretation = (
                                                "The analysis indicates "
                                                "statistically significant "
                                                "positive spatial "
                                                "autocorrelation. Similar "
                                                "flaring-volume values tend "
                                                "to occur near one another."
                                            )

                                        else:

                                            moran_interpretation = (
                                                "The analysis indicates "
                                                "statistically significant "
                                                "negative spatial "
                                                "autocorrelation. Nearby "
                                                "locations tend to have "
                                                "dissimilar flaring-volume "
                                                "values."
                                            )

                                    else:

                                        moran_interpretation = (
                                            "The analysis does not provide "
                                            "sufficient statistical evidence "
                                            "of global spatial "
                                            "autocorrelation at the 5% "
                                            "significance level."
                                        )

                                    st.markdown(
                                        "**Research Interpretation**"
                                    )

                                    st.write(moran_interpretation)

                                    st.caption(
                                        "Spatial weights were constructed "
                                        "using K-nearest neighbours. "
                                        "Flaring volume was averaged across "
                                        "observations sharing the same "
                                        "coordinate pair. The permutation "
                                        "p-value is a simulated "
                                        "significance measure."
                                    )
                                    
                                    # ----------------------------------
                                    # 8. CALCULATE LOCAL MORAN'S I (LISA)
                                    # ----------------------------------

                                    lisa_result = Moran_Local(
                                        spatial_summary[
                                            "Spatial_Value"
                                        ].to_numpy(),
                                        spatial_weights,
                                        permutations=int(
                                            spatial_permutations
                                        )
                                    )

                                    lisa_summary = spatial_summary.copy()
                                    lisa_summary["Location_ID"] = (
                                        lisa_summary["_latitude"].round(6).astype(str)
                                        + "_"
                                        + lisa_summary["_longitude"].round(6).astype(str)
                                    )

                                    lisa_summary["Local_Moran_I"] = (
                                        lisa_result.Is
                                    )

                                    lisa_summary["P_Value"] = (
                                        lisa_result.p_sim
                                    )
                                    # ----------------------------------
                                    # FDR CORRECTION: BENJAMINI-HOCHBERG
                                    # ----------------------------------

                                    p_values = lisa_summary[
                                        "P_Value"
                                    ].to_numpy()

                                    n_tests = len(p_values)

                                    sorted_indices = np.argsort(
                                        p_values
                                    )

                                    sorted_p_values = p_values[
                                        sorted_indices
                                    ]

                                    adjusted_sorted = (
                                        sorted_p_values
                                        * n_tests
                                        / np.arange(1, n_tests + 1)
                                    )

                                    adjusted_sorted = np.minimum.accumulate(
                                        adjusted_sorted[::-1]
                                    )[::-1]

                                    adjusted_sorted = np.clip(
                                        adjusted_sorted,
                                        0,
                                        1
                                    )

                                    fdr_adjusted = np.empty(
                                        n_tests,
                                        dtype=float
                                    )

                                    fdr_adjusted[
                                        sorted_indices
                                    ] = adjusted_sorted

                                    lisa_summary["FDR_P_Value"] = (
                                        fdr_adjusted
                                    )

                                    lisa_summary["Quadrant"] = (
                                        lisa_result.q
                                    )

                                    # ----------------------------------
                                    # 9. CLASSIFY LOCAL CLUSTERS
                                    # ----------------------------------

                                    lisa_labels = {
                                        1: "High-High",
                                        2: "Low-High",
                                        3: "Low-Low",
                                        4: "High-Low"
                                    }

                                    # Original unadjusted classification
                                    lisa_summary["Cluster_Unadjusted"] = (
                                        lisa_summary["Quadrant"]
                                        .map(lisa_labels)
                                    )

                                    lisa_summary[
                                        "Cluster_Unadjusted"
                                    ] = np.where(
                                        lisa_summary["P_Value"] < 0.05,
                                        lisa_summary["Cluster_Unadjusted"],
                                        "Not Significant"
                                    )

                                    # FDR-adjusted classification
                                    lisa_summary["Cluster"] = (
                                        lisa_summary["Quadrant"]
                                        .map(lisa_labels)
                                    )

                                    lisa_summary["Cluster"] = np.where(
                                        lisa_summary["FDR_P_Value"] < 0.05,
                                        lisa_summary["Cluster"],
                                        "Not Significant"
                                    )
                                    # Save FDR-adjusted LISA results for this K
                                    lisa_sensitivity_results = lisa_summary[
                                        [
                                            "Location_ID",
                                            "_latitude",
                                            "_longitude",
                                            "Cluster"
                                        ]
                                    ].copy()
                                        
                                    st.session_state["lisa_sensitivity_results"][
                                            int(spatial_k)
                                    ] = lisa_sensitivity_results

                                    # ----------------------------------
                                    # COMPARE ORIGINAL AND FDR RESULTS
                                    # ----------------------------------

                                    cluster_order = [
                                        "High-High",
                                        "Low-Low",
                                        "High-Low",
                                        "Low-High",
                                        "Not Significant"
                                    ]

                                    original_counts = (
                                        lisa_summary[
                                            "Cluster_Unadjusted"
                                        ]
                                        .value_counts()
                                        .reindex(
                                            cluster_order,
                                            fill_value=0
                                        )
                                    )

                                    cluster_counts = (
                                        lisa_summary["Cluster"]
                                        .value_counts()
                                        .reindex(
                                            cluster_order,
                                            fill_value=0
                                        )
                                    )

                                    lisa_comparison_table = pd.DataFrame({
                                        "Cluster Category": cluster_order,
                                        "Unadjusted Locations": (
                                            original_counts.values
                                        ),
                                        "FDR-Adjusted Locations": (
                                            cluster_counts.values
                                        )
                                    })

                                    st.dataframe(
                                        lisa_comparison_table,
                                        use_container_width=True,
                                        hide_index=True
                                    )
                                    # ----------------------------------
                                    # 10. DISPLAY LISA SUMMARY
                                    # ----------------------------------

                                    st.markdown(
                                        "**Local Moran's I (LISA) Results**"
                                    )

                                    cluster_counts = (
                                        lisa_summary["Cluster"]
                                        .value_counts()
                                        .reindex(
                                            [
                                                "High-High",
                                                "Low-Low",
                                                "High-Low",
                                                "Low-High",
                                                "Not Significant"
                                            ],
                                            fill_value=0
                                        )
                                    )

                                    lisa_table = pd.DataFrame({
                                        "Cluster Category": (
                                            cluster_counts.index
                                        ),
                                        "Number of Locations": (
                                            cluster_counts.values
                                        )
                                    })

                                    st.dataframe(
                                        lisa_table,
                                        use_container_width=True,
                                        hide_index=True
                                    )

                                    # ----------------------------------
                                    # 11. DISPLAY LISA CLUSTER MAP
                                    # ----------------------------------

                                    st.markdown(
                                        "**Spatial Cluster Map**"
                                    )

                                    cluster_colours = {
                                        "High-High": "red",
                                        "Low-Low": "blue",
                                        "High-Low": "orange",
                                        "Low-High": "purple",
                                        "Not Significant": "lightgray"
                                    }

                                    lisa_map = folium.Map(
                                        location=[
                                            lisa_summary[
                                                "_latitude"
                                            ].mean(),
                                            lisa_summary[
                                                "_longitude"
                                            ].mean()
                                        ],
                                        zoom_start=6,
                                        tiles="OpenStreetMap"
                                    )

                                    for _, row in lisa_summary.iterrows():

                                        cluster = row["Cluster"]

                                        folium.CircleMarker(
                                            location=[
                                                row["_latitude"],
                                                row["_longitude"]
                                            ],
                                            radius=4,
                                            color=cluster_colours[
                                                cluster
                                            ],
                                            fill=True,
                                            fill_color=cluster_colours[
                                                cluster
                                            ],
                                            fill_opacity=0.8,
                                            popup=(
                                                f"Cluster: {cluster}<br>"
                                                f"Mean flaring volume: "
                                                f"{row['Spatial_Value']:.4f}"
                                                f"<br>Local Moran's I: "
                                                f"{row['Local_Moran_I']:.4f}"
                                                f"<br>Unadjusted p-value: "
                                                f"{row['P_Value']:.4f}"
                                                f"<br>FDR-adjusted p-value: "
                                                f"{row['FDR_P_Value']:.4f}"
                                            )
                                        ).add_to(lisa_map)

                                    st_folium(
                                        lisa_map,
                                        width=1000,
                                        height=600,
                                        returned_objects=[]
                                    )

                                    # ----------------------------------
                                    # 12. LISA INTERPRETATION
                                    # ----------------------------------

                                    hh_count = int(
                                        cluster_counts["High-High"]
                                    )

                                    ll_count = int(
                                        cluster_counts["Low-Low"]
                                    )

                                    hl_count = int(
                                        cluster_counts["High-Low"]
                                    )

                                    lh_count = int(
                                        cluster_counts["Low-High"]
                                    )

                                    st.markdown(
                                        "**Research Interpretation**"
                                    )

                                    st.write(
                                        f"The Local Moran's I analysis "
                                        f"identified {hh_count} statistically "
                                        f"significant High-High locations, "
                                        f"{ll_count} Low-Low locations, "
                                        f"{hl_count} High-Low locations, "
                                        f"and {lh_count} Low-High locations. "
                                        f"The remaining "
                                        f"{int(cluster_counts['Not Significant'])} "
                                        f"locations were not statistically "
                                        f"significant at the 5% level."
                                    )

                                    st.caption(
                                        "High-High locations represent "
                                        "potential gas-flaring hotspots, "
                                        "while Low-Low locations represent "
                                        "clusters of relatively low flaring. "
                                        "High-Low and Low-High locations "
                                        "represent spatial outliers. "
                                        "Classification is based on "
                                        "Benjamini-Hochberg False Discovery "
                                        "Rate-adjusted permutation "
                                        "p-values at the 5% significance "
                                        "level."
                                    )
                                    # ----------------------------------
                                    # SAVE LISA RESULTS FOR REPORT
                                    # ----------------------------------

                                    from io import BytesIO

                                    lisa_fig, lisa_ax = plt.subplots(
                                        figsize=(10, 7)
                                    )

                                    for cluster, colour in cluster_colours.items():

                                        cluster_data = lisa_summary[
                                            lisa_summary["Cluster"] == cluster
                                        ]

                                        lisa_ax.scatter(
                                            cluster_data["_longitude"],
                                            cluster_data["_latitude"],
                                            s=12,
                                            c=colour,
                                            label=cluster,
                                            alpha=0.8,
                                            edgecolors="none"
                                        )

                                    lisa_ax.set_xlabel("Longitude")
                                    lisa_ax.set_ylabel("Latitude")
                                    lisa_ax.set_title(
                                        f"LISA Spatial Clusters (K={spatial_k})"
                                    )
                                    lisa_ax.legend(
                                        title="Cluster Category",
                                        loc="best"
                                    )

                                    lisa_fig.tight_layout()

                                    lisa_buffer = BytesIO()

                                    lisa_fig.savefig(
                                        lisa_buffer,
                                        format="png",
                                        dpi=200,
                                        bbox_inches="tight"
                                    )

                                    plt.close(lisa_fig)

                                    st.session_state["lisa_report_payload"] = {
                                        "spatial_k": int(spatial_k),
                                        "permutations": int(spatial_permutations),
                                        "sample_size": int(n_locations),
                                        "moran_table": moran_table.copy(),
                                        "lisa_comparison_table": (
                                            lisa_comparison_table.copy()
                                        ),
                                        "lisa_table": lisa_table.copy(),
                                        "figure_bytes": lisa_buffer.getvalue(),
                                        "metrics": {
                                            "Global Moran's I": float(moran_result.I),
                                            "Expected Moran's I": float(moran_result.EI),
                                            "Z-score": float(moran_result.z_sim),
                                            "Permutation p-value": float(moran_result.p_sim),
                                            "Spatial neighbours (K)": int(spatial_k),
                                            "Random permutations": int(spatial_permutations),
                                            "High-High locations": hh_count,
                                            "Low-Low locations": ll_count,
                                            "High-Low locations": hl_count,
                                            "Low-High locations": lh_count,
                                            "Not Significant locations": int(
                                                cluster_counts["Not Significant"]
                                            )
                                        },
                                        "interpretation": (
                                            moran_interpretation
                                            + " "
                                            + (
                                                f"LISA identified {hh_count} "
                                                f"High-High, {ll_count} Low-Low, "
                                                f"{hl_count} High-Low and "
                                                f"{lh_count} Low-High locations. "
                                                f"{int(cluster_counts['Not Significant'])} "
                                                "locations were not significant "
                                                "after FDR adjustment."
                                            )
                                        )
                                    }
                                    # ----------------------------------
                                    # REGISTER GLOBAL MORAN'S I AND LISA
                                    # ----------------------------------

                                    lisa_payload = st.session_state.get(
                                        "lisa_report_payload"
                                    )

                                    if lisa_payload is not None:

                                        register_completed_analysis(
                                            analysis_id=(
                                                f"spatial_clustering_"
                                                f"{spatial_k}"
                                            ),
                                            analysis_name=(
                                                "Global Moran's I and "
                                                "Local Spatial Autocorrelation "
                                                "(LISA)"
                                            ),
                                            category="Geographical Analysis",
                                            dataset_sig=upload_signature,
                                            state_hash=current_state_hash,
                                            source_label=analysis_source,
                                            variables=[
                                                latitude_variable,
                                                longitude_variable,
                                                map_outcome
                                            ],
                                            sample_size=(
                                                lisa_payload["sample_size"]
                                            ),
                                            methods=(
                                                "Global Moran's I using "
                                                "permutation inference, "
                                                "followed by Local Moran's I "
                                                "with Benjamini-Hochberg "
                                                "FDR adjustment."
                                            ),
                                            metrics=(
                                                lisa_payload["metrics"]
                                            ),
                                            tables=[
                                                {
                                                    "title": (
                                                        "Global Moran's I "
                                                        "Results"
                                                    ),
                                                    "df": (
                                                        lisa_payload[
                                                            "moran_table"
                                                        ]
                                                    )
                                                },
                                                {
                                                    "title": (
                                                        "LISA Cluster "
                                                        "Comparison"
                                                    ),
                                                    "df": (
                                                        lisa_payload[
                                                            "lisa_comparison_table"
                                                        ]
                                                    )
                                                },
                                                {
                                                    "title": (
                                                        "FDR-Adjusted LISA "
                                                        "Cluster Summary"
                                                    ),
                                                    "df": (
                                                        lisa_payload[
                                                            "lisa_table"
                                                        ]
                                                    )
                                                }
                                            ],
                                            figures=[
                                                {
                                                    "caption": (
                                                        "LISA Spatial "
                                                        "Cluster Map"
                                                    ),
                                                    "bytes": (
                                                        lisa_payload[
                                                            "figure_bytes"
                                                        ]
                                                    )
                                                }
                                            ],
                                            interpretation=(
                                                lisa_payload[
                                                    "interpretation"
                                                ]
                                            ),
                                            repro_code=(
                                                "# Global Moran's I and "
                                                "Local Moran's I\n"
                                                "# Spatial weights based "
                                                "on K nearest neighbours.\n"
                                                f"K = {spatial_k}\n"
                                                f"Permutations = "
                                                f"{spatial_permutations}\n"
                                                "# Local significance "
                                                "adjusted using the "
                                                "Benjamini-Hochberg FDR "
                                                "procedure."
                                            )
                                        )

                                        st.success(
                                            "Global Moran's I and LISA "
                                            "results have been registered "
                                            "for the comprehensive report."
                                        )

                            except Exception as e:

                                st.error(
                                    f"Global Moran's I could not be "
                                    f"calculated: {e}"
                                )
                        # --------------------------------------------
                        # LISA CLUSTER STABILITY ANALYSIS
                        # --------------------------------------------
                        
                        st.markdown("### LISA Cluster Stability Analysis")
                        
                        required_k_values = [4, 8, 12]
                        
                        available_results = st.session_state.get(
                            "lisa_sensitivity_results",
                            {}
                        )
                        
                        if all(k in available_results for k in required_k_values):
                        
                            k4 = available_results[4].copy()
                            k8 = available_results[8].copy()
                            k12 = available_results[12].copy()
                        
                            # Merge classifications using coordinate identifiers
                            stability_data = k4[
                                ["Location_ID", "Cluster"]
                            ].rename(columns={"Cluster": "K4_Cluster"})
                        
                            stability_data = stability_data.merge(
                                k8[["Location_ID", "Cluster"]].rename(
                                    columns={"Cluster": "K8_Cluster"}
                                ),
                                on="Location_ID",
                                how="inner"
                            )
                        
                            stability_data = stability_data.merge(
                                k12[["Location_ID", "Cluster"]].rename(
                                    columns={"Cluster": "K12_Cluster"}
                                ),
                                on="Location_ID",
                                how="inner"
                            )
                        
                            # Compare classifications
                            stability_data["Same_Classification"] = (
                                (stability_data["K4_Cluster"] == stability_data["K8_Cluster"])
                                &
                                (stability_data["K8_Cluster"] == stability_data["K12_Cluster"])
                            )
                        
                            stable_count = int(
                                stability_data["Same_Classification"].sum()
                            )
                        
                            total_compared = len(stability_data)
                        
                            st.metric(
                                "Locations compared across all three K values",
                                total_compared
                            )
                        
                            st.metric(
                                "Locations with identical classifications",
                                stable_count
                            )
                        
                            st.metric(
                                "Classification stability",
                                f"{stable_count / total_compared * 100:.2f}%"
                                if total_compared > 0 else "N/A"
                            )
                        
                            # Display classification transition table
                            st.markdown("**Classification Comparison**")
                        
                            st.dataframe(
                                pd.crosstab(
                                    stability_data["K4_Cluster"],
                                    stability_data["K8_Cluster"]
                                ),
                                use_container_width=True
                            )
                        
                            st.markdown("**K = 8 versus K = 12**")
                        
                            st.dataframe(
                                pd.crosstab(
                                    stability_data["K8_Cluster"],
                                    stability_data["K12_Cluster"]
                                ),
                                use_container_width=True
                            )
                            # --------------------------------------------
                            # REGISTER LISA STABILITY FOR REPORT
                            # --------------------------------------------

                            if total_compared > 0:

                                stability_percentage = (
                                    stable_count / total_compared
                                ) * 100

                                k4_k8_table = pd.crosstab(
                                    stability_data["K4_Cluster"],
                                    stability_data["K8_Cluster"]
                                ).reset_index()

                                k8_k12_table = pd.crosstab(
                                    stability_data["K8_Cluster"],
                                    stability_data["K12_Cluster"]
                                ).reset_index()

                                stability_summary_table = pd.DataFrame({
                                    "Stability Measure": [
                                        "Locations Compared",
                                        "Identical Classifications",
                                        "Classification Stability (%)"
                                    ],
                                    "Result": [
                                        total_compared,
                                        stable_count,
                                        round(stability_percentage, 2)
                                    ]
                                })

                                register_completed_analysis(
                                    analysis_id=(
                                        "lisa_cluster_stability_k4_k8_k12"
                                    ),
                                    analysis_name=(
                                        "LISA Cluster Stability and "
                                        "Sensitivity Analysis"
                                    ),
                                    category="Geographical Analysis",
                                    dataset_sig=upload_signature,
                                    state_hash=current_state_hash,
                                    source_label=analysis_source,
                                    variables=[
                                        "Location_ID",
                                        "Cluster"
                                    ],
                                    sample_size=total_compared,
                                    methods=(
                                        "Sensitivity analysis comparing "
                                        "Local Moran's I cluster "
                                        "classifications across K = 4, "
                                        "K = 8 and K = 12 nearest "
                                        "neighbours."
                                    ),
                                    metrics={
                                        "Locations Compared": (
                                            total_compared
                                        ),
                                        "Identical Classifications": (
                                            stable_count
                                        ),
                                        "Classification Stability (%)": (
                                            round(stability_percentage, 2)
                                        ),
                                        "Neighbourhood Specifications": (
                                            "K = 4, K = 8, K = 12"
                                        )
                                    },
                                    tables=[
                                        {
                                            "title": (
                                                "LISA Stability Summary"
                                            ),
                                            "df": stability_summary_table
                                        },
                                        {
                                            "title": (
                                                "Classification Comparison: "
                                                "K = 4 versus K = 8"
                                            ),
                                            "df": k4_k8_table
                                        },
                                        {
                                            "title": (
                                                "Classification Comparison: "
                                                "K = 8 versus K = 12"
                                            ),
                                            "df": k8_k12_table
                                        }
                                    ],
                                    interpretation=(
                                        f"Of the {total_compared} locations "
                                        f"compared across K = 4, K = 8 and "
                                        f"K = 12, {stable_count} retained "
                                        f"identical cluster classifications, "
                                        f"representing {stability_percentage:.2f}% "
                                        f"classification stability. "
                                        f"This indicates the extent to which "
                                        f"the identified spatial cluster "
                                        f"patterns are consistent across "
                                        f"different neighbourhood "
                                        f"specifications."
                                    ),
                                    repro_code=(
                                        "Compare LISA cluster classifications "
                                        "for K = 4, K = 8 and K = 12.\n"
                                        "Merge classifications by Location_ID.\n"
                                        "Identify locations with identical "
                                        "classifications across all three "
                                        "neighbourhood specifications.\n"
                                        "Calculate the percentage of stable "
                                        "classifications."
                                    )
                                )

                                st.success(
                                    "LISA stability analysis has been "
                                    "registered for the comprehensive report."
                                )
                        
                        else:
                        
                            missing_k = [
                                k for k in required_k_values
                                if k not in available_results
                            ]
                        
                            st.info(
                                f"Please run the LISA analysis for K = "
                                f"{', '.join(map(str, missing_k))} "
                                f"to complete the stability analysis."
                            )
                                
                                




            # =========================================================
            # REGRESSION ANALYSIS
            # =========================================================
            with st.expander("Regression Analysis", expanded=False):
                regression_type = st.selectbox(
                    "Select regression model",
                    [
                        "Simple Linear Regression",
                        "Multiple Linear Regression",
                        "Mixed-Effects Regression",
                        "Logistic Regression"
                    ]
                )

                numeric_columns = data.select_dtypes(include=np.number).columns.tolist()

                regression_predictor_columns = []

                for col in data.columns:
                    if col not in numeric_columns:
                        if data[col].nunique(dropna=True) > 1:
                            regression_predictor_columns.append(col)

                all_regression_predictors = (
                    numeric_columns + regression_predictor_columns
                )
                
                if regression_type in ["Simple Linear Regression", "Multiple Linear Regression"]:
                    st.subheader("1. Procedure & Purpose")
                    st.write(f"**{regression_type}**: Used to model the relationship between a continuous dependent variable (Y) and one or more independent predictor variables (X).")

                    if len(numeric_columns) < 2:
                        st.warning("At least two numeric variables are required.")
                    else:
                        dependent = st.selectbox(
                            "Select dependent variable (Y)",
                            numeric_columns,
                            key="linear_y"
                        )

                        if regression_type == "Simple Linear Regression":
                            available_predictors = [
                                col for col in numeric_columns if col != dependent
                            ]
                        else:
                            available_predictors = [
                                col for col in all_regression_predictors
                                if col != dependent
                            ]
                        if regression_type == "Simple Linear Regression":
                            predictors = [
                                st.selectbox(
                                    "Select independent variable (X)",
                                    available_predictors,
                                    key="simple_x"
                                )
                            ]
                        else:
                            predictors = st.multiselect(
                                "Select independent variables (X)",
                                available_predictors,
                                default=available_predictors[:2],
                                key="multiple_x"
                            )
                        outcome_transformation = st.selectbox(
                            "Select outcome transformation",
                            [
                                "No transformation",
                                "Log(1 + Y)",
                                "Natural Log (ln Y)",
                                "Square Root (√Y)"
                            ],
                            index=0,
                            key="linear_outcome_transformation"
                        )

                        if outcome_transformation != "No transformation":
                            st.info(
                                f"The dependent variable will be transformed "
                                f"using: {outcome_transformation}. "
                                "The original dataset will remain unchanged."
                            )

                        if predictors:

                            regression_data = data[[dependent] + predictors].dropna().copy()

                            Y = pd.to_numeric(
                                regression_data[dependent],
                                errors="coerce"
                            )

                            X = regression_data[predictors].copy()

                            # Convert categorical predictors into dummy variables
                            categorical_vars = [
                                col for col in predictors
                                if col in regression_predictor_columns
                            ]
                            X = pd.get_dummies(
                                X,
                                columns=categorical_vars,
                                drop_first=True,
                                dtype=float
                            )

                            # Ensure all predictors are numeric
                            X = X.apply(pd.to_numeric, errors="coerce")

                            # Remove observations with invalid numeric values
                            valid_rows = Y.notna() & X.notna().all(axis=1)
                            X = X.loc[valid_rows]
                            Y = Y.loc[valid_rows]

                            # Apply selected outcome transformation
                            if outcome_transformation == "Log(1 + Y)":
                                if (Y < 0).any():
                                    raise ValueError(
                                        "Log(1 + Y) requires non-negative "
                                        "dependent-variable values."
                                    )
                                Y = np.log1p(Y)

                            elif outcome_transformation == "Natural Log (ln Y)":
                                if (Y <= 0).any():
                                    raise ValueError(
                                        "Natural logarithm requires "
                                        "strictly positive values."
                                    )
                                Y = np.log(Y)

                            elif outcome_transformation == "Square Root (√Y)":
                                if (Y < 0).any():
                                    raise ValueError(
                                        "Square root transformation requires "
                                        "non-negative values."
                                    )
                                Y = np.sqrt(Y)

                            X = sm.add_constant(X)
                            
                            try:
                                model_conv = sm.OLS(Y, X).fit()
                                model_robust = sm.OLS(Y, X).fit(cov_type='HC3')
                                conf_bounds = model_conv.conf_int()

                                st.subheader("2. Regression Coefficients (Conventional vs HC3 Robust SE)")
                                results_table = pd.DataFrame({
                                    "Coefficient": model_conv.params,
                                    "Conventional SE": model_conv.bse,
                                    "HC3 Robust SE": model_robust.bse,
                                    "t-stat (Conv)": model_conv.tvalues,
                                    "95% CI Lower": conf_bounds[0],
                                    "95% CI Upper": conf_bounds[1],
                                    "p-value (Conv)": model_conv.pvalues.apply(format_p_value),
                                    "p-value (Robust)": model_robust.pvalues.apply(format_p_value)
                                })
                                st.dataframe(results_table)

                                reg_tables = [{"title": f"{regression_type} Coefficients ({dependent})", "df": results_table}]
                                reg_diags = {}

                                if len(predictors) > 1:
                                    st.subheader("Collinearity Diagnostics (VIF & Tolerance)")

                                    # Use the dummy-encoded predictors from the regression model
                                    X_vif = X.drop(columns=["const"], errors="ignore")

                                    X_vif_const = sm.add_constant(X_vif)

                                    vif_data = pd.DataFrame({
                                        "Variable": X_vif.columns,
                                        "VIF": [
                                            variance_inflation_factor(
                                                X_vif_const.values, i + 1
                                            )
                                            for i in range(len(X_vif.columns))
                                        ]
                                    })

                                    vif_data["Tolerance"] = 1 / vif_data["VIF"]

                                    st.dataframe(vif_data.round(4))

                                    reg_tables.append({
                                        "title": "Variance Inflation Factor (VIF) & Tolerance",
                                        "df": vif_data.round(4)
                                    })

                                    high_vif = vif_data[vif_data["VIF"] > 5]

                                    if not high_vif.empty:
                                        st.warning(
                                            "⚠️ Warning: High multicollinearity detected (VIF > 5) for: "
                                            + ", ".join(high_vif["Variable"].tolist())
                                        )
                                        reg_diags["Multicollinearity"] = (
                                            "High VIF (> 5) detected for: "
                                            + ", ".join(high_vif["Variable"].tolist())
                                        )
                                    else:
                                        reg_diags["Multicollinearity"] = (
                                            "All predictors have VIF <= 5."
                                        )

                                st.subheader("3. Model Summary & Fit Statistics")
                                col1, col2, col3 = st.columns(3)
                                col1.metric("R-squared", f"{model_conv.rsquared:.4f}")
                                col2.metric("Adjusted R-squared", f"{model_conv.rsquared_adj:.4f}")
                                col3.metric("F-statistic", f"{model_conv.fvalue:.4f}")
                                st.write(f"- Observations ($n$): {int(model_conv.nobs)}")
                                st.write(f"- Model p-value: {format_p_value(model_conv.f_pvalue)}")

                                st.subheader("4. Heteroscedasticity & Residual Diagnostics")
                                try:
                                    bp_test = het_breuschpagan(model_conv.resid, model_conv.model.exog)
                                    white_test = het_white(model_conv.resid, model_conv.model.exog)

                                    bp_df = pd.DataFrame({
                                        "Test": ["Breusch–Pagan Test", "White Test"],
                                        "Statistic": [bp_test[0], white_test[0]],
                                        "Degrees of Freedom": [bp_test[3] if len(bp_test)>3 else X.shape[1]-1, white_test[3] if len(white_test)>3 else None],
                                        "p-value": [format_p_value(bp_test[1]), format_p_value(white_test[1])]
                                    })
                                    st.dataframe(bp_df)
                                    reg_tables.append({"title": "Heteroscedasticity Diagnostic Tests", "df": bp_df})
                                    reg_diags["Breusch–Pagan Test"] = f"LM = {bp_test[0]:.4f}, {format_p_value(bp_test[1])}"
                                    reg_diags["White Test"] = f"LM = {white_test[0]:.4f}, {format_p_value(white_test[1])}"
                                    if bp_test[1] < 0.05 or white_test[1] < 0.05:
                                        st.warning("⚠️ Warning: Tests indicate potential heteroscedasticity (p < 0.05). Consider inspecting robust standard errors.")
                                except Exception as het_err:
                                    st.info(f"Heteroscedasticity tests notice: {het_err}")

                                col_p1, col_p2 = st.columns(2)
                                with col_p1:
                                    fig_res, ax_res = plt.subplots()
                                    ax_res.scatter(model_conv.fittedvalues, model_conv.resid, alpha=0.7)
                                    ax_res.axhline(y=0, color='r', linestyle="--")
                                    ax_res.set_xlabel("Fitted Values")
                                    ax_res.set_ylabel("Residuals")
                                    ax_res.set_title("Residuals vs Fitted")
                                    png_reg_res = fig_to_png_bytes(fig_res)
                                    st.pyplot(fig_res)
                                    plt.close(fig_res)

                                with col_p2:
                                    fig_qq, ax_qq = plt.subplots()
                                    smg.qqplot(model_conv.resid, line='45', ax=ax_qq, fit=True)
                                    ax_qq.set_title("Normal Q–Q Plot")
                                    png_reg_qq = fig_to_png_bytes(fig_qq)
                                    st.pyplot(fig_qq)
                                    plt.close(fig_qq)

                                st.subheader("5. Interpretation")
                                pred_summaries = []

                                for pred in model_conv.params.index:
                                    if pred == "const":
                                        continue

                                    b = model_conv.params[pred]
                                    pv = model_conv.pvalues[pred]

                                    dir_str = "positively" if b > 0 else "negatively"
                                    sig_str = "statistically significant" if pv < 0.05 else "not statistically significant"

                                    pred_summaries.append(
                                        f"'{pred}' is {dir_str} associated with '{dependent}' "
                                        f"(β = {b:.4f}, {format_p_value(pv)}; {sig_str})"
                                    )

                                outcome_description = (
                                    f"the transformed outcome of '{dependent}' "
                                    f"using {outcome_transformation}"
                                    if outcome_transformation != "No transformation"
                                    else f"'{dependent}'"
                                )

                                interp_ols = (
                                    f"The {regression_type.lower()} model (n = {int(model_conv.nobs)}) "
                                    f"explains {model_conv.rsquared * 100:.2f}% of the variance in "
                                    f"{outcome_description} "
                                    f"(Adjusted R² = {model_conv.rsquared_adj:.4f}, "
                                    f"F = {model_conv.fvalue:.4f}, "
                                    f"{format_p_value(model_conv.f_pvalue)}). Specifically, "
                                    + "; ".join(pred_summaries) + "."
                                )

                                st.write(
                                    f"The model explains "
                                    f"{model_conv.rsquared * 100:.2f}% of the variance in "
                                    f"{outcome_description}."
                                )
                                register_completed_analysis(
                                    analysis_id=f"ols_{dependent}_on_{'_'.join(predictors)}",
                                    analysis_name=f"{regression_type}: {dependent} ~ {' + '.join(predictors)}",
                                    category="Regression Analysis",
                                    dataset_sig=upload_signature,
                                    state_hash=current_state_hash,
                                    source_label=analysis_source,
                                    variables=[dependent] + predictors,
                                    sample_size=int(model_conv.nobs),
                                    methods=(
                                        "Ordinary Least Squares (OLS) with Conventional "
                                        "and HC3 Robust Standard Errors; "
                                        f"Outcome transformation: {outcome_transformation}"
                                    ),
                                    metrics={
                                        "Sample Size (n)": int(model_conv.nobs),
                                        "Outcome Transformation": outcome_transformation,
                                        "R-squared": f"{model_conv.rsquared:.4f}",
                                        "Adjusted R-squared": f"{model_conv.rsquared_adj:.4f}",
                                        "F-statistic": f"{model_conv.fvalue:.4f}",
                                        "Omnibus Model P-value": format_p_value(model_conv.f_pvalue),
                                        "AIC": f"{model_conv.aic:.2f}",
                                        "BIC": f"{model_conv.bic:.2f}"
                                    },
                                    tables=reg_tables,
                                    figures=[
                                        {"caption": f"Residuals vs Fitted Values ({dependent})", "bytes": png_reg_res},
                                        {"caption": f"Normal Q-Q Plot of OLS Residuals ({dependent})", "bytes": png_reg_qq}
                                    ],
                                    diagnostics=reg_diags,
                                    interpretation=interp_ols,
                                    repro_code=(
    f"Y = pd.to_numeric(data['{dependent}'], errors='coerce')\n"
    f"# Outcome transformation: {outcome_transformation}\n"
    + (
        "Y = np.log1p(Y)\n"
        if outcome_transformation == "Log(1 + Y)"
        else
        "Y = np.log(Y)\n"
        if outcome_transformation == "Natural Log (ln Y)"
        else
        "Y = np.sqrt(Y)\n"
        if outcome_transformation == "Square Root (√Y)"
        else ""
    )
    + f"X = pd.get_dummies(data[{predictors}], drop_first=True, dtype=float)\n"
    + "X = sm.add_constant(X)\n"
    + "model = sm.OLS(Y, X).fit(cov_type='HC3')"
))
                            except Exception as e:
                                st.error(f"Regression could not be completed: {e}")

                        else:
                            st.warning("Select at least one independent variable.")

                elif regression_type == "Logistic Regression":

                    st.subheader("1. Procedure & Purpose")
                    st.write("**Binary Logistic Regression**: Used to model the probability of a binary categorical outcome (coded 0 or 1) based on one or more predictor variables.")

                    dependent = st.selectbox(
                        "Select binary dependent variable",
                        data.columns.tolist(),
                        key="logistic_y"
                    )

                    available_predictors = [
                        col for col in data.columns if col != dependent
                    ]

                    predictors = st.multiselect(
                        "Select independent variables",
                        available_predictors,
                        key="logistic_x"
                    )

                    if predictors:

                        logistic_data = data[[dependent] + predictors].dropna().copy()
                        outcome_categories = logistic_data[dependent].unique()

                        if len(outcome_categories) == 2:

                            mapped_codes, unique_classes = pd.factorize(logistic_data[dependent])
                            logistic_data[dependent] = mapped_codes
                            Y = logistic_data[dependent]

                            st.write(f"ℹ️ **Event Coding**: Model estimates the probability that **{dependent} = 1** ('{unique_classes[1]}'), relative to 0 ('{unique_classes[0]}').")

                            X = pd.get_dummies(logistic_data[predictors], drop_first=True, dtype=float)
                            X = X.astype(float)
                            X = sm.add_constant(X)

                            try:
                                model = sm.Logit(Y, X).fit(disp=False)

                                st.subheader("2. Coefficients, Odds Ratios & Confidence Intervals")
                                odds_ratios = np.exp(model.params)
                                conf_int = np.exp(model.conf_int())
                                conf_int.columns = ["OR 95% CI Lower", "OR 95% CI Upper"]

                                results_table = pd.DataFrame({
                                    "Coefficient": model.params,
                                    "Standard Error": model.bse,
                                    "p-value": model.pvalues.apply(format_p_value),
                                    "Odds Ratio": odds_ratios
                                })
                                results_table = pd.concat([results_table, conf_int], axis=1)
                                st.dataframe(results_table)

                                st.subheader("3. Model Fit & Performance")
                                col1, col2, col3 = st.columns(3)
                                col1.metric("Observations", int(model.nobs))
                                col2.metric("Pseudo R² (McFadden)", f"{model.prsquared:.4f}")
                                col3.metric("Likelihood Ratio p-value", format_p_value(model.llr_pvalue))

                                threshold = st.slider("Classification Threshold", min_value=0.05, max_value=0.95, value=0.50, step=0.05)
                                y_pred_prob = model.predict(X)
                                y_pred = (y_pred_prob >= threshold).astype(int)

                                cm = confusion_matrix(Y, y_pred)
                                acc = accuracy_score(Y, y_pred)
                                precision, recall, f1, _ = precision_recall_fscore_support(Y, y_pred, average='binary', zero_division=0)
                                tn, fp, fn, tp = cm.ravel() if cm.shape == (2, 2) else (0, 0, 0, 0)
                                specificity = tn / (tn + fp) if (tn + fp) > 0 else 0.0

                                st.write(f"**Accuracy**: {acc:.4f} | **Sensitivity**: {recall:.4f} | **Specificity**: {specificity:.4f} | **Precision**: {precision:.4f} | **F1-score**: {f1:.4f}")

                                st.write("**Confusion Matrix**:")
                                cm_df = pd.DataFrame(cm, index=[f"Actual 0 ({unique_classes[0]})", f"Actual 1 ({unique_classes[1]})"], columns=["Predicted 0", "Predicted 1"])
                                st.dataframe(cm_df)

                                fig_roc, ax_roc = plt.subplots(figsize=(6, 4))
                                fpr, tpr, _ = roc_curve(Y, y_pred_prob)
                                roc_auc = auc(fpr, tpr)
                                ax_roc.plot(fpr, tpr, color='darkorange', lw=2, label=f'ROC curve (AUC = {roc_auc:.3f})')
                                ax_roc.plot([0, 1], [0, 1], color='navy', lw=2, linestyle='--')
                                ax_roc.set_xlabel('False Positive Rate')
                                ax_roc.set_ylabel('True Positive Rate')
                                ax_roc.set_title('ROC Curve')
                                ax_roc.legend(loc="lower right")
                                png_logit_roc = fig_to_png_bytes(fig_roc)
                                st.pyplot(fig_roc)
                                plt.close(fig_roc)

                                st.subheader("4. Interpretation")
                                st.write("Odds ratios above 1 indicate increased odds of the modeled event occurring, while ratios below 1 indicate decreased odds.")

                                interp_logit = (
                                    f"Binary logistic regression modeled the probability of '{dependent} = {unique_classes[1]}' "
                                    f"(reference: '{unique_classes[0]}', n = {int(model.nobs)}). The model achieved McFadden's "
                                    f"Pseudo R² = {model.prsquared:.4f} (Likelihood Ratio {format_p_value(model.llr_pvalue)}), "
                                    f"ROC-AUC = {roc_auc:.4f}, and classification accuracy = {acc:.4f} at threshold {threshold:.2f}."
                                )

                                register_completed_analysis(
                                    analysis_id=f"logit_{dependent}_on_{'_'.join(predictors)}",
                                    analysis_name=f"Binary Logistic Regression: {dependent} ~ {' + '.join(predictors)}",
                                    category="Regression Analysis",
                                    dataset_sig=upload_signature,
                                    state_hash=current_state_hash,
                                    source_label=analysis_source,
                                    variables=[dependent] + predictors,
                                    sample_size=int(model.nobs),
                                    methods="Maximum Likelihood Binary Logistic Regression",
                                    metrics={
                                        "Sample Size (n)": int(model.nobs),
                                        "Event Coding": f"1 = '{unique_classes[1]}', 0 = '{unique_classes[0]}'",
                                        "McFadden's Pseudo R²": f"{model.prsquared:.4f}",
                                        "Likelihood Ratio P-value": format_p_value(model.llr_pvalue),
                                        "ROC-AUC": f"{roc_auc:.4f}",
                                        f"Accuracy (Threshold {threshold:.2f})": f"{acc:.4f}",
                                        "Sensitivity / Specificity": f"{recall:.4f} / {specificity:.4f}"
                                    },
                                    tables=[
                                        {"title": f"Logistic Regression Coefficients & Odds Ratios ({dependent})", "df": results_table},
                                        {"title": f"Confusion Matrix (Threshold = {threshold:.2f})", "df": cm_df}
                                    ],
                                    figures=[{"caption": f"Receiver Operating Characteristic (ROC) Curve (AUC = {roc_auc:.3f})", "bytes": png_logit_roc}],
                                    interpretation=interp_logit,
                                    repro_code=f"model = sm.Logit(Y, X).fit()  # Outcome: {dependent}, Predictors: {predictors}"
                                )

                            except Exception as e:
                                st.error(f"Logistic regression could not be completed: {e}")

                        else:
                            st.warning("Select a binary dependent variable with exactly two distinct categories.")
                        # =========================================================
            # MIXED-EFFECTS REGRESSION
            # =========================================================

            enable_mixed = st.checkbox(
                "I want to perform Mixed-Effects Regression",
                value=False,
                key="enable_mixed_effects"
            )

            if enable_mixed:
                with st.expander("Mixed-Effects Regression", expanded=True):

                    st.subheader("1. Procedure & Purpose")

                    st.write(
                        "**Mixed-Effects Regression**: Used when observations "
                        "are grouped or clustered, allowing the model to account "
                        "for variation between groups while estimating the "
                        "relationships between predictors and the outcome."
                    )

                    st.info(
                        "Examples of grouping variables include hospitals, "
                        "schools, geographical locations, companies, fields, "
                        "and individual subjects."
                    )

                    if data is None or data.empty:
                        st.warning("Please upload a dataset before proceeding.")

                    else:
                        st.subheader("2. Select Model Variables")
                        all_columns = data.columns.tolist()

                        numeric_columns = data.select_dtypes(
                            include=np.number
                        ).columns.tolist()

                        dependent = st.selectbox(
                            "Select Dependent Variable (Outcome)",
                            options=numeric_columns,
                            key="mixed_dependent"
                        )

                        grouping_options = [
                            col for col in all_columns
                            if col != dependent
                            and data[col].nunique(dropna=True) > 1
                        ]

                        group_variable = st.selectbox(
                            "Select Grouping Variable",
                            options=grouping_options,
                            key="mixed_group"
                        )

                        predictor_options = [
                            col for col in all_columns
                            if col not in [dependent, group_variable]
                            and data[col].nunique(dropna=True) > 1
                        ]

                        predictors = st.multiselect(
                            "Select Fixed-Effect Predictors",
                            options=predictor_options,
                            key="mixed_predictors"
                        )
                        mixed_transformation = st.selectbox(
                            "Select Outcome Transformation",
                            [
                                "No transformation",
                                "Log(1 + Y)",
                                "Natural Log (ln Y)",
                                "Square Root (√Y)"
                            ],
                            index=0,
                            key="mixed_outcome_transformation"
                        )
                        st.subheader("3. Data Validation")

                        if not predictors:
                            st.warning(
                                "Please select at least one fixed-effect predictor."
                            )

                        elif not group_variable:
                            st.warning(
                                "Please select a grouping variable."
                            )

                        else:
                            mixed_data = data[
                                [dependent, group_variable] + predictors
                            ].copy()
                            mixed_data[dependent] = pd.to_numeric(
                                mixed_data[dependent],
                                errors="coerce"
                            )

                            mixed_data = mixed_data.dropna().copy()
                            # Centre Year to improve numerical stability
                            if "Year" in mixed_data.columns:
                                mixed_data["Year_c"] = (
                                    pd.to_numeric(
                                        mixed_data["Year"],
                                        errors="coerce"
                                    ) - 2018
                                )

                            # Preserve the original outcome
                            mixed_data["__mixed_outcome__"] = (
                                mixed_data[dependent].copy()
                            )

                            # Apply selected outcome transformation
                            if mixed_transformation == "Log(1 + Y)":
                                if (mixed_data["__mixed_outcome__"] < 0).any():
                                    st.error(
                                        "Log(1 + Y) requires non-negative "
                                        "outcome values."
                                    )
                                    st.stop()

                                mixed_data["__mixed_outcome__"] = np.log1p(
                                    mixed_data["__mixed_outcome__"]
                                )

                            elif mixed_transformation == "Natural Log (ln Y)":
                                if (mixed_data["__mixed_outcome__"] <= 0).any():
                                    st.error(
                                        "Natural logarithm requires "
                                        "strictly positive outcome values."
                                    )
                                    st.stop()

                                mixed_data["__mixed_outcome__"] = np.log(
                                    mixed_data["__mixed_outcome__"]
                                )

                            elif mixed_transformation == "Square Root (√Y)":
                                if (mixed_data["__mixed_outcome__"] < 0).any():
                                    st.error(
                                        "Square root requires non-negative "
                                        "outcome values."
                                    )
                                    st.stop()

                                mixed_data["__mixed_outcome__"] = np.sqrt(
                                    mixed_data["__mixed_outcome__"]
                                )
                            number_of_groups = mixed_data[
                                group_variable
                            ].nunique()

                            group_sizes = mixed_data.groupby(
                                group_variable
                            ).size()

                            st.write(
                                f"**Observations available:** {len(mixed_data):,}"
                            )

                            st.write(
                                f"**Number of groups:** {number_of_groups:,}"
                            )

                            st.write(
                                f"**Smallest group size:** {group_sizes.min()}"
                            )

                            st.write(
                                f"**Largest group size:** {group_sizes.max()}"
                            )

                            if number_of_groups < 5:
                                st.warning(
                                    "The grouping variable has fewer than "
                                    "5 groups. Random-effect estimates may "
                                    "be unreliable."
                                )

                            if group_sizes.min() < 2:
                                st.warning(
                                    "Some groups contain only one observation. "
                                    "Interpret the random-effect estimates "
                                    "with caution."
                                )

                            if number_of_groups < 2:
                                st.error(
                                    "Mixed-effects regression requires at "
                                    "least two groups."
                                )

                            elif len(mixed_data) <= len(predictors) + 2:
                                st.error(
                                    "There are insufficient observations "
                                    "for the selected model."
                                )

                            else:
                                st.subheader("4. Fit Mixed-Effects Model")

                                if st.button(
                                    "Run Mixed-Effects Regression",
                                    key="run_mixed_model"
                                ):
                                    try:
                                        mixed_model = smf.mixedlm(
                                            formula=(
                                                "Q('__mixed_outcome__') ~ "
                                                + " + ".join(
                                                    [
                                                        (
                                                            "Q('Year_c')"
                                                            if p == "Year"
                                                            else (
                                                                f"C(Q('{p}'))"
                                                                if not pd.api.types.is_numeric_dtype(
                                                                    mixed_data[p]
                                                                )
                                                                else f"Q('{p}')"
                                                            )
                                                        )
                                                        for p in predictors
                                                    ]
                                                )
                                            ),
                                            data=mixed_data,
                                            groups=mixed_data[group_variable],
                                            re_formula="1"
                                        )

                                        mixed_result = None
                                        selected_mixed_method = None
                                        candidate_methods = [
                                            "bfgs", "powell", "nm", "cg", "lbfgs"
                                        ]

                                        for opt_method in candidate_methods:
                                            try:
                                                candidate_fit = mixed_model.fit(
                                                    reml=False,
                                                    method=opt_method,
                                                    maxiter=500
                                                )

                                                cov_val = float(
                                                    candidate_fit.cov_re.iloc[0, 0]
                                                )

                                                se_ok = (
                                                    candidate_fit.bse_fe is not None
                                                    and np.isfinite(
                                                        candidate_fit.bse_fe
                                                    ).all()
                                                )

                                                llf_ok = np.isfinite(
                                                    float(candidate_fit.llf)
                                                )

                                                if (
                                                    bool(candidate_fit.converged)
                                                    and llf_ok
                                                    and cov_val > 1e-6
                                                    and se_ok
                                                ):
                                                    mixed_result = candidate_fit
                                                    selected_mixed_method = opt_method
                                                    break

                                            except Exception:
                                                continue

                                        if mixed_result is None:
                                            raise RuntimeError(
                                                "No candidate optimiser produced "
                                                "a converged model with finite "
                                                "likelihood, valid standard errors "
                                                "and positive random-effect variance."
                                            )
                                        st.success(
                                            "Mixed-effects model fitted successfully."
                                        )
                                        st.subheader("5. Model Summary")

                                        st.write(
                                            f"**Number of observations:** "
                                            f"{int(mixed_result.nobs):,}"
                                        )

                                        st.write(
                                            f"**Number of groups:** "
                                            f"{number_of_groups:,}"
                                        )

                                        st.write(
                                            f"**Convergence:** "
                                            f"{mixed_result.converged}"
                                        )

                                        st.write(
                                            f"**AIC:** {mixed_result.aic:.4f}"
                                        )

                                        st.write(
                                            f"**BIC:** {mixed_result.bic:.4f}"
                                        )

                                        st.write(
                                            f"**Log-Likelihood:** "
                                            f"{mixed_result.llf:.4f}"
                                        )

                                        st.subheader("6. Fixed-Effects Estimates")

                                        fixed_effects_table = pd.DataFrame({
                                            "Coefficient": mixed_result.fe_params,
                                            "Standard Error": mixed_result.bse_fe,
                                            "P-value": mixed_result.pvalues[
                                                mixed_result.fe_params.index
                                            ]
                                        })

                                        fixed_effects_table["95% CI Lower"] = (
                                            mixed_result.conf_int().loc[
                                                fixed_effects_table.index, 0
                                            ]
                                        )

                                        fixed_effects_table["95% CI Upper"] = (
                                            mixed_result.conf_int().loc[
                                                fixed_effects_table.index, 1
                                            ]
                                        )

                                        st.dataframe(
                                            fixed_effects_table.round(4),
                                            use_container_width=True
                                        )

                                        st.subheader("7. Random-Effects Variance")

                                        random_variance = float(
                                            mixed_result.cov_re.iloc[0, 0]
                                        )

                                        residual_variance = float(
                                            mixed_result.scale
                                        )

                                        icc = (
                                            random_variance /
                                            (random_variance + residual_variance)
                                        )

                                        variance_table = pd.DataFrame({
                                            "Component": [
                                                "Between-group variance",
                                                "Residual variance",
                                                "Intraclass Correlation Coefficient (ICC)"
                                            ],
                                            "Estimate": [
                                                random_variance,
                                                residual_variance,
                                                icc
                                            ]
                                        })

                                        st.dataframe(
                                            variance_table.round(4),
                                            use_container_width=True
                                        )
                                        
                                        # ==========================================
                                        # 7. MIXED-EFFECTS MODEL DIAGNOSTICS
                                        # ==========================================

                                        st.subheader("7. Model Diagnostics")

                                        # Extract residuals and fitted values
                                        mixed_residuals = mixed_result.resid
                                        mixed_fitted = mixed_result.fittedvalues

                                        # ------------------------------------------
                                        # 7.1 Residuals versus Fitted Values
                                        # ------------------------------------------
                                        st.markdown("**7.1 Residuals versus Fitted Values**")

                                        fig, ax = plt.subplots(figsize=(8, 5))

                                        ax.scatter(
                                            mixed_fitted,
                                            mixed_residuals,
                                            alpha=0.5
                                        )

                                        ax.axhline(
                                            y=0,
                                            linestyle="--",
                                            linewidth=1
                                        )

                                        ax.set_xlabel("Fitted Values")
                                        ax.set_ylabel("Residuals")
                                        ax.set_title(
                                            "Residuals versus Fitted Values"
                                        )

                                        st.pyplot(fig)
                                        plt.close(fig)

                                        # ------------------------------------------
                                        # 7.2 Normal Q-Q Plot of Residuals
                                        # ------------------------------------------
                                        st.markdown("**7.2 Normal Q-Q Plot of Residuals**")

                                        fig, ax = plt.subplots(figsize=(8, 5))

                                        stats.probplot(
                                            mixed_residuals,
                                            dist="norm",
                                            plot=ax
                                        )

                                        ax.set_title(
                                            "Normal Q-Q Plot of Mixed-Model Residuals"
                                        )

                                        st.pyplot(fig)
                                        plt.close(fig)

                                        # ------------------------------------------
                                        # 7.3 Histogram of Residuals
                                        # ------------------------------------------
                                        st.markdown("**7.3 Distribution of Residuals**")

                                        fig, ax = plt.subplots(figsize=(8, 5))

                                        sns.histplot(
                                            mixed_residuals,
                                            kde=True,
                                            ax=ax
                                        )

                                        ax.set_xlabel("Residuals")
                                        ax.set_ylabel("Frequency")
                                        ax.set_title(
                                            "Distribution of Mixed-Model Residuals"
                                        )

                                        st.pyplot(fig)
                                        plt.close(fig)

                                        # ------------------------------------------
                                        # 7.4 Random Intercepts Q-Q Plot
                                        # ------------------------------------------
                                        st.markdown("**7.4 Random Intercepts Q-Q Plot**")

                                        random_intercepts = [
                                            float(np.asarray(effect).ravel()[0])
                                            for effect in mixed_result.random_effects.values()
                                        ]

                                        fig, ax = plt.subplots(figsize=(8, 5))

                                        stats.probplot(
                                            random_intercepts,
                                            dist="norm",
                                            plot=ax
                                        )

                                        ax.set_title(
                                            "Normal Q-Q Plot of Field Random Intercepts"
                                        )

                                        ax.set_xlabel("Theoretical Quantiles")
                                        ax.set_ylabel("Sample Quantiles")

                                        st.pyplot(fig)
                                        plt.close(fig)
                                        
                                        # ==========================================
                                        # 7.5 RESIDUAL VARIANCE ASSESSMENT
                                        # ==========================================

                                        st.markdown(
                                            "**7.5 Residual Variance Across "
                                            "Fitted-Value Groups**"
                                        )

                                        # Create a diagnostic dataframe
                                        residual_diagnostic = pd.DataFrame({
                                            "Fitted": np.asarray(mixed_fitted),
                                            "Residual": np.asarray(mixed_residuals)
                                        })

                                        # Divide fitted values into five groups
                                        residual_diagnostic["Fitted Group"] = pd.qcut(
                                            residual_diagnostic["Fitted"],
                                            q=5,
                                            duplicates="drop"
                                        )

                                        # Calculate residual variability per group
                                        residual_spread = (
                                            residual_diagnostic
                                            .groupby(
                                                "Fitted Group",
                                                observed=True
                                            )
                                            .agg(
                                                Observations=("Residual", "size"),
                                                Mean_Fitted=("Fitted", "mean"),
                                                Residual_SD=("Residual", "std"),
                                                Mean_Absolute_Residual=(
                                                    "Residual",
                                                    lambda x: np.mean(np.abs(x))
                                                )
                                            )
                                            .reset_index()
                                        )

                                        st.write(
                                            "Residual variability across groups "
                                            "of fitted values:"
                                        )

                                        st.dataframe(
                                            residual_spread.round(4),
                                            use_container_width=True
                                        )

                                        # Compare largest and smallest residual SD
                                        valid_sd = residual_spread[
                                            "Residual_SD"
                                        ].dropna()

                                        if len(valid_sd) >= 2:
                                            smallest_sd = valid_sd.min()
                                            largest_sd = valid_sd.max()

                                            if smallest_sd > 0:
                                                spread_ratio = (
                                                    largest_sd / smallest_sd
                                                )

                                                st.write(
                                                    "**Largest-to-smallest "
                                                    f"residual SD ratio:** "
                                                    f"{spread_ratio:.3f}"
                                                )

                                                if spread_ratio < 1.5:
                                                    st.success(
                                                        "Residual variability "
                                                        "appears relatively stable "
                                                        "across fitted-value groups."
                                                    )
                                                else:
                                                    st.warning(
                                                        "Residual variability "
                                                        "differs across fitted-value "
                                                        "groups. This may indicate "
                                                        "heteroscedasticity and "
                                                        "requires further assessment."
                                                    )
                                            else:
                                                st.info(
                                                    "The residual SD comparison "
                                                    "could not be calculated "
                                                    "because the smallest SD is zero."
                                                )
                                        else:
                                            st.info(
                                                "Insufficient variation to compare "
                                                "residual variability across groups."
                                            )



                                    except Exception as e:
                                        st.error(
                                            f"Mixed-effects model failed: {e}"
                                        )
            
                        # =========================================================
            # SURVIVAL ANALYSIS
            # =========================================================

            enable_survival = st.checkbox(
                "I want to perform Survival Analysis",
                value=False,
                key="enable_survival_analysis"
            )

            if enable_survival:
                with st.expander("Survival Analysis", expanded=True):
                    st.subheader("1. Procedure & Purpose")
                    st.write(
                        "**Survival Analysis**: Used to analyze time-to-event data, "
                        "accounting for censored observations where the event of interest "
                        "has not occurred by the end of follow-up."
                    )

                    all_columns = [
                        col for col in data.columns
                        if pd.notna(col) and str(col).strip() != ""
                    ]

                    if len(all_columns) < 2:
                        st.warning(
                            "Survival Analysis requires at least two valid columns: "
                            "one for survival time and another for event status."
                        )

                    else:
                        duration_var = st.selectbox(
                            "Select survival time variable",
                            all_columns,
                            key="survival_duration"
                        )

                        event_options = [
                            col for col in all_columns
                            if col != duration_var
                        ]

                        event_var = st.selectbox(
                            "Select event status variable (1 = event, 0 = censored)",
                            event_options,
                            key="survival_event"
                        )
                survival_data = data[[duration_var, event_var]].copy()
                survival_data[duration_var] = pd.to_numeric(survival_data[duration_var], errors="coerce")
                survival_data[event_var] = pd.to_numeric(survival_data[event_var], errors="coerce")
                survival_data = survival_data.dropna()
                survival_data = survival_data[
                    (survival_data[duration_var] >= 0) &
                    (survival_data[event_var].isin([0, 1]))
                ].copy()

                if len(survival_data) == 0:
                    st.warning("No valid survival observations found.")
                else:
                    survival_data[event_var] = survival_data[event_var].astype(int)
                    n_surv = len(survival_data)
                    n_events = int(survival_data[event_var].sum())
                    n_cens = int((survival_data[event_var] == 0).sum())

                    st.subheader("2. Summary Statistics")
                    st.write(f"- Valid Observations ($n$): {n_surv}")
                    st.write(f"- Events Observed: {n_events}")
                    st.write(f"- Censored Observations (0 = censored): {n_cens}")

                    survival_method = st.selectbox(
                        "Select survival analysis method",
                        [
                            "Kaplan-Meier Survival Estimation",
                            "Log-Rank Test",
                            "Cox Proportional Hazards Regression"
                        ],
                        key="survival_method"
                    )

                    if survival_method == "Kaplan-Meier Survival Estimation":
                        st.subheader("3. Kaplan-Meier Estimation")
                        group_options = ["None"] + [col for col in all_columns if col not in [duration_var, event_var]]
                        group_var = st.selectbox("Optional grouping variable", group_options, key="km_group")

                        kmf = KaplanMeierFitter()
                        fig, ax = plt.subplots()
                        km_metrics = {
                            "Valid Observations (n)": n_surv,
                            "Observed Events": n_events,
                            "Censored Observations": n_cens
                        }

                        if group_var == "None":
                            kmf.fit(durations=survival_data[duration_var], event_observed=survival_data[event_var], label="Overall Survival")
                            kmf.plot_survival_function(ax=ax, ci_show=True)
                            st.write(f"- Median survival time: {kmf.median_survival_time_}")
                            km_metrics["Overall Median Survival Time"] = str(kmf.median_survival_time_)
                            km_vars = [duration_var, event_var]
                        else:
                            km_data = data[[duration_var, event_var, group_var]].copy()
                            km_data[duration_var] = pd.to_numeric(km_data[duration_var], errors="coerce")
                            km_data[event_var] = pd.to_numeric(km_data[event_var], errors="coerce")
                            km_data = km_data.dropna()
                            for grp in km_data[group_var].unique():
                                subset = km_data[km_data[group_var] == grp]
                                if len(subset) > 0:
                                    kmf.fit(durations=subset[duration_var], event_observed=subset[event_var], label=str(grp))
                                    kmf.plot_survival_function(ax=ax, ci_show=True)
                                    st.write(f"- Median survival time for {grp}: {kmf.median_survival_time_}")
                                    km_metrics[f"Median Survival ({grp})"] = str(kmf.median_survival_time_)
                            km_vars = [duration_var, event_var, group_var]

                        ax.set_title("Kaplan-Meier Survival Curve")
                        ax.set_xlabel("Survival Time")
                        ax.set_ylabel("Probability of Survival")
                        png_km = fig_to_png_bytes(fig)
                        st.pyplot(fig)
                        plt.close(fig)

                        register_completed_analysis(
                            analysis_id=f"km_{duration_var}_{event_var}_{group_var}",
                            analysis_name=f"Kaplan-Meier Survival Estimation ({duration_var})" + (f" by {group_var}" if group_var != "None" else ""),
                            category="Survival Analysis",
                            dataset_sig=upload_signature,
                            state_hash=current_state_hash,
                            source_label=analysis_source,
                            variables=km_vars,
                            sample_size=n_surv,
                            methods="Non-Parametric Kaplan-Meier Product-Limit Estimator",
                            metrics=km_metrics,
                            figures=[{"caption": f"Kaplan-Meier Survival Curve ({duration_var})", "bytes": png_km}],
                            interpretation=(
                                f"Kaplan-Meier survival curves were estimated for '{duration_var}' (event: '{event_var}', "
                                f"n = {n_surv}, {n_events} events, {n_cens} censored)."
                            ),
                            repro_code=f"kmf = KaplanMeierFitter()\nkmf.fit(durations=df['{duration_var}'], event_observed=df['{event_var}'])"
                        )

                    elif survival_method == "Log-Rank Test":
                        st.subheader("3. Log-Rank Test Results")
                        group_var = st.selectbox("Select grouping variable", [col for col in all_columns if col not in [duration_var, event_var]], key="logrank_group")
                        lr_data = data[[duration_var, event_var, group_var]].copy()
                        lr_data[duration_var] = pd.to_numeric(lr_data[duration_var], errors="coerce")
                        lr_data[event_var] = pd.to_numeric(lr_data[event_var], errors="coerce")
                        lr_data = lr_data.dropna()

                        groups = lr_data[group_var].unique()
                        if len(groups) == 2:
                            g1 = lr_data[lr_data[group_var] == groups[0]]
                            g2 = lr_data[lr_data[group_var] == groups[1]]
                            result = logrank_test(g1[duration_var], g2[duration_var], event_observed_A=g1[event_var], event_observed_B=g2[event_var])
                            st.write(f"- Test Statistic: {result.test_statistic:.4f}")
                            st.write(f"- P-value: {format_p_value(result.p_value)}")
                            st.info(conclusion(result.p_value))

                            register_completed_analysis(
                                analysis_id=f"logrank_{duration_var}_{event_var}_by_{group_var}",
                                analysis_name=f"Log-Rank Test: {duration_var} by {group_var}",
                                category="Survival Analysis",
                                dataset_sig=upload_signature,
                                state_hash=current_state_hash,
                                source_label=analysis_source,
                                variables=[duration_var, event_var, group_var],
                                sample_size=len(lr_data),
                                methods="Two-Sample Log-Rank Survival Comparison Test",
                                metrics={
                                    "Sample Size (n)": len(lr_data),
                                    "Groups Compared": f"{groups[0]} vs {groups[1]}",
                                    "Test Statistic (χ²)": f"{result.test_statistic:.4f}",
                                    "P-value": format_p_value(result.p_value)
                                },
                                interpretation=(
                                    f"The log-rank test comparing survival distributions between '{groups[0]}' and '{groups[1]}' "
                                    f"(n = {len(lr_data)}) produced χ² = {result.test_statistic:.4f}, {format_p_value(result.p_value)}. "
                                    f"{survival_p_interpretation(result.p_value)}"
                                ),
                                repro_code=f"logrank_test(g1['{duration_var}'], g2['{duration_var}'], g1['{event_var}'], g2['{event_var}'])"
                            )
                        elif len(groups) > 2:
                            result = multivariate_logrank_test(lr_data[duration_var], lr_data[group_var], lr_data[event_var])
                            st.write(f"- Test Statistic: {result.test_statistic:.4f}")
                            st.write(f"- P-value: {format_p_value(result.p_value)}")
                            st.info(conclusion(result.p_value))

                            register_completed_analysis(
                                analysis_id=f"logrank_multi_{duration_var}_{event_var}_by_{group_var}",
                                analysis_name=f"Multivariate Log-Rank Test: {duration_var} by {group_var}",
                                category="Survival Analysis",
                                dataset_sig=upload_signature,
                                state_hash=current_state_hash,
                                source_label=analysis_source,
                                variables=[duration_var, event_var, group_var],
                                sample_size=len(lr_data),
                                methods="Multivariate Log-Rank Survival Comparison Test",
                                metrics={
                                    "Sample Size (n)": len(lr_data),
                                    "Number of Groups": len(groups),
                                    "Test Statistic (χ²)": f"{result.test_statistic:.4f}",
                                    "P-value": format_p_value(result.p_value)
                                },
                                interpretation=(
                                    f"The multivariate log-rank test across {len(groups)} groups of '{group_var}' "
                                    f"(n = {len(lr_data)}) yielded χ² = {result.test_statistic:.4f}, {format_p_value(result.p_value)}. "
                                    f"{survival_p_interpretation(result.p_value)}"
                                ),
                                repro_code=f"multivariate_logrank_test(df['{duration_var}'], df['{group_var}'], df['{event_var}'])"
                            )
                        else:
                            st.warning("At least two observed groups are required.")

                    elif survival_method == "Cox Proportional Hazards Regression":
                        st.subheader("3. Cox Proportional Hazards Model")
                        predictor_options = [col for col in all_columns if col not in [duration_var, event_var]]
                        predictors = st.multiselect("Select predictor variables", predictor_options, key="cox_predictors")

                        if predictors:
                            cox_data = data[[duration_var, event_var] + predictors].copy()
                            cox_data[duration_var] = pd.to_numeric(cox_data[duration_var], errors="coerce")
                            cox_data[event_var] = pd.to_numeric(cox_data[event_var], errors="coerce")
                            cox_data = cox_data.dropna()
                            cox_data[event_var] = cox_data[event_var].astype(int)

                            categorical_predictors = [col for col in predictors if not pd.api.types.is_numeric_dtype(cox_data[col])]
                            cox_data = pd.get_dummies(cox_data, columns=categorical_predictors, drop_first=True, dtype=float)
                            cox_data = cox_data.rename(columns={duration_var: "duration", event_var: "event"})
                            model_predictors = [col for col in cox_data.columns if col not in ["duration", "event"]]

                            if model_predictors:
                                cph = CoxPHFitter()
                                model_data = cox_data[["duration", "event"] + model_predictors]
                                cph.fit(model_data, duration_col="duration", event_col="event")

                                cox_summary = cph.summary.copy()
                                cox_summary["Hazard Ratio"] = np.exp(cox_summary["coef"])
                                cox_summary["HR 95% CI Lower"] = np.exp(cox_summary["coef lower 95%"])
                                cox_summary["HR 95% CI Upper"] = np.exp(cox_summary["coef upper 95%"])

                                cox_display = cox_summary[["coef", "se(coef)", "z", "p", "Hazard Ratio", "HR 95% CI Lower", "HR 95% CI Upper"]].round(4)
                                st.dataframe(cox_display, use_container_width=True)
                                st.metric("Concordance Index", f"{cph.concordance_index_:.4f}")

                                cox_tables = [{"title": f"Cox Proportional Hazards Parameter Estimates ({duration_var})", "df": cox_display}]
                                cox_diags = {}

                                st.subheader("4. Proportional Hazards Assumption Test")
                                try:
                                    ph_test = proportional_hazard_test(cph, model_data, time_transform="rank")
                                    ph_df = ph_test.summary.round(4)
                                    st.dataframe(ph_df)
                                    cox_tables.append({"title": "Schoenfeld Proportional Hazards Assumption Test", "df": ph_df})
                                    min_ph_p = float(ph_df["p"].min())
                                    cox_diags["Proportional Hazards Assumption"] = (
                                        f"Minimum Schoenfeld residual test p = {min_ph_p:.4f} "
                                        f"({'Potential PH violation (p < 0.05)' if min_ph_p < 0.05 else 'PH assumption supported (all p >= 0.05)'})"
                                    )
                                except Exception as ph_err:
                                    st.warning(f"PH test could not be completed: {ph_err}")

                                hr_notes = []
                                for cov_name, r_row in cox_display.iterrows():
                                    hr_notes.append(
                                        f"'{cov_name}': HR = {r_row['Hazard Ratio']:.4f} "
                                        f"(95% CI [{r_row['HR 95% CI Lower']:.4f}, {r_row['HR 95% CI Upper']:.4f}], p = {r_row['p']:.4f})"
                                    )
                                interp_cox = (
                                    f"Cox proportional hazards regression (n = {len(model_data)}, events = {int(model_data['event'].sum())}) "
                                    f"achieved a Concordance Index of {cph.concordance_index_:.4f}. Covariate hazard ratios: "
                                    + "; ".join(hr_notes) + "."
                                )

                                register_completed_analysis(
                                    analysis_id=f"cox_{duration_var}_{event_var}_{'_'.join(predictors)}",
                                    analysis_name=f"Cox Proportional Hazards Model: {duration_var} ~ {' + '.join(predictors)}",
                                    category="Survival Analysis",
                                    dataset_sig=upload_signature,
                                    state_hash=current_state_hash,
                                    source_label=analysis_source,
                                    variables=[duration_var, event_var] + predictors,
                                    sample_size=len(model_data),
                                    methods="Semi-Parametric Cox Proportional Hazards Regression",
                                    metrics={
                                        "Sample Size (n)": len(model_data),
                                        "Observed Events": int(model_data["event"].sum()),
                                        "Concordance Index (C-index)": f"{cph.concordance_index_:.4f}",
                                        "Log-Likelihood": f"{cph.log_likelihood_:.2f}"
                                    },
                                    tables=cox_tables,
                                    diagnostics=cox_diags,
                                    interpretation=interp_cox,
                                    repro_code=f"cph = CoxPHFitter()\ncph.fit(model_data, duration_col='duration', event_col='event')"
                                )

            # =========================================================
            # UPGRADED TIME-SERIES ANALYSIS & FORECASTING MODULE
            # =========================================================
            with st.expander("Time-Series Analysis & Forecasting", expanded=False):
                st.subheader("1. Time-Series Configuration & Indexing")
                st.write(
                    "Configure temporal indexing, observation frequency, and target metrics "
                    "for decomposition, stationarity diagnostics, modeling, and forecasting."
                )

                ts_cols = data.select_dtypes(include=[np.number]).columns.tolist()
                date_cols = [col for col in data.columns if any(k in col.lower() for k in ["date", "time", "year", "month", "day", "period"])]
                all_cols = data.columns.tolist()

                if not ts_cols:
                    st.warning("No numeric variables available for time-series analysis.")
                else:
                    col_cfg1, col_cfg2, col_cfg3 = st.columns(3)
                    with col_cfg1:
                        time_var = st.selectbox("Select Time / Date Variable", date_cols if date_cols else all_cols, key="ts_time_variable_v2")
                    with col_cfg2:
                        target_var = st.selectbox("Select Target Metric", ts_cols, key="ts_target_variable_v2")
                    with col_cfg3:
                        freq_choice = st.selectbox("Select Frequency", ["Auto-detect", "Daily (D)", "Monthly (M)", "Quarterly (Q)", "Annual (Y)"], key="ts_frequency_v2")

                    ts_df = data[[time_var, target_var]].dropna().copy()
                    try:
                        ts_df[time_var] = pd.to_datetime(ts_df[time_var], errors="coerce")
                        ts_df = ts_df.dropna(subset=[time_var])
                        ts_df = ts_df.sort_values(by=time_var)
                        ts_df.set_index(time_var, inplace=True)

                        if freq_choice != "Auto-detect":
                            freq_map = {"Daily (D)": "D", "Monthly (M)": "ME", "Quarterly (Q)": "QE", "Annual (Y)": "YE"}
                            ts_df = ts_df.resample(freq_map[freq_choice]).mean().interpolate(method="linear")
                    except Exception as e:
                        st.error(f"Error formatting time index: {e}")

                    if len(ts_df) < 10:
                        st.warning("Insufficient observations after time-series indexing (minimum 10 required).")
                    else:
                        st.success(f"Time-series indexed successfully. Total observations: {len(ts_df)}")

                        # =====================================================
                        # 2. VISUALISATION & DECOMPOSITION (Classical & STL)
                        # =====================================================
                        st.subheader("2. Time-Series Visualisation & Decomposition")

                        fig_ts, ax_ts = plt.subplots(figsize=(10, 4))
                        ax_ts.plot(ts_df.index, ts_df[target_var], marker='o', linestyle='-', color='teal', linewidth=1.5)
                        ax_ts.set_title(f"Time Series Plot: {target_var} over {time_var}")
                        ax_ts.set_xlabel("Time")
                        ax_ts.set_ylabel(target_var)
                        png_ts_series = fig_to_png_bytes(fig_ts)
                        st.pyplot(fig_ts)
                        plt.close(fig_ts)

                        decomp_type = st.selectbox("Decomposition Method", ["Classical Decomposition", "STL (Seasonal-Trend using LOESS)"], key="ts_decomposition_method")
                        period_val = st.number_input("Seasonal Period (e.g., 12 for monthly, 4 for quarterly)", min_value=2, value=12, step=1, key="ts_seasonal_period")

                        if st.button("Run Decomposition", key="run_ts_decomposition"):
                            try:
                                from statsmodels.tsa.seasonal import seasonal_decompose, STL
                                series_clean = ts_df[target_var].dropna()
                                if decomp_type == "Classical Decomposition":
                                    decomposition = seasonal_decompose(series_clean, model='additive', period=period_val)
                                    fig_dec = decomposition.plot()
                                    fig_dec.set_size_inches(10, 8)
                                    png_dec = fig_to_png_bytes(fig_dec)
                                    st.pyplot(fig_dec)
                                    plt.close(fig_dec)
                                else:
                                    stl = STL(series_clean, period=period_val)
                                    res = stl.fit()
                                    fig_stl = res.plot()
                                    fig_stl.set_size_inches(10, 8)
                                    png_dec = fig_to_png_bytes(fig_stl)
                                    st.pyplot(fig_stl)
                                    plt.close(fig_stl)

                                register_completed_analysis(
                                    analysis_id=f"ts_decomp_{target_var}_{decomp_type.split()[0]}_{period_val}",
                                    analysis_name=f"Time-Series Decomposition ({decomp_type}): {target_var}",
                                    category="Time-Series Analysis",
                                    dataset_sig=upload_signature,
                                    state_hash=current_state_hash,
                                    source_label=analysis_source,
                                    variables=[time_var, target_var],
                                    sample_size=len(series_clean),
                                    methods=f"{decomp_type} (period = {period_val})",
                                    metrics={
                                        "Observations": len(series_clean),
                                        "Decomposition Method": decomp_type,
                                        "Seasonal Period": period_val
                                    },
                                    figures=[{"caption": f"{decomp_type} of {target_var} (Period = {period_val})", "bytes": png_dec}],
                                    interpretation=(
                                        f"Temporal series '{target_var}' (n = {len(series_clean)}) was decomposed into trend, "
                                        f"seasonal (period = {period_val}), and irregular remainder components using {decomp_type}."
                                    ),
                                    repro_code=f"seasonal_decompose(series, period={period_val})" if "Classical" in decomp_type else f"STL(series, period={period_val}).fit()"
                                )
                                st.success("Decomposition completed successfully and registered for report generation.")
                            except Exception as dec_error:
                                st.error(f"Decomposition error: {dec_error}")

                        # =====================================================
                        # 3. STATIONARITY TESTS & STANDALONE DIFFERENCING
                        # =====================================================
                        st.subheader("3. Stationarity Tests & Standalone Differencing")

                        if st.button("Run Stationarity Diagnostics", key="run_stationarity_tests"):
                            from statsmodels.tsa.stattools import adfuller, kpss
                            series_clean = ts_df[target_var].dropna()

                            adf_res = adfuller(series_clean, autolag='AIC')
                            st.markdown("**Augmented Dickey-Fuller Test (H0: Non-stationary)**")
                            st.write(f"- ADF Statistic: `{adf_res[0]:.4f}` | p-value: `{adf_res[1]:.4f}`")
                            adf_conc = 'Stationary (Reject H0)' if adf_res[1] < 0.05 else 'Non-Stationary (Fail to reject H0)'
                            st.info(f"Result: {adf_conc}")

                            stat_rows = [{
                                "Test": "Augmented Dickey-Fuller (ADF)",
                                "Null Hypothesis": "Unit root / Non-stationary",
                                "Statistic": round(float(adf_res[0]), 4),
                                "P-value": round(float(adf_res[1]), 4),
                                "Conclusion": adf_conc
                            }]
                            kpss_summary_str = "Not evaluated"

                            try:
                                kpss_res = kpss(series_clean, regression='c', nlags="auto")
                                st.markdown("**KPSS Test (H0: Stationary)**")
                                st.write(f"- KPSS Statistic: `{kpss_res[0]:.4f}` | p-value: `{kpss_res[1]:.4f}`")
                                kpss_conc = 'Stationary (Fail to reject H0)' if kpss_res[1] >= 0.05 else 'Non-Stationary (Reject H0)'
                                st.info(f"Result: {kpss_conc}")
                                stat_rows.append({
                                    "Test": "KPSS Test",
                                    "Null Hypothesis": "Level Stationary",
                                    "Statistic": round(float(kpss_res[0]), 4),
                                    "P-value": round(float(kpss_res[1]), 4),
                                    "Conclusion": kpss_conc
                                })
                                kpss_summary_str = f"KPSS = {kpss_res[0]:.4f} (p = {kpss_res[1]:.4f}: {kpss_conc})"
                            except Exception:
                                st.info("KPSS test skipped due to series constraints.")

                            stat_df = pd.DataFrame(stat_rows)
                            register_completed_analysis(
                                analysis_id=f"ts_stationarity_{target_var}",
                                analysis_name=f"Stationarity Diagnostics (ADF & KPSS): {target_var}",
                                category="Time-Series Analysis",
                                dataset_sig=upload_signature,
                                state_hash=current_state_hash,
                                source_label=analysis_source,
                                variables=[time_var, target_var],
                                sample_size=len(series_clean),
                                methods="Augmented Dickey-Fuller (ADF) and KPSS Unit-Root/Stationarity Tests",
                                metrics={
                                    "ADF Statistic": f"{adf_res[0]:.4f}",
                                    "ADF P-value": f"{adf_res[1]:.4f}",
                                    "ADF Assessment": adf_conc,
                                    "KPSS Assessment": kpss_summary_str
                                },
                                tables=[{"title": f"Stationarity Test Results for {target_var}", "df": stat_df}],
                                interpretation=(
                                    f"Stationarity diagnostics on '{target_var}' (n = {len(series_clean)}): "
                                    f"ADF statistic = {adf_res[0]:.4f} (p = {adf_res[1]:.4f}, {adf_conc}); {kpss_summary_str}."
                                ),
                                repro_code=f"adfuller(series, autolag='AIC')\nkpss(series, regression='c', nlags='auto')"
                            )

                        diff_order = st.slider("Apply Standalone Differencing Order (d)", min_value=0, max_value=2, value=0, key="ts_diff_order")
                        
# =====================================================
# Prepare a one-dimensional time series
# =====================================================
                        # Prepare a one-dimensional time series
                        selected_data = ts_df[target_var]

                        if isinstance(selected_data, pd.DataFrame):
                            if selected_data.shape[1] > 1:
                                st.error(
                                    f"Multiple columns named '{target_var}' were found. "
                                    "Please resolve duplicate column names."
                                )
                                st.stop()
                            selected_data = selected_data.iloc[:, 0]

                        selected_data = pd.to_numeric(
                            selected_data, errors="coerce"
                        )

                        working_series = (
                            selected_data.diff(diff_order).dropna()
                            if diff_order > 0
                            else selected_data.dropna()
                        )

                        # =====================================================
                        # 4. ACF & PACF PLOTS
                        # =====================================================
                        st.subheader("4. Autocorrelation (ACF) & Partial Autocorrelation (PACF)")

                        if len(working_series) < 5:
                            st.warning("Insufficient observations for ACF and PACF analysis.")
                        else:
                            col_acf1, col_acf2 = st.columns(2)

                            from statsmodels.graphics.tsaplots import plot_acf, plot_pacf

                            with col_acf1:
                                fig_acf, ax_acf = plt.subplots()
                                acf_lags = min(20, len(working_series) // 2 - 1)
                                plot_acf(working_series, ax=ax_acf, lags=acf_lags)
                                ax_acf.set_title("ACF Plot")
                                st.pyplot(fig_acf)
                                plt.close(fig_acf)

                            with col_acf2:
                                fig_pacf, ax_pacf = plt.subplots()
                                pacf_lags = min(20, len(working_series) // 2 - 2)
                                plot_pacf(
                                    working_series,
                                    ax=ax_pacf,
                                    lags=pacf_lags,
                                    method="ywm"
                                )
                                ax_pacf.set_title("PACF Plot")
                                st.pyplot(fig_pacf)
                                plt.close(fig_pacf)


                        # =====================================================
                        # 5. MODEL ESTIMATION & ACCURACY EVALUATION
                        # =====================================================
                        st.subheader("5. Model Estimation & Forecasting")

                        model_choice = st.selectbox(
                            "Select Forecasting Model",
                            ["ARIMA(p,d,q)", "SARIMA(p,d,q)(P,D,Q)s", "Exponential Smoothing (Holt-Winters)"],
                            key="ts_model_selection"
                        )

                        forecast_steps = st.number_input("Forecast Horizon (Steps ahead)", min_value=1, value=12, step=1, key="ts_forecast_horizon")

                        if model_choice == "ARIMA(p,d,q)":
                            col_p, col_d, col_q = st.columns(3)
                            p_val = col_p.number_input("p (AR)", 0, 5, 1, key="arima_p")
                            d_val = col_d.number_input("d (Diff)", 0, 2, diff_order, key="arima_d")
                            q_val = col_q.number_input("q (MA)", 0, 5, 1, key="arima_q")
                        elif model_choice == "SARIMA(p,d,q)(P,D,Q)s":
                            col_p, col_d, col_q = st.columns(3)
                            p_val = col_p.number_input("p", 0, 3, 1, key="sarima_p")
                            d_val = col_d.number_input("d", 0, 2, 1, key="sarima_d")
                            q_val = col_q.number_input("q", 0, 3, 1, key="sarima_q")
                            col_P, col_D, col_Q, col_S = st.columns(4)
                            P_val = col_P.number_input("P", 0, 2, 1, key="sarima_P")
                            D_val = col_D.number_input("D", 0, 1, 1, key="sarima_D")
                            Q_val = col_Q.number_input("Q", 0, 2, 1, key="sarima_Q")
                            S_val = col_S.number_input("Seasonal s", 1, 36, period_val, key="sarima_s")
                        else:
                            col_hw1, col_hw2, col_hw3 = st.columns(3)
                            hw_trend = col_hw1.selectbox("Holt-Winters Trend", ['add', 'mul', None], key="hw_trend")
                            hw_seasonal = col_hw2.selectbox("Holt-Winters Seasonal", ['add', 'mul', None], key="hw_seasonal")
                            hw_damped = col_hw3.checkbox("Damped Trend", value=False, key="hw_damped")

                        if st.button("Fit Model & Generate Forecast", key="run_ts_forecast"):
                            try:
                                from statsmodels.tsa.arima.model import ARIMA
                                from statsmodels.tsa.statespace.sarimax import SARIMAX
                                from statsmodels.tsa.holtwinters import ExponentialSmoothing

                                series_to_fit = ts_df[target_var].dropna()
                                ic_metrics = {}
                                model_spec_label = model_choice

                                if model_choice == "ARIMA(p,d,q)":
                                    model_spec_label = f"ARIMA({p_val},{d_val},{q_val})"
                                    fitted_model = ARIMA(series_to_fit, order=(p_val, d_val, q_val)).fit()
                                    forecast_res = fitted_model.get_forecast(steps=forecast_steps)
                                    fc_mean = forecast_res.predicted_mean
                                    fc_ci = forecast_res.conf_int(alpha=0.05)
                                elif model_choice == "SARIMA(p,d,q)(P,D,Q)s":
                                    model_spec_label = f"SARIMA({p_val},{d_val},{q_val})({P_val},{D_val},{Q_val})[{S_val}]"
                                    fitted_model = SARIMAX(series_to_fit, order=(p_val, d_val, q_val), seasonal_order=(P_val, D_val, Q_val, S_val)).fit(disp=False)
                                    forecast_res = fitted_model.get_forecast(steps=forecast_steps)
                                    fc_mean = forecast_res.predicted_mean
                                    fc_ci = forecast_res.conf_int(alpha=0.05)
                                else:
                                    model_spec_label = f"Holt-Winters (trend={hw_trend}, seasonal={hw_seasonal}, damped={hw_damped})"
                                    fitted_model = ExponentialSmoothing(
                                        series_to_fit, trend=hw_trend, seasonal=hw_seasonal,
                                        seasonal_periods=period_val if hw_seasonal else None, damped_trend=hw_damped
                                    ).fit()
                                    fc_mean = fitted_model.forecast(steps=forecast_steps)
                                    std_err = np.std(fitted_model.resid) if hasattr(fitted_model, "resid") else 1.0
                                    fc_ci = pd.DataFrame({"lower": fc_mean - 1.96 * std_err, "upper": fc_mean + 1.96 * std_err})

                                if model_choice != "Exponential Smoothing (Holt-Winters)":
                                    st.text(str(fitted_model.summary()))
                                    col_ic1, col_ic2, col_ic3 = st.columns(3)
                                    col_ic1.metric("AIC", f"{fitted_model.aic:.2f}")
                                    col_ic2.metric("BIC", f"{fitted_model.bic:.2f}")
                                    col_ic3.metric("Log-Likelihood", f"{fitted_model.llf:.2f}")
                                    ic_metrics["AIC"] = f"{fitted_model.aic:.2f}"
                                    ic_metrics["BIC"] = f"{fitted_model.bic:.2f}"
                                    ic_metrics["Log-Likelihood"] = f"{fitted_model.llf:.2f}"

                                fitted_vals = fitted_model.fittedvalues if hasattr(fitted_model, "fittedvalues") else series_to_fit
                                residuals = series_to_fit - fitted_vals
                                mae = float(np.mean(np.abs(residuals)))
                                rmse = float(np.sqrt(np.mean(residuals**2)))
                                nonzero_mask = series_to_fit != 0
                                mape = float(np.mean(np.abs(residuals[nonzero_mask] / series_to_fit[nonzero_mask])) * 100) if nonzero_mask.any() else float("nan")

                                st.write("### In-Sample Forecast Accuracy Evaluation")
                                col_m1, col_m2, col_m3 = st.columns(3)
                                col_m1.metric("MAE", f"{mae:.4f}")
                                col_m2.metric("RMSE", f"{rmse:.4f}")
                                col_m3.metric("MAPE", f"{mape:.2f}%" if not np.isnan(mape) else "N/A")

                                # =====================================================
                                # 6. AUTOMATED RESIDUAL DIAGNOSTICS (Shapiro & Ljung-Box)
                                # =====================================================
                                st.subheader("6. Residual Diagnostics & Model Validation")
                                from scipy.stats import shapiro
                                from statsmodels.stats.diagnostic import acorr_ljungbox

                                clean_resid = residuals.dropna()
                                sw_stat, sw_pval = shapiro(clean_resid)
                                lag_val = min(10, len(clean_resid) // 5) if len(clean_resid) > 10 else 1
                                lb_res = acorr_ljungbox(clean_resid, lags=[lag_val], return_df=True)
                                lb_stat = float(lb_res['lb_stat'].iloc[0])
                                lb_pval = float(lb_res['lb_pvalue'].iloc[0])

                                diag_col1, diag_col2 = st.columns(2)
                                with diag_col1:
                                    st.markdown("**Normality (Shapiro-Wilk)**")
                                    st.write(f"- Stat: `{sw_stat:.4f}` | p-value: `{sw_pval:.4f}`")
                                    st.success("Normal" if sw_pval > 0.05 else "Non-normal")
                                with diag_col2:
                                    st.markdown(f"**White Noise (Ljung-Box, lag={lag_val})**")
                                    st.write(f"- Q-Stat: `{lb_stat:.4f}` | p-value: `{lb_pval:.4f}`")
                                    st.success("White Noise Confirmed" if lb_pval > 0.05 else "Autocorrelation detected")

                                fig_res, (ax1, ax2) = plt.subplots(1, 2, figsize=(10, 4))
                                sns.histplot(clean_resid, kde=True, ax=ax1, color='teal')
                                ax1.set_title("Residual Distribution")
                                sm.qqplot(clean_resid, line='45', ax=ax2, fit=True)
                                ax2.set_title("Residual Q-Q Plot")
                                png_ts_resid = fig_to_png_bytes(fig_res)
                                st.pyplot(fig_res)
                                plt.close(fig_res)

                                # =====================================================
                                # 7. FORECAST TABLE, CSV EXPORT & SESSION HANDOFF
                                # =====================================================
                                st.subheader("7. Forecast Table & Confidence Limits")
                                forecast_index = pd.date_range(start=series_to_fit.index[-1], periods=forecast_steps + 1, freq=series_to_fit.index.freq or 'D')[1:]
                                forecast_df = pd.DataFrame({
                                    "Period": forecast_index,
                                    "Forecasted Value": fc_mean.values,
                                    "Lower 95% CI": fc_ci.iloc[:, 0].values,
                                    "Upper 95% CI": fc_ci.iloc[:, 1].values
                                })
                                st.dataframe(forecast_df, use_container_width=True, hide_index=True)

                                st.download_button(
                                    label="Download Forecast Results as CSV",
                                    data=forecast_df.to_csv(index=False).encode('utf-8'),
                                    file_name=f"forecast_{target_var}.csv",
                                    mime="text/csv"
                                )

                                fig_fc, ax_fc = plt.subplots(figsize=(10, 5))
                                ax_fc.plot(series_to_fit.index, series_to_fit, label="Historical Data", color="black")
                                ax_fc.plot(forecast_index, fc_mean, label="Forecast", color="red", linestyle="--")
                                ax_fc.fill_between(forecast_index, fc_ci.iloc[:, 0], fc_ci.iloc[:, 1], color="pink", alpha=0.3, label="95% Confidence Interval")
                                ax_fc.set_title(f"Forecast for {target_var} ({model_spec_label})")
                                ax_fc.legend()
                                png_ts_fc = fig_to_png_bytes(fig_fc)
                                st.pyplot(fig_fc)
                                plt.close(fig_fc)

                                st.session_state["latest_ts_results"] = {
                                    "target": target_var, "model": model_spec_label,
                                    "rmse": rmse, "mae": mae, "mape": mape, "forecast_df": forecast_df
                                }

                                fc_table_clean = forecast_df.copy()
                                fc_table_clean["Period"] = fc_table_clean["Period"].apply(
                                    lambda d: d.strftime("%Y-%m-%d") if hasattr(d, "strftime") else str(d)
                                )

                                acc_df = pd.DataFrame({
                                    "Metric": ["MAE", "RMSE", "MAPE (%)"],
                                    "Value": [round(mae, 4), round(rmse, 4), round(mape, 2) if not np.isnan(mape) else None]
                                })

                                ts_metrics_all = {
                                    "Model Specification": model_spec_label,
                                    "Forecast Horizon": f"{forecast_steps} steps",
                                    "In-Sample MAE": f"{mae:.4f}",
                                    "In-Sample RMSE": f"{rmse:.4f}",
                                    "In-Sample MAPE": f"{mape:.2f}%" if not np.isnan(mape) else "N/A",
                                    **ic_metrics
                                }

                                interp_ts = (
                                    f"A {model_spec_label} time-series model was fitted to '{target_var}' (n = {len(series_to_fit)}) "
                                    f"to generate a {forecast_steps}-step forecast. In-sample fit achieved MAE = {mae:.4f}, "
                                    f"RMSE = {rmse:.4f}" + (f", MAPE = {mape:.2f}%" if not np.isnan(mape) else "") + ". "
                                    f"Residual diagnostics yielded Shapiro-Wilk W = {sw_stat:.4f} (p = {sw_pval:.4f}) and "
                                    f"Ljung-Box Q({lag_val}) = {lb_stat:.4f} (p = {lb_pval:.4f})."
                                )

                                register_completed_analysis(
                                    analysis_id=f"ts_forecast_{target_var}_{model_spec_label}",
                                    analysis_name=f"Time-Series Forecasting ({model_spec_label}): {target_var}",
                                    category="Time-Series Forecasting",
                                    dataset_sig=upload_signature,
                                    state_hash=current_state_hash,
                                    source_label=analysis_source,
                                    variables=[time_var, target_var],
                                    sample_size=len(series_to_fit),
                                    methods=model_spec_label,
                                    metrics=ts_metrics_all,
                                    tables=[
                                        {"title": f"In-Sample Forecast Accuracy ({model_spec_label})", "df": acc_df},
                                        {"title": f"{forecast_steps}-Step Forecast Summary ({target_var})", "df": fc_table_clean.round(4)}
                                    ],
                                    figures=[
                                        {"caption": f"Historical Series & {forecast_steps}-Step Forecast ({target_var})", "bytes": png_ts_fc},
                                        {"caption": f"Forecast Model Residual Distribution & Q-Q Plot ({target_var})", "bytes": png_ts_resid}
                                    ],
                                    diagnostics={
                                        "Residual Normality (Shapiro-Wilk)": f"W = {sw_stat:.4f}, p = {sw_pval:.4f} ({'Normal' if sw_pval > 0.05 else 'Non-normal'})",
                                        f"Residual White Noise (Ljung-Box, lag={lag_val})": f"Q = {lb_stat:.4f}, p = {lb_pval:.4f} ({'White Noise Confirmed' if lb_pval > 0.05 else 'Autocorrelation detected'})"
                                    },
                                    interpretation=interp_ts,
                                    repro_code=f"# Model: {model_spec_label} on target '{target_var}' with horizon={forecast_steps}"
                                )
                                st.success("✨ Model fitted, evaluated, diagnosed, and cached for report generation!")
                            except Exception as model_err:
                                st.error(f"Modeling error: {model_err}")

            with st.expander("Research Report Generator", expanded=False):
                st.write(
                    "Open the **Comprehensive Research Report** section from the left sidebar (or use the quick link below) "
                    "to curate your completed analyses and export editable Word (.docx) or PDF (.pdf) research reports."
                )
                active_cnt, _ = get_dataset_registry_records(upload_signature, current_state_hash)
                st.info(f"Currently registered completed analyses for this dataset state: **{len(active_cnt)}**")

                report_file = create_word_report(data, analysis_results)

                st.download_button(
                    label="Quick Download Basic Word Report (.docx)",
                    data=report_file,
                    file_name="GideonStats_Basic_Report.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )

    except Exception as error:
        st.error(f"Analysis error: {error}")
        st.exception(error)

else:
    if nav_section == "Comprehensive Research Report":
        st.header("Comprehensive Research Report Generator")
        st.info("Please upload a dataset first and run at least one statistical analysis before generating a research report.")
    else:
        st.info("Upload a dataset to begin analysis.")

st.divider()
st.caption("GideonStats | Statistical Analysis and Research Reporting")

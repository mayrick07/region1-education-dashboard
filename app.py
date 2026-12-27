"""
Region I Education & Dropout Monitoring Dashboard
Run:
    py -m pip install streamlit pandas plotly openpyxl
    py -m streamlit run app.py

Source workbook structure verified against:
    Priority SDOs Data.xlsx

The parser reads worksheet cells as raw rows. It does not use
pd.read_csv() or assume one header row for the entire workbook.
"""

from __future__ import annotations

import io
import re
from typing import Any

import pandas as pd
import plotly.express as px
import streamlit as st
from openpyxl import load_workbook


# ============================================================
# PAGE CONFIGURATION
# ============================================================

st.set_page_config(
    page_title="Region I Education & Dropout Monitoring Dashboard",
    page_icon="📊",
    layout="wide",
)

st.title("Region I Education & Dropout Monitoring Dashboard")
st.caption(
    "Priority Schools | Dropout Monitoring | LARDOs | Balik-Aral | "
    "OHSP | Completion | School Leaver Rate | Key Stage 1"
)


# ============================================================
# SOURCE WORKBOOK MAPPING
# ============================================================

# Worksheet names below are based on the uploaded workbook.
PRIORITY_SHEET_MAP = {
    "Number of Dropouts SDO Alaminos": "Alaminos City",
    "Number of Dropouts SDO Ilocos S": "Ilocos Sur",
    "Number of Dropouts SDO La Union": "La Union",
    "Number of Dropouts SDO San Carl": "San Carlos City",
    "Number of Dropouts SDO Pangasin": "Pangasinan II",
    "Number of Dropouts Pangasinan I": "Pangasinan I",
}

PRIORITY_SDO_ORDER = [
    "Alaminos City",
    "Ilocos Sur",
    "La Union",
    "San Carlos City",
    "Pangasinan II",
    "Pangasinan I",
]

ALL_14_SDOS = [
    "Alaminos City",
    "Batac City",
    "Candon City",
    "Dagupan City",
    "Ilocos Norte",
    "Ilocos Sur",
    "Laoag City",
    "La Union",
    "Pangasinan I",
    "Pangasinan II",
    "San Carlos City",
    "San Fernando City",
    "Urdaneta City",
    "Vigan City",
]

YEARS = ["2023-2024", "2024-2025", "2025-2026"]

DROPOUT_COLS = [
    "Dropouts SY 2023-2024",
    "Dropouts SY 2024-2025",
    "Dropouts SY 2025-2026",
]

SCHOOL_NUMERIC_COLS = DROPOUT_COLS + [
    "LARDOs SY 2026-2027",
    "Balik-Aral SY 2026-2027",
    "OHSP Enrollees",
]


# ============================================================
# GENERAL CLEANING UTILITIES
# ============================================================

def text_value(value: Any) -> str:
    """Convert a cell to clean text without turning blanks into 'nan'."""
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass

    text = str(value).replace("\r", " ").replace("\n", " ").strip()
    if text.lower() in {"nan", "none", "null"}:
        return ""
    return re.sub(r"\s+", " ", text)


def number_value(value: Any, default: float = 0) -> float:
    """
    Convert numeric cells to numbers.
    NA, N/A, No OHSP, not offered, blanks, and nonnumeric text
    become the requested default.
    """
    if value is None:
        return default

    if isinstance(value, (int, float)) and not isinstance(value, bool):
        try:
            if pd.isna(value):
                return default
        except (TypeError, ValueError):
            pass
        return float(value)

    text = text_value(value).replace(",", "")
    if not text or text.lower() in {
        "na", "n/a", "no ohsp", "not offered", "none", "-", "—"
    }:
        return default

    match = re.search(r"-?\d+(?:\.\d+)?", text)
    if not match:
        return default

    try:
        return float(match.group(0))
    except ValueError:
        return default


def percentage_value(value: Any):
    """Return a numeric percentage or None when the source cell is blank."""
    text = text_value(value)
    if not text or text.lower() in {"na", "n/a", "-", "—"}:
        return None

    value_num = number_value(text, default=None)
    return value_num


def display_number(value: Any) -> str:
    """Clean Excel-style phone values such as 9123456789.0."""
    text = text_value(value)
    if not text:
        return ""
    if re.fullmatch(r"\d+\.0", text):
        return text[:-2]
    return text


def normalize_name(value: Any) -> str:
    text = text_value(value).lower()
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def is_numbered_school_row(row: tuple | list) -> bool:
    """Priority records have a numeric sequence in column A and name in B."""
    if len(row) < 2:
        return False
    seq = text_value(row[0])
    school = text_value(row[1])
    return bool(re.fullmatch(r"\d+(?:\.0)?", seq)) and bool(school)


def row_contains(row: tuple | list, phrase: str) -> bool:
    phrase_norm = normalize_name(phrase)
    joined = " ".join(normalize_name(x) for x in row if text_value(x))
    return phrase_norm in joined


# ============================================================
# RAW WORKBOOK READING
# ============================================================

@st.cache_data(show_spinner=False)
def workbook_to_raw_rows(file_bytes: bytes) -> dict[str, list[list[Any]]]:
    """
    Read each worksheet as raw cell rows using openpyxl.
    No worksheet is loaded with a guessed header row.
    """
    workbook = load_workbook(
        io.BytesIO(file_bytes),
        data_only=True,
        read_only=True,
    )

    raw = {}
    for ws in workbook.worksheets:
        raw[ws.title] = [
            list(row)
            for row in ws.iter_rows(values_only=True)
        ]

    workbook.close()
    return raw


# ============================================================
# DATASET A: PRIORITY SCHOOLS
# ============================================================

def parse_priority_schools(raw_sheets: dict) -> pd.DataFrame:
    records = []

    for sheet_name, division in PRIORITY_SHEET_MAP.items():
        rows = raw_sheets.get(sheet_name)
        if rows is None:
            continue

        # Source workbook has its column headers on worksheet row 2.
        # Data begins on row 3. Read raw cells by their verified positions.
        for row in rows[2:]:
            padded = list(row) + [None] * max(0, 12 - len(row))

            # Exclude the "New Priority" and improving-school sub-tables.
            if row_contains(padded, "New Priority"):
                break
            if row_contains(padded, "Improving not included as priority"):
                break

            # Only numbered rows with a school name belong to Dataset A.
            if not is_numbered_school_row(padded):
                continue

            school_name = text_value(padded[1])
            if normalize_name(school_name) in {
                "total", "grand total", "overall total"
            }:
                continue

            training_text = text_value(padded[5]).lower()
            if training_text in {"yes", "y"}:
                training = "Yes"
            elif training_text in {"no", "n"}:
                training = "No"
            else:
                training = "Not indicated"

            records.append({
                "SDO / Division": division,
                "Priority School": school_name,
                "Address": text_value(padded[2]),
                "School Head": text_value(padded[3]),
                "Contact Details": display_number(padded[4]),
                "FLP Training Attendance": training,
                "Dropouts SY 2023-2024": number_value(padded[6]),
                "Dropouts SY 2024-2025": number_value(padded[7]),
                "Dropouts SY 2025-2026": number_value(padded[8]),
                "LARDOs SY 2026-2027": number_value(padded[9]),
                "Balik-Aral SY 2026-2027": number_value(padded[10]),
                # In the source workbook this column is headed:
                # "If offering OHSP, how many previous dropouts are
                # enrolled in the OHSP at present".
                "OHSP Enrollees": number_value(padded[11]),
            })

    columns = [
        "SDO / Division",
        "Priority School",
        "Address",
        "School Head",
        "Contact Details",
        "FLP Training Attendance",
        *SCHOOL_NUMERIC_COLS,
    ]

    df = pd.DataFrame(records, columns=columns)

    if not df.empty:
        df = df.drop_duplicates(
            subset=["SDO / Division", "Priority School"],
            keep="first",
        )
        for col in SCHOOL_NUMERIC_COLS:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    return df


# ============================================================
# DATASET B: SDO SUMMARY STATUS
# ============================================================

def parse_sdo_summary(raw_sheets: dict) -> pd.DataFrame:
    rows = raw_sheets.get("SUMMARY IN SLR", [])
    records = []

    # Verified source layout:
    # A SDO, B-D dropouts, E LARDOs, F Balik-Aral,
    # G previous dropouts enrolled in OHSP, H With OHSP,
    # I With Training, K Total Priority Schools 2026.
    for row in rows[2:]:
        padded = list(row) + [None] * max(0, 11 - len(row))
        sdo = text_value(padded[0])

        if not sdo:
            continue
        if normalize_name(sdo) in {"total", "region i", "regional training"}:
            continue

        records.append({
            "SDO": sdo.title() if sdo.isupper() else sdo,
            "Dropouts SY 2023-2024": number_value(padded[1]),
            "Dropouts SY 2024-2025": number_value(padded[2]),
            "Dropouts SY 2025-2026": number_value(padded[3]),
            "LARDOs SY 2026-2027": number_value(padded[4]),
            "Balik-Aral SY 2026-2027": number_value(padded[5]),
            "OHSP Enrollees": number_value(padded[6]),
            "Schools With OHSP": number_value(padded[7]),
            "Schools With Training": number_value(padded[8]),
            "Total Priority Schools 2026": number_value(padded[10]),
        })

    return pd.DataFrame(records)


# ============================================================
# DATASET C: COMPLETION RATE AND SCHOOL LEAVER RATE
# ============================================================

def parse_rates(raw_sheets: dict):
    rows = raw_sheets.get("SUMMARY IN SLR", [])

    completion_records = []
    leaver_records = []

    # Source worksheet columns:
    # V:Y = Completion Rate table (SDO + 3 school years)
    # AA:AD = School Leaver Rate table (SDO + 3 school years)
    # Excel columns are zero-indexed here: V=21, AA=26.
    for row in rows[2:]:
        padded = list(row) + [None] * max(0, 30 - len(row))

        completion_sdo = text_value(padded[21])
        leaver_sdo = text_value(padded[26])

        if completion_sdo:
            completion_records.append({
                "SDO": completion_sdo,
                "2023-2024": percentage_value(padded[22]),
                "2024-2025": percentage_value(padded[23]),
                "2025-2026": percentage_value(padded[24]),
            })

        if leaver_sdo:
            leaver_records.append({
                "SDO": leaver_sdo,
                "2023-2024": percentage_value(padded[27]),
                "2024-2025": percentage_value(padded[28]),
                "2025-2026": percentage_value(padded[29]),
            })

    return pd.DataFrame(completion_records), pd.DataFrame(leaver_records)


# ============================================================
# DATASET D: KEY STAGE 1 LITERACY AND NUMERACY
# ============================================================

def parse_key_stage(raw_sheets: dict) -> pd.DataFrame:
    rows = raw_sheets.get("Lit and Numeracy KS1", [])
    records = []

    # Verified worksheet layout:
    # A SDO
    # B Literacy Low Emerging
    # C Literacy At Grade Level
    # E Numeracy Emerging (Not Proficient)
    # F Numeracy At Grade Level
    for row in rows[2:]:
        padded = list(row) + [None] * max(0, 7 - len(row))
        sdo = text_value(padded[0])

        if not sdo:
            continue
        if normalize_name(sdo) in {"region", "total", "region i"}:
            continue

        records.append({
            "SDO": sdo,
            "Literacy Low Emerging": percentage_value(padded[1]),
            "Literacy At Grade Level": percentage_value(padded[2]),
            "Numeracy Emerging / Not Proficient": percentage_value(padded[4]),
            "Numeracy At Grade Level": percentage_value(padded[5]),
        })

    return pd.DataFrame(records)


# ============================================================
# LOAD DATASETS
# ============================================================

with st.sidebar:
    st.header("Data Source")
    uploaded_file = st.file_uploader(
        "Upload the Region I Excel workbook",
        type=["xlsx", "xlsm"],
        help="Upload Priority SDOs Data.xlsx or an updated workbook with the same worksheet structure.",
    )

    st.divider()
    st.header("Dashboard Filters")

if uploaded_file is None:
    st.info("Upload the Region I school performance workbook to display the dashboard.")
    st.markdown(
        """
        **Expected worksheets:**
        - Six priority-school worksheets
        - `SUMMARY IN SLR`
        - `Lit and Numeracy KS1`
        """
    )
    st.stop()

try:
    raw_sheets = workbook_to_raw_rows(uploaded_file.getvalue())

    schools = parse_priority_schools(raw_sheets)
    sdo_summary = parse_sdo_summary(raw_sheets)
    completion, school_leaver = parse_rates(raw_sheets)
    key_stage = parse_key_stage(raw_sheets)

except Exception as exc:
    st.error(f"Unable to read or parse the workbook: {exc}")
    st.stop()


# ============================================================
# DATASET VALIDATION / STATUS
# ============================================================

with st.sidebar:
    st.subheader("Dataset Extraction Status")

    status_items = {
        "Priority Schools": schools,
        "SDO Summary": sdo_summary,
        "Completion Rate": completion,
        "School Leaver Rate": school_leaver,
        "Key Stage 1": key_stage,
    }

    for label, frame in status_items.items():
        if frame.empty:
            st.warning(f"{label}: no records extracted")
        else:
            st.success(f"{label}: {len(frame)} records")


if schools.empty:
    st.error(
        "No numbered priority-school records were extracted. "
        "Check that the six priority-school worksheet names and column layout "
        "match the uploaded workbook."
    )
    st.stop()


# ============================================================
# SIDEBAR FILTERS
# ============================================================

# Offer all 14 SDOs in the filter so that the Completion, School Leaver,
# and Key Stage 1 tabs can be explored beyond the six priority-school SDOs.
with st.sidebar:
    selected_sdos = st.multiselect(
        "SDO / Division (14 SDOs)",
        options=ALL_14_SDOS,
        default=ALL_14_SDOS,
        help="The priority-school table contains six SDOs; the Key Stage 1 table contains 14.",
    )

    selected_training = st.multiselect(
        "FLP Training Attendance",
        options=["Yes", "No", "Not indicated"],
        default=["Yes", "No", "Not indicated"],
    )

    selected_dropout_years = st.multiselect(
        "Dropout trend school years",
        options=YEARS,
        default=YEARS,
    )

filtered_schools = schools[
    schools["SDO / Division"].isin(selected_sdos)
    & schools["FLP Training Attendance"].isin(selected_training)
].copy()


# ============================================================
# KPI CARDS
# ============================================================

def safe_sum(frame: pd.DataFrame, column: str) -> float:
    if frame.empty or column not in frame.columns:
        return 0
    return pd.to_numeric(frame[column], errors="coerce").fillna(0).sum()


total_dropout_2526 = safe_sum(
    filtered_schools, "Dropouts SY 2025-2026"
)
total_lardo = safe_sum(
    filtered_schools, "LARDOs SY 2026-2027"
)
total_balik = safe_sum(
    filtered_schools, "Balik-Aral SY 2026-2027"
)
total_ohsp = safe_sum(
    filtered_schools, "OHSP Enrollees"
)

st.subheader("Key Performance Indicators")
k1, k2, k3, k4 = st.columns(4)

k1.metric("Total Dropouts (SY 2025-2026)", f"{total_dropout_2526:,.0f}")
k2.metric("Total LARDOs (SY 2026-2027)", f"{total_lardo:,.0f}")
k3.metric("Total Balik-Aral (SY 2026-2027)", f"{total_balik:,.0f}")
k4.metric("Total OHSP Enrollees", f"{total_ohsp:,.0f}")

st.caption(
    "KPI values are calculated from the filtered numbered priority-school "
    "records. OHSP Enrollees uses the source column describing previous "
    "dropouts currently enrolled in OHSP."
)

st.divider()


# ============================================================
# TABS
# ============================================================

tab1, tab2, tab3 = st.tabs([
    "Dropout & LARDO Trends",
    "Completion & School Leaver Rates",
    "Key Stage 1 Literacy & Numeracy",
])


# ============================================================
# TAB 1: DROPOUT & LARDO TRENDS
# ============================================================

with tab1:
    st.subheader("Dropout Trends by SDO")

    if filtered_schools.empty:
        st.warning("No priority-school records match the selected filters.")
    else:
        dropout_by_sdo = (
            filtered_schools
            .groupby("SDO / Division", as_index=False)[DROPOUT_COLS]
            .sum()
        )

        dropout_long = dropout_by_sdo.melt(
            id_vars="SDO / Division",
            value_vars=DROPOUT_COLS,
            var_name="School Year",
            value_name="Number of Dropouts",
        )

        year_labels = {
            DROPOUT_COLS[0]: "2023-2024",
            DROPOUT_COLS[1]: "2024-2025",
            DROPOUT_COLS[2]: "2025-2026",
        }
        dropout_long["School Year"] = dropout_long["School Year"].map(year_labels)
        dropout_long = dropout_long[
            dropout_long["School Year"].isin(selected_dropout_years)
        ]

        fig_dropout = px.bar(
            dropout_long,
            x="SDO / Division",
            y="Number of Dropouts",
            color="School Year",
            barmode="group",
            text_auto=".0f",
            category_orders={"School Year": YEARS},
            title="Priority-School Dropout Comparison by School Year",
        )
        fig_dropout.update_layout(
            xaxis_title="SDO / Division",
            yaxis_title="Number of Dropouts",
            xaxis_tickangle=-30,
            legend_title="School Year",
            height=480,
        )
        st.plotly_chart(fig_dropout, use_container_width=True)

    st.divider()
    st.subheader("Priority School Ranking")

    ranking_col1, ranking_col2 = st.columns([2, 1])
    with ranking_col1:
        ranking_metric = st.selectbox(
            "Rank schools by",
            options=[
                "LARDOs SY 2026-2027",
                "Dropouts SY 2025-2026",
                "Balik-Aral SY 2026-2027",
                "OHSP Enrollees",
            ],
            index=0,
        )
    with ranking_col2:
        top_n = st.slider("Number of schools", min_value=5, max_value=30, value=10)

    if filtered_schools.empty:
        st.info("No records available for the selected filters.")
    else:
        top10 = (
            filtered_schools
            .sort_values(ranking_metric, ascending=False)
            .head(top_n)
            .sort_values(ranking_metric, ascending=True)
        )

        fig_lardo = px.bar(
            top10,
            x=ranking_metric,
            y="Priority School",
            color="SDO / Division",
            orientation="h",
            text="LARDOs SY 2026-2027",
            title=f"Top {top_n} Schools by {ranking_metric}",
        )
        fig_lardo.update_layout(
            xaxis_title=ranking_metric,
            yaxis_title="Priority School",
            height=550,
        )
        st.plotly_chart(fig_lardo, use_container_width=True)

    st.divider()
    st.subheader("Searchable Priority Schools Monitoring Records")

    search_text = st.text_input(
        "Search by school, SDO, school head, address, or contact details",
        key="school_search",
    )

    school_view = filtered_schools.copy()
    if search_text.strip():
        searchable = school_view.astype(str).apply(
            lambda col: col.str.contains(
                search_text.strip(),
                case=False,
                na=False,
                regex=False,
            )
        )
        school_view = school_view[searchable.any(axis=1)]

    table_columns = [
        "SDO / Division",
        "Priority School",
        "Address",
        "School Head",
        "Contact Details",
        "FLP Training Attendance",
        *SCHOOL_NUMERIC_COLS,
    ]

    st.dataframe(
        school_view[table_columns],
        use_container_width=True,
        hide_index=True,
        height=450,
    )

    st.download_button(
        "Download Filtered Priority Schools (CSV)",
        data=school_view.to_csv(index=False).encode("utf-8-sig"),
        file_name="Region_I_Priority_Schools_Filtered.csv",
        mime="text/csv",
    )

    st.divider()
    st.subheader("Individual School Drill-Down")
    if not filtered_schools.empty:
        school_options = filtered_schools["Priority School"].dropna().sort_values().unique().tolist()
        chosen_school = st.selectbox(
            "Select a school to view its monitoring profile",
            options=school_options,
            key="school_drilldown",
        )
        school_record = filtered_schools[
            filtered_schools["Priority School"] == chosen_school
        ].iloc[0]
        st.markdown(
            f"**{chosen_school}**  |  **SDO:** {school_record['SDO / Division']}  |  "
            f"**School Head:** {school_record['School Head'] or 'Not indicated'}"
        )
        d1, d2, d3, d4 = st.columns(4)
        d1.metric("Dropouts SY 2025-2026", f"{school_record['Dropouts SY 2025-2026']:,.0f}")
        d2.metric("LARDOs SY 2026-2027", f"{school_record['LARDOs SY 2026-2027']:,.0f}")
        d3.metric("Balik-Aral", f"{school_record['Balik-Aral SY 2026-2027']:,.0f}")
        d4.metric("OHSP Enrollees", f"{school_record['OHSP Enrollees']:,.0f}")
        school_trend = pd.DataFrame({
            "School Year": YEARS,
            "Dropouts": [
                school_record["Dropouts SY 2023-2024"],
                school_record["Dropouts SY 2024-2025"],
                school_record["Dropouts SY 2025-2026"],
            ],
        })
        fig_school = px.bar(
            school_trend,
            x="School Year",
            y="Dropouts",
            text="Dropouts",
            title=f"Dropout History – {chosen_school}",
        )
        st.plotly_chart(fig_school, use_container_width=True)
    else:
        st.info("No schools are available for the current filters.")

    st.divider()
    st.subheader("SDO Summary Status")

    if sdo_summary.empty:
        st.warning("The SDO Summary Status table was not extracted.")
    else:
        summary_view = sdo_summary.copy()

        # Apply the division filter to the summary where names match.
        selected_norm = {normalize_name(x) for x in selected_sdos}
        summary_view = summary_view[
            summary_view["SDO"].apply(
                lambda x: normalize_name(x) in selected_norm
            )
        ]

        st.dataframe(
            summary_view,
            use_container_width=True,
            hide_index=True,
        )

        st.download_button(
            "Download SDO Summary (CSV)",
            data=summary_view.to_csv(index=False).encode("utf-8-sig"),
            file_name="Region_I_SDO_Summary.csv",
            mime="text/csv",
        )


# ============================================================
# TAB 2: COMPLETION AND SCHOOL LEAVER RATES
# ============================================================

with tab2:
    st.subheader("Completion Rate and School Leaver Rate Trajectories")

    selected_norm = {normalize_name(x) for x in selected_sdos}

    completion_view = completion[
        completion["SDO"].apply(
            lambda x: normalize_name(x) in selected_norm
        )
    ].copy() if not completion.empty else completion.copy()

    leaver_view = school_leaver[
        school_leaver["SDO"].apply(
            lambda x: normalize_name(x) in selected_norm
        )
    ].copy() if not school_leaver.empty else school_leaver.copy()

    left, right = st.columns(2)

    with left:
        st.markdown("**Completion Rate (%)**")
        if completion_view.empty:
            st.info(
                "No Completion Rate records match the selected SDOs. "
                "The source workbook provides this table for five SDOs "
                "and Region I only."
            )
        else:
            comp_long = completion_view.melt(
                id_vars="SDO",
                value_vars=[y for y in YEARS if y in completion_view.columns],
                var_name="School Year",
                value_name="Completion Rate",
            ).dropna(subset=["Completion Rate"])

            fig_comp = px.line(
                comp_long,
                x="School Year",
                y="Completion Rate",
                color="SDO",
                markers=True,
                category_orders={"School Year": YEARS},
                title="Completion Rate by SDO",
            )
            fig_comp.update_layout(
                yaxis_title="Completion Rate (%)",
                xaxis_title="School Year",
                height=500,
            )
            st.plotly_chart(fig_comp, use_container_width=True)

    with right:
        st.markdown("**School Leaver Rate (%)**")
        if leaver_view.empty:
            st.info(
                "No School Leaver Rate records match the selected SDOs. "
                "The source workbook provides this table for five SDOs "
                "and Region I only."
            )
        else:
            leaver_long = leaver_view.melt(
                id_vars="SDO",
                value_vars=[y for y in YEARS if y in leaver_view.columns],
                var_name="School Year",
                value_name="School Leaver Rate",
            ).dropna(subset=["School Leaver Rate"])

            fig_leaver = px.line(
                leaver_long,
                x="School Year",
                y="School Leaver Rate",
                color="SDO",
                markers=True,
                category_orders={"School Year": YEARS},
                title="School Leaver Rate by SDO",
            )
            fig_leaver.update_layout(
                yaxis_title="School Leaver Rate (%)",
                xaxis_title="School Year",
                height=500,
            )
            st.plotly_chart(fig_leaver, use_container_width=True)

    st.divider()
    st.markdown("**Completion Rate Source Data**")
    if completion.empty:
        st.warning("Completion Rate table not found.")
    else:
        st.dataframe(completion, use_container_width=True, hide_index=True)

    st.markdown("**School Leaver Rate Source Data**")
    if school_leaver.empty:
        st.warning("School Leaver Rate table not found.")
    else:
        st.dataframe(school_leaver, use_container_width=True, hide_index=True)


# ============================================================
# TAB 3: KEY STAGE 1 LITERACY AND NUMERACY
# ============================================================

with tab3:
    st.subheader("Key Stage 1 Literacy and Numeracy Performance")

    if key_stage.empty:
        st.warning("The Key Stage 1 table was not extracted.")
    else:
        key_view = key_stage[
            key_stage["SDO"].apply(
                lambda x: normalize_name(x) in selected_norm
            )
        ].copy()

        if key_view.empty:
            st.info("No Key Stage 1 records match the selected SDO filters.")
        else:
            st.markdown("### Literacy – Key Stage 1")

            literacy_long = key_view.melt(
                id_vars="SDO",
                value_vars=[
                    "Literacy Low Emerging",
                    "Literacy At Grade Level",
                ],
                var_name="Performance Level",
                value_name="Percentage",
            ).dropna(subset=["Percentage"])

            fig_literacy = px.bar(
                literacy_long,
                x="Percentage",
                y="SDO",
                color="Performance Level",
                barmode="group",
                orientation="h",
                text="Percentage",
                title="Literacy: Low Emerging vs. At Grade Level",
            )
            fig_literacy.update_layout(
                xaxis_title="Percentage (%)",
                yaxis_title="SDO",
                height=560,
            )
            st.plotly_chart(fig_literacy, use_container_width=True)

            st.divider()
            st.markdown("### Numeracy – Key Stage 1")

            numeracy_long = key_view.melt(
                id_vars="SDO",
                value_vars=[
                    "Numeracy Emerging / Not Proficient",
                    "Numeracy At Grade Level",
                ],
                var_name="Performance Level",
                value_name="Percentage",
            ).dropna(subset=["Percentage"])

            fig_numeracy = px.bar(
                numeracy_long,
                x="Percentage",
                y="SDO",
                color="Performance Level",
                barmode="group",
                orientation="h",
                text="Percentage",
                title="Numeracy: Emerging / Not Proficient vs. At Grade Level",
            )
            fig_numeracy.update_layout(
                xaxis_title="Percentage (%)",
                yaxis_title="SDO",
                height=560,
            )
            st.plotly_chart(fig_numeracy, use_container_width=True)

            st.divider()
            st.subheader("Key Stage 1 Source Data")
            st.dataframe(
                key_view,
                use_container_width=True,
                hide_index=True,
            )

            st.download_button(
                "Download Key Stage 1 Data (CSV)",
                data=key_view.to_csv(index=False).encode("utf-8-sig"),
                file_name="Region_I_Key_Stage_1.csv",
                mime="text/csv",
            )


# ============================================================
# FOOTER / DATA NOTES
# ============================================================

st.divider()
st.caption(
    "Region I Education & Dropout Monitoring Dashboard | "
    "Field Technical Assistance Division"
)

with st.expander("Data interpretation and source limitations"):
    st.markdown(
        """
        - Priority-school records are read from the six dedicated SDO worksheets.
        - The parser stops before each worksheet's **New Priority** /
          improving-school subsection and excludes summary rows without a school name.
        - Blank, NA, N/A, and No OHSP numeric cells are treated as zero in
          school-level count fields. Missing rate percentages remain blank.
        - Contact details are retained as text where possible. Excel numeric
          phone cells may already have lost leading zeroes in the source workbook.
        - The OHSP KPI is based on the source column asking how many previous
          dropouts are currently enrolled in OHSP; it is not the number of
          schools offering OHSP.
        - The source `SUMMARY IN SLR` worksheet contains five SDO records for
          Completion Rate and School Leaver Rate, plus a Region I row.
          It does not provide those rates for all 14 SDOs.
        - Key Stage 1 source data contains 14 SDO rows. The Region row is not
          plotted as an SDO. The SDO filter lists all 14 SDOs so this dataset
          and the rate tables can be explored; priority-school totals naturally
          include only the six SDOs with priority-school worksheets.
        - Always validate extracted figures against the original workbook
          before using them in official reports.
        """
    )

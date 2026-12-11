"""
NextGen Analytics — Learning Center Dashboard
Capstone Project NextGen Tim A26-CS009

Run:
    python -m streamlit run dashboard.py

The app reads the Excel workbook directly with pandas + openpyxl.
The source workbook is never modified. Names of students/parents, emails,
account details, teacher notes, and photo URLs are not displayed.
"""

from __future__ import annotations

import datetime as dt
import itertools
import math
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import matplotlib.pyplot as plt
import seaborn as sns
import streamlit as st


# ---------------------------------------------------------------------
# 1. PAGE CONFIGURATION & DESIGN TOKENS
# ---------------------------------------------------------------------
st.set_page_config(
    page_title="NextGen Analytics",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)

BASE_DIR = Path(__file__).resolve().parent
DATA_FILE = BASE_DIR / "data" / "NextGen_Dataset.xlsx"

COLORS = {
    "primary": "#2457C5",
    "navy": "#14213D",
    "teal": "#14B8A6",
    "amber": "#F2B84B",
    "background": "#F7F9FC",
    "card": "#FFFFFF",
    "text": "#1F2937",
    "muted": "#64748B",
    "border": "#E2E8F0",
    "present": "#2E9B67",
    "sick": "#F2B84B",
    "permission": "#4C78A8",
    "absent": "#D9534F",
}
CHART_COLORS = [
    COLORS["primary"],
    COLORS["teal"],
    COLORS["amber"],
    COLORS["permission"],
    COLORS["absent"],
    "#7C83FD",
]
ATTENDANCE_COLORS = {
    "hadir": COLORS["present"],
    "sakit": COLORS["sick"],
    "izin": COLORS["permission"],
    "alpha": COLORS["absent"],
}
ATTENDANCE_ORDER = ["hadir", "sakit", "izin", "alpha"]
STUDENT_STATUS_ORDER = ["aktif", "berhenti", "selesai_modul"]
GRADE_ORDER = ["TK/PAUD", "SD", "SMP", "SMA"]
DAY_ORDER = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu"]
SCHEDULE_PRIORITY = ["terkonfirmasi", "sesuai_jurnal"]

st.markdown(
    """
    <style>
    .stApp {
        background-color: var(--background-color);
        color: var(--text-color);
    }
    [data-testid="stSidebar"] {
        background-color: var(--secondary-background-color);
        border-right: 1px solid var(--border-color, #E2E8F0);
    }
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p {
        color: var(--text-color);
    }
    h1, h2, h3 {
        color: var(--text-color);
        letter-spacing: -0.02em;
    }
    /* Theme-aware KPI cards: labels and values remain readable in light/dark mode. */
    div[data-testid="stMetric"] {
        background-color: var(--secondary-background-color) !important;
        color: var(--text-color) !important;
        border: 1px solid var(--border-color, #E2E8F0) !important;
        border-radius: 14px;
        padding: 15px 16px;
        box-shadow: 0 2px 8px rgba(20, 33, 61, 0.035);
    }
    div[data-testid="stMetricLabel"],
    div[data-testid="stMetricLabel"] *,
    div[data-testid="stMetricValue"],
    div[data-testid="stMetricValue"] *,
    div[data-testid="stMetricDelta"],
    div[data-testid="stMetricDelta"] * {
        color: var(--text-color) !important;
        opacity: 1 !important;
    }
    div[data-testid="stMetricLabel"] {
        font-size: 0.84rem;
    }
    div[data-testid="stMetricValue"] {
        font-weight: 700;
    }
    .ng-brand {
        padding: 8px 0 16px 0;
        border-bottom: 1px solid var(--border-color, #E2E8F0);
        margin-bottom: 16px;
    }
    .ng-brand-title {
        color: var(--text-color);
        font-size: 1.28rem;
        font-weight: 800;
        letter-spacing: -0.03em;
    }
    .ng-brand-sub {
        color: var(--text-color);
        opacity: 0.72;
        font-size: 0.78rem;
        margin-top: 2px;
    }
    .ng-kicker {
        color: var(--primary-color);
        font-weight: 700;
        font-size: 0.76rem;
        text-transform: uppercase;
        letter-spacing: 0.08em;
        margin-bottom: 4px;
    }
    .ng-note {
        color: var(--text-color);
        opacity: 0.72;
        font-size: 0.82rem;
    }
    div[data-testid="stVerticalBlock"] div[data-testid="stAlert"] {
        border-radius: 10px;
    }
    .stButton button, .stFormSubmitButton button {
        border-radius: 9px;
        font-weight: 650;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ---------------------------------------------------------------------
# 2. WORKBOOK LOADING & STRUCTURAL VALIDATION
# ---------------------------------------------------------------------
REQUIRED_COLUMNS = {
    "tutor": ["tutor_id", "nama_tutor"],
    "mata_pelajaran": ["kode_mapel", "nama_mapel", "kategori_mapel"],
    "kelas": [
        "kode_kelas", "program", "tipe_layanan", "jenjang_target",
        "tutor_utama_id", "tutor_pendamping_id",
    ],
    "jadwal": [
        "jadwal_id", "kode_kelas", "hari", "jam_mulai", "jam_selesai",
        "jenis_jadwal", "status_jadwal",
    ],
    "kode_kelas_mapel": ["kode_kelas", "kode_mapel"],
    "siswa": [
        "student_code", "jenjang", "kelas_label", "tgl_pertama_masuk",
        "status_siswa",
    ],
    "pendaftaran": [
        "enrollment_id", "student_code", "kode_kelas", "tgl_masuk", "status",
    ],
    "sesi": [
        "sesi_id", "kode_kelas", "tanggal", "jam_mulai", "jam_selesai",
        "tutor_id", "jenis_sesi",
    ],
    "presensi": [
        "presensi_id", "sesi_id", "student_code", "kode_mapel",
        "status_kehadiran", "nilai",
    ],
}


@st.cache_data(show_spinner=False)
def load_workbook_data(file_path: str, modified_at: float) -> dict[str, pd.DataFrame]:
    """Read every worksheet directly from the Excel workbook."""
    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(
            f"File dataset tidak ditemukan: {path}. "
            "Pastikan workbook berada di folder data/."
        )
    sheets = pd.read_excel(path, sheet_name=None, engine="openpyxl")
    if not sheets:
        raise ValueError("Workbook tidak memiliki sheet yang dapat dibaca.")
    missing_sheets = [name for name in REQUIRED_COLUMNS if name not in sheets]
    if missing_sheets:
        raise ValueError(f"Sheet operasional tidak ditemukan: {missing_sheets}")
    reference_sheets = ["README", "data_dictionary", "perlu_konfirmasi", "qc_report"]
    missing_references = [name for name in reference_sheets if name not in sheets]
    if missing_references:
        raise ValueError(f"Sheet referensi wajib tidak ditemukan: {missing_references}")
    dictionary_columns = {"tabel", "kolom", "tipe_sql", "kunci", "keterangan"}
    missing_dictionary_columns = dictionary_columns - set(sheets["data_dictionary"].columns)
    if missing_dictionary_columns:
        raise ValueError(
            "Struktur sheet data_dictionary tidak sesuai. "
            f"Kolom yang hilang: {sorted(missing_dictionary_columns)}"
        )

    for sheet_name, required in REQUIRED_COLUMNS.items():
        missing_columns = [col for col in required if col not in sheets[sheet_name].columns]
        if missing_columns:
            raise ValueError(
                f"Kolom pada sheet '{sheet_name}' tidak sesuai. "
                f"Kolom yang hilang: {missing_columns}"
            )
    # The other workbook sheets are deliberately loaded too, so README,
    # data_dictionary, perlu_konfirmasi, and qc_report remain available
    # as references without being used as chart dimensions.
    return sheets


def parse_minutes(value: Any) -> float:
    """Convert Excel time/string values (HH:MM[:SS]) to minutes after midnight."""
    if value is None or pd.isna(value):
        return np.nan
    if isinstance(value, dt.datetime):
        value = value.time()
    if isinstance(value, dt.time):
        return float(value.hour * 60 + value.minute + value.second / 60)
    text = str(value).strip()
    try:
        parsed = dt.time.fromisoformat(text)
        return float(parsed.hour * 60 + parsed.minute + parsed.second / 60)
    except ValueError:
        parsed_dt = pd.to_datetime(text, errors="coerce")
        if pd.isna(parsed_dt):
            return np.nan
        return float(parsed_dt.hour * 60 + parsed_dt.minute)


def prepare_analytics(sheets: dict[str, pd.DataFrame]) -> dict[str, Any]:
    """
    Prepare dimensions and analysis tables.
    Every join involving attendance uses many_to_one validation to prevent
    accidental row multiplication.
    """
    data = {name: df.copy() for name, df in sheets.items()}

    date_columns = {
        "sesi": ["tanggal"],
        "pendaftaran": ["tgl_masuk"],
        "siswa": ["tgl_pertama_masuk"],
        "kelas": [],
    }
    for table, columns in date_columns.items():
        for column in columns:
            data[table][column] = pd.to_datetime(data[table][column], errors="coerce")

    data["presensi"]["nilai"] = pd.to_numeric(data["presensi"]["nilai"], errors="coerce")

    # Dimension tables contain only the fields needed for analysis.
    dim_session = data["sesi"][
        ["sesi_id", "kode_kelas", "tanggal", "jam_mulai", "jam_selesai", "tutor_id", "jenis_sesi"]
    ].copy()
    dim_student = data["siswa"][
        ["student_code", "jenjang", "kelas_label", "status_siswa"]
    ].copy()
    dim_class = data["kelas"][
        ["kode_kelas", "program", "tipe_layanan", "jenjang_target",
         "tutor_utama_id", "tutor_pendamping_id"]
    ].copy()
    dim_subject = data["mata_pelajaran"][
        ["kode_mapel", "nama_mapel", "kategori_mapel"]
    ].copy()
    dim_tutor = data["tutor"][["tutor_id", "nama_tutor"]].copy()

    # Fact grain remains one row per presensi_id.
    fact = (
        data["presensi"][
            ["presensi_id", "sesi_id", "student_code", "kode_mapel",
             "status_kehadiran", "nilai"]
        ]
        .merge(dim_session, on="sesi_id", how="left", validate="many_to_one")
        .merge(dim_student, on="student_code", how="left", validate="many_to_one")
        .merge(
            dim_class[["kode_kelas", "program", "tipe_layanan"]],
            on="kode_kelas", how="left", validate="many_to_one",
        )
        .merge(dim_subject, on="kode_mapel", how="left", validate="many_to_one")
        .merge(dim_tutor, on="tutor_id", how="left", validate="many_to_one")
    )

    if len(fact) != len(data["presensi"]):
        raise ValueError(
            "Validasi join gagal: jumlah baris fakta presensi berbeda dari tabel presensi."
        )
    if fact["presensi_id"].duplicated().any():
        raise ValueError("Join menghasilkan presensi_id duplikat.")
    if fact[["tanggal", "kode_kelas", "jenjang", "program", "nama_mapel", "nama_tutor"]].isna().any().any():
        raise ValueError(
            "Ada relasi presensi yang tidak menemukan induk pada tabel dimensi. "
            "Periksa kembali relasi di workbook."
        )

    day_map = {
        0: "Senin", 1: "Selasa", 2: "Rabu", 3: "Kamis",
        4: "Jumat", 5: "Sabtu", 6: "Minggu",
    }
    fact["bulan"] = fact["tanggal"].dt.strftime("%Y-%m")
    fact["hari"] = fact["tanggal"].dt.dayofweek.map(day_map)
    fact["is_hadir"] = fact["status_kehadiran"].eq("hadir").astype(int)

    # Session fact: one row per sesi_id, enriched with class/tutor dimensions.
    session_fact = (
        data["sesi"].copy()
        .merge(
            dim_class[["kode_kelas", "program", "tipe_layanan", "jenjang_target"]],
            on="kode_kelas", how="left", validate="many_to_one",
        )
        .merge(dim_tutor, on="tutor_id", how="left", validate="many_to_one")
    )
    if len(session_fact) != len(data["sesi"]) or session_fact["sesi_id"].duplicated().any():
        raise ValueError("Validasi join sesi gagal: sesi terduplikasi atau jumlah baris berubah.")

    # Registration fact: a registration remains the analysis unit.
    registration_fact = (
        data["pendaftaran"].copy()
        .merge(
            dim_student[["student_code", "jenjang", "status_siswa"]],
            on="student_code", how="left", validate="many_to_one",
        )
        .merge(
            dim_class[["kode_kelas", "program", "tipe_layanan", "jenjang_target"]],
            on="kode_kelas", how="left", validate="many_to_one",
        )
    )
    if len(registration_fact) != len(data["pendaftaran"]):
        raise ValueError("Validasi join pendaftaran gagal: jumlah baris berubah.")

    # Parse durations independently; do not rewrite source time columns.
    session_fact["mulai_menit"] = session_fact["jam_mulai"].map(parse_minutes)
    session_fact["selesai_menit"] = session_fact["jam_selesai"].map(parse_minutes)
    session_fact["durasi_jam"] = (
        session_fact["selesai_menit"] - session_fact["mulai_menit"]
    ) / 60
    session_fact.loc[session_fact["durasi_jam"] < 0, "durasi_jam"] += 24

    # Schedule time values are weekly master data, not daily activity records.
    schedule = data["jadwal"].copy()
    schedule["mulai_menit"] = schedule["jam_mulai"].map(parse_minutes)
    schedule["selesai_menit"] = schedule["jam_selesai"].map(parse_minutes)

    # Quality summary comes from the workbook qc_report and is not recomputed
    # by changing the original workbook.
    qc = data.get("qc_report", pd.DataFrame())
    qc_summary = {
        "checks": int(len(qc)),
        "violations": int(pd.to_numeric(qc.get("pelanggaran", pd.Series(dtype=float)), errors="coerce").fillna(0).sum()),
    }

    return {
        "sheets": data,
        "fact": fact,
        "session_fact": session_fact,
        "registration_fact": registration_fact,
        "dim_student": dim_student,
        "dim_class": dim_class,
        "dim_tutor": dim_tutor,
        "schedule": schedule,
        "qc_summary": qc_summary,
    }


# ---------------------------------------------------------------------
# 3. FILTERING & ANALYTIC HELPERS
# ---------------------------------------------------------------------
def class_matches_grade(target: Any, grade: str) -> bool:
    if grade == "Semua":
        return True
    if pd.isna(target):
        return False
    mapping = {"Pra-sekolah/TK": "TK/PAUD"}
    tokens = [mapping.get(part.strip(), part.strip()) for part in str(target).split(",")]
    return grade in tokens


def filter_dimensions(df: pd.DataFrame, filters: dict[str, Any], class_col: str = "kode_kelas") -> pd.DataFrame:
    out = df.copy()
    if filters["program"] != "Semua" and "program" in out.columns:
        out = out[out["program"].eq(filters["program"])]
    if filters["kelas"] != "Semua" and class_col in out.columns:
        out = out[out[class_col].eq(filters["kelas"])]
    if filters["jenjang"] != "Semua" and "jenjang" in out.columns:
        out = out[out["jenjang"].eq(filters["jenjang"])]
    return out


def apply_all_filters(data: dict[str, Any], filters: dict[str, Any]) -> dict[str, pd.DataFrame]:
    start = filters["start"]
    end = filters["end"]
    grade = filters["jenjang"]
    if start is not None and end is not None and start > end:
        raise ValueError("Start Date tidak boleh lebih besar daripada End Date.")

    classes = data["dim_class"].copy()
    if filters["program"] != "Semua":
        classes = classes[classes["program"].eq(filters["program"])]
    if filters["kelas"] != "Semua":
        classes = classes[classes["kode_kelas"].eq(filters["kelas"])]
    if grade != "Semua":
        classes = classes[classes["jenjang_target"].map(lambda x: class_matches_grade(x, grade))]
    valid_class_codes = set(classes["kode_kelas"])

    # Activities in the selected period use sesi.tanggal.
    sessions = filter_date_range(data["session_fact"], "tanggal", start, end)
    sessions = sessions[sessions["kode_kelas"].isin(valid_class_codes)]

    facts = filter_date_range(data["fact"], "tanggal", start, end)
    if filters["program"] != "Semua":
        facts = facts[facts["program"].eq(filters["program"])]
    if filters["kelas"] != "Semua":
        facts = facts[facts["kode_kelas"].eq(filters["kelas"])]
    # Attendance is filtered by the student's actual grade, not by a broad
    # class target label.
    if grade != "Semua":
        facts = facts[facts["jenjang"].eq(grade)]

    # Registration analysis uses pendaftaran.tgl_masuk, never sesi.tanggal.
    registrations = filter_date_range(data["registration_fact"], "tgl_masuk", start, end)
    if filters["program"] != "Semua":
        registrations = registrations[registrations["program"].eq(filters["program"])]
    if filters["kelas"] != "Semua":
        registrations = registrations[registrations["kode_kelas"].eq(filters["kelas"])]
    if grade != "Semua":
        registrations = registrations[registrations["jenjang"].eq(grade)]

    # Master student counts are not date-filtered. Program/class selections
    # restrict membership through all registration records, irrespective of
    # the date window, so a date filter does not rewrite the student master.
    students = data["dim_student"].copy()
    if grade != "Semua":
        students = students[students["jenjang"].eq(grade)]
    if filters["program"] != "Semua" or filters["kelas"] != "Semua":
        all_reg = data["registration_fact"].copy()
        if filters["program"] != "Semua":
            all_reg = all_reg[all_reg["program"].eq(filters["program"])]
        if filters["kelas"] != "Semua":
            all_reg = all_reg[all_reg["kode_kelas"].eq(filters["kelas"])]
        if grade != "Semua":
            all_reg = all_reg[all_reg["jenjang"].eq(grade)]
        students = students[students["student_code"].isin(all_reg["student_code"].unique())]

    # Weekly schedule is a recurring master schedule, not a daily event table.
    weekly_schedule = data["schedule"].copy()
    weekly_schedule = weekly_schedule[
        weekly_schedule["jenis_jadwal"].astype(str).str.lower().eq("utama")
    ]
    weekly_schedule = weekly_schedule[weekly_schedule["kode_kelas"].isin(valid_class_codes)]

    return {
        "classes": classes,
        "students": students,
        "sessions": sessions,
        "facts": facts,
        "registrations": registrations,
        "weekly_schedule": weekly_schedule,
    }


def attendance_rate(df: pd.DataFrame) -> float:
    if df.empty:
        return 0.0
    # Denominator includes hadir, sakit, izin, and alpha.
    return float(df["status_kehadiran"].eq("hadir").sum() / len(df) * 100)


def status_counts(df: pd.DataFrame) -> pd.Series:
    return df["status_kehadiran"].value_counts().reindex(ATTENDANCE_ORDER, fill_value=0)


def month_summary(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame(columns=["bulan", "total_presensi", "hadir", "persen_hadir", "siswa_tercatat"])
    result = (
        df.groupby("bulan", as_index=False)
        .agg(
            total_presensi=("presensi_id", "count"),
            hadir=("is_hadir", "sum"),
            siswa_tercatat=("student_code", "nunique"),
        )
        .sort_values("bulan")
    )
    result["persen_hadir"] = np.where(
        result["total_presensi"].gt(0),
        result["hadir"] / result["total_presensi"] * 100,
        0,
    )
    return result


def metric_row(items: list[tuple[str, str, str | None]]) -> None:
    cols = st.columns(len(items))
    for col, (label, value, help_text) in zip(cols, items):
        with col:
            st.metric(label, value, help=help_text)


def _plotly_layout(fig: go.Figure, height: int = 340, show_legend: bool = False) -> go.Figure:
    """Apply the shared NextGen chart theme to a Plotly figure."""
    fig.update_layout(
        template="plotly_white",
        height=height,
        autosize=True,
        margin={"l": 64, "r": 24, "t": 22, "b": 58},
        font={"family": "Arial, sans-serif", "color": COLORS["text"], "size": 12},
        paper_bgcolor=COLORS["card"],
        plot_bgcolor=COLORS["card"],
        hoverlabel={
            "bgcolor": COLORS["card"],
            "bordercolor": COLORS["border"],
            "font": {"color": COLORS["text"]},
        },
        showlegend=show_legend,
        legend={"orientation": "h", "yanchor": "bottom", "y": 1.02, "xanchor": "right", "x": 1},
        bargap=0.28,
    )
    fig.update_xaxes(
        showgrid=False,
        zeroline=False,
        linecolor=COLORS["border"],
        tickfont={"color": COLORS["muted"]},
        title_font={"color": COLORS["text"]},
    )
    fig.update_yaxes(
        showgrid=True,
        gridcolor="#EEF2F7",
        zeroline=False,
        linecolor=COLORS["border"],
        tickfont={"color": COLORS["muted"]},
        title_font={"color": COLORS["text"]},
    )
    return fig


def render_chart(title: str, figure: go.Figure, height: int | None = None, key: str | None = None) -> None:
    """Render an interactive Plotly chart with a consistent title and layout."""
    st.markdown(f"**{title}**")
    if height is not None:
        figure.update_layout(height=height)
    st.plotly_chart(
        figure,
        width="stretch",
        theme=None,
        key=key,
        config={
            "displaylogo": False,
            "responsive": True,
            "scrollZoom": True,
            "modeBarButtonsToRemove": ["lasso2d", "select2d"],
        },
    )


def vertical_bar_option(
    labels: list[str],
    values: list[float],
    y_name: str,
    color: str | None = None,
    value_formatter: str = "localized",
) -> go.Figure:
    if "%" in value_formatter:
        hover_value = "%{y:.1f}%"
    elif "jam" in value_formatter:
        hover_value = "%{y:.1f} jam"
    elif ".2f" in value_formatter:
        hover_value = "%{y:.2f}"
    else:
        hover_value = "%{y:,.0f}"
    fig = go.Figure(
        go.Bar(
            x=labels,
            y=values,
            marker={"color": color or COLORS["primary"], "line": {"width": 0}},
            text=[f"{v:,.1f}" if isinstance(v, (float, np.floating)) and not float(v).is_integer() else f"{v:,.0f}" for v in values],
            textposition="outside",
            cliponaxis=False,
            hovertemplate=f"<b>%{{x}}</b><br>{y_name}: {hover_value}<extra></extra>",
        )
    )
    fig.update_xaxes(title_text=None, tickangle=0, automargin=True)
    fig.update_yaxes(title_text=y_name, rangemode="tozero", automargin=True)
    return _plotly_layout(fig)


def horizontal_bar_option(
    labels: list[str],
    values: list[float],
    x_name: str,
    color: str | None = None,
    value_formatter: str = "localized",
    bar_colors: list[str] | None = None,
) -> go.Figure:
    if "%" in value_formatter:
        hover_value = "%{x:.1f}%"
    elif "jam" in value_formatter:
        hover_value = "%{x:.1f} jam"
    elif ".2f" in value_formatter:
        hover_value = "%{x:.2f}"
    else:
        hover_value = "%{x:,.0f}"
    fig = go.Figure(
        go.Bar(
            x=values,
            y=labels,
            orientation="h",
            marker={"color": bar_colors if bar_colors is not None else (color or COLORS["primary"]), "line": {"width": 0}},
            text=[f"{v:,.1f}" if isinstance(v, (float, np.floating)) and not float(v).is_integer() else f"{v:,.0f}" for v in values],
            textposition="outside",
            cliponaxis=False,
            hovertemplate=f"<b>%{{y}}</b><br>{x_name}: {hover_value}<extra></extra>",
        )
    )
    fig.update_xaxes(title_text=x_name, rangemode="tozero", automargin=True)
    fig.update_yaxes(title_text=None, automargin=True)
    return _plotly_layout(fig, height=max(300, 34 * len(labels) + 90))


def line_option(
    labels: list[str],
    values: list[float],
    y_name: str,
    percent: bool = False,
) -> go.Figure:
    fig = go.Figure(
        go.Scatter(
            x=labels,
            y=values,
            mode="lines+markers",
            line={"color": COLORS["primary"], "width": 3, "shape": "spline"},
            marker={"color": COLORS["primary"], "size": 8},
            fill="tozeroy",
            fillcolor="rgba(36, 87, 197, 0.08)",
            hovertemplate=("<b>%{x}</b><br>" + y_name + ": %{y:.1f}%<extra></extra>")
            if percent else "<b>%{x}</b><br>" + y_name + ": %{y:,.0f}<extra></extra>",
        )
    )
    fig.update_xaxes(title_text=None, automargin=True)
    if percent:
        fig.update_yaxes(title_text=y_name, range=[0, 100], ticksuffix="%", automargin=True)
    else:
        fig.update_yaxes(title_text=y_name, rangemode="tozero", automargin=True)
    return _plotly_layout(fig)


def stacked_bar_option(
    labels: list[str],
    series_values: dict[str, list[int]],
    horizontal: bool = False,
    show_totals: bool = False,
) -> go.Figure:
    status_colors = {
        "aktif": COLORS["present"],
        "berhenti": COLORS["absent"],
        "selesai_modul": COLORS["permission"],
        "hadir": COLORS["present"],
        "sakit": COLORS["amber"],
        "izin": COLORS["permission"],
        "alpha": COLORS["absent"],
    }
    fig = go.Figure()
    for idx, (name, values) in enumerate(series_values.items()):
        color = status_colors.get(name, CHART_COLORS[idx % len(CHART_COLORS)])
        if horizontal:
            fig.add_trace(go.Bar(
                name=name, x=values, y=labels, orientation="h",
                marker_color=color,
                hovertemplate=f"<b>%{{y}}</b><br>{name}: %{{x:,.0f}}<extra></extra>",
            ))
        else:
            fig.add_trace(go.Bar(
                name=name, x=labels, y=values,
                marker_color=color,
                hovertemplate=f"<b>%{{x}}</b><br>{name}: %{{y:,.0f}}<extra></extra>",
            ))
    fig.update_layout(barmode="stack")
    totals = [sum(values[i] for values in series_values.values()) for i in range(len(labels))]
    if show_totals:
        for label, total in zip(labels, totals):
            if horizontal:
                fig.add_annotation(
                    x=total, y=label, text=f"{total:,}", showarrow=False,
                    xanchor="left", xshift=7, font={"size": 11, "color": COLORS["text"]},
                )
            else:
                fig.add_annotation(
                    x=label, y=total, text=f"{total:,}", showarrow=False,
                    yanchor="bottom", yshift=7, font={"size": 11, "color": COLORS["text"]},
                )
    if horizontal:
        fig.update_xaxes(title_text="Jumlah pendaftaran", rangemode="tozero")
        fig.update_yaxes(title_text=None, automargin=True)
    else:
        fig.update_xaxes(title_text=None, automargin=True)
        fig.update_yaxes(title_text="Jumlah siswa", rangemode="tozero")
    fig = _plotly_layout(fig, show_legend=True)
    if show_totals:
        if horizontal:
            fig.update_xaxes(range=[0, max(totals, default=0) * 1.18 if max(totals, default=0) else 1])
        else:
            fig.update_yaxes(range=[0, max(totals, default=0) * 1.16 if max(totals, default=0) else 1])
        fig.update_layout(margin={"l": 64, "r": 75 if horizontal else 24, "t": 38 if not horizontal else 22, "b": 58})
    return fig


def no_data(message: str = "Tidak ada data pada periode dan filter yang dipilih.") -> None:
    st.info(message)


def add_section_note(text: str) -> None:
    st.caption(text)


def validate_date_range(
    start_date: Any,
    end_date: Any,
) -> tuple[tuple[dt.date | None, dt.date | None] | None, str | None]:
    """Validate an optional inclusive date range; both inputs may be empty."""
    try:
        parsed_start = None if start_date is None else pd.to_datetime(start_date, errors="raise").date()
        parsed_end = None if end_date is None else pd.to_datetime(end_date, errors="raise").date()
        if parsed_start is not None and parsed_end is not None and parsed_start > parsed_end:
            return None, "Start Date tidak boleh lebih besar daripada End Date. Silakan periksa kembali rentang tanggal."
        return (parsed_start, parsed_end), None
    except (TypeError, ValueError, OverflowError):
        return None, "Format tanggal tidak valid. Silakan pilih tanggal melalui kalender."


def filter_date_range(df: pd.DataFrame, date_column: str, start: dt.date | None, end: dt.date | None) -> pd.DataFrame:
    """Apply optional bounds to the date column appropriate to this analysis."""
    out = df.copy()
    if start is None and end is None:
        return out
    dates = pd.to_datetime(out[date_column], errors="coerce")
    mask = dates.notna()
    if start is not None:
        mask &= dates.ge(pd.Timestamp(start))
    if end is not None:
        mask &= dates.le(pd.Timestamp(end))
    return out.loc[mask].copy()


def page_context(filters: dict[str, Any]) -> None:
    start, end = filters["start"], filters["end"]
    if start is None and end is None:
        period = "Seluruh periode data"
    elif start is not None and end is not None:
        period = f"{start:%d %b %Y} – {end:%d %b %Y}"
    elif start is not None:
        period = f"Mulai {start:%d %b %Y} hingga akhir data masing-masing tabel"
    else:
        period = f"Awal data masing-masing tabel hingga {end:%d %b %Y}"
    dimensions = []
    for key, label in [("jenjang", "Jenjang"), ("program", "Program"), ("kelas", "Kelas")]:
        if filters[key] != "Semua":
            dimensions.append(f"{label}: {filters[key]}")
    suffix = " · ".join(dimensions) if dimensions else "Semua jenjang, program, dan kelas"


# ---------------------------------------------------------------------
# 4. PAGE 1 — RINGKASAN
# ---------------------------------------------------------------------
def page_summary(data: dict[str, Any], views: dict[str, pd.DataFrame], filters: dict[str, Any]) -> None:
    st.markdown('<div class="ng-kicker">Overview</div>', unsafe_allow_html=True)
    st.title("Ringkasan")
    st.caption("Gambaran umum kondisi siswa, kelas, pembelajaran, dan kehadiran NextGen.")
    page_context(filters)

    students = views["students"]
    classes = views["classes"]
    sessions = views["sessions"]
    facts = views["facts"]

    total_students = int(students["student_code"].nunique())
    active_students = int(students.loc[students["status_siswa"].eq("aktif"), "student_code"].nunique())
    total_classes = int(classes["kode_kelas"].nunique())
    total_programs = int(classes["program"].nunique())
    total_sessions = int(sessions["sesi_id"].nunique())
    total_attendance = int(facts["presensi_id"].nunique())
    rate = attendance_rate(facts)

    metric_row([
        ("Total Siswa", f"{total_students:,}", "Siswa unik pada tabel master; tidak dibatasi tanggal aktivitas."),
        ("Siswa Berstatus Aktif", f"{active_students:,}", "Status terkini pada tabel master siswa."),
        ("Total Kelas", f"{total_classes:,}", "Kelas master sesuai filter dimensi."),
        ("Total Program", f"{total_programs:,}", "Program unik pada kelas yang terpilih."),
    ])
    st.write("")
    metric_row([
        ("Total Sesi Pembelajaran", f"{total_sessions:,}", "Sesi unik berdasarkan sesi_id dan tanggal sesi."),
        ("Total Catatan Presensi", f"{total_attendance:,}", "Baris unik berdasarkan presensi_id."),
        ("Tingkat Kehadiran", f"{rate:.1f}%", "Jumlah hadir dibagi seluruh catatan presensi: hadir, sakit, izin, dan alpha."),
    ])

    if facts.empty:
        no_data()
        return

    monthly = month_summary(facts)
    left, right = st.columns(2)
    with left:
        render_chart(
            "Perkembangan Tingkat Kehadiran per Bulan",
            line_option(monthly["bulan"].tolist(), monthly["persen_hadir"].round(2).tolist(),
                        "Tingkat kehadiran (%)", percent=True),
            key="summary_monthly_attendance",
        )
    with right:
        counts = status_counts(facts)
        status_figure = horizontal_bar_option(
            counts.index.tolist(), counts.astype(int).tolist(), "Jumlah catatan",
            value_formatter="localized",
        )
        status_figure.update_traces(marker_color=[ATTENDANCE_COLORS[k] for k in counts.index])
        render_chart("Distribusi Status Presensi", status_figure, key="summary_attendance_status")

    render_chart(
        "Jumlah Siswa yang Tercatat dalam Presensi per Bulan",
        vertical_bar_option(
            monthly["bulan"].tolist(),
            monthly["siswa_tercatat"].astype(int).tolist(),
            "Siswa unik",
            color=COLORS["teal"],
        ),
        key="summary_students_monthly",
    )

    # Small data-derived insight panel.
    insights = []
    if not monthly.empty:
        best_month = monthly.loc[monthly["persen_hadir"].idxmax()]
        lowest_month = monthly.loc[monthly["persen_hadir"].idxmin()]
        insights.append(
            f"Bulan dengan tingkat kehadiran tertinggi adalah **{best_month['bulan']}** "
            f"({best_month['persen_hadir']:.1f}%)."
        )
        insights.append(
            f"Bulan dengan tingkat kehadiran terendah adalah **{lowest_month['bulan']}** "
            f"({lowest_month['persen_hadir']:.1f}%)."
        )
    if not students.empty:
        grade_top = students["jenjang"].value_counts()
        if not grade_top.empty:
            insights.append(
                f"Komposisi master siswa terbanyak berada pada jenjang "
                f"**{grade_top.index[0]}** ({int(grade_top.iloc[0])} siswa)."
            )
    if insights:
        st.markdown("**Insight periode terpilih**")
        for item in insights:
            st.markdown(f"- {item}")


# ---------------------------------------------------------------------
# 5. PAGE 2 — SISWA & PROGRAM
# ---------------------------------------------------------------------
def page_students_programs(data: dict[str, Any], views: dict[str, pd.DataFrame], filters: dict[str, Any]) -> None:
    st.markdown('<div class="ng-kicker">Student & Program</div>', unsafe_allow_html=True)
    st.title("Siswa & Program")
    st.caption("Komposisi siswa dan performa pendaftaran pada periode terpilih.")
    page_context(filters)

    students = views["students"]
    registrations = views["registrations"]

    left, right = st.columns(2)
    with left:
        if students.empty:
            no_data("Tidak ada siswa master untuk filter dimensi yang dipilih.")
        else:
            grade_counts = (
                students["jenjang"].value_counts()
                .reindex(GRADE_ORDER, fill_value=0)
            )
            render_chart(
                "Jumlah Siswa Berdasarkan Jenjang Pendidikan",
                vertical_bar_option(
                    grade_counts.index.tolist(), grade_counts.astype(int).tolist(),
                    "Siswa unik", color=COLORS["primary"],
                ),
                key="students_by_grade",
            )
    with right:
        if students.empty:
            no_data("Tidak ada siswa master untuk filter dimensi yang dipilih.")
        else:
            status_table = pd.crosstab(students["jenjang"], students["status_siswa"])
            status_table = status_table.reindex(index=GRADE_ORDER, columns=STUDENT_STATUS_ORDER, fill_value=0)
            series = {
                status: status_table[status].astype(int).tolist()
                for status in STUDENT_STATUS_ORDER
            }
            render_chart(
                "Status Siswa Berdasarkan Jenjang Pendidikan",
                stacked_bar_option(status_table.index.tolist(), series, horizontal=False, show_totals=True),
                key="student_status_by_grade",
            )

    st.divider()
    st.subheader("Pendaftaran Program")

    if registrations.empty:
        no_data("Tidak ada pendaftaran pada rentang tgl_masuk dan filter yang dipilih.")
        return

    reg_unique = registrations.drop_duplicates(subset=["enrollment_id"]).copy()
    program_order = (
        reg_unique.groupby("program")["enrollment_id"].nunique()
        .sort_values(ascending=True).index.tolist()
    )
    reg_counts = reg_unique.groupby("program")["enrollment_id"].nunique().reindex(program_order)
    left, right = st.columns(2)
    with left:
        render_chart(
            "Jumlah Pendaftaran Berdasarkan Program",
            horizontal_bar_option(program_order, reg_counts.astype(int).tolist(), "Pendaftaran unik"),
            key="enrollments_by_program",
        )
    with right:
        status_table = (
            reg_unique.pivot_table(
                index="program", columns="status", values="enrollment_id",
                aggfunc="nunique", fill_value=0,
            )
            .reindex(index=program_order, columns=STUDENT_STATUS_ORDER, fill_value=0)
        )
        render_chart(
            "Komposisi Status Pendaftaran Berdasarkan Program",
            stacked_bar_option(
                status_table.index.tolist(),
                {status: status_table[status].astype(int).tolist() for status in STUDENT_STATUS_ORDER},
                horizontal=True,
                show_totals=True,
            ),
            key="enrollment_status_by_program",
        )
    
    # Jenjang mengikuti filter global
    selected_grades = (
        [filters["jenjang"]]
        if filters["jenjang"] != "Semua"
        else GRADE_ORDER
    )

    # JUMLAH PENDAFTAR PROGRAM BERDASARKAN JENJANG
    program_order = (
        reg_unique.groupby("program")["enrollment_id"]
        .nunique()
        .sort_values(ascending=True)
        .index.tolist()
    )

    program_grade = (
        reg_unique.groupby(["program", "jenjang"])["enrollment_id"]
        .nunique()
        .unstack(fill_value=0)
        .reindex(
            index=program_order,
            columns=selected_grades,
            fill_value=0,
        )
    )

    fig_program = go.Figure()

    for idx, grade in enumerate(selected_grades):
        values = program_grade[grade].astype(int).tolist()

        fig_program.add_trace(go.Bar(
            name=grade,
            x=values,
            y=program_order,
            orientation="h",
            marker_color=CHART_COLORS[idx % len(CHART_COLORS)],
            text=[f"{v:,}" if v > 0 else "" for v in values],
            textposition="outside",
            cliponaxis=False,
            hovertemplate=(
                f"<b>%{{y}}</b><br>"
                f"Jenjang: {grade}<br>"
                "Jumlah pendaftar: %{x:,.0f}"
                "<extra></extra>"
            ),
        ))

    max_program = int(program_grade.to_numpy().max())

    fig_program.update_layout(barmode="group")
    fig_program.update_xaxes(
        title_text="Jumlah pendaftar",
        range=[0, max_program * 1.25 if max_program else 1],
        rangemode="tozero",
    )
    fig_program.update_yaxes(
        title_text="Program",
        autorange="reversed",
        automargin=True,
    )

    fig_program = _plotly_layout(
        fig_program,
        height=max(380, len(program_order) * 60 + 140),
        show_legend=len(selected_grades) > 1,
    )

    render_chart(
        "Jumlah Pendaftar Program Berdasarkan Jenjang",
        fig_program,
        key="program_preference_by_grade",
    )

    mapel_link = (
        reg_unique[
            ["student_code", "kode_kelas", "jenjang"]
        ]
        .drop_duplicates()
        .merge(
            data["sheets"]["kode_kelas_mapel"][
                ["kode_kelas", "kode_mapel"]
            ].drop_duplicates(),
            on="kode_kelas",
            how="inner",
        )
        .merge(
            data["sheets"]["mata_pelajaran"][
                ["kode_mapel", "nama_mapel"]
            ].drop_duplicates(),
            on="kode_mapel",
            how="left",
            validate="many_to_one",
        )
        .dropna(subset=["nama_mapel"])
    )

    if mapel_link.empty:
        no_data(
            "Tidak ditemukan relasi mata pelajaran "
            "pada kelas yang memiliki pendaftaran."
        )
    else:
        subject_order = sorted(
            mapel_link["nama_mapel"].unique().tolist()
        )

        subject_grade = (
            mapel_link.groupby(["jenjang", "nama_mapel"])["student_code"]
            .nunique()
            .unstack(fill_value=0)
            .reindex(
                index=selected_grades,
                columns=subject_order,
                fill_value=0,
            )
        )

        fig_subject = go.Figure(
            go.Heatmap(
                z=subject_grade.to_numpy(),
                x=subject_grade.columns.tolist(),
                y=subject_grade.index.tolist(),
                text=subject_grade.to_numpy(),
                texttemplate="%{text}",
                colorscale=[
                    [0, "#F7F9FC"],
                    [0.5, COLORS["teal"]],
                    [1, COLORS["primary"]],
                ],
                zmin=0,
                zmax=max(
                    int(subject_grade.to_numpy().max()), 1
                ),
                colorbar={"title": "Siswa unik"},
                hovertemplate=(
                    "<b>Jenjang: %{y}</b><br>"
                    "Mata pelajaran: %{x}<br>"
                    "Jumlah siswa: %{z:,.0f}"
                    "<extra></extra>"
                ),
            )
        )

        fig_subject = _plotly_layout(
            fig_subject,
            height=460,
            show_legend=False,
        )

        fig_subject.update_xaxes(
            title_text="Mata Pelajaran",
            tickangle=-35,
            automargin=True,
        )
        fig_subject.update_yaxes(
            title_text="Jenjang Pendidikan",
            autorange="reversed",
            automargin=True,
        )
        fig_subject.update_layout(
            margin={"l": 90, "r": 35, "t": 25, "b": 130}
        )

        render_chart(
            "Minat Mata Pelajaran Berdasarkan Jenjang",
            fig_subject,
            height=460,
            key="subject_preference_by_grade",
        )

    # Stop rate is calculated from unique students within each program.
    per_program = (
        reg_unique.groupby("program")
        .agg(
            total_siswa=("student_code", "nunique"),
            siswa_berhenti=("student_code", lambda x: x[reg_unique.loc[x.index, "status"].eq("berhenti")].nunique()),
        )
        .reset_index()
    )
    per_program["persen_berhenti"] = np.where(
        per_program["total_siswa"].gt(0),
        per_program["siswa_berhenti"] / per_program["total_siswa"] * 100,
        0,
    )
    per_program = per_program.sort_values("persen_berhenti", ascending=True)
    render_chart(
        "Persentase Siswa Berstatus Berhenti Berdasarkan Program",
        horizontal_bar_option(
            per_program["program"].tolist(),
            per_program["persen_berhenti"].round(1).tolist(),
            "Siswa berhenti (%)",
            color=COLORS["amber"],
            value_formatter="%.1f%%",
        ),
        key="stopped_students_by_program",
    )


# ---------------------------------------------------------------------
# 6. PAGE 3 — ANALISIS PRESENSI
# ---------------------------------------------------------------------
def page_attendance(data: dict[str, Any], views: dict[str, pd.DataFrame], filters: dict[str, Any]) -> None:
    st.markdown('<div class="ng-kicker">Attendance Analysis</div>', unsafe_allow_html=True)
    st.title("Analisis Presensi")
    st.caption("Pola kehadiran siswa berdasarkan catatan presensi pada sesi terpilih.")
    page_context(filters)

    facts = views["facts"]
    if facts.empty:
        no_data()
        return

    status_selection = st.selectbox(
        "Filter Distribusi Status Presensi",
        ["Semua"] + ATTENDANCE_ORDER,
        index=0,
        key="attendance_status_filter",
    )
    status_df = facts if status_selection == "Semua" else facts[facts["status_kehadiran"].eq(status_selection)]

    counts = status_counts(status_df)
    status_figure = horizontal_bar_option(
        counts.index.tolist(), counts.astype(int).tolist(), "Jumlah catatan",
    )
    status_figure.update_traces(marker_color=[ATTENDANCE_COLORS[k] for k in counts.index])
    render_chart("Distribusi Status Presensi", status_figure, key="attendance_status_distribution")

    monthly = month_summary(facts)
    left, right = st.columns(2)
    with left:
        render_chart(
            "Tren Tingkat Kehadiran per Bulan",
            line_option(monthly["bulan"].tolist(), monthly["persen_hadir"].round(2).tolist(),
                        "Tingkat kehadiran (%)", percent=True),
            key="attendance_monthly_rate",
        )
    with right:
        class_summary = (
            facts.groupby(["kode_kelas", "program"], as_index=False)
            .agg(total_presensi=("presensi_id", "count"), hadir=("is_hadir", "sum"))
        )
        class_summary["persen_hadir"] = class_summary["hadir"] / class_summary["total_presensi"] * 100
        class_summary["label"] = class_summary["kode_kelas"] + " · " + class_summary["program"]
        class_summary = class_summary.sort_values("persen_hadir", ascending=True)
        render_chart(
            "Tingkat Kehadiran Berdasarkan Kelas",
            horizontal_bar_option(
                class_summary["label"].tolist(),
                class_summary["persen_hadir"].round(1).tolist(),
                "Tingkat kehadiran (%)",
                color=COLORS["teal"],
                value_formatter="%.1f%%",
            ),
            key="attendance_by_class",
        )

    left, right = st.columns(2)
    with left:
        day_summary = (
            facts.groupby("hari", as_index=False)
            .agg(total=("presensi_id", "count"), hadir=("is_hadir", "sum"))
        )
        day_summary["persen_hadir"] = day_summary["hadir"] / day_summary["total"] * 100
        day_summary["hari"] = pd.Categorical(day_summary["hari"], DAY_ORDER, ordered=True)
        day_summary = day_summary.sort_values("hari")
        render_chart(
            "Tingkat Kehadiran Berdasarkan Hari Pembelajaran",
            vertical_bar_option(
                day_summary["hari"].astype(str).tolist(),
                day_summary["persen_hadir"].round(1).tolist(),
                "Tingkat kehadiran (%)",
                color=COLORS["primary"],
                value_formatter="%.1f%%",
            ),
            key="attendance_by_weekday",
        )
    with right:
        grade_summary = (
            facts.groupby("jenjang", as_index=False)
            .agg(total=("presensi_id", "count"), hadir=("is_hadir", "sum"))
        )
        grade_summary["persen_hadir"] = grade_summary["hadir"] / grade_summary["total"] * 100
        grade_summary["jenjang"] = pd.Categorical(grade_summary["jenjang"], GRADE_ORDER, ordered=True)
        grade_summary = grade_summary.sort_values("jenjang")
        render_chart(
            "Tingkat Kehadiran Berdasarkan Jenjang Pendidikan",
            vertical_bar_option(
                grade_summary["jenjang"].astype(str).tolist(),
                grade_summary["persen_hadir"].round(1).tolist(),
                "Tingkat kehadiran (%)",
                color=COLORS["teal"],
                value_formatter="%.1f%%",
            ),
            key="attendance_by_grade",
        )

    # Student attendance distribution uses one record per student.
    by_student = (
        facts.groupby("student_code", as_index=False)
        .agg(total_presensi=("presensi_id", "count"), hadir=("is_hadir", "sum"))
    )
    by_student["persen_hadir"] = by_student["hadir"] / by_student["total_presensi"] * 100
    bins = [0, 10, 20, 30, 40, 50, 60, 70, 80, 90, 100.000001]
    labels = ["0–10%", ">10–20%", ">20–30%", ">30–40%", ">40–50%",
              ">50–60%", ">60–70%", ">70–80%", ">80–90%", ">90–100%"]
    by_student["kelompok_kehadiran"] = pd.cut(
        by_student["persen_hadir"], bins=bins, labels=labels, include_lowest=True, right=True,
    )
    histogram = by_student["kelompok_kehadiran"].value_counts().reindex(labels, fill_value=0)
    render_chart(
        "Distribusi Persentase Kehadiran Siswa",
        vertical_bar_option(labels, histogram.astype(int).tolist(), "Siswa unik", color=COLORS["amber"]),
        key="attendance_student_histogram",
    )
    add_section_note(
        "Sebanyak 136 dari 145 siswa (93,8%) memiliki tingkat kehadiran di atas 80%, dengan 83 siswa berada pada rentang 90–100%. "
        "Hal ini menunjukkan bahwa tingkat kehadiran siswa NextGen secara umum tergolong baik, meskipun 9 siswa masih memerlukan perhatian untuk meningkatkan konsistensi kehadirannya."
    )


# ---------------------------------------------------------------------
# 7. PAGE 4 — PERFORMA PEMBELAJARAN
# ---------------------------------------------------------------------
def page_learning_performance(data: dict[str, Any], views: dict[str, pd.DataFrame], filters: dict[str, Any]) -> None:
    st.markdown('<div class="ng-kicker">Learning Performance</div>', unsafe_allow_html=True)
    st.title("Performa Pembelajaran")
    st.caption("Penilaian per sesi dan keterkaitannya dengan kehadiran siswa.")
    page_context(filters)

    facts = views["facts"]
    scored = facts.dropna(subset=["nilai"]).copy()
    if scored.empty:
        no_data("Tidak ada nilai pembelajaran yang terisi pada periode dan filter yang dipilih.")
        return

    score_counts = scored["nilai"].astype(int).value_counts().reindex([1, 2, 3, 4, 5], fill_value=0)
    left, right = st.columns(2)
    with left:
        render_chart(
            "Distribusi Nilai Pembelajaran",
            vertical_bar_option(
                [str(x) for x in score_counts.index],
                score_counts.astype(int).tolist(),
                "Jumlah penilaian per sesi",
                color=COLORS["primary"],
            ),
            key="learning_score_distribution",
        )
    with right:
        subject_avg = (
            scored.groupby(["nama_mapel", "kategori_mapel"], as_index=False)
            .agg(jumlah_nilai=("nilai", "count"), rata_nilai=("nilai", "mean"))
            .sort_values("rata_nilai", ascending=True)
        )
        render_chart(
            "Rata-Rata Nilai Berdasarkan Mata Pelajaran",
            horizontal_bar_option(
                subject_avg["nama_mapel"].tolist(),
                subject_avg["rata_nilai"].round(2).tolist(),
                "Rata-rata nilai (skala 1–5)",
                color=COLORS["teal"],
                value_formatter="%.2f",
            ),
            key="learning_average_by_subject",
        )

    grade_avg = (
        scored.groupby("jenjang", as_index=False)
        .agg(jumlah_nilai=("nilai", "count"), rata_nilai=("nilai", "mean"))
    )
    grade_avg["jenjang"] = pd.Categorical(grade_avg["jenjang"], GRADE_ORDER, ordered=True)
    grade_avg = grade_avg.sort_values("jenjang")
    render_chart(
        "Rata-Rata Nilai Berdasarkan Jenjang Pendidikan",
        vertical_bar_option(
            grade_avg["jenjang"].astype(str).tolist(),
            grade_avg["rata_nilai"].round(2).tolist(),
            "Rata-rata nilai (skala 1–5)",
            color=COLORS["amber"],
            value_formatter="%.2f",
        ),
        key="learning_average_by_grade",
    )

    # Scatter unit = student_code. Attendance denominator retains all statuses;
    # mean score uses only non-null nilai.
    attendance_by_student = (
        facts.groupby("student_code", as_index=False)
        .agg(total_presensi=("presensi_id", "count"), hadir=("is_hadir", "sum"))
    )
    attendance_by_student["persen_hadir"] = (
        attendance_by_student["hadir"] / attendance_by_student["total_presensi"] * 100
    )
    score_by_student = (
        scored.groupby("student_code", as_index=False)
        .agg(rata_nilai=("nilai", "mean"), jumlah_nilai=("nilai", "count"))
    )
    scatter = (
        attendance_by_student.merge(
            score_by_student, on="student_code", how="inner", validate="one_to_one"
        )
        .dropna(subset=["persen_hadir", "rata_nilai"])
        .sort_values("student_code")
    )
    n_students = int(scatter["student_code"].nunique())
    pearson = np.nan
    if n_students >= 2 and scatter["persen_hadir"].nunique() > 1 and scatter["rata_nilai"].nunique() > 1:
        pearson = float(scatter["persen_hadir"].corr(scatter["rata_nilai"], method="pearson"))

    m1, m2 = st.columns(2)
    with m1:
        st.metric("Korelasi Pearson (r)", "—" if not np.isfinite(pearson) else f"{pearson:.3f}",
                  help="Korelasi deskriptif antara persentase kehadiran dan rata-rata nilai per siswa.")
    with m2:
        st.metric("Jumlah Siswa Dianalisis (n)", f"{n_students:,}",
                  help="Siswa unik yang memiliki catatan presensi dan minimal satu nilai terisi.")

    if n_students < 2:
        no_data("Scatter plot dan korelasi membutuhkan minimal dua siswa dengan data kehadiran dan nilai.")
        return

    # Plotly scatter: one point per student, with a descriptive linear trend line.
    scatter_fig = go.Figure()
    scatter_fig.add_trace(go.Scatter(
        x=scatter["persen_hadir"],
        y=scatter["rata_nilai"],
        mode="markers",
        name="Siswa",
        customdata=scatter[["student_code", "jumlah_nilai"]],
        marker={"size": 10, "color": COLORS["primary"], "opacity": 0.78,
                "line": {"width": 1, "color": COLORS["card"]}},
        hovertemplate=(
            "Kode siswa: %{customdata[0]}<br>"
            "Kehadiran: %{x:.1f}%<br>"
            "Rata-rata nilai: %{y:.2f}<br>"
            "Jumlah penilaian: %{customdata[1]}<extra></extra>"
        ),
    ))
    if np.isfinite(pearson) and scatter["persen_hadir"].nunique() > 1:
        slope, intercept = np.polyfit(scatter["persen_hadir"], scatter["rata_nilai"], 1)
        x_min = float(scatter["persen_hadir"].min())
        x_max = float(scatter["persen_hadir"].max())
        x_line = np.linspace(x_min, x_max, 100)
        scatter_fig.add_trace(go.Scatter(
            x=x_line,
            y=slope * x_line + intercept,
            mode="lines",
            name="Garis tren linear",
            line={"color": COLORS["amber"], "width": 2, "dash": "dash"},
            hovertemplate="Kehadiran: %{x:.1f}%<br>Prediksi tren: %{y:.2f}<extra></extra>",
        ))
    scatter_fig.update_xaxes(title_text="Kehadiran (%)", range=[0, 100], ticksuffix="%")
    scatter_fig.update_yaxes(title_text="Rata-rata nilai (skala 1–5)", range=[1, 5])
    _plotly_layout(scatter_fig, height=420, show_legend=True)
    render_chart(
        "Hubungan Persentase Kehadiran dengan Rata-Rata Nilai Siswa",
        scatter_fig,
        height=420,
        key="learning_attendance_score_scatter",
    )
    if not np.isfinite(pearson):
        scatter_insight = (
            f"Analisis mencakup {n_students:,} siswa, tetapi korelasi linear belum dapat dihitung "
            "karena salah satu variabel tidak memiliki variasi yang cukup."
        )
    else:
        abs_r = abs(pearson)
        if abs_r < 0.20:
            strength = "sangat lemah"
        elif abs_r < 0.40:
            strength = "lemah"
        elif abs_r < 0.60:
            strength = "sedang"
        elif abs_r < 0.80:
            strength = "kuat"
        else:
            strength = "sangat kuat"
        direction = "positif" if pearson > 0 else "negatif" if pearson < 0 else "mendekati nol"
        if pearson > 0:
            tendency = "Siswa dengan persentase kehadiran lebih tinggi cenderung memiliki rata-rata nilai per sesi lebih tinggi."
        elif pearson < 0:
            tendency = "Pada data ini, persentase kehadiran yang lebih tinggi cenderung beriringan dengan rata-rata nilai per sesi yang lebih rendah."
        else:
            tendency = "Tidak terlihat kecenderungan linear antara persentase kehadiran dan rata-rata nilai per sesi."
        scatter_insight = (
            f"Dari {n_students:,} siswa yang dianalisis, korelasi Pearson sebesar **r = {pearson:.3f}** "
            f"menunjukkan hubungan linear **{strength} dan {direction}**. {tendency} "
        )
    st.markdown(f"**Insight:** {scatter_insight}")
    add_section_note(
        "Nilai adalah penilaian pembelajaran per sesi (skala 1–5) "
    )


# ---------------------------------------------------------------------
# 8. PAGE 5 — TUTOR & JADWAL
# ---------------------------------------------------------------------
def schedule_overlaps(
    schedule: pd.DataFrame,
    classes: pd.DataFrame,
    tutors: pd.DataFrame,
) -> pd.DataFrame:
    """Detect overlapping main weekly schedules for primary and assistant tutors."""
    main = schedule[schedule["jenis_jadwal"].astype(str).str.lower().eq("utama")].copy()
    class_assignments = classes[["kode_kelas", "tutor_utama_id", "tutor_pendamping_id"]].copy()

    primary = class_assignments[["kode_kelas", "tutor_utama_id"]].rename(
        columns={"tutor_utama_id": "tutor_id"}
    )
    primary["peran"] = "utama"
    assistant = class_assignments[["kode_kelas", "tutor_pendamping_id"]].dropna().rename(
        columns={"tutor_pendamping_id": "tutor_id"}
    )
    assistant["peran"] = "pendamping"
    assignments = pd.concat([primary, assistant], ignore_index=True).dropna(subset=["tutor_id"])

    scheduled = (
        main.merge(assignments, on="kode_kelas", how="inner", validate="many_to_many")
        .merge(tutors[["tutor_id", "nama_tutor"]], on="tutor_id", how="left", validate="many_to_one")
    )
    scheduled = scheduled.dropna(subset=["mulai_menit", "selesai_menit", "tutor_id"])

    rows = []
    for (tutor_id, tutor_name, day), group in scheduled.groupby(
        ["tutor_id", "nama_tutor", "hari"], dropna=False
    ):
        group = group.sort_values("mulai_menit").reset_index(drop=True)
        adjacency: dict[int, set[int]] = {i: set() for i in range(len(group))}
        for i, j in itertools.combinations(range(len(group)), 2):
            a = group.loc[i]
            b = group.loc[j]
            # Strict interval overlap: touching endpoints are not a clash.
            overlap = (
                float(a["mulai_menit"]) < float(b["selesai_menit"])
                and float(b["mulai_menit"]) < float(a["selesai_menit"])
                and a["kode_kelas"] != b["kode_kelas"]
            )
            if overlap:
                adjacency[i].add(j)
                adjacency[j].add(i)

        visited = set()
        for start_idx in range(len(group)):
            if start_idx in visited or not adjacency[start_idx]:
                continue
            stack = [start_idx]
            component = []
            while stack:
                current = stack.pop()
                if current in visited:
                    continue
                visited.add(current)
                component.append(current)
                stack.extend(adjacency[current] - visited)

            component_df = group.iloc[component].copy()
            component_df = component_df.drop_duplicates(subset=["kode_kelas"])
            class_labels = [
                f"{r.kode_kelas} ({r.jam_mulai}–{r.jam_selesai})"
                for r in component_df.itertuples()
            ]
            earliest_idx = component_df["mulai_menit"].astype(float).idxmin()
            latest_idx = component_df["selesai_menit"].astype(float).idxmax()
            rows.append({
                "nama_tutor": tutor_name,
                "hari": day,
                "jam_mulai": str(component_df.loc[earliest_idx, "jam_mulai"]),
                "jam_selesai": str(component_df.loc[latest_idx, "jam_selesai"]),
                "kelas_terkait": ", ".join(class_labels),
                "jumlah_kelas": int(component_df["kode_kelas"].nunique()),
            })

    return pd.DataFrame(rows, columns=[
        "nama_tutor", "hari", "jam_mulai", "jam_selesai",
        "kelas_terkait", "jumlah_kelas",
    ]).sort_values(["nama_tutor", "hari"]) if rows else pd.DataFrame(columns=[
        "nama_tutor", "hari", "jam_mulai", "jam_selesai",
        "kelas_terkait", "jumlah_kelas",
    ])


def page_tutors_schedule(data: dict[str, Any], views: dict[str, pd.DataFrame], filters: dict[str, Any]) -> None:
    st.markdown('<div class="ng-kicker">Tutor & Schedule</div>', unsafe_allow_html=True)
    st.title("Tutor & Jadwal")
    st.caption("Distribusi aktivitas mengajar dan kepadatan jadwal mingguan.")
    page_context(filters)

    sessions = views["sessions"]
    facts = views["facts"]
    weekly = views["weekly_schedule"]
    tutors = data["dim_tutor"]

    tutor_options = ["Semua"] + sorted(tutors["nama_tutor"].dropna().astype(str).unique().tolist())
    tutor_selected = st.selectbox("Filter Tutor", tutor_options, key="tutor_page_filter")

    if sessions.empty:
        no_data("Tidak ada sesi pembelajaran pada periode dan filter yang dipilih.")
    else:
        activity = (
            sessions.groupby(["tutor_id", "nama_tutor"], as_index=False)
            .agg(
                jumlah_sesi=("sesi_id", "nunique"),
                total_jam=("durasi_jam", "sum"),
            )
        )
        if tutor_selected != "Semua":
            activity = activity[activity["nama_tutor"].eq(tutor_selected)]
        activity = activity.sort_values("jumlah_sesi", ascending=True)
        if activity.empty:
            no_data("Tidak ada sesi mengajar untuk tutor dan periode yang dipilih.")
        else:
            left, right = st.columns(2)
            with left:
                render_chart(
                    "Jumlah Sesi Mengajar per Tutor",
                    horizontal_bar_option(
                        activity["nama_tutor"].tolist(),
                        activity["jumlah_sesi"].astype(int).tolist(),
                        "Sesi unik",
                        color=COLORS["primary"],
                    ),
                    key="tutor_session_count",
                )
            with right:
                activity_hours = activity.sort_values("total_jam", ascending=True)
                render_chart(
                    "Total Jam Mengajar per Tutor",
                    horizontal_bar_option(
                        activity_hours["nama_tutor"].tolist(),
                        activity_hours["total_jam"].round(1).tolist(),
                        "Jam mengajar",
                        color=COLORS["teal"],
                        value_formatter="%.1f jam",
                    ),
                    key="tutor_teaching_hours",
                )

    st.divider()
    st.subheader("Kepadatan Jadwal Pembelajaran")
    # Heatmap only uses the requested priority statuses.
    heat = weekly[weekly["status_jadwal"].isin(SCHEDULE_PRIORITY)].copy()
    if tutor_selected != "Semua":
        tutor_id_selected = tutors.loc[tutors["nama_tutor"].eq(tutor_selected), "tutor_id"].iloc[0]
        main_assignments = views["classes"][["kode_kelas", "tutor_utama_id", "tutor_pendamping_id"]].copy()
        tutor_class_codes = set(
            main_assignments.loc[
                main_assignments["tutor_utama_id"].eq(tutor_id_selected)
                | main_assignments["tutor_pendamping_id"].eq(tutor_id_selected),
                "kode_kelas",
            ]
        )
        heat = heat[heat["kode_kelas"].isin(tutor_class_codes)]

    if heat.empty:
        no_data("Tidak ada jadwal utama berstatus terkonfirmasi/sesuai_jurnal untuk filter yang dipilih.")
    else:
        heat["slot"] = heat["jam_mulai"].astype(str) + "–" + heat["jam_selesai"].astype(str)
        slot_order = (
            heat.assign(_start=heat["mulai_menit"])
            .sort_values("_start")["slot"].drop_duplicates().tolist()
        )
        day_order = [d for d in DAY_ORDER if d in heat["hari"].unique()]
        counts = heat.groupby(["hari", "slot"])["kode_kelas"].nunique().reset_index(name="jumlah_kelas")
        heat_matrix = (
            counts.pivot(index="slot", columns="hari", values="jumlah_kelas")
            .reindex(index=slot_order, columns=day_order)
            .fillna(0)
            .astype(int)
        )
        fig, ax = plt.subplots(
            figsize=(max(8, len(day_order) * 1.35), max(3.2, len(slot_order) * 0.55))
        )
        cmap = sns.light_palette(COLORS["primary"], as_cmap=True)
        sns.heatmap(
            heat_matrix,
            annot=True,
            fmt="d",
            linewidths=0.6,
            linecolor=COLORS["border"],
            cmap=cmap,
            vmin=0,
            cbar_kws={"label": "Jumlah kelas"},
            ax=ax,
        )
        ax.set_title("Jumlah Kelas per Kombinasi Hari dan Slot Waktu", loc="left", pad=14,
                     color=COLORS["navy"], fontsize=12, fontweight="bold")
        ax.set_xlabel("Hari", color=COLORS["text"])
        ax.set_ylabel("Slot waktu", color=COLORS["text"])
        ax.tick_params(axis="x", rotation=0, colors=COLORS["muted"])
        ax.tick_params(axis="y", rotation=0, colors=COLORS["muted"])
        fig.tight_layout()
        st.pyplot(fig, clear_figure=True, width="stretch")
        plt.close(fig)

        peak_count = int(counts["jumlah_kelas"].max())
        peak_cells = counts[counts["jumlah_kelas"].eq(peak_count)]
        peak_labels = [f"{row.hari} pada slot {row.slot}" for row in peak_cells.itertuples()]
        if len(peak_labels) == 1:
            peak_description = peak_labels[0]
        else:
            peak_description = ", ".join(peak_labels[:3])
            if len(peak_labels) > 3:
                peak_description += f", dan {len(peak_labels) - 3} kombinasi lainnya"
        schedule_insight = (
            f"Kepadatan tertinggi tercatat sebanyak **{peak_count} kelas** pada **{peak_description}**. "
            f"Heatmap ini mencakup {heat['kode_kelas'].nunique():,} kelas pada "
            f"{len(day_order)} hari pembelajaran untuk filter tutor dan kelas yang sedang dipilih."
        )
        st.markdown(f"**Insight:** {schedule_insight}")

    st.divider()
    st.subheader("Potensi Bentrok Jadwal Tutor")

    # The clash table uses weekly main schedules; no date filter is applied.
    classes_for_clash = views["classes"]
    overlap_table = schedule_overlaps(data["schedule"], classes_for_clash, tutors)
    if tutor_selected != "Semua" and not overlap_table.empty:
        overlap_table = overlap_table[overlap_table["nama_tutor"].eq(tutor_selected)]

    c1, c2 = st.columns(2)
    c1.metric("Kelompok Indikasi Bentrok", f"{len(overlap_table):,}")
    c2.metric(
        "Tutor Terindikasi Bentrok",
        f"{overlap_table['nama_tutor'].nunique():,}" if not overlap_table.empty else "0",
        help="Jumlah tutor unik yang memiliki setidaknya satu kelompok jadwal dengan waktu saling tumpang tindih.",
    )
    if overlap_table.empty:
        no_data("Tidak ditemukan indikasi bentrok untuk penugasan dan filter jadwal yang dipilih.")
    else:
        st.dataframe(
            overlap_table,
            width="stretch",
            hide_index=True,
            column_config={
                "nama_tutor": st.column_config.TextColumn("Nama Tutor"),
                "hari": st.column_config.TextColumn("Hari"),
                "jam_mulai": st.column_config.TextColumn("Jam Mulai"),
                "jam_selesai": st.column_config.TextColumn("Jam Selesai"),
                "kelas_terkait": st.column_config.TextColumn("Kelas Terkait", width="large"),
                "jumlah_kelas": st.column_config.NumberColumn("Jumlah Kelas", format="%d"),
            },
        )


# ---------------------------------------------------------------------
# 9. SIDEBAR NAVIGATION & DATE VALIDATION
# ---------------------------------------------------------------------
def reset_filter_state() -> None:
    for key, value in {
        "filter_start_date": None,
        "filter_end_date": None,
        "filter_grade": "Semua",
        "filter_program": "Semua",
        "filter_class": "Semua",
        "applied_filters": {
            "start": None,
            "end": None,
            "jenjang": "Semua",
            "program": "Semua",
            "kelas": "Semua",
        },
        "filter_error": None,
    }.items():
        st.session_state[key] = value


def build_sidebar(data: dict[str, Any]) -> tuple[str, dict[str, Any], str | None]:
    st.sidebar.markdown(
        """
        <div class="ng-brand">
            <div class="ng-brand-title">🎓 NextGen Analytics</div>
            <div class="ng-brand-sub">Learning Center Dashboard</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    navigation = {
        "📊 Ringkasan": "Ringkasan",
        "👨‍🎓 Siswa & Program": "Siswa & Program",
        "🗓️ Analisis Presensi": "Analisis Presensi",
        "📘 Performa Pembelajaran": "Performa Pembelajaran",
        "👩‍🏫 Tutor & Jadwal": "Tutor & Jadwal",
    }
    selected_navigation = st.sidebar.radio(
        "Navigasi",
        list(navigation.keys()),
        index=0,
        key="active_page",
        label_visibility="collapsed",
    )
    page = navigation[selected_navigation]

    st.sidebar.markdown("---")
    st.sidebar.markdown("**Filter Periode Analisis**")

    sessions = data["session_fact"]
    registrations = data["registration_fact"]
    min_candidates = [
        x for x in [sessions["tanggal"].min(), registrations["tgl_masuk"].min()]
        if pd.notna(x)
    ]
    max_candidates = [
        x for x in [sessions["tanggal"].max(), registrations["tgl_masuk"].max()]
        if pd.notna(x)
    ]
    min_date = min(min_candidates).date() if min_candidates else dt.date(2026, 1, 1)
    max_date = max(max_candidates).date() if max_candidates else dt.date.today()

    classes = data["dim_class"]
    students = data["dim_student"]
    grade_options = ["Semua"] + [g for g in GRADE_ORDER if g in set(students["jenjang"].dropna())]
    program_options = ["Semua"] + sorted(classes["program"].dropna().astype(str).unique().tolist())
    class_options = ["Semua"] + sorted(classes["kode_kelas"].dropna().astype(str).unique().tolist())

    if "filter_start_date" not in st.session_state:
        st.session_state["filter_start_date"] = None
    if "filter_end_date" not in st.session_state:
        st.session_state["filter_end_date"] = None
    if "filter_grade" not in st.session_state:
        st.session_state["filter_grade"] = "Semua"
    if "filter_program" not in st.session_state:
        st.session_state["filter_program"] = "Semua"
    if "filter_class" not in st.session_state:
        st.session_state["filter_class"] = "Semua"
    if not isinstance(st.session_state.get("applied_filters"), dict):
        st.session_state["applied_filters"] = {
            "start": None, "end": None, "jenjang": "Semua",
            "program": "Semua", "kelas": "Semua",
        }
    if "filter_error" not in st.session_state:
        st.session_state["filter_error"] = None

    with st.sidebar.form("global_filter_form", clear_on_submit=False):
        start_date = st.date_input(
            "Start Date",
            value=None,
            min_value=min_date,
            max_value=max_date,
            key="filter_start_date",
            format="DD/MM/YYYY",
        )
        end_date = st.date_input(
            "End Date",
            value=None,
            min_value=min_date,
            max_value=max_date,
            key="filter_end_date",
            format="DD/MM/YYYY",
        )
        selected_grade = st.selectbox(
            "Jenjang Pendidikan", grade_options,
            index=grade_options.index(st.session_state["filter_grade"])
            if st.session_state["filter_grade"] in grade_options else 0,
            key="filter_grade",
        )
        selected_program = st.selectbox(
            "Program", program_options,
            index=program_options.index(st.session_state["filter_program"])
            if st.session_state["filter_program"] in program_options else 0,
            key="filter_program",
        )
        selected_class = st.selectbox(
            "Kelas", class_options,
            index=class_options.index(st.session_state["filter_class"])
            if st.session_state["filter_class"] in class_options else 0,
            key="filter_class",
        )
        submitted = st.form_submit_button(
            "Terapkan Filter",
            type="primary",
            use_container_width=True,
        )

    # Callback updates widget state before the next rerun.
    st.sidebar.button(
        "↺ Reset Filter",
        use_container_width=True,
        on_click=reset_filter_state,
        key="reset_filters_button",
    )

    if submitted:
        st.session_state["filter_error"] = None
        validated_range, validation_error = validate_date_range(start_date, end_date)
        if validation_error:
            st.session_state["filter_error"] = validation_error
        elif validated_range is not None:
            parsed_start, parsed_end = validated_range
            st.session_state["applied_filters"] = {
                "start": parsed_start,
                "end": parsed_end,
                "jenjang": selected_grade,
                "program": selected_program,
                "kelas": selected_class,
            }

    # A dimension selection is considered applied only after the form submit.
    applied = st.session_state.get("applied_filters")
    error = st.session_state.get("filter_error")
    st.sidebar.markdown("---")
    st.sidebar.caption(
        f"Rentang data sesi: {sessions['tanggal'].min():%d %b %Y} – "
        f"{sessions['tanggal'].max():%d %b %Y}"
    )
    qc = data["qc_summary"]
    return page, applied, error


# ---------------------------------------------------------------------
# 10. MAIN APP
# ---------------------------------------------------------------------
def main() -> None:
    if not hasattr(st, "plotly_chart"):
        st.error("Versi Streamlit yang terpasang belum menyediakan st.plotly_chart. Silakan perbarui Streamlit.")
        st.stop()

    if not DATA_FILE.exists():
        st.error(
            f"Dataset tidak ditemukan di `{DATA_FILE}`. "
            "Letakkan file NextGen_Dataset.xlsx di folder `data/`."
        )
        st.stop()

    try:
        workbook = load_workbook_data(str(DATA_FILE), DATA_FILE.stat().st_mtime)
        analytics = prepare_analytics(workbook)
    except FileNotFoundError as exc:
        st.error(str(exc))
        st.stop()
    except (ValueError, KeyError, OSError, ImportError) as exc:
        st.error(f"Gagal membaca atau memvalidasi workbook: {exc}")
        st.stop()

    page, filters, filter_error = build_sidebar(analytics)
    if filter_error:
        st.error(filter_error)

    try:
        views = apply_all_filters(analytics, filters)
    except (ValueError, TypeError, KeyError) as exc:
        st.error(f"Filter tidak dapat diterapkan: {exc}")
        st.stop()

    no_activity = views["sessions"].empty and views["facts"].empty and views["registrations"].empty
    if no_activity:
        st.info(
            "Tidak ada data aktivitas pada periode dan filter yang dipilih. "
            "Data master tetap ditampilkan pada halaman yang relevan."
        )

    if page == "Ringkasan":
        page_summary(analytics, views, filters)
    elif page == "Siswa & Program":
        page_students_programs(analytics, views, filters)
    elif page == "Analisis Presensi":
        page_attendance(analytics, views, filters)
    elif page == "Performa Pembelajaran":
        page_learning_performance(analytics, views, filters)
    elif page == "Tutor & Jadwal":
        page_tutors_schedule(analytics, views, filters)

    st.markdown("---")
    st.markdown(
        """
        <div style="text-align: center; color: #64748B; font-size: 14px;">
            NextGen Analytics · A26-CS009 · Streamlit 1.66.1
        </div>
        """,
        unsafe_allow_html=True,
    )


if __name__ == "__main__":
    main()

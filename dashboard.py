from __future__ import annotations

import datetime as dt
import itertools
import math
from pathlib import Path
from typing import Any

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import plotly.graph_objects as go
import seaborn as sns
import streamlit as st


# =====================================================================
# 1. APP CONFIGURATION
# =====================================================================
st.set_page_config(
    page_title="NextGen Business Dashboard",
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
    "green": "#2E9B67",
    "red": "#D9534F",
    "blue": "#4C78A8",
    "purple": "#8172B2",
    "text": "#1F2937",
    "muted": "#64748B",
    "grid": "#E8EDF4",
    "present": "#2E9B67",
    "sick": "#F2B84B",
    "permission": "#4C78A8",
    "absent": "#D9534F",
}

CHART_COLORS = [
    COLORS["primary"], COLORS["teal"], COLORS["amber"],
    COLORS["blue"], COLORS["red"], COLORS["purple"],
]
ATTENDANCE_COLORS = {
    "hadir": COLORS["present"],
    "sakit": COLORS["sick"],
    "izin": COLORS["permission"],
    "alpha": COLORS["absent"],
}
ATTENDANCE_ORDER = ["hadir", "sakit", "izin", "alpha"]
STUDENT_STATUS_ORDER = ["aktif", "berhenti", "selesai_modul"]
ENROLLMENT_STATUS_ORDER = ["aktif", "berhenti", "selesai_modul"]
GRADE_ORDER = ["TK/PAUD", "SD", "SMP", "SMA"]
DAY_ORDER = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu"]
SCHEDULE_PRIORITY = ["terkonfirmasi", "sesuai_jurnal"]
MONTH_NAMES = [
    "Jan", "Feb", "Mar", "Apr", "Mei", "Jun",
    "Jul", "Agu", "Sep", "Okt", "Nov", "Des",
]

st.markdown(
    """
    <style>
      .stApp { background: var(--background-color); }
      [data-testid="stSidebar"] {
        border-right: 1px solid var(--secondary-background-color);
      }
      .ng-brand {
        padding: 7px 0 15px 0;
        border-bottom: 1px solid var(--secondary-background-color);
        margin-bottom: 14px;
      }
      .ng-brand-title {
        color: var(--text-color);
        font-size: 1.2rem;
        font-weight: 800;
        letter-spacing: -0.03em;
      }
      .ng-brand-sub {
        color: #64748B;
        font-size: 0.76rem;
        margin-top: 3px;
      }
      .ng-kicker {
        color: #2457C5;
        font-weight: 750;
        font-size: 0.72rem;
        text-transform: uppercase;
        letter-spacing: 0.09em;
        margin-bottom: 2px;
      }
      .ng-section-note {
        color: #64748B;
        font-size: 0.84rem;
      }
      .ng-footer {
        text-align: center;
        color: #64748B;
        font-size: 0.82rem;
        padding: 9px 0 4px 0;
      }
      div[data-testid="stMetric"] {
        border: 1px solid var(--secondary-background-color);
        border-radius: 13px;
        padding: 13px 15px;
        background: var(--secondary-background-color);
      }
      div[data-testid="stMetricLabel"] p { font-size: 0.82rem; }
      div[data-testid="stMetricValue"] { font-weight: 750; }
      .stButton button, .stFormSubmitButton button { border-radius: 9px; }
    </style>
    """,
    unsafe_allow_html=True,
)


# =====================================================================
# 2. WORKBOOK LOADING AND DATA VALIDATION
# =====================================================================
REQUIRED_COLUMNS: dict[str, list[str]] = {
    "tutor": ["tutor_id", "nama_tutor"],
    "mata_pelajaran": ["kode_mapel", "nama_mapel", "kategori_mapel"],
    "kelas": [
        "kode_kelas", "program", "tipe_layanan", "kategori_mapel",
        "jenjang_target", "tutor_utama_id", "tutor_pendamping_id",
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
REFERENCE_SHEETS = ["README", "data_dictionary", "perlu_konfirmasi", "qc_report"]


@st.cache_data(show_spinner=False)
def load_workbook_data(file_path: str, modified_at: float) -> dict[str, pd.DataFrame]:
    """Load all workbook sheets. The source workbook is never modified."""
    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(
            f"Dataset tidak ditemukan: {path}. Pastikan workbook berada di folder data/."
        )

    sheets = pd.read_excel(path, sheet_name=None, engine="openpyxl")
    if not sheets:
        raise ValueError("Workbook tidak memiliki sheet yang dapat dibaca.")

    missing_sheets = [name for name in [*REQUIRED_COLUMNS, *REFERENCE_SHEETS] if name not in sheets]
    if missing_sheets:
        raise ValueError(f"Sheet wajib tidak ditemukan: {missing_sheets}")

    dictionary_required = {"tabel", "kolom", "tipe_sql", "kunci", "keterangan"}
    missing_dictionary = dictionary_required - set(sheets["data_dictionary"].columns)
    if missing_dictionary:
        raise ValueError(
            "Struktur data_dictionary tidak sesuai. Kolom yang hilang: "
            f"{sorted(missing_dictionary)}"
        )

    for sheet_name, required in REQUIRED_COLUMNS.items():
        missing = [c for c in required if c not in sheets[sheet_name].columns]
        if missing:
            raise ValueError(
                f"Kolom wajib pada sheet '{sheet_name}' tidak ditemukan: {missing}"
            )

    return sheets


def parse_minutes(value: Any) -> float:
    """Convert Excel time/string values to minutes after midnight."""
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


def parse_grade_targets(value: Any) -> list[str]:
    if value is None or pd.isna(value):
        return []
    mapping = {"Pra-sekolah/TK": "TK/PAUD", "Preschool": "TK/PAUD", "TK": "TK/PAUD"}
    return [mapping.get(part.strip(), part.strip()) for part in str(value).split(",") if part.strip()]


def class_matches_grade(target: Any, grade: str) -> bool:
    if grade == "Semua":
        return True
    return grade in parse_grade_targets(target)


def prepare_analytics(sheets: dict[str, pd.DataFrame]) -> dict[str, Any]:
    """Prepare dimensions and fact tables with validated join grain."""
    data = {name: frame.copy() for name, frame in sheets.items()}

    date_columns = {
        "sesi": ["tanggal"],
        "pendaftaran": ["tgl_masuk", "bulan_berhenti"],
        "siswa": ["tgl_pertama_masuk"],
    }
    for table, columns in date_columns.items():
        for column in columns:
            if column in data[table].columns:
                data[table][column] = pd.to_datetime(data[table][column], errors="coerce")

    data["presensi"]["nilai"] = pd.to_numeric(data["presensi"]["nilai"], errors="coerce")

    dim_student = data["siswa"][
        ["student_code", "jenjang", "kelas_label", "status_siswa", "tgl_pertama_masuk"]
    ].copy()
    dim_class = data["kelas"][
        [
            "kode_kelas", "program", "tipe_layanan", "kategori_mapel", "jenjang_target",
            "tutor_utama_id", "tutor_pendamping_id",
        ]
    ].copy()
    dim_subject = data["mata_pelajaran"][
        ["kode_mapel", "nama_mapel", "kategori_mapel"]
    ].copy()
    dim_tutor = data["tutor"][ ["tutor_id", "nama_tutor"] ].copy()
    dim_session = data["sesi"][
        ["sesi_id", "kode_kelas", "tanggal", "jam_mulai", "jam_selesai", "tutor_id", "jenis_sesi"]
    ].copy()

    # Grain: one row per presensi_id.
    fact = (
        data["presensi"][
            ["presensi_id", "sesi_id", "student_code", "kode_mapel", "status_kehadiran", "nilai"]
        ]
        .merge(dim_session, on="sesi_id", how="left", validate="many_to_one")
        .merge(dim_student.drop(columns=["tgl_pertama_masuk"]), on="student_code", how="left", validate="many_to_one")
        .merge(
            dim_class[["kode_kelas", "program", "tipe_layanan", "kategori_mapel"]],
            on="kode_kelas", how="left", validate="many_to_one",
        )
        .merge(dim_subject, on="kode_mapel", how="left", validate="many_to_one", suffixes=("", "_mapel"))
        .merge(dim_tutor, on="tutor_id", how="left", validate="many_to_one")
    )
    if len(fact) != len(data["presensi"]):
        raise ValueError("Validasi join presensi gagal: jumlah baris berubah setelah join.")
    if fact["presensi_id"].duplicated().any():
        raise ValueError("Join presensi menghasilkan presensi_id duplikat.")
    required_fact = [
        "tanggal", "kode_kelas", "jenjang", "program", "nama_mapel", "nama_tutor",
    ]
    if fact[required_fact].isna().any().any():
        missing_counts = fact[required_fact].isna().sum()
        raise ValueError(
            "Ada relasi presensi yang tidak menemukan data induk. Periksa relasi workbook: "
            f"{missing_counts[missing_counts.gt(0)].to_dict()}"
        )

    day_map = {
        0: "Senin", 1: "Selasa", 2: "Rabu", 3: "Kamis",
        4: "Jumat", 5: "Sabtu", 6: "Minggu",
    }
    fact["bulan"] = fact["tanggal"].dt.to_period("M").astype(str)
    fact["hari"] = fact["tanggal"].dt.dayofweek.map(day_map)
    fact["is_hadir"] = fact["status_kehadiran"].eq("hadir").astype(int)

    # Grain: one row per sesi_id.
    session_fact = (
        data["sesi"].copy()
        .merge(
            dim_class[["kode_kelas", "program", "tipe_layanan", "jenjang_target"]],
            on="kode_kelas", how="left", validate="many_to_one",
        )
        .merge(dim_tutor, on="tutor_id", how="left", validate="many_to_one")
    )
    if len(session_fact) != len(data["sesi"]) or session_fact["sesi_id"].duplicated().any():
        raise ValueError("Validasi sesi gagal: sesi_id terduplikasi atau jumlah baris berubah.")
    session_fact["mulai_menit"] = session_fact["jam_mulai"].map(parse_minutes)
    session_fact["selesai_menit"] = session_fact["jam_selesai"].map(parse_minutes)
    session_fact["durasi_jam"] = (
        session_fact["selesai_menit"] - session_fact["mulai_menit"]
    ) / 60
    session_fact.loc[session_fact["durasi_jam"] < 0, "durasi_jam"] += 24

    # Grain: one row per enrollment_id.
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
        raise ValueError("Validasi pendaftaran gagal: jumlah baris berubah setelah join.")
    if registration_fact["enrollment_id"].duplicated().any():
        raise ValueError("Join pendaftaran menghasilkan enrollment_id duplikat.")

    # Weekly master schedule; not a daily activity table.
    schedule = data["jadwal"].copy()
    schedule["mulai_menit"] = schedule["jam_mulai"].map(parse_minutes)
    schedule["selesai_menit"] = schedule["jam_selesai"].map(parse_minutes)

    qc = data.get("qc_report", pd.DataFrame())
    qc_violations = (
        pd.to_numeric(qc.get("pelanggaran", pd.Series(dtype=float)), errors="coerce")
        .fillna(0).sum()
    )
    qc_summary = {"checks": int(len(qc)), "violations": int(qc_violations)}

    return {
        "sheets": data,
        "fact": fact,
        "session_fact": session_fact,
        "registration_fact": registration_fact,
        "dim_student": dim_student,
        "dim_class": dim_class,
        "dim_tutor": dim_tutor,
        "dim_subject": dim_subject,
        "schedule": schedule,
        "qc_summary": qc_summary,
    }


# =====================================================================
# 3. FILTERING AND BUSINESS METRICS
# =====================================================================
def filter_date_range(
    frame: pd.DataFrame,
    date_column: str,
    start: dt.date | None,
    end: dt.date | None,
) -> pd.DataFrame:
    result = frame.copy()
    if start is None and end is None:
        return result
    date_values = pd.to_datetime(result[date_column], errors="coerce")
    mask = date_values.notna()
    if start is not None:
        mask &= date_values.ge(pd.Timestamp(start))
    if end is not None:
        mask &= date_values.le(pd.Timestamp(end))
    return result.loc[mask].copy()


def apply_dimensions(
    frame: pd.DataFrame,
    filters: dict[str, Any],
    class_column: str = "kode_kelas",
) -> pd.DataFrame:
    result = frame.copy()
    if filters["program"] != "Semua" and "program" in result.columns:
        result = result[result["program"].eq(filters["program"])]
    if filters["kelas"] != "Semua" and class_column in result.columns:
        result = result[result[class_column].eq(filters["kelas"])]
    if filters["jenjang"] != "Semua" and "jenjang" in result.columns:
        result = result[result["jenjang"].eq(filters["jenjang"])]
    return result


def apply_all_filters(data: dict[str, Any], filters: dict[str, Any]) -> dict[str, pd.DataFrame]:
    classes = data["dim_class"].copy()
    if filters["program"] != "Semua":
        classes = classes[classes["program"].eq(filters["program"])]
    if filters["kelas"] != "Semua":
        classes = classes[classes["kode_kelas"].eq(filters["kelas"])]
    if filters["jenjang"] != "Semua":
        classes = classes[
            classes["jenjang_target"].map(lambda value: class_matches_grade(value, filters["jenjang"]))
        ]
    selected_class_codes = set(classes["kode_kelas"].dropna())

    sessions = filter_date_range(data["session_fact"], "tanggal", filters["start"], filters["end"])
    sessions = sessions[sessions["kode_kelas"].isin(selected_class_codes)]

    facts = filter_date_range(data["fact"], "tanggal", filters["start"], filters["end"])
    facts = apply_dimensions(facts, filters)

    registrations = filter_date_range(
        data["registration_fact"], "tgl_masuk", filters["start"], filters["end"]
    )
    registrations = apply_dimensions(registrations, filters)

    # Master students are not period-filtered. Program/class membership is
    # derived from all registrations to avoid changing master counts by dates.
    students = data["dim_student"].copy()
    if filters["jenjang"] != "Semua":
        students = students[students["jenjang"].eq(filters["jenjang"])]
    if filters["program"] != "Semua" or filters["kelas"] != "Semua":
        all_registrations = data["registration_fact"].copy()
        if filters["program"] != "Semua":
            all_registrations = all_registrations[all_registrations["program"].eq(filters["program"])]
        if filters["kelas"] != "Semua":
            all_registrations = all_registrations[all_registrations["kode_kelas"].eq(filters["kelas"])]
        if filters["jenjang"] != "Semua":
            all_registrations = all_registrations[all_registrations["jenjang"].eq(filters["jenjang"])]
        students = students[students["student_code"].isin(all_registrations["student_code"].unique())]

    weekly_schedule = data["schedule"].copy()
    weekly_schedule = weekly_schedule[
        weekly_schedule["jenis_jadwal"].astype(str).str.lower().eq("utama")
    ]
    weekly_schedule = weekly_schedule[weekly_schedule["kode_kelas"].isin(selected_class_codes)]

    return {
        "classes": classes,
        "students": students,
        "sessions": sessions,
        "facts": facts,
        "registrations": registrations,
        "weekly_schedule": weekly_schedule,
    }


def attendance_rate(frame: pd.DataFrame) -> float:
    if frame.empty:
        return 0.0
    denominator = frame["status_kehadiran"].isin(ATTENDANCE_ORDER).sum()
    if denominator == 0:
        return 0.0
    numerator = frame["status_kehadiran"].eq("hadir").sum()
    return float(numerator / denominator * 100)


def status_counts(frame: pd.DataFrame) -> pd.Series:
    return frame["status_kehadiran"].value_counts().reindex(ATTENDANCE_ORDER, fill_value=0)


def month_summary(frame: pd.DataFrame) -> pd.DataFrame:
    columns = ["bulan", "total_presensi", "hadir", "persen_hadir", "siswa_tercatat"]
    if frame.empty:
        return pd.DataFrame(columns=columns)
    result = (
        frame.groupby("bulan", as_index=False)
        .agg(
            total_presensi=("presensi_id", "nunique"),
            hadir=("is_hadir", "sum"),
            siswa_tercatat=("student_code", "nunique"),
        )
        .sort_values("bulan")
    )
    result["persen_hadir"] = np.where(
        result["total_presensi"].gt(0),
        result["hadir"] / result["total_presensi"] * 100,
        0.0,
    )
    return result


def enrollment_month_summary(frame: pd.DataFrame) -> pd.DataFrame:
    if frame.empty:
        return pd.DataFrame(columns=["bulan", "pendaftaran"])
    work = frame.copy()
    work["bulan"] = work["tgl_masuk"].dt.to_period("M").astype(str)
    return (
        work.groupby("bulan", as_index=False)
        .agg(pendaftaran=("enrollment_id", "nunique"))
        .sort_values("bulan")
    )


def format_month(value: str) -> str:
    try:
        year, month = value.split("-")
        return f"{MONTH_NAMES[int(month) - 1]} {year}"
    except (ValueError, IndexError):
        return value


def month_recap(frame: pd.DataFrame) -> pd.DataFrame:
    if frame.empty:
        return pd.DataFrame()
    recap = (
        frame.groupby(["kode_kelas", "program", "tipe_layanan", "bulan"], as_index=False)
        .agg(
            total_presensi=("presensi_id", "nunique"),
            siswa_tercatat=("student_code", "nunique"),
        )
    )
    status_wide = pd.crosstab(
        [frame["kode_kelas"], frame["bulan"]], frame["status_kehadiran"]
    ).reset_index()
    recap = recap.merge(status_wide, on=["kode_kelas", "bulan"], how="left")
    for status in ATTENDANCE_ORDER:
        if status not in recap.columns:
            recap[status] = 0
    recap["persen_hadir"] = np.where(
        recap["total_presensi"].gt(0), recap["hadir"] / recap["total_presensi"] * 100, 0
    )
    recap["bulan_label"] = recap["bulan"].map(format_month)
    return recap.sort_values(["bulan", "kode_kelas"], ascending=[False, True])


def validate_date_range(start: Any, end: Any) -> tuple[tuple[dt.date | None, dt.date | None] | None, str | None]:
    try:
        parsed_start = None if start is None else pd.to_datetime(start, errors="raise").date()
        parsed_end = None if end is None else pd.to_datetime(end, errors="raise").date()
        if parsed_start is not None and parsed_end is not None and parsed_start > parsed_end:
            return None, "Start Date tidak boleh lebih besar daripada End Date."
        return (parsed_start, parsed_end), None
    except (TypeError, ValueError, OverflowError):
        return None, "Format tanggal tidak valid. Silakan pilih ulang tanggal."


# =====================================================================
# 4. VISUALIZATION HELPERS
# =====================================================================
def style_figure(
    fig: go.Figure,
    height: int = 350,
    show_legend: bool = False,
    horizontal: bool = False,
) -> go.Figure:
    fig.update_layout(
        height=height,
        template="plotly_white",
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font={"family": "Arial, sans-serif", "color": COLORS["text"], "size": 12},
        margin={"l": 55 if horizontal else 45, "r": 25, "t": 28, "b": 55},
        legend={"orientation": "h", "yanchor": "bottom", "y": 1.02, "xanchor": "right", "x": 1},
        showlegend=show_legend,
        hoverlabel={"bgcolor": "white", "font": {"color": COLORS["text"]}},
    )
    fig.update_xaxes(showgrid=True, gridcolor=COLORS["grid"], zeroline=False, automargin=True)
    fig.update_yaxes(showgrid=True, gridcolor=COLORS["grid"], zeroline=False, automargin=True)
    return fig


def render_chart(title: str, fig: go.Figure, key: str, caption: str | None = None, height: int | None = None) -> None:
    st.markdown(f"**{title}**")
    if caption:
        st.caption(caption)
    st.plotly_chart(
        fig,
        use_container_width=True,
        key=key,
        config={"displaylogo": False, "responsive": True},
        theme="streamlit",
    )


def bar_figure(
    labels: list[str],
    values: list[float],
    name: str,
    color: str = COLORS["primary"],
    horizontal: bool = False,
    suffix: str = "",
    height: int | None = None,
    text_format: str = ",.0f",
) -> go.Figure:
    fig = go.Figure()
    if horizontal:
        fig.add_trace(go.Bar(
            x=values, y=labels, orientation="h", name=name,
            marker_color=color, text=[f"{v:{text_format}}{suffix}" for v in values],
            textposition="outside", cliponaxis=False,
            hovertemplate=f"<b>%{{y}}</b><br>{name}: %{{x:{text_format}}}{suffix}<extra></extra>",
        ))
    else:
        fig.add_trace(go.Bar(
            x=labels, y=values, name=name,
            marker_color=color, text=[f"{v:{text_format}}{suffix}" for v in values],
            textposition="outside", cliponaxis=False,
            hovertemplate=f"<b>%{{x}}</b><br>{name}: %{{y:{text_format}}}{suffix}<extra></extra>",
        ))
    if suffix == "%":
        if horizontal:
            fig.update_xaxes(range=[0, max(values, default=0) * 1.22 if max(values, default=0) else 1], ticksuffix="%")
        else:
            fig.update_yaxes(range=[0, max(values, default=0) * 1.22 if max(values, default=0) else 1], ticksuffix="%")
    else:
        if horizontal:
            fig.update_xaxes(range=[0, max(values, default=0) * 1.2 if max(values, default=0) else 1], rangemode="tozero")
        else:
            fig.update_yaxes(range=[0, max(values, default=0) * 1.2 if max(values, default=0) else 1], rangemode="tozero")
    if horizontal:
        fig.update_yaxes(autorange="reversed")
    return style_figure(fig, height=height or max(310, len(labels) * 36 + 90), horizontal=horizontal)


def line_figure(
    labels: list[str], values: list[float], name: str,
    percent: bool = False, color: str = COLORS["primary"],
) -> go.Figure:
    fig = go.Figure(go.Scatter(
        x=labels, y=values, mode="lines+markers", name=name,
        line={"color": color, "width": 3, "shape": "spline"},
        marker={"color": color, "size": 8},
        hovertemplate=("<b>%{x}</b><br>" + name + ": %{y:.1f}%<extra></extra>")
        if percent else "<b>%{x}</b><br>" + name + ": %{y:,.0f}<extra></extra>",
    ))
    if percent:
        fig.update_yaxes(range=[0, 100], ticksuffix="%")
    else:
        fig.update_yaxes(rangemode="tozero")
    return style_figure(fig, height=350)


def donut_figure(counts: pd.Series, title: str = "Status") -> go.Figure:
    labels = [str(label).title() for label, value in counts.items() if int(value) > 0]
    values = [int(value) for value in counts.values if int(value) > 0]
    color_lookup = {
        "Hadir": COLORS["present"], "Sakit": COLORS["sick"],
        "Izin": COLORS["permission"], "Alpha": COLORS["absent"],
    }
    fig = go.Figure(go.Pie(
        labels=labels,
        values=values,
        hole=0.62,
        sort=False,
        marker={"colors": [color_lookup.get(label, COLORS["primary"]) for label in labels]},
        textinfo="percent+label",
        hovertemplate="<b>%{label}</b><br>%{value:,} catatan<br>%{percent}<extra></extra>",
    ))
    fig.update_layout(annotations=[{
        "text": f"{sum(values):,}<br><span style='font-size:11px'>Catatan</span>",
        "x": 0.5, "y": 0.5, "showarrow": False,
        "font": {"size": 18, "color": COLORS["navy"]},
    }])
    return style_figure(fig, height=350, show_legend=True)


def stacked_bar_figure(
    frame: pd.DataFrame,
    category: str,
    statuses: list[str],
    status_colors: dict[str, str],
    horizontal: bool = False,
    total_label: bool = False,
    height: int | None = None,
) -> go.Figure:
    if frame.empty:
        return style_figure(go.Figure(), height=height or 330)
    fig = go.Figure()
    categories = frame[category].astype(str).tolist()
    for status in statuses:
        vals = pd.to_numeric(frame[status], errors="coerce").fillna(0).astype(int).tolist()
        if horizontal:
            fig.add_trace(go.Bar(
                name=status.replace("_", " ").title(), x=vals, y=categories,
                orientation="h", marker_color=status_colors[status],
                hovertemplate=f"<b>%{{y}}</b><br>{status}: %{{x:,}}<extra></extra>",
            ))
        else:
            fig.add_trace(go.Bar(
                name=status.replace("_", " ").title(), x=categories, y=vals,
                marker_color=status_colors[status],
                hovertemplate=f"<b>%{{x}}</b><br>{status}: %{{y:,}}<extra></extra>",
            ))
    fig.update_layout(barmode="stack")
    totals = frame[statuses].sum(axis=1).astype(int).tolist()
    if total_label:
        for category_value, total in zip(categories, totals):
            if horizontal:
                fig.add_annotation(
                    x=total, y=category_value, text=f"{total:,}", showarrow=False,
                    xanchor="left", xshift=7, font={"size": 11, "color": COLORS["text"]},
                )
            else:
                fig.add_annotation(
                    x=category_value, y=total, text=f"{total:,}", showarrow=False,
                    yanchor="bottom", yshift=7, font={"size": 11, "color": COLORS["text"]},
                )
        max_total = max(totals, default=0)
        if horizontal:
            fig.update_xaxes(range=[0, max_total * 1.2 if max_total else 1])
        else:
            fig.update_yaxes(range=[0, max_total * 1.18 if max_total else 1])
    if horizontal:
        fig.update_yaxes(autorange="reversed")
    return style_figure(fig, height=height or max(330, len(categories) * 42 + 120), show_legend=True, horizontal=horizontal)


def no_data(message: str = "Tidak ada data untuk filter yang dipilih.") -> None:
    st.info(message)


def page_header(kicker: str, title: str, description: str) -> None:
    st.markdown(f'<div class="ng-kicker">{kicker}</div>', unsafe_allow_html=True)
    st.title(title)
    st.caption(description)


def page_context(filters: dict[str, Any]) -> None:
    start, end = filters["start"], filters["end"]
    if start is None and end is None:
        period = "Seluruh periode dataset"
    elif start is not None and end is not None:
        period = f"{start:%d %b %Y} – {end:%d %b %Y}"
    elif start is not None:
        period = f"Mulai {start:%d %b %Y} hingga akhir data"
    else:
        period = f"Awal data hingga {end:%d %b %Y}"
    dimensions = [
        f"Jenjang: {filters['jenjang']}" if filters["jenjang"] != "Semua" else None,
        f"Program: {filters['program']}" if filters["program"] != "Semua" else None,
        f"Kelas: {filters['kelas']}" if filters["kelas"] != "Semua" else None,
    ]
    suffix = " · ".join(value for value in dimensions if value) or "Semua kategori"
    st.caption(f"Periode: {period} · {suffix}")


def metric_grid(items: list[tuple[str, str, str]]) -> None:
    columns = st.columns(len(items))
    for column, (label, value, help_text) in zip(columns, items):
        with column:
            st.metric(label=label, value=value, help=help_text)


# =====================================================================
# 5. BUSINESS DASHBOARD — RINGKASAN
# =====================================================================
def page_business_overview(data: dict[str, Any], views: dict[str, pd.DataFrame], filters: dict[str, Any]) -> None:
    page_header(
        "Business Overview",
        "Ringkasan Bisnis",
        "Gambaran kondisi siswa, kelas, pendaftaran, dan kehadiran NextGen.",
    )
    page_context(filters)

    students = views["students"]
    classes = views["classes"]
    sessions = views["sessions"]
    facts = views["facts"]
    registrations = views["registrations"]

    total_students = int(students["student_code"].nunique())
    active_students = int(students.loc[students["status_siswa"].eq("aktif"), "student_code"].nunique())
    total_classes = int(classes["kode_kelas"].nunique())
    attendance_pct = attendance_rate(facts)
    new_enrollments = int(registrations["enrollment_id"].nunique())

    metric_grid([
        ("Siswa Aktif / Total", f"{active_students:,} / {total_students:,}", "Siswa aktif dan total siswa unik pada tabel master sesuai filter dimensi."),
        ("Total Kelas", f"{total_classes:,}", "Jumlah kelas terdaftar pada tabel master; workbook tidak memiliki status aktif kelas."),
        ("Rata-rata Kehadiran", f"{attendance_pct:.1f}%", "Presensi hadir dibagi seluruh catatan hadir, sakit, izin, dan alpha."),
        ("Pendaftaran pada Periode", f"{new_enrollments:,}", "Jumlah enrollment_id unik berdasarkan tanggal pendaftaran."),
    ])
    st.caption(
        f"Aktivitas pada filter: {sessions['sesi_id'].nunique():,} sesi pembelajaran · "
        f"{facts['presensi_id'].nunique():,} catatan presensi."
    )

    st.divider()
    left, right = st.columns(2)
    with left:
        if facts.empty:
            no_data("Belum ada catatan presensi untuk menghitung tingkat kehadiran per program.")
        else:
            by_program = (
                facts.groupby("program", as_index=False)
                .agg(total=("presensi_id", "nunique"), hadir=("is_hadir", "sum"))
            )
            by_program["rate"] = np.where(by_program["total"].gt(0), by_program["hadir"] / by_program["total"] * 100, 0)
            by_program = by_program.sort_values("rate", ascending=True)
            fig = bar_figure(
                by_program["program"].tolist(), by_program["rate"].round(1).tolist(),
                "Tingkat Kehadiran", color=COLORS["primary"], suffix="%", height=355,
                text_format=".1f",
            )
            fig.update_yaxes(range=[0, 110], ticksuffix="%")
            fig.update_layout(margin={"l": 42, "r": 32, "t": 25, "b": 65})
            render_chart(
                "Tingkat Kehadiran Siswa per Program", fig,
                key="business_attendance_by_program",
                caption="Persentase presensi hadir terhadap seluruh catatan presensi pada tiap program.",
            )
    with right:
        if facts.empty:
            no_data("Belum ada catatan status kehadiran untuk ditampilkan.")
        else: 
            attendance_counts = status_counts(facts)

            labels = [
                str(label).title()
                for label, value in attendance_counts.items()
                if int(value) > 0
            ]

            values = [
                int(value)
                for value in attendance_counts.values
                if int(value) > 0
            ]

            color_lookup = {
                "Hadir": COLORS["present"],
                "Sakit": COLORS["sick"],
                "Izin": COLORS["permission"],
                "Alpha": COLORS["absent"],
            }

            fig = go.Figure(
                go.Pie(
                    labels=labels,
                    values=values,
                    hole=0,
                    sort=False,

                    # Posisi dan ukuran pie chart.
                    domain={
                        "x": [0.02, 0.68],
                        "y": [0.05, 0.95],
                    },

                    # Persentase di dalam irisan.
                    textinfo="percent",
                    textposition="inside",
                    insidetextorientation="horizontal",
                    textfont={
                        "size": 13,
                        "color": "white",
                    },
                    insidetextfont={"color": "white"},

                    # Warna dan batas antaririsan.
                    marker={
                        "colors": [
                            color_lookup.get(label, COLORS["primary"])
                            for label in labels
                        ],
                        "line": {
                            "color": "white",
                            "width": 2,
                        },
                    },

                    # Sedikit jarak antaririsan.
                    pull=[0.015] * len(labels),

                    hovertemplate=(
                        "<b>%{label}</b><br>"
                        "Jumlah: %{value:,}<br>"
                        "Persentase: %{percent}"
                        "<extra></extra>"
                    ),
                )
            )

            fig = style_figure(fig, height=380, show_legend=True)

            fig.update_layout(
                margin={
                    "l": 15,
                    "r": 20,
                    "t": 20,
                    "b": 20,
                },

                # Legenda di kanan atas dengan jarak dari tepi.
                legend={
                    "orientation": "v",
                    "x": 0.74,
                    "y": 0.82,
                    "xanchor": "left",
                    "yanchor": "top",
                    "font": {
                        "size": 12,
                        "color": COLORS["text"],
                    },
                    "bgcolor": "rgba(0,0,0,0)",
                    "borderwidth": 0,
                    "itemsizing": "constant",
                    "traceorder": "normal",
                },

                showlegend=True,
            )

            fig.update_traces(
                sort=False,
                selector=dict(type="pie"),
            )

            render_chart(
                "Persentase Status Kehadiran Siswa",
                fig,
                key="business_attendance_status_pie",
                caption="Distribusi persentase catatan hadir, izin, sakit, dan alpha.",
            )


    left, right = st.columns(2)
    with left:
        if students.empty:
            no_data("Tidak ada siswa untuk filter dimensi yang dipilih.")
        else:
            active_by_grade = (
                students[students["status_siswa"].eq("aktif")]
                .groupby("jenjang")["student_code"].nunique()
                .reindex(GRADE_ORDER, fill_value=0)
            )
            fig = bar_figure(
                active_by_grade.index.tolist(), active_by_grade.astype(int).tolist(),
                "Siswa aktif", color=COLORS["teal"], height=345,
            )
            render_chart(
                "Jumlah Siswa Aktif per Jenjang Pendidikan", fig,
                key="business_active_students_by_grade",
            )
    with right:
        if facts.empty:
            no_data("Belum ada data presensi untuk tren bulanan.")
        else:
            monthly = month_summary(facts)
            fig = line_figure(
                [format_month(v) for v in monthly["bulan"].tolist()],
                monthly["persen_hadir"].round(1).tolist(),
                "Tingkat Kehadiran", percent=True,
            )
            render_chart(
                "Tren Kehadiran Siswa per Bulan", fig,
                key="business_monthly_attendance_trend",
                caption="Perkembangan persentase kehadiran berdasarkan tanggal sesi pembelajaran.",
            )

    st.divider()
    if registrations.empty:
        no_data("Tidak ada pendaftaran pada rentang tanggal dan filter yang dipilih.")
    else:
        enrollment_status = (
            registrations.pivot_table(
                index="program", columns="status", values="enrollment_id",
                aggfunc="nunique", fill_value=0,
            )
            .reindex(columns=ENROLLMENT_STATUS_ORDER, fill_value=0)
            .reset_index()
        )
        status_colors = {
            "aktif": COLORS["primary"],
            "berhenti": COLORS["red"],
            "selesai_modul": COLORS["green"],
        }
        fig = stacked_bar_figure(
            enrollment_status, "program", ENROLLMENT_STATUS_ORDER,
            status_colors, total_label=True, height=max(350, 60 * len(enrollment_status) + 140),
        )
        render_chart(
            "Distribusi Status Pendaftaran per Program", fig,
            key="business_enrollment_status_by_program",
        )

    st.divider()
    st.markdown("**Rekap Kehadiran Kelas per Bulan**")
    recap = month_recap(facts)
    if recap.empty:
        no_data("Belum ada rekap kehadiran kelas untuk filter yang dipilih.")
    else:
        display = recap[
            ["kode_kelas", "program", "tipe_layanan", "bulan_label", "total_presensi", "hadir", "sakit", "izin", "alpha", "persen_hadir"]
        ].rename(columns={
            "kode_kelas": "Kelas", "program": "Program", "tipe_layanan": "Tipe Layanan",
            "bulan_label": "Bulan", "total_presensi": "Total", "hadir": "Hadir",
            "sakit": "Sakit", "izin": "Izin", "alpha": "Alpha", "persen_hadir": "% Hadir",
        })
        st.dataframe(
            display.head(30),
            use_container_width=True,
            hide_index=True,
            column_config={"% Hadir": st.column_config.NumberColumn(format="%.1f%%")},
        )

# =====================================================================
# 6. STUDENTS AND ENROLLMENT
# =====================================================================
def page_students_enrollment(data: dict[str, Any], views: dict[str, pd.DataFrame], filters: dict[str, Any]) -> None:
    page_header(
        "Student & Enrollment",
        "Siswa & Pendaftaran",
        "Komposisi siswa, perkembangan pendaftaran, dan status keberlanjutan program.",
    )
    page_context(filters)
    students = views["students"]
    registrations = views["registrations"]

    left, right = st.columns(2)
    with left:
        if students.empty:
            no_data("Tidak ada siswa untuk filter yang dipilih.")
        else:
            grade_counts = students.groupby("jenjang")["student_code"].nunique().reindex(GRADE_ORDER, fill_value=0)
            fig = bar_figure(grade_counts.index.tolist(), grade_counts.astype(int).tolist(), "Siswa unik", height=340)
            render_chart("Jumlah Siswa Berdasarkan Jenjang Pendidikan", fig, key="students_total_by_grade")
    with right:
        if students.empty:
            no_data("Tidak ada siswa untuk filter yang dipilih.")
        else:
            status_frame = (
                students.pivot_table(
                    index="jenjang", columns="status_siswa", values="student_code",
                    aggfunc="nunique", fill_value=0,
                )
                .reindex(index=GRADE_ORDER, columns=STUDENT_STATUS_ORDER, fill_value=0)
                .reset_index()
            )
            fig = stacked_bar_figure(
                status_frame, "jenjang", STUDENT_STATUS_ORDER,
                {"aktif": COLORS["green"], "berhenti": COLORS["red"], "selesai_modul": COLORS["blue"]},
                total_label=True, height=355,
            )
            render_chart("Status Siswa Berdasarkan Jenjang Pendidikan", fig, key="students_status_by_grade")

    st.divider()
    if registrations.empty:
        no_data("Tidak ada pendaftaran pada periode dan filter yang dipilih.")
        return

    monthly_reg = enrollment_month_summary(registrations)
    left, right = st.columns(2)
    with left:
        fig = line_figure(
            [format_month(v) for v in monthly_reg["bulan"].tolist()],
            monthly_reg["pendaftaran"].astype(int).tolist(),
            "Pendaftaran", percent=False, color=COLORS["teal"],
        )
        render_chart(
            "Tren Pendaftaran Bulanan", fig,
            key="enrollment_monthly_trend",
            caption="Jumlah enrollment_id unik berdasarkan tanggal masuk pendaftaran.",
        )
    with right:
        status_table = (
            registrations.pivot_table(
                index="program", columns="status", values="enrollment_id",
                aggfunc="nunique", fill_value=0,
            )
            .reindex(columns=ENROLLMENT_STATUS_ORDER, fill_value=0)
            .reset_index()
        )
        fig = stacked_bar_figure(
            status_table, "program", ENROLLMENT_STATUS_ORDER,
            {"aktif": COLORS["primary"], "berhenti": COLORS["red"], "selesai_modul": COLORS["green"]},
            horizontal=True, total_label=True,
        )
        render_chart(
            "Komposisi Status Pendaftaran Berdasarkan Program", fig,
            key="enrollment_status_stacked_by_program",
            caption="Total di samping batang menunjukkan jumlah pendaftaran unik tiap program.",
        )

    stop_summary = (
        registrations.groupby("program")
        .agg(
            total_pendaftaran=("enrollment_id", "nunique"),
            pendaftaran_berhenti=("enrollment_id", lambda x: x[registrations.loc[x.index, "status"].eq("berhenti")].nunique()),
        )
        .reset_index()
    )
    stop_summary["persen_berhenti"] = np.where(
        stop_summary["total_pendaftaran"].gt(0),
        stop_summary["pendaftaran_berhenti"] / stop_summary["total_pendaftaran"] * 100,
        0.0,
    )
    stop_summary = stop_summary.sort_values("persen_berhenti", ascending=True)
    fig = bar_figure(
        stop_summary["program"].tolist(), stop_summary["persen_berhenti"].round(1).tolist(),
        "Pendaftaran berhenti", color=COLORS["amber"], horizontal=True, suffix="%",
        text_format=".1f",
    )
    render_chart(
        "Persentase Pendaftaran Berstatus Berhenti Berdasarkan Program", fig,
        key="enrollment_stop_rate_by_program",
        caption="Rasio dihitung dari pendaftaran berstatus berhenti terhadap seluruh pendaftaran pada program tersebut.",
    )


# =====================================================================
# 7. PROGRAM AND EDUCATION LEVEL
# =====================================================================
def page_program_level(data: dict[str, Any], views: dict[str, pd.DataFrame], filters: dict[str, Any]) -> None:
    page_header(
        "Program & Education Level",
        "Program & Jenjang",
        "Distribusi pendaftaran dan partisipasi mata pelajaran menurut jenjang pendidikan.",
    )
    page_context(filters)
    registrations = views["registrations"]
    selected_grades = [filters["jenjang"]] if filters["jenjang"] != "Semua" else GRADE_ORDER

    if registrations.empty:
        no_data("Tidak ada pendaftaran untuk membangun analisis program dan jenjang.")
        return

    # Grouped bar: enrollment_id unique by program and actual student grade.
    preference = (
        registrations.groupby(["program", "jenjang"])["enrollment_id"]
        .nunique()
        .unstack(fill_value=0)
        .reindex(columns=selected_grades, fill_value=0)
    )
    fig = go.Figure()
    for idx, grade in enumerate(selected_grades):
        fig.add_trace(go.Bar(
            name=grade,
            x=preference.index.tolist(),
            y=preference[grade].astype(int).tolist(),
            marker_color=CHART_COLORS[idx % len(CHART_COLORS)],
            text=preference[grade].astype(int).tolist(),
            textposition="outside",
            cliponaxis=False,
            hovertemplate=f"<b>%{{x}}</b><br>Jenjang: {grade}<br>Pendaftaran: %{{y:,}}<extra></extra>",
        ))
    fig.update_layout(barmode="group")
    fig.update_yaxes(rangemode="tozero")
    fig = style_figure(fig, height=420, show_legend=len(selected_grades) > 1)
    render_chart(
        "Jumlah Pendaftar Program Berdasarkan Jenjang", fig,
        key="program_enrollment_by_grade",
    )

    st.divider()
    # Participation by subject: infer participation from class-mapel mapping
    # and deduplicate by student + grade + subject.
    reg_link = registrations[["student_code", "kode_kelas", "jenjang"]].drop_duplicates()
    class_mapel = data["sheets"]["kode_kelas_mapel"][["kode_kelas", "kode_mapel"]].drop_duplicates()
    subjects = data["dim_subject"]
    subject_participation = (
        reg_link.merge(class_mapel, on="kode_kelas", how="inner")
        .merge(subjects[["kode_mapel", "nama_mapel"]], on="kode_mapel", how="left", validate="many_to_one")
        .dropna(subset=["nama_mapel"])
        .drop_duplicates(subset=["student_code", "jenjang", "kode_mapel"])
    )

    if subject_participation.empty:
        no_data("Relasi pendaftaran, kelas, dan mata pelajaran belum menghasilkan data partisipasi.")
    else:
        subject_matrix = (
            subject_participation.groupby(
                ["jenjang", "nama_mapel"]
            )["student_code"]
            .nunique()
            .unstack(fill_value=0)
            .reindex(index=selected_grades, fill_value=0)
        )

        subject_matrix = subject_matrix.astype(int)

        # Membuat heatmap menggunakan Plotly.
        fig = go.Figure(go.Heatmap(
            x=subject_matrix.columns.tolist(),
            y=subject_matrix.index.tolist(),
            z=subject_matrix.values.tolist(),
            text=subject_matrix.astype(str).values.tolist(),
            texttemplate="%{text}",
            textfont={"size": 12},
            colorscale="Blues",
            zmin=0,
            xgap=2,
            ygap=2,
            colorbar={"title": "Siswa unik"},
            hovertemplate=(
                "<b>Jenjang: %{y}</b><br>"
                "Mata Pelajaran: %{x}<br>"
                "Jumlah Siswa: %{z}<extra></extra>"
            ),
        ))

        fig = style_figure(fig, height=420)

        fig.update_xaxes(
            title="Mata Pelajaran",
            tickangle=-35,
            showgrid=False,
        )

        fig.update_yaxes(
            title="Jenjang Pendidikan",
            autorange="reversed",
            showgrid=False,
        )

        fig.update_layout(
            margin={"l": 65, "r": 35, "t": 30, "b": 120}
        )

        render_chart(
            "Minat Mata Pelajaran Berdasarkan Jenjang",
            fig,
            key="subject_participation_heatmap",
        )

    st.divider()
    facts = views["facts"]
    if facts.empty:
        no_data("Belum ada catatan presensi untuk melihat aktivitas mata pelajaran.")
    else:
        subject_activity = (
            facts.groupby("nama_mapel")["presensi_id"].nunique()
            .sort_values(ascending=True)
        )
        fig = bar_figure(
            subject_activity.index.tolist(), subject_activity.astype(int).tolist(),
            "Catatan presensi", color=COLORS["teal"], horizontal=True,
        )
        render_chart(
            "Aktivitas Pembelajaran Berdasarkan Mata Pelajaran", fig,
            key="subject_activity_attendance_count",
            caption="Jumlah catatan presensi yang terhubung dengan mata pelajaran pada sesi pembelajaran.",
        )


# =====================================================================
# 8. ATTENDANCE AND LEARNING PERFORMANCE
# =====================================================================
def page_attendance_learning(data: dict[str, Any], views: dict[str, pd.DataFrame], filters: dict[str, Any]) -> None:
    page_header(
        "Attendance & Learning",
        "Presensi & Pembelajaran",
        "Analisis mendalam pola kehadiran dan hasil pembelajaran siswa.",
    )
    page_context(filters)
    facts = views["facts"]
    if facts.empty:
        no_data("Belum ada catatan presensi pada periode dan filter yang dipilih.")
        return

    monthly = month_summary(facts)
    left, right = st.columns(2)
    with left:
        attendance_counts = status_counts(facts)

        labels = [
            str(label).title()
            for label, value in attendance_counts.items()
            if int(value) > 0
        ]

        values = [
            int(value)
            for value in attendance_counts.values
            if int(value) > 0
        ]

        color_lookup = {
            "Hadir": COLORS["present"],
            "Sakit": COLORS["sick"],
            "Izin": COLORS["permission"],
            "Alpha": COLORS["absent"],
        }

        fig = go.Figure(
            go.Pie(
                labels=labels,
                values=values,
                hole=0,
                sort=False,

                domain={
                    "x": [0.02, 0.68],
                    "y": [0.05, 0.95],
                },

                textinfo="percent",
                textposition="inside",
                insidetextorientation="horizontal",
                textfont={
                    "size": 13,
                    "color": "white",
                },
                insidetextfont={"color": "white"},

                marker={
                    "colors": [
                        color_lookup.get(label, COLORS["primary"])
                        for label in labels
                    ],
                    "line": {
                        "color": "white",
                        "width": 2,
                    },
                },

                pull=[0.015] * len(labels),

                hovertemplate=(
                    "<b>%{label}</b><br>"
                    "Jumlah: %{value:,}<br>"
                    "Persentase: %{percent}"
                    "<extra></extra>"
                ),
            )
        )

        fig = style_figure(fig, height=380, show_legend=True)

        fig.update_layout(
            margin={
                "l": 15,
                "r": 20,
                "t": 20,
                "b": 20,
            },

            legend={
                "orientation": "v",
                "x": 0.74,
                "y": 0.82,
                "xanchor": "left",
                "yanchor": "top",
                "font": {
                    "size": 12,
                    "color": COLORS["text"],
                },
                "bgcolor": "rgba(0,0,0,0)",
                "borderwidth": 0,
                "itemsizing": "constant",
                "traceorder": "normal",
            },

            showlegend=True,
        )

        fig.update_traces(
            sort=False,
            selector=dict(type="pie"),
        )

        render_chart(
            "Distribusi Status Presensi",
            fig,
            key="attendance_deep_status_pie",
        )
    with right:
        fig = line_figure(
            [format_month(v) for v in monthly["bulan"].tolist()],
            monthly["persen_hadir"].round(1).tolist(),
            "Tingkat Kehadiran", percent=True,
        )
        render_chart("Tren Tingkat Kehadiran per Bulan", fig, key="attendance_deep_monthly_trend")

    # Attendance by class.
    by_class = (
        facts.groupby(["kode_kelas", "program"], as_index=False)
        .agg(total=("presensi_id", "nunique"), hadir=("is_hadir", "sum"))
    )
    by_class["persen_hadir"] = np.where(by_class["total"].gt(0), by_class["hadir"] / by_class["total"] * 100, 0)
    by_class["label"] = by_class["kode_kelas"] + " · " + by_class["program"]
    by_class = by_class.sort_values("persen_hadir", ascending=True)
    fig = bar_figure(
        by_class["label"].tolist(), by_class["persen_hadir"].round(1).tolist(),
        "Tingkat Kehadiran", color=COLORS["blue"], horizontal=True, suffix="%", text_format=".1f",
    )
    render_chart("Tingkat Kehadiran Berdasarkan Kelas", fig, key="attendance_rate_by_class")

    left, right = st.columns(2)
    with left:
        by_day = (
            facts.groupby("hari", as_index=False)
            .agg(total=("presensi_id", "nunique"), hadir=("is_hadir", "sum"))
        )
        by_day["rate"] = np.where(by_day["total"].gt(0), by_day["hadir"] / by_day["total"] * 100, 0)
        by_day["hari"] = pd.Categorical(by_day["hari"], DAY_ORDER, ordered=True)
        by_day = by_day.sort_values("hari")
        fig = bar_figure(
            by_day["hari"].astype(str).tolist(), by_day["rate"].round(1).tolist(),
            "Tingkat Kehadiran", color=COLORS["primary"], suffix="%", text_format=".1f",
        )
        render_chart("Tingkat Kehadiran Berdasarkan Hari", fig, key="attendance_rate_by_day")
    with right:
        by_grade = (
            facts.groupby("jenjang", as_index=False)
            .agg(total=("presensi_id", "nunique"), hadir=("is_hadir", "sum"))
        )
        by_grade["rate"] = np.where(by_grade["total"].gt(0), by_grade["hadir"] / by_grade["total"] * 100, 0)
        by_grade["jenjang"] = pd.Categorical(by_grade["jenjang"], GRADE_ORDER, ordered=True)
        by_grade = by_grade.sort_values("jenjang")
        fig = bar_figure(
            by_grade["jenjang"].astype(str).tolist(), by_grade["rate"].round(1).tolist(),
            "Tingkat Kehadiran", color=COLORS["teal"], suffix="%", text_format=".1f",
        )
        render_chart("Tingkat Kehadiran Berdasarkan Jenjang", fig, key="attendance_rate_by_grade")

    # Distribution of student-level attendance percentage.
    by_student = (
        facts.groupby("student_code", as_index=False)
        .agg(total_presensi=("presensi_id", "nunique"), hadir=("is_hadir", "sum"))
    )
    by_student["persen_hadir"] = by_student["hadir"] / by_student["total_presensi"] * 100
    bins = [0, 10, 20, 30, 40, 50, 60, 70, 80, 90, 100.000001]
    labels = ["0–10%", ">10–20%", ">20–30%", ">30–40%", ">40–50%", ">50–60%", ">60–70%", ">70–80%", ">80–90%", ">90–100%"]
    by_student["kelompok"] = pd.cut(by_student["persen_hadir"], bins=bins, labels=labels, include_lowest=True)
    histogram = by_student["kelompok"].value_counts().reindex(labels, fill_value=0)
    fig = bar_figure(labels, histogram.astype(int).tolist(), "Siswa unik", color=COLORS["amber"], height=360)
    render_chart(
        "Distribusi Persentase Kehadiran Siswa", fig,
        key="attendance_student_rate_distribution",
    )

    st.divider()
    st.subheader("Performa Pembelajaran")
    scored = facts.dropna(subset=["nilai"]).copy()
    if scored.empty:
        no_data("Tidak ada nilai pembelajaran yang terisi pada periode dan filter yang dipilih.")
        return

    score_counts = scored["nilai"].value_counts().reindex([1, 2, 3, 4, 5], fill_value=0)
    subject_average = (
        scored.groupby("nama_mapel", as_index=False)
        .agg(jumlah_nilai=("nilai", "count"), rata_nilai=("nilai", "mean"))
        .sort_values("rata_nilai", ascending=True)
    )
    left, right = st.columns(2)
    with left:
        fig = bar_figure(
            [str(int(v)) for v in score_counts.index], score_counts.astype(int).tolist(),
            "Jumlah penilaian", color=COLORS["primary"],
        )
        render_chart("Distribusi Nilai Pembelajaran", fig, key="learning_score_distribution")
    with right:
        fig = bar_figure(
            subject_average["nama_mapel"].tolist(), subject_average["rata_nilai"].round(2).tolist(),
            "Rata-rata nilai", color=COLORS["teal"], horizontal=True, text_format=".2f",
        )
        fig.update_xaxes(range=[0, 5.7])
        render_chart("Rata-Rata Nilai Berdasarkan Mata Pelajaran", fig, key="learning_average_by_subject")

    # Student-level attendance/score relationship; one row per student.
    attendance_by_student = (
        facts.groupby("student_code", as_index=False)
        .agg(total_presensi=("presensi_id", "nunique"), hadir=("is_hadir", "sum"))
    )
    attendance_by_student["persen_hadir"] = (
        attendance_by_student["hadir"] / attendance_by_student["total_presensi"] * 100
    )
    score_by_student = (
        scored.groupby("student_code", as_index=False)
        .agg(rata_nilai=("nilai", "mean"), jumlah_nilai=("nilai", "count"))
    )
    scatter = attendance_by_student.merge(
        score_by_student, on="student_code", how="inner", validate="one_to_one"
    ).dropna(subset=["persen_hadir", "rata_nilai"])

    n_students = int(scatter["student_code"].nunique())
    pearson = np.nan
    if n_students >= 2 and scatter["persen_hadir"].nunique() > 1 and scatter["rata_nilai"].nunique() > 1:
        pearson = float(scatter["persen_hadir"].corr(scatter["rata_nilai"], method="pearson"))

    m1, m2 = st.columns(2)
    m1.metric("Korelasi Pearson (r)", "—" if not np.isfinite(pearson) else f"{pearson:.3f}")
    m2.metric("Jumlah Siswa Dianalisis (n)", f"{n_students:,}")

    if n_students < 2:
        no_data("Scatter plot dan korelasi membutuhkan minimal dua siswa yang memiliki presensi dan nilai.")
        return

    fig = go.Figure(go.Scatter(
        x=scatter["persen_hadir"], y=scatter["rata_nilai"],
        mode="markers", marker={"size": 10, "color": COLORS["primary"], "opacity": 0.75},
        customdata=scatter[["student_code", "jumlah_nilai"]],
        hovertemplate=(
            "<b>%{customdata[0]}</b><br>Kehadiran: %{x:.1f}%<br>"
            "Rata-rata nilai: %{y:.2f}<br>Jumlah nilai: %{customdata[1]}<extra></extra>"
        ),
    ))
    if scatter["persen_hadir"].nunique() > 1:
        slope, intercept = np.polyfit(scatter["persen_hadir"], scatter["rata_nilai"], 1)
        x_line = np.array([scatter["persen_hadir"].min(), scatter["persen_hadir"].max()])
        fig.add_trace(go.Scatter(
            x=x_line, y=slope * x_line + intercept, mode="lines",
            line={"color": COLORS["amber"], "dash": "dash", "width": 2},
            name="Garis tren", hoverinfo="skip",
        ))
    fig.update_xaxes(title="Persentase Kehadiran (%)", range=[0, 105])
    fig.update_yaxes(title="Rata-rata Nilai (skala 1–5)", range=[0.8, 5.3])
    render_chart(
        "Hubungan Persentase Kehadiran dengan Rata-Rata Nilai Siswa",
        style_figure(fig, height=440, show_legend=True),
        key="learning_attendance_score_scatter",
        caption="Setiap titik mewakili satu siswa. Korelasi bersifat deskriptif dan tidak membuktikan hubungan sebab-akibat.",
    )
    if np.isfinite(pearson):
        if pearson >= 0.5:
            interpretation = "terdapat hubungan positif yang relatif kuat"
        elif pearson >= 0.2:
            interpretation = "terdapat hubungan positif yang lemah hingga sedang"
        elif pearson > -0.2:
            interpretation = "hubungan linear antara kehadiran dan nilai relatif lemah"
        elif pearson > -0.5:
            interpretation = "terdapat hubungan negatif yang lemah hingga sedang"
        else:
            interpretation = "terdapat hubungan negatif yang relatif kuat"
        st.info(
            f"Pada {n_students} siswa yang dianalisis, nilai korelasi Pearson sebesar {pearson:.3f}. "
            f"Hasil ini menunjukkan {interpretation}. Temuan ini menggambarkan pola pada dataset "
            "dan tidak dapat digunakan untuk menyimpulkan bahwa kehadiran menyebabkan perubahan nilai."
        )
    else:
        st.caption("Korelasi Pearson tidak dapat dihitung karena variasi kehadiran atau nilai tidak mencukupi.")


# =====================================================================
# 9. TUTOR AND OPERATIONS
# =====================================================================
def schedule_overlaps(
    schedule: pd.DataFrame,
    classes: pd.DataFrame,
    tutors: pd.DataFrame,
) -> pd.DataFrame:
    """Detect overlapping intervals for weekly main schedules."""
    columns = ["nama_tutor", "hari", "jam_mulai", "jam_selesai", "kelas_terkait", "jumlah_kelas"]
    if schedule.empty or classes.empty or tutors.empty:
        return pd.DataFrame(columns=columns)

    main = schedule[schedule["jenis_jadwal"].astype(str).str.lower().eq("utama")].copy()
    assignments = []
    for role_col in ["tutor_utama_id", "tutor_pendamping_id"]:
        part = classes[["kode_kelas", role_col]].dropna().rename(columns={role_col: "tutor_id"})
        assignments.append(part)
    if not assignments:
        return pd.DataFrame(columns=columns)
    tutor_assignments = pd.concat(assignments, ignore_index=True).drop_duplicates()

    scheduled = (
        main.merge(tutor_assignments, on="kode_kelas", how="inner")
        .merge(tutors[["tutor_id", "nama_tutor"]], on="tutor_id", how="left", validate="many_to_one")
        .dropna(subset=["mulai_menit", "selesai_menit", "nama_tutor"])
    )

    rows: list[dict[str, Any]] = []
    for (tutor_id, tutor_name, day), group in scheduled.groupby(
        ["tutor_id", "nama_tutor", "hari"], dropna=False
    ):
        group = group.sort_values("mulai_menit").reset_index(drop=True)
        graph: dict[int, set[int]] = {i: set() for i in range(len(group))}
        for i, j in itertools.combinations(range(len(group)), 2):
            a, b = group.loc[i], group.loc[j]
            overlaps = (
                float(a["mulai_menit"]) < float(b["selesai_menit"])
                and float(b["mulai_menit"]) < float(a["selesai_menit"])
                and a["kode_kelas"] != b["kode_kelas"]
            )
            if overlaps:
                graph[i].add(j)
                graph[j].add(i)

        visited: set[int] = set()
        for start_idx in range(len(group)):
            if start_idx in visited or not graph[start_idx]:
                continue
            stack = [start_idx]
            component: list[int] = []
            while stack:
                current = stack.pop()
                if current in visited:
                    continue
                visited.add(current)
                component.append(current)
                stack.extend(graph[current] - visited)
            subset = group.iloc[component].drop_duplicates(subset=["kode_kelas"])
            labels = [
                f"{row.kode_kelas} ({row.jam_mulai}–{row.jam_selesai})"
                for row in subset.itertuples()
            ]
            rows.append({
                "nama_tutor": tutor_name,
                "hari": day,
                "jam_mulai": str(subset.loc[subset["mulai_menit"].idxmin(), "jam_mulai"]),
                "jam_selesai": str(subset.loc[subset["selesai_menit"].idxmax(), "jam_selesai"]),
                "kelas_terkait": ", ".join(labels),
                "jumlah_kelas": int(subset["kode_kelas"].nunique()),
            })
    if not rows:
        return pd.DataFrame(columns=columns)
    return pd.DataFrame(rows, columns=columns).sort_values(["nama_tutor", "hari"])


def page_tutor_operations(data: dict[str, Any], views: dict[str, pd.DataFrame], filters: dict[str, Any]) -> None:
    page_header(
        "Tutor & Operations",
        "Tutor & Operasional",
        "Distribusi sesi mengajar, jam mengajar, dan kepadatan jadwal mingguan.",
    )
    page_context(filters)
    sessions = views["sessions"]
    tutors = data["dim_tutor"]
    weekly = views["weekly_schedule"]

    tutor_options = ["Semua"] + sorted(tutors["nama_tutor"].dropna().astype(str).unique().tolist())
    tutor_selected = st.selectbox("Filter Tutor", tutor_options, key="operations_tutor_filter")

    if sessions.empty:
        no_data("Tidak ada sesi pembelajaran pada periode dan filter yang dipilih.")
    else:
        activity = (
            sessions.groupby(["tutor_id", "nama_tutor"], as_index=False)
            .agg(jumlah_sesi=("sesi_id", "nunique"), total_jam=("durasi_jam", "sum"))
        )
        if tutor_selected != "Semua":
            activity = activity[activity["nama_tutor"].eq(tutor_selected)]
        left, right = st.columns(2)
        with left:
            activity = activity.sort_values("jumlah_sesi", ascending=True)
            fig = bar_figure(
                activity["nama_tutor"].tolist(), activity["jumlah_sesi"].astype(int).tolist(),
                "Jumlah sesi", color=COLORS["primary"], horizontal=True,
            )
            render_chart("Jumlah Sesi Mengajar per Tutor", fig, key="operations_tutor_sessions")
        with right:
            by_hours = activity.sort_values("total_jam", ascending=True)
            fig = bar_figure(
                by_hours["nama_tutor"].tolist(), by_hours["total_jam"].round(1).tolist(),
                "Jam mengajar", color=COLORS["teal"], horizontal=True, text_format=".1f",
            )
            render_chart("Total Jam Mengajar per Tutor", fig, key="operations_tutor_hours")

    st.divider()
    st.subheader("Kepadatan Jadwal Pembelajaran")
    heat = weekly[weekly["status_jadwal"].isin(SCHEDULE_PRIORITY)].copy()
    if tutor_selected != "Semua":
        selected_tutor_id = tutors.loc[tutors["nama_tutor"].eq(tutor_selected), "tutor_id"]
        if not selected_tutor_id.empty:
            tutor_id = selected_tutor_id.iloc[0]
            selected_class_rows = views["classes"]
            class_mask = (
                selected_class_rows["tutor_utama_id"].eq(tutor_id)
                | selected_class_rows["tutor_pendamping_id"].eq(tutor_id)
            )
            tutor_class_codes = set(selected_class_rows.loc[class_mask, "kode_kelas"])
            heat = heat[heat["kode_kelas"].isin(tutor_class_codes)]

    if heat.empty:
        no_data("Tidak ada jadwal utama terkonfirmasi atau sesuai jurnal untuk filter yang dipilih.")
    else:
        heat["slot"] = (
            heat["jam_mulai"].astype(str)
            + "–"
            + heat["jam_selesai"].astype(str)
        )

        # Urutan slot waktu berdasarkan jam mulai.
        slot_order = (
            heat.assign(_start=heat["mulai_menit"])
            .sort_values("_start")["slot"]
            .drop_duplicates()
            .tolist()
        )

        # Selalu tampilkan urutan hari Senin sampai Sabtu.
        days = DAY_ORDER

        # Menghitung jumlah kelas unik pada setiap hari dan slot.
        counts = (
            heat.groupby(["hari", "slot"])["kode_kelas"]
            .nunique()
            .unstack(fill_value=0)
        )

        counts = counts.reindex(
            index=days,
            columns=slot_order,
            fill_value=0,
        )

        # Transpose agar slot waktu menjadi sumbu Y
        # dan hari menjadi sumbu X.
        heatmap_matrix = counts.T
        z_values = heatmap_matrix.to_numpy(dtype=int)

        max_value = max(1, int(z_values.max()))

        # Membuat chart heatmap interaktif menggunakan Plotly.
        fig = go.Figure(
            data=go.Heatmap(
                x=days,
                y=slot_order,
                z=z_values,
                colorscale="Blues",
                zmin=0,
                zmax=max_value,
                xgap=2,
                ygap=2,
                colorbar={
                    "title": {"text": "Jumlah kelas"},
                    "tickmode": "linear",
                    "dtick": 1,
                    "thickness": 18,
                },
                hovertemplate=(
                    "<b>Hari: %{x}</b><br>"
                    "Slot Waktu: %{y}<br>"
                    "Jumlah Kelas: %{z}"
                    "<extra></extra>"
                ),
            )
        )

        # Menambahkan angka pada setiap sel heatmap.
        # Warna angka disesuaikan dengan intensitas sel.
        for row_idx, slot in enumerate(slot_order):
            for col_idx, day in enumerate(days):
                value = int(z_values[row_idx, col_idx])

                text_color = (
                    "white"
                    if value >= max_value * 0.6
                    else COLORS["text"]
                )

                fig.add_annotation(
                    x=day,
                    y=slot,
                    text=str(value),
                    showarrow=False,
                    xref="x",
                    yref="y",
                    font={
                        "size": 15,
                        "color": text_color,
                    },
                )

        fig = style_figure(
            fig,
            height=max(430, 110 + 70 * len(slot_order)),
        )

        fig.update_layout(
            title={
                "text": "Jumlah Kelas per Kombinasi Hari dan Slot Waktu",
                "x": 0.5,
                "xanchor": "center",
                "font": {
                    "size": 22,
                    "color": COLORS["navy"],
                },
            },
            margin={
                "l": 90,
                "r": 95,
                "t": 75,
                "b": 70,
            },
        )

        # Sumbu X: Hari.
        fig.update_xaxes(
            title="Hari",
            categoryorder="array",
            categoryarray=days,
            tickangle=0,
            showgrid=False,
            zeroline=False,
        )

        # Sumbu Y: Slot waktu.
        # Dibalik agar urutan waktu paling awal berada di atas.
        fig.update_yaxes(
            title="Slot Waktu",
            categoryorder="array",
            categoryarray=slot_order,
            autorange="reversed",
            showgrid=False,
            zeroline=False,
        )

        st.plotly_chart(
            fig,
            use_container_width=True,
            key="operations_weekly_schedule_heatmap",
            config={
                "displaylogo": False,
                "responsive": True,
            },
            theme="streamlit",
        )

        # Insight berdasarkan hasil heatmap.
        if z_values.size > 0 and z_values.max() > 0:

            # Kombinasi hari dan slot dengan jumlah kelas tertinggi.
            max_position = np.unravel_index(
                np.argmax(z_values),
                z_values.shape,
            )

            busiest_slot = slot_order[max_position[0]]
            busiest_day_slot = days[max_position[1]]
            peak_count = int(z_values[max_position])

            # Hari dengan akumulasi penempatan kelas tertinggi.
            daily_totals = counts.sum(axis=1)
            busiest_day = str(daily_totals.idxmax())
            busiest_day_total = int(daily_totals.max())

            # Menghitung sel yang memiliki jadwal.
            filled_cells = int((z_values > 0).sum())
            total_cells = int(z_values.size)

            st.info(
                f"Kombinasi jadwal paling padat berada pada "
                f"hari {busiest_day_slot}, pukul {busiest_slot}, "
                f"dengan {peak_count} kelas. "
                f"Secara keseluruhan, hari {busiest_day} memiliki "
                f"akumulasi penempatan kelas tertinggi, yaitu "
                f"{busiest_day_total} kelas pada seluruh slot waktu. "
                f"Dari {total_cells} kombinasi hari dan slot waktu, "
                f"{filled_cells} kombinasi memiliki jadwal."
            )

        else:
            st.info(
                "Belum terdapat penempatan kelas pada kombinasi "
                "hari dan slot waktu yang dipilih."
            )


    st.divider()
    st.subheader("Potensi Bentrok Jadwal Tutor")
    overlap = schedule_overlaps(data["schedule"], views["classes"], tutors)
    if tutor_selected != "Semua" and not overlap.empty:
        overlap = overlap[overlap["nama_tutor"].eq(tutor_selected)]
    if overlap.empty:
        metric_grid([("Kelompok Indikasi Bentrok", "0", "Tidak ditemukan interval jadwal yang saling tumpang tindih pada filter ini."), ("Tutor Terindikasi", "0", "Jumlah tutor unik dalam kelompok indikasi.")])
        no_data("Tidak ditemukan indikasi bentrok pada jadwal yang dipilih.")
    else:
        metric_grid([
            ("Kelompok Indikasi Bentrok", f"{len(overlap):,}", "Kelompok interval jadwal yang terindikasi tumpang tindih."),
            ("Tutor Terindikasi", f"{overlap['nama_tutor'].nunique():,}", "Jumlah tutor unik yang muncul dalam kelompok indikasi."),
        ])
        st.dataframe(
            overlap,
            use_container_width=True,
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

# =====================================================================
# 10. SIDEBAR NAVIGATION AND GLOBAL FILTERS
# =====================================================================
def default_filters() -> dict[str, Any]:
    return {"start": None, "end": None, "jenjang": "Semua", "program": "Semua", "kelas": "Semua"}


def reset_filter_state() -> None:
    st.session_state["filter_start_date"] = None
    st.session_state["filter_end_date"] = None
    st.session_state["filter_grade"] = "Semua"
    st.session_state["filter_program"] = "Semua"
    st.session_state["filter_class"] = "Semua"

    st.session_state["applied_filters"] = default_filters()
    st.session_state["filter_error"] = None


def build_sidebar(data: dict[str, Any]) -> tuple[str, dict[str, Any], str | None]:
    st.sidebar.markdown(
        """
        <div class="ng-brand">
          <div class="ng-brand-title">🎓 NextGen Analytics</div>
          <div class="ng-brand-sub">Learning Center Business Monitoring</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    navigation = {
        "📊 Ringkasan Bisnis": "Ringkasan Bisnis",
        "👥 Siswa & Pendaftaran": "Siswa & Pendaftaran",
        "📚 Program & Jenjang": "Program & Jenjang",
        "📝 Presensi & Pembelajaran": "Presensi & Pembelajaran",
        "👩‍🏫 Tutor & Operasional": "Tutor & Operasional",
    }
    selected = st.sidebar.radio(
        "Navigasi Dashboard", list(navigation.keys()), index=0,
        key="business_navigation", label_visibility="collapsed",
    )
    page = navigation[selected]

    sessions = data["session_fact"]
    registrations = data["registration_fact"]
    date_candidates = [
        pd.to_datetime(sessions["tanggal"], errors="coerce").dropna(),
        pd.to_datetime(registrations["tgl_masuk"], errors="coerce").dropna(),
    ]
    available_dates = pd.concat(date_candidates, ignore_index=True) if date_candidates else pd.Series(dtype="datetime64[ns]")
    min_date = available_dates.min().date() if not available_dates.empty else dt.date(2026, 1, 1)
    max_date = available_dates.max().date() if not available_dates.empty else dt.date.today()

    grades = ["Semua"] + [grade for grade in GRADE_ORDER if grade in set(data["dim_student"]["jenjang"].dropna())]
    programs = ["Semua"] + sorted(data["dim_class"]["program"].dropna().astype(str).unique().tolist())
    classes = ["Semua"] + sorted(data["dim_class"]["kode_kelas"].dropna().astype(str).unique().tolist())

    if not isinstance(st.session_state.get("applied_filters"), dict):
        st.session_state["applied_filters"] = default_filters()
    if "filter_error" not in st.session_state:
        st.session_state["filter_error"] = None


    st.sidebar.markdown("**Filter Analisis**")
    with st.sidebar.form("global_business_filters", clear_on_submit=False):
        start_value = st.date_input(
            "Start Date", value=None,
            min_value=min_date, max_value=max_date,
            key="filter_start_date", format="DD/MM/YYYY",
        )
        end_value = st.date_input(
            "End Date", value=None,
            min_value=min_date, max_value=max_date,
            key="filter_end_date", format="DD/MM/YYYY",
        )
        selected_grade = st.selectbox(
            "Jenjang Pendidikan", grades,
            index=grades.index(st.session_state.get("filter_grade", "Semua"))
            if st.session_state.get("filter_grade", "Semua") in grades else 0,
            key="filter_grade",
        )
        selected_program = st.selectbox(
            "Program", programs,
            index=programs.index(st.session_state.get("filter_program", "Semua"))
            if st.session_state.get("filter_program", "Semua") in programs else 0,
            key="filter_program",
        )
        selected_class = st.selectbox(
            "Kelas", classes,
            index=classes.index(st.session_state.get("filter_class", "Semua"))
            if st.session_state.get("filter_class", "Semua") in classes else 0,
            key="filter_class",
        )
        submitted = st.form_submit_button("Terapkan Filter", type="primary", use_container_width=True)

    st.sidebar.button("↺ Reset Filter", use_container_width=True, on_click=reset_filter_state,)

    if submitted:
        validated, error = validate_date_range(start_value, end_value)
        if error:
            st.session_state["filter_error"] = error
        else:
            start_date, end_date = validated
            st.session_state["applied_filters"] = {
                "start": start_date,
                "end": end_date,
                "jenjang": selected_grade,
                "program": selected_program,
                "kelas": selected_class,
            }
            st.session_state["filter_error"] = None

    st.sidebar.caption(
        f"Periode data sesi: {sessions['tanggal'].min():%d %b %Y} – {sessions['tanggal'].max():%d %b %Y}"
    )
    return page, st.session_state["applied_filters"], st.session_state.get("filter_error")


# =====================================================================
# 11. MAIN APP
# =====================================================================
def main() -> None:
    if not DATA_FILE.exists():
        st.error(
            f"Dataset tidak ditemukan: `{DATA_FILE}`. Letakkan NextGen_Dataset.xlsx di folder data/."
        )
        st.stop()

    try:
        workbook = load_workbook_data(str(DATA_FILE), DATA_FILE.stat().st_mtime)
        analytics = prepare_analytics(workbook)
    except (FileNotFoundError, ValueError, KeyError, OSError, ImportError) as exc:
        st.error(f"Gagal membaca atau memvalidasi workbook: {exc}")
        st.stop()

    page, filters, filter_error = build_sidebar(analytics)
    if filter_error:
        st.sidebar.error(filter_error)

    try:
        views = apply_all_filters(analytics, filters)
    except (ValueError, TypeError, KeyError) as exc:
        st.error(f"Filter tidak dapat diterapkan: {exc}")
        st.stop()

    if views["facts"].empty and views["registrations"].empty and views["sessions"].empty:
        st.info(
            "Tidak ada aktivitas pada periode dan filter yang dipilih. "
            "Data master masih ditampilkan pada halaman yang relevan."
        )

    if page == "Ringkasan Bisnis":
        page_business_overview(analytics, views, filters)
    elif page == "Siswa & Pendaftaran":
        page_students_enrollment(analytics, views, filters)
    elif page == "Program & Jenjang":
        page_program_level(analytics, views, filters)
    elif page == "Presensi & Pembelajaran":
        page_attendance_learning(analytics, views, filters)
    elif page == "Tutor & Operasional":
        page_tutor_operations(analytics, views, filters)

    st.markdown("---")
    st.markdown(
        f'<div class="ng-footer">NextGen Analytics · A26-CS009 · Streamlit {st.__version__}</div>',
        unsafe_allow_html=True,
    )


if __name__ == "__main__":
    main()

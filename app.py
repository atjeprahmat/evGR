from __future__ import annotations

from datetime import date
from html import escape
from io import BytesIO
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st

from reflection_analysis import (
    DEFAULT_EXCEL_PATH,
    RTL_COLUMNS,
    SHEET_NAME,
    SUGGESTION_SHEET_NAME,
    build_dimension_recommendation,
    build_dimension_summary,
    build_overview_metrics,
    build_priority_table,
    build_representative_comments,
    build_rtl_table,
    build_suggestion_overview,
    build_suggestion_recommendations,
    build_theme_summary,
    extract_school_name,
    extract_teacher_name,
    format_table_for_download,
    format_indonesian_date,
    infer_subject_name,
    load_reflection_data,
    load_suggestion_data,
)

st.set_page_config(
    page_title="Dashboard Refleksi KBM Guru",
    page_icon=":bar_chart:",
    layout="wide",
)


def inject_app_styles() -> None:
    st.markdown(
        """
        <style>
          :root {
            --brand-navy: #12355b;
            --brand-blue: #1d4ed8;
            --brand-sky: #56cfe1;
            --brand-gold: #f59e0b;
            --brand-sand: #fffaf0;
            --brand-ink: #1f2937;
            --brand-soft: #eef6ff;
            --brand-border: #d8e6f5;
          }

          .stApp {
            background:
              radial-gradient(circle at top left, rgba(86, 207, 225, 0.18), transparent 30%),
              radial-gradient(circle at top right, rgba(245, 158, 11, 0.14), transparent 24%),
              linear-gradient(180deg, #f8fbff 0%, #fffdf8 100%);
          }

          .stApp, .stMarkdown, .stDataFrame, .stTabs, .stSelectbox, .stTextInput, .stFileUploader {
            color: var(--brand-ink);
            font-family: "Trebuchet MS", "Segoe UI", sans-serif;
          }

          h1, h2, h3 {
            color: var(--brand-navy);
            font-family: Georgia, "Palatino Linotype", serif;
            letter-spacing: 0.01em;
          }

          .block-container {
            max-width: 1240px;
            padding-top: 2rem;
            padding-bottom: 4rem;
          }

          .hero-banner {
            padding: 1.35rem 1.5rem;
            border-radius: 22px;
            border: 1px solid rgba(18, 53, 91, 0.08);
            background: linear-gradient(135deg, rgba(18, 53, 91, 0.98), rgba(29, 78, 216, 0.92));
            box-shadow: 0 18px 50px rgba(18, 53, 91, 0.18);
            color: #ffffff;
            margin: 0.5rem 0 1.25rem 0;
          }

          .hero-kicker {
            display: inline-block;
            padding: 0.35rem 0.8rem;
            border-radius: 999px;
            background: rgba(255, 255, 255, 0.16);
            font-size: 0.86rem;
            font-weight: 700;
            margin-bottom: 0.85rem;
          }

          .hero-title {
            font-family: Georgia, "Palatino Linotype", serif;
            font-size: 2rem;
            line-height: 1.15;
            font-weight: 700;
            margin-bottom: 0.45rem;
          }

          .hero-text {
            font-size: 1rem;
            line-height: 1.65;
            color: rgba(255, 255, 255, 0.92);
            max-width: 780px;
          }

          .section-title {
            display: flex;
            align-items: center;
            gap: 0.7rem;
            margin: 1rem 0 0.8rem 0;
          }

          .section-icon {
            width: 2rem;
            height: 2rem;
            border-radius: 12px;
            display: inline-flex;
            align-items: center;
            justify-content: center;
            background: linear-gradient(135deg, #f59e0b, #ffd166);
            color: #12355b;
            font-size: 1rem;
            box-shadow: 0 8px 18px rgba(245, 158, 11, 0.25);
          }

          .section-label {
            color: var(--brand-navy);
            font-family: Georgia, "Palatino Linotype", serif;
            font-size: 1.35rem;
            font-weight: 700;
          }

          .source-panel {
            text-align: center;
            padding: 0.2rem 0 0.6rem 0;
          }

          .source-chip {
            display: inline-flex;
            align-items: center;
            gap: 0.45rem;
            padding: 0.45rem 0.9rem;
            border-radius: 999px;
            background: rgba(29, 78, 216, 0.08);
            color: var(--brand-blue);
            font-size: 0.88rem;
            font-weight: 700;
            margin-bottom: 0.65rem;
          }

          .source-title {
            font-family: Georgia, "Palatino Linotype", serif;
            color: var(--brand-navy);
            font-size: 1.55rem;
            font-weight: 700;
            margin-bottom: 0.2rem;
          }

          .source-text {
            color: #4b5563;
            max-width: 620px;
            margin: 0 auto 1rem auto;
            line-height: 1.65;
          }

          .metric-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(210px, 1fr));
            gap: 0.9rem;
            margin: 0.6rem 0 1rem 0;
          }

          .metric-card {
            background: rgba(255, 255, 255, 0.88);
            border: 1px solid var(--brand-border);
            border-radius: 20px;
            padding: 1rem 1rem 0.95rem 1rem;
            box-shadow: 0 10px 26px rgba(18, 53, 91, 0.06);
            min-height: 132px;
          }

          .metric-icon {
            width: 2.1rem;
            height: 2.1rem;
            border-radius: 12px;
            display: inline-flex;
            align-items: center;
            justify-content: center;
            background: linear-gradient(135deg, rgba(29, 78, 216, 0.14), rgba(86, 207, 225, 0.28));
            margin-bottom: 0.7rem;
            font-size: 1.05rem;
          }

          .metric-label {
            font-size: 0.9rem;
            color: #5b6472;
            margin-bottom: 0.22rem;
          }

          .metric-value {
            font-size: 1.7rem;
            font-weight: 800;
            color: var(--brand-navy);
            line-height: 1.1;
          }

          .info-card {
            background: rgba(255, 255, 255, 0.9);
            border: 1px solid var(--brand-border);
            border-radius: 18px;
            padding: 1rem 1.1rem;
            box-shadow: 0 10px 24px rgba(18, 53, 91, 0.05);
          }

          .stTabs [data-baseweb="tab-list"] {
            gap: 0.5rem;
            flex-wrap: wrap;
            padding-bottom: 0.4rem;
          }

          .stTabs [data-baseweb="tab"] {
            border-radius: 999px;
            border: 1px solid rgba(18, 53, 91, 0.10);
            background: rgba(255, 255, 255, 0.78);
            padding: 0.5rem 1rem;
            color: var(--brand-navy);
            font-weight: 700;
          }

          .stTabs [aria-selected="true"] {
            background: linear-gradient(135deg, rgba(29, 78, 216, 0.12), rgba(245, 158, 11, 0.16));
            border-color: rgba(29, 78, 216, 0.22);
          }

          .stDataFrame, div[data-testid="stFileUploader"], div[data-testid="stTextInput"], div[data-testid="stSelectbox"], div[data-testid="stMultiSelect"] {
            background: rgba(255, 255, 255, 0.82);
            border-radius: 16px;
          }

          div[data-testid="stFileUploader"], div[data-testid="stTextInput"] {
            padding: 0.2rem 0.3rem 0.5rem 0.3rem;
          }

          @media (max-width: 900px) {
            [data-testid="column"] {
              width: 100% !important;
              flex: 1 1 100% !important;
              min-width: 100% !important;
            }

            .hero-title {
              font-size: 1.6rem;
            }

            .source-title {
              font-size: 1.3rem;
            }
          }

          @media (max-width: 640px) {
            .block-container {
              padding-top: 1.25rem;
              padding-left: 0.9rem;
              padding-right: 0.9rem;
            }

            .hero-banner {
              padding: 1.1rem 1rem;
              border-radius: 18px;
            }

            .hero-title {
              font-size: 1.38rem;
            }

            .hero-text {
              font-size: 0.95rem;
            }

            .metric-grid {
              grid-template-columns: 1fr;
            }

            .metric-card {
              min-height: auto;
            }

            .stTabs [data-baseweb="tab"] {
              width: 100%;
              justify-content: center;
            }

            .rtl-sheet {
              padding: 18px 14px 24px 14px !important;
            }

            .rtl-print-table {
              font-size: 11px !important;
            }
          }
        </style>
        """,
        unsafe_allow_html=True,
    )


def render_hero_banner() -> None:
    st.markdown(
        """
        <div class="hero-banner">
          <div class="hero-kicker">📚 Dashboard Evaluasi Guru</div>
          <div class="hero-title">Analisis refleksi, saran siswa, dan RTL dalam satu tampilan yang rapi</div>
          <div class="hero-text">
            Aplikasi ini dirancang agar nyaman dibuka dari laptop, tablet, maupun ponsel, sekaligus membantu
            guru membaca data lebih cepat lewat ringkasan visual, warna yang jelas, dan tab kerja yang terpisah.
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_section_title(icon: str, label: str) -> None:
    st.markdown(
        f"""
        <div class="section-title">
          <div class="section-icon">{icon}</div>
          <div class="section-label">{escape(label)}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_metric_cards(cards: list[dict[str, str]]) -> None:
    html_cards = []
    for card in cards:
        html_cards.append(
            (
                '<div class="metric-card">'
                f'<div class="metric-icon">{card["icon"]}</div>'
                f'<div class="metric-label">{escape(card["label"])}</div>'
                f'<div class="metric-value">{escape(card["value"])}</div>'
                "</div>"
            )
        )

    st.markdown(f"<div class='metric-grid'>{''.join(html_cards)}</div>", unsafe_allow_html=True)


def _load_source(uploaded_file, source_path: str):
    if uploaded_file is not None:
        return BytesIO(uploaded_file.getvalue()), uploaded_file.name

    return Path(source_path), Path(source_path).name


def _build_indicator_chart(filtered_df: pd.DataFrame) -> alt.Chart:
    chart_data = filtered_df.copy()
    chart_data["label"] = chart_data["no"].astype(str) + ". " + chart_data["indikator"]

    return (
        alt.Chart(chart_data)
        .mark_bar(cornerRadiusTopRight=6, cornerRadiusBottomRight=6)
        .encode(
            x=alt.X("skor_adjusted_persen:Q", title="Skor refleksi terstandar"),
            y=alt.Y("label:N", sort="-x", title="Indikator"),
            color=alt.Color(
                "status:N",
                scale=alt.Scale(
                    domain=["Kekuatan", "Cukup", "Prioritas"],
                    range=["#1b998b", "#f4a261", "#d62828"],
                ),
                legend=alt.Legend(title="Status"),
            ),
            tooltip=[
                alt.Tooltip("no:Q", title="No"),
                alt.Tooltip("dimension:N", title="Dimensi"),
                alt.Tooltip("polarity:N", title="Polaritas"),
                alt.Tooltip("skor_persen:Q", title="Indeks respon asli", format=".2f"),
                alt.Tooltip("skor_adjusted_persen:Q", title="Skor terstandar", format=".2f"),
                alt.Tooltip("status:N", title="Status"),
            ],
        )
        .properties(height=max(320, len(chart_data) * 28))
    )


def _build_dimension_chart(summary_df: pd.DataFrame) -> alt.Chart:
    return (
        alt.Chart(summary_df)
        .mark_bar(cornerRadiusTopLeft=6, cornerRadiusTopRight=6, color="#3a86ff")
        .encode(
            x=alt.X("dimension:N", sort="-y", title="Dimensi"),
            y=alt.Y("skor_dimensi:Q", title="Skor rata-rata dimensi"),
            tooltip=[
                alt.Tooltip("dimension:N", title="Dimensi"),
                alt.Tooltip("skor_dimensi:Q", title="Skor", format=".2f"),
                alt.Tooltip("indikator:Q", title="Jumlah indikator"),
                alt.Tooltip("kekuatan:Q", title="Kekuatan"),
                alt.Tooltip("prioritas:Q", title="Prioritas"),
            ],
        )
        .properties(height=320)
    )


def _build_theme_chart(summary_df: pd.DataFrame, color: str, title: str) -> alt.Chart:
    return (
        alt.Chart(summary_df)
        .mark_bar(cornerRadiusTopRight=6, cornerRadiusBottomRight=6, color=color)
        .encode(
            x=alt.X("jumlah:Q", title="Jumlah respons"),
            y=alt.Y("tema:N", sort="-x", title="Tema"),
            tooltip=[
                alt.Tooltip("tema:N", title="Tema"),
                alt.Tooltip("jumlah:Q", title="Jumlah"),
                alt.Tooltip("persentase:Q", title="Persentase", format=".2f"),
            ],
        )
        .properties(height=max(280, len(summary_df) * 42), title=title)
    )


def _rtl_dataframe_to_html(df: pd.DataFrame) -> str:
    header_html = "".join(f"<th>{escape(str(column))}</th>" for column in df.columns)
    body_rows: list[str] = []
    for row in df.itertuples(index=False):
        cells = "".join(f"<td>{escape(str(value))}</td>" for value in row)
        body_rows.append(f"<tr>{cells}</tr>")
    return (
        "<table class='rtl-print-table'>"
        f"<thead><tr>{header_html}</tr></thead>"
        f"<tbody>{''.join(body_rows)}</tbody>"
        "</table>"
    )


def _build_printable_rtl_html(
    rtl_df: pd.DataFrame,
    school_name: str,
    teacher_name: str,
    subject_name: str,
    city_name: str,
    document_date: str,
) -> str:
    table_html = _rtl_dataframe_to_html(rtl_df[RTL_COLUMNS])
    return f"""
    <style>
      .rtl-sheet {{
        background: #ffffff;
        color: #1f2937;
        border: 1px solid #d7deea;
        padding: 28px 24px 36px 24px;
        border-radius: 12px;
        box-shadow: 0 8px 24px rgba(15, 23, 42, 0.06);
      }}
      .rtl-title {{
        text-align: center;
        font-weight: 700;
        font-size: 20px;
        margin-bottom: 4px;
      }}
      .rtl-subtitle {{
        text-align: center;
        font-weight: 700;
        margin-bottom: 20px;
      }}
      .rtl-meta {{
        width: 100%;
        border-collapse: collapse;
        margin-bottom: 16px;
      }}
      .rtl-meta td {{
        padding: 3px 4px;
        vertical-align: top;
        font-size: 14px;
      }}
      .rtl-print-table {{
        width: 100%;
        border-collapse: collapse;
        table-layout: fixed;
        font-size: 12px;
      }}
      .rtl-print-table th, .rtl-print-table td {{
        border: 1px solid #4b5563;
        padding: 8px 6px;
        vertical-align: top;
        word-wrap: break-word;
      }}
      .rtl-print-table th {{
        background: #edf2f7;
        text-align: center;
        font-weight: 700;
      }}
      .rtl-signature {{
        width: 100%;
        margin-top: 28px;
        font-size: 14px;
      }}
      .rtl-signature-right {{
        width: 38%;
        margin-left: auto;
        text-align: center;
      }}
      .rtl-spacer {{
        height: 76px;
      }}
    </style>
    <div class="rtl-sheet">
      <div class="rtl-title">Rencana Tindak Lanjut (RTL) Hasil Refleksi Diri Semester Ganjil 2025/2026</div>
      <div class="rtl-subtitle">{escape(school_name)}</div>
      <table class="rtl-meta">
        <tr><td style="width: 160px;"><strong>Nama GTK</strong></td><td style="width: 16px;">:</td><td>{escape(teacher_name)}</td></tr>
        <tr><td><strong>Mata Pelajaran</strong></td><td>:</td><td>{escape(subject_name)}</td></tr>
      </table>
      {table_html}
      <div class="rtl-signature">
        <div class="rtl-signature-right">
          <div>{escape(city_name)}, {escape(document_date)}</div>
          <div>Tenaga Pendidik</div>
          <div class="rtl-spacer"></div>
          <div><strong>({escape(teacher_name)})</strong></div>
        </div>
      </div>
    </div>
    """


def render_reflection_tab(df: pd.DataFrame, source_name: str, teacher_name: str, priority_count: int) -> None:
    overview = build_overview_metrics(df)
    dimension_summary = build_dimension_summary(df)
    priority_df = build_priority_table(df, top_n=priority_count)

    st.subheader(f"Profil Refleksi: {teacher_name}")
    st.write(f"Sumber data: `{source_name}` | Sheet: `{SHEET_NAME}`")

    render_metric_cards(
        [
            {"icon": "📈", "label": "Skor refleksi total", "value": f"{overview['overall_score']:.2f}"},
            {"icon": "🌟", "label": "Jumlah kekuatan", "value": str(overview["strength_count"])},
            {"icon": "🛠️", "label": "Jumlah prioritas", "value": str(overview["priority_count"])},
            {"icon": "🧩", "label": "Jumlah indikator", "value": str(overview["indicator_count"])},
        ]
    )

    render_section_title("🧭", "Overview")
    left_col, right_col = st.columns([1.2, 1])
    with left_col:
        st.info(
            "Skor refleksi total dihitung dari `skor_adjusted`, sehingga item negatif "
            "dibalik agar semakin tinggi skor semakin baik."
        )
        st.write(build_dimension_recommendation(dimension_summary))

    with right_col:
        status_summary = (
            df["status"]
            .value_counts()
            .reindex(["Kekuatan", "Cukup", "Prioritas"], fill_value=0)
            .rename_axis("status")
            .reset_index(name="jumlah")
        )
        st.dataframe(status_summary, use_container_width=True, hide_index=True)

    render_section_title("📊", "Analisis Indikator")
    all_dimensions = sorted(df["dimension"].unique().tolist())
    all_statuses = ["Kekuatan", "Cukup", "Prioritas"]

    filter_col_1, filter_col_2 = st.columns(2)
    with filter_col_1:
        selected_dimensions = st.multiselect(
            "Filter dimensi",
            options=all_dimensions,
            default=all_dimensions,
            key="refleksi_dimensi",
        )
    with filter_col_2:
        selected_statuses = st.multiselect(
            "Filter status",
            options=all_statuses,
            default=all_statuses,
            key="refleksi_status",
        )

    filtered_df = df[
        df["dimension"].isin(selected_dimensions) & df["status"].isin(selected_statuses)
    ].copy()

    if filtered_df.empty:
        st.warning("Tidak ada indikator yang sesuai dengan filter saat ini.")
    else:
        st.altair_chart(_build_indicator_chart(filtered_df), use_container_width=True)

    render_section_title("🧠", "Analisis Dimensi")
    dim_left, dim_right = st.columns([1.2, 1])
    with dim_left:
        st.altair_chart(_build_dimension_chart(dimension_summary), use_container_width=True)
    with dim_right:
        st.dataframe(dimension_summary, use_container_width=True, hide_index=True)

    render_section_title("🎯", "Prioritas Tindak Lanjut")
    st.dataframe(
        priority_df[
            ["no", "dimension", "indikator", "skor_adjusted_persen", "status", "rekomendasi"]
        ].rename(
            columns={
                "no": "No",
                "dimension": "Dimensi",
                "indikator": "Indikator",
                "skor_adjusted_persen": "Skor refleksi",
                "status": "Status",
                "rekomendasi": "Rekomendasi",
            }
        ),
        use_container_width=True,
        hide_index=True,
    )

    weakest_dimension = dimension_summary.sort_values("skor_dimensi").iloc[0]["dimension"]
    st.success(
        f"Fokus pengembangan terdekat: perkuat dimensi `{weakest_dimension}` sambil menjaga praktik "
        "yang sudah masuk kategori kekuatan."
    )

    render_section_title("🗃️", "Data Table")
    table_df = format_table_for_download(
        filtered_df[
            [
                "no",
                "indikator",
                "dimension",
                "polarity",
                "skor_persen",
                "skor_adjusted_persen",
                "status",
                "focus",
            ]
        ]
    ).rename(
        columns={
            "no": "No",
            "indikator": "Indikator",
            "dimension": "Dimensi",
            "polarity": "Polaritas",
            "skor_persen": "Indeks respon asli",
            "skor_adjusted_persen": "Skor refleksi",
            "status": "Status",
            "focus": "Fokus catatan",
        }
    )
    st.dataframe(table_df, use_container_width=True, hide_index=True)
    st.download_button(
        "Unduh tabel hasil analisis Refleksi (CSV)",
        data=table_df.to_csv(index=False).encode("utf-8"),
        file_name="analisis_refleksi.csv",
        mime="text/csv",
    )


def render_suggestion_tab(df: pd.DataFrame, source_name: str, teacher_name: str) -> None:
    overview = build_suggestion_overview(df)
    suggestion_summary = build_theme_summary(
        df,
        theme_column="tema_pembelajaran",
        informative_column="pembelajaran_informatif",
        total_label="Saran pembelajaran informatif",
    )
    appreciation_summary = build_theme_summary(
        df,
        theme_column="tema_guru",
        informative_column="guru_informatif",
        total_label="Apresiasi guru informatif",
    )
    sample_suggestions = build_representative_comments(df, "saran_pembelajaran", "tema_pembelajaran")
    sample_appreciations = build_representative_comments(df, "saran_guru", "tema_guru")
    action_points = build_suggestion_recommendations(suggestion_summary, appreciation_summary)

    st.subheader(f"Analisis Saran Siswa: {teacher_name}")
    st.write(f"Sumber data: `{source_name}` | Sheet: `{SUGGESTION_SHEET_NAME}`")

    render_metric_cards(
        [
            {"icon": "💬", "label": "Total respons", "value": str(overview["total_respon"])},
            {"icon": "📝", "label": "Saran informatif", "value": str(overview["saran_informatif"])},
            {"icon": "👏", "label": "Apresiasi informatif", "value": str(overview["apresiasi_informatif"])},
            {"icon": "🔤", "label": "Rata-rata kata saran", "value": str(overview["rata_kata_saran"])},
        ]
    )

    render_section_title("🔎", "Cara Membaca Sheet Saran")
    st.info(
        "Pisahkan dua pertanyaan ini: kolom `saran_pembelajaran` dibaca sebagai kebutuhan perbaikan, "
        "sedangkan kolom `saran_guru` dibaca sebagai hal yang paling disukai siswa dari gaya mengajar."
    )

    guide_col_1, guide_col_2 = st.columns(2)
    with guide_col_1:
        st.markdown(
            "\n".join(
                [
                    "- Fokus pada tema yang paling sering muncul, bukan satu komentar yang sangat panjang.",
                    "- Bedakan respons informatif dengan jawaban singkat seperti `tidak ada` atau `ya`.",
                    "- Baca tema sebagai sinyal pola kelas, bukan penilaian absolut.",
                ]
            )
        )
    with guide_col_2:
        st.markdown(
            "\n".join(
                [
                    "- Triangulasikan dengan sheet `Refleksi` untuk melihat apakah keluhan teks sejalan dengan skor kuantitatif.",
                    "- Prioritaskan masukan yang frekuensinya tinggi dan dampaknya besar ke fokus belajar siswa.",
                    "- Simpan tema yang sering diapresiasi sebagai praktik yang perlu dipertahankan.",
                ]
            )
        )

    render_section_title("🧵", "Ringkasan Tema")
    theme_left, theme_right = st.columns(2)
    with theme_left:
        st.altair_chart(
            _build_theme_chart(suggestion_summary, "#fb8500", "Tema Saran Pembelajaran"),
            use_container_width=True,
        )
    with theme_right:
        st.altair_chart(
            _build_theme_chart(appreciation_summary, "#219ebc", "Tema yang Disukai Siswa"),
            use_container_width=True,
        )

    render_section_title("💡", "Rekomendasi Bacaan dan Tindak Lanjut")
    for recommendation in action_points:
        st.write(f"- {recommendation}")

    sample_col_1, sample_col_2 = st.columns(2)
    with sample_col_1:
        render_section_title("🗣️", "Contoh Saran Representatif")
        st.dataframe(
            sample_suggestions.rename(
                columns={"tema": "Tema", "no": "No", "contoh_komentar": "Contoh komentar"}
            ),
            use_container_width=True,
            hide_index=True,
        )
    with sample_col_2:
        render_section_title("❤️", "Contoh Apresiasi Representatif")
        st.dataframe(
            sample_appreciations.rename(
                columns={"tema": "Tema", "no": "No", "contoh_komentar": "Contoh komentar"}
            ),
            use_container_width=True,
            hide_index=True,
        )

    render_section_title("🗃️", "Data Table")
    saran_view = df[
        [
            "no",
            "saran_pembelajaran",
            "saran_guru",
            "pembelajaran_informatif",
            "guru_informatif",
            "tema_pembelajaran",
            "tema_guru",
        ]
    ].copy()
    saran_view["tema_pembelajaran"] = saran_view["tema_pembelajaran"].apply(", ".join)
    saran_view["tema_guru"] = saran_view["tema_guru"].apply(", ".join)
    saran_view = saran_view.rename(
        columns={
            "no": "No",
            "saran_pembelajaran": "Saran pembelajaran",
            "saran_guru": "Hal yang disukai dari guru",
            "pembelajaran_informatif": "Saran informatif",
            "guru_informatif": "Apresiasi informatif",
            "tema_pembelajaran": "Tema saran",
            "tema_guru": "Tema apresiasi",
        }
    )
    st.dataframe(saran_view, use_container_width=True, hide_index=True)
    st.download_button(
        "Unduh tabel hasil analisis Saran (CSV)",
        data=saran_view.to_csv(index=False).encode("utf-8"),
        file_name="analisis_saran.csv",
        mime="text/csv",
    )


def render_rtl_tab(
    reflection_df: pd.DataFrame,
    suggestion_df: pd.DataFrame,
    source_name: str,
    teacher_name: str,
    school_name: str,
    subject_name: str,
) -> None:
    rtl_df = build_rtl_table(reflection_df, suggestion_df, top_reflection=5, top_suggestions=3)
    default_date = format_indonesian_date(date.today())

    st.subheader(f"Rencana Tindak Lanjut: {teacher_name}")
    st.write(f"Sumber data: `{source_name}` | Analisis gabungan sheet `Refleksi` dan `Saran`")
    st.caption(
        "Format tabel mengikuti struktur sheet `Rencana tindak lanjut` pada file Excel: "
        "permasalahan, rencana perbaikan, strategi, waktu pelaksanaan, indikator keberhasilan, dan dukungan."
    )

    identity_col_1, identity_col_2, identity_col_3 = st.columns(3)
    with identity_col_1:
        school_override = st.text_input("Nama sekolah", value=school_name, key="rtl_school")
    with identity_col_2:
        subject_override = st.text_input("Mata pelajaran", value=subject_name, key="rtl_subject")
    with identity_col_3:
        city_override = st.text_input("Kota dan tanggal", value=f"Bogor, {default_date}", key="rtl_date_line")

    if "," in city_override:
        city_name, document_date = [part.strip() for part in city_override.split(",", 1)]
    else:
        city_name, document_date = "Bogor", city_override.strip()

    render_section_title("🖨️", "Layout Siap Cetak")
    printable_html = _build_printable_rtl_html(
        rtl_df=rtl_df,
        school_name=school_override,
        teacher_name=teacher_name,
        subject_name=subject_override,
        city_name=city_name,
        document_date=document_date,
    )
    st.markdown(printable_html, unsafe_allow_html=True)

    render_section_title("🗂️", "Tabel RTL")
    st.dataframe(rtl_df[RTL_COLUMNS], use_container_width=True, hide_index=True)

    render_section_title("📌", "Catatan Penggunaan")
    st.markdown(
        "\n".join(
            [
                "- Baris awal berasal dari indikator prioritas pada sheet `Refleksi`.",
                "- Baris tambahan berasal dari tema saran yang paling sering muncul pada sheet `Saran`.",
                "- Tabel ini bisa dijadikan draf awal RTL sebelum dipindahkan ke format administrasi final sekolah.",
            ]
        )
    )

    st.download_button(
        "Unduh tabel RTL (CSV)",
        data=rtl_df.to_csv(index=False).encode("utf-8"),
        file_name="rencana_tindak_lanjut.csv",
        mime="text/csv",
    )


def main() -> None:
    inject_app_styles()
    st.title("Dashboard Analisis Refleksi KBM Guru")
    st.caption(
        "Dashboard ini membaca sheet `Refleksi` dan `Saran`, lalu menampilkan insight kuantitatif "
        "dan kualitatif secara terpisah agar tindak lanjut guru lebih terarah."
    )
    render_hero_banner()

    left_spacer, source_col, right_spacer = st.columns([1, 1.8, 1])
    with source_col:
        st.markdown(
            """
            <div class="source-panel">
              <div class="source-chip">📥 Input Workbook</div>
              <div class="source-title">Sumber Data</div>
              <div class="source-text">
                Unggah file Excel atau gunakan path lokal. Panel ini dipusatkan agar tetap nyaman dijangkau
                pada layar ponsel, tablet, maupun desktop.
              </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        uploaded_file = st.file_uploader("Unggah file Excel", type=["xlsx"])
        source_path = st.text_input("Atau gunakan path file", value=str(DEFAULT_EXCEL_PATH))

    try:
        source, source_name = _load_source(uploaded_file, source_path)
        reflection_df = load_reflection_data(source)
        suggestion_df = load_suggestion_data(source)
        teacher_name = extract_teacher_name(source)
        school_name = extract_school_name(source)
        subject_name = infer_subject_name(source)
    except FileNotFoundError:
        st.error("File Excel tidak ditemukan. Unggah file atau periksa path yang digunakan.")
        st.stop()
    except ValueError as exc:
        st.error(str(exc))
        st.stop()
    except Exception as exc:
        st.error(f"Gagal memproses file Excel: {exc}")
        st.stop()

    reflection_tab, suggestion_tab, rtl_tab = st.tabs(
        ["📊 Analisis Refleksi", "💬 Analisis Saran", "🗂️ Rencana Tindak Lanjut"]
    )
    with reflection_tab:
        render_reflection_tab(reflection_df, source_name, teacher_name, priority_count=5)
    with suggestion_tab:
        render_suggestion_tab(suggestion_df, source_name, teacher_name)
    with rtl_tab:
        render_rtl_tab(
            reflection_df,
            suggestion_df,
            source_name,
            teacher_name,
            school_name,
            subject_name,
        )


if __name__ == "__main__":
    main()

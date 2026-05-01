from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from io import BytesIO
from pathlib import Path
from typing import BinaryIO, Literal

import pandas as pd
import re

SHEET_NAME = "Refleksi"
SUGGESTION_SHEET_NAME = "Saran"

DEFAULT_EXCEL_PATH = Path(r"d:\0. 2025-2026\EVALUASI KBM\Acep Rahmat rev1.xlsx")

StatusLabel = Literal["Kekuatan", "Cukup", "Prioritas"]
PolarityLabel = Literal["positive", "negative"]


@dataclass(frozen=True)
class IndicatorMeta:
    polarity: PolarityLabel
    dimension: str
    focus: str


@dataclass(frozen=True)
class ThemeMeta:
    label: str
    keywords: tuple[str, ...]
    recommendation: str


INDICATOR_METADATA: dict[int, IndicatorMeta] = {
    1: IndicatorMeta("positive", "Manajemen kelas", "Pertahankan ketegasan yang tenang dan konsisten."),
    2: IndicatorMeta("positive", "Manajemen kelas", "Perkuat disiplin yang mendidik tanpa mempermalukan siswa."),
    3: IndicatorMeta("positive", "Manajemen kelas", "Jaga konsistensi aturan yang adil untuk semua siswa."),
    4: IndicatorMeta("negative", "Iklim emosional", "Bangun suasana kelas yang aman dan tidak menegangkan."),
    5: IndicatorMeta("negative", "Iklim emosional", "Hindari bahasa yang menyindir atau menjatuhkan mental siswa."),
    6: IndicatorMeta("negative", "Iklim emosional", "Kelola emosi agar koreksi tetap proporsional dan tenang."),
    7: IndicatorMeta("positive", "Empati dan dukungan", "Mulai kelas dengan membangun koneksi singkat dengan siswa."),
    8: IndicatorMeta("positive", "Empati dan dukungan", "Sediakan pengulangan atau pendampingan bagi siswa yang belum paham."),
    9: IndicatorMeta("positive", "Empati dan dukungan", "Perbanyak apresiasi atas usaha, bukan hanya hasil akhir."),
    10: IndicatorMeta("positive", "Empati dan dukungan", "Lebih peka terhadap perubahan perilaku atau kondisi belajar siswa."),
    11: IndicatorMeta("positive", "Empati dan dukungan", "Perkuat diskusi inklusif dan pendampingan saat kerja kelompok."),
    12: IndicatorMeta("negative", "Empati dan dukungan", "Respons cepat saat siswa tidak fokus atau tertidur agar tetap terlibat."),
    13: IndicatorMeta("negative", "Empati dan dukungan", "Sesuaikan ritme belajar ketika energi kelas sedang turun."),
    14: IndicatorMeta("negative", "Empati dan dukungan", "Hindari label atau julukan yang berpotensi merendahkan siswa."),
    15: IndicatorMeta("positive", "Komunikasi pembelajaran", "Gunakan contoh yang dekat dengan dunia siswa dan jurusannya."),
    16: IndicatorMeta("positive", "Komunikasi pembelajaran", "Gunakan analogi untuk menyederhanakan konsep sulit."),
    17: IndicatorMeta("positive", "Komunikasi pembelajaran", "Akhiri pelajaran dengan rangkuman poin inti yang jelas."),
    18: IndicatorMeta("negative", "Komunikasi pembelajaran", "Sederhanakan istilah teknis dan jelaskan maknanya secara bertahap."),
    19: IndicatorMeta("negative", "Komunikasi pembelajaran", "Atur tempo bicara agar poin penting tidak terlewat."),
    20: IndicatorMeta("negative", "Komunikasi pembelajaran", "Pastikan instruksi tugas stabil, jelas, dan tidak berubah-ubah."),
    21: IndicatorMeta("positive", "Manajemen kelas", "Pertahankan gaya mengajar santai yang tetap berwibawa."),
    22: IndicatorMeta("positive", "Manajemen kelas", "Lanjutkan kebiasaan mobile teaching saat siswa mengerjakan tugas."),
    23: IndicatorMeta("positive", "Strategi pembelajaran", "Tingkatkan penggunaan media visual yang menarik dan relevan."),
    24: IndicatorMeta("positive", "Strategi pembelajaran", "Sisipi jeda singkat untuk menyegarkan fokus kelas."),
    25: IndicatorMeta("negative", "Keterlibatan siswa", "Perbanyak kontak mata agar interaksi tidak terpusat ke papan atau layar."),
    26: IndicatorMeta("negative", "Keterlibatan siswa", "Selipkan cek fokus siswa saat penjelasan berlangsung."),
    27: IndicatorMeta("negative", "Keterlibatan siswa", "Variasikan aktivitas agar materi tidak terasa monoton."),
    28: IndicatorMeta("negative", "Keterlibatan siswa", "Pantau aktivitas siswa lebih aktif selama pembelajaran berlangsung."),
}

LOW_SIGNAL_RESPONSES = {
    "",
    "-",
    "ya",
    "tidak",
    "tidak ada",
    "ga ada",
    "gak ada",
    "none",
    "nihil",
    "no",
    "mengajar",
}

SUGGESTION_THEMES: tuple[ThemeMeta, ...] = (
    ThemeMeta(
        "Ice breaking dan kuis",
        ("ice breaking", "ice", "breaking", "quiz", "kuis", "menti", "game"),
        "Tambahkan ice breaking, kuis singkat, atau game ringan di tengah dan akhir sesi.",
    ),
    ThemeMeta(
        "Jeda dan ritme belajar",
        ("jeda", "istirahat", "break", "ngantuk", "fresh", "sejenak"),
        "Atur ritme kelas dengan jeda singkat pada sesi yang panjang agar fokus siswa pulih.",
    ),
    ThemeMeta(
        "Variasi metode dan suasana",
        ("interaktif", "seru", "asik", "monoton", "tidak monoton", "kolaboratif", "menyenangkan"),
        "Variasikan metode belajar supaya suasana tetap hidup dan siswa tidak cepat jenuh.",
    ),
    ThemeMeta(
        "Praktik dan proyek",
        ("praktik", "praktek", "project", "proyek", "hands on"),
        "Perbanyak praktik atau proyek kecil agar materi lebih terasa aplikatif.",
    ),
    ThemeMeta(
        "Kejelasan penjelasan",
        ("jelas", "dipahami", "mengerti", "mengulang", "penjelasan", "menjelaskan"),
        "Pastikan penjelasan inti, contoh, dan pengulangan materi tetap menjadi kekuatan utama.",
    ),
    ThemeMeta(
        "Beban tugas",
        ("tugas", "banyak tugas", "jenuh"),
        "Tinjau beban tugas agar tetap menantang tetapi tidak menurunkan energi belajar.",
    ),
    ThemeMeta(
        "Media dan teknologi",
        ("video", "teknologi", "digital", "slide", "media"),
        "Gunakan media visual dan teknologi pembelajaran untuk menjaga perhatian siswa.",
    ),
    ThemeMeta(
        "Perhatian individual",
        ("perhatikan", "kurang mengerti", "belum paham", "tanya jawab", "fokus"),
        "Tambahkan cek pemahaman dan pendampingan untuk siswa yang masih tertinggal.",
    ),
)

GURU_APPRECIATION_THEMES: tuple[ThemeMeta, ...] = (
    ThemeMeta(
        "Penjelasan jelas",
        ("jelas", "mudah dipahami", "dipahami", "teori", "menjelaskan"),
        "Pertahankan gaya menjelaskan yang jelas dan mudah dipahami karena ini paling banyak diapresiasi.",
    ),
    ThemeMeta(
        "Santai dan seru",
        ("santai", "seru", "asik", "candaan", "humor"),
        "Pertahankan suasana santai dan seru tanpa mengurangi fokus belajar.",
    ),
    ThemeMeta(
        "Sabar dan mengulang",
        ("mengulang", "sabar", "pelan", "diulang"),
        "Lanjutkan kebiasaan mengulang poin penting untuk membantu siswa yang belum paham.",
    ),
    ThemeMeta(
        "Apresiasi dan dukungan",
        ("apresiasi", "dihargai", "memberi apresiasi", "semangat", "mendukung"),
        "Perbanyak apresiasi kecil yang membuat siswa merasa dihargai dan termotivasi.",
    ),
    ThemeMeta(
        "Emosi stabil",
        ("tidak marah", "bad mood", "baik", "ramah"),
        "Jaga kestabilan emosi dan kehadiran positif di kelas karena itu sangat diperhatikan siswa.",
    ),
    ThemeMeta(
        "Interaktif dan praktik",
        ("quiz", "kuis", "praktik", "interaktif", "tanya jawab"),
        "Gabungkan interaksi dan praktik karena siswa menikmati keterlibatan langsung.",
    ),
)

RTL_COLUMNS = [
    "No",
    "Permasalahan",
    "Rencana Perbaikan",
    "Strategi/Metode",
    "Waktu Pelaksanaan",
    "Indikator Keberhasilan",
    "Dukungan yang Dibutuhkan",
]

DIMENSION_THEME_PREFERENCE: dict[str, tuple[str, ...]] = {
    "Keterlibatan siswa": ("Ice breaking dan kuis", "Variasi metode dan suasana", "Jeda dan ritme belajar"),
    "Strategi pembelajaran": ("Praktik dan proyek", "Media dan teknologi", "Ice breaking dan kuis"),
    "Komunikasi pembelajaran": ("Kejelasan penjelasan", "Perhatian individual", "Ice breaking dan kuis"),
    "Empati dan dukungan": ("Perhatian individual", "Jeda dan ritme belajar", "Variasi metode dan suasana"),
    "Manajemen kelas": ("Variasi metode dan suasana", "Ice breaking dan kuis", "Perhatian individual"),
    "Iklim emosional": ("Jeda dan ritme belajar", "Perhatian individual", "Variasi metode dan suasana"),
}

THEME_EXECUTION_MAP: dict[str, dict[str, str]] = {
    "Ice breaking dan kuis": {
        "strategy": "Sisipi ice breaking 5-7 menit dan kuis formatif singkat di tengah atau akhir pembelajaran.",
        "support": "Bank kuis, proyektor, internet, dan aplikasi kuis interaktif.",
        "success": "Siswa kembali fokus, transisi kelas lebih hidup, dan partisipasi saat cek pemahaman meningkat.",
    },
    "Jeda dan ritme belajar": {
        "strategy": "Bagi sesi panjang menjadi beberapa blok belajar dengan jeda singkat, refleksi, atau peregangan.",
        "support": "Rundown pembelajaran, timer kelas, dan kesepakatan jeda bersama siswa.",
        "success": "Keluhan jenuh atau mengantuk berkurang dan daya fokus siswa lebih terjaga sampai akhir sesi.",
    },
    "Variasi metode dan suasana": {
        "strategy": "Kombinasikan diskusi, studi kasus, demonstrasi singkat, dan aktivitas kolaboratif agar kelas tidak monoton.",
        "support": "Contoh aktivitas, lembar kerja ringkas, dan kolaborasi ide dengan guru sejawat.",
        "success": "Suasana kelas lebih aktif, siswa lebih terlibat, dan interaksi dua arah meningkat.",
    },
    "Praktik dan proyek": {
        "strategy": "Tambahkan praktik terbimbing, mini project, atau latihan kontekstual setelah penjelasan konsep.",
        "support": "Perangkat praktik, contoh project sederhana, dan alokasi waktu praktik yang cukup.",
        "success": "Siswa lebih cepat memahami aplikasi materi dan hasil kerja lebih mandiri.",
    },
    "Kejelasan penjelasan": {
        "strategy": "Pertahankan penjelasan bertahap dengan contoh konkret, lalu tutup dengan rangkuman atau cek pemahaman.",
        "support": "Slide ringkas, contoh kasus dekat dengan siswa, dan bank pertanyaan reflektif.",
        "success": "Siswa menyatakan materi lebih mudah dipahami dan kesalahan karena salah instruksi menurun.",
    },
    "Beban tugas": {
        "strategy": "Tinjau volume tugas dan ubah sebagian menjadi latihan singkat atau diskusi terarah.",
        "support": "Perencanaan asesmen yang seimbang dan koordinasi target tugas mingguan.",
        "success": "Siswa tetap tertantang tetapi tidak cepat jenuh atau kehilangan fokus belajar.",
    },
    "Media dan teknologi": {
        "strategy": "Gunakan video, visual, atau tools digital sederhana untuk memperkuat penjelasan konsep penting.",
        "support": "Akses media, perangkat presentasi, dan materi visual yang siap pakai.",
        "success": "Perhatian siswa lebih terjaga dan materi lebih mudah diingat kembali.",
    },
    "Perhatian individual": {
        "strategy": "Tambahkan cek pemahaman, observasi singkat, dan pendampingan saat ada siswa yang tertinggal.",
        "support": "Catatan monitoring siswa, pertanyaan pemantik, dan waktu follow-up singkat.",
        "success": "Lebih banyak siswa berani bertanya dan siswa yang tertinggal cepat terdeteksi.",
    },
}


def _coerce_source(source: str | Path | BytesIO | BinaryIO) -> str | Path | BytesIO | BinaryIO:
    if isinstance(source, BytesIO):
        source.seek(0)
        return source

    if isinstance(source, (str, Path)):
        return source

    if hasattr(source, "read"):
        content = source.read()
        if hasattr(source, "seek"):
            source.seek(0)
        return BytesIO(content)

    raise TypeError("Sumber file harus berupa path atau file-like object.")


def extract_teacher_name(source: str | Path | BytesIO | BinaryIO) -> str:
    df = pd.read_excel(_coerce_source(source), sheet_name=SHEET_NAME, header=None)
    possible_name = df.iloc[3, 1] if len(df.index) > 3 and len(df.columns) > 1 else None
    if pd.isna(possible_name):
        return "Guru"
    return str(possible_name).strip()


def extract_school_name(source: str | Path | BytesIO | BinaryIO) -> str:
    df = pd.read_excel(_coerce_source(source), sheet_name=SHEET_NAME, header=None)
    possible_school = df.iloc[1, 0] if len(df.index) > 1 and len(df.columns) > 0 else None
    if pd.isna(possible_school):
        return "Satuan Pendidikan"
    return str(possible_school).strip()


def infer_subject_name(source: str | Path | BytesIO | BinaryIO) -> str:
    df = pd.read_excel(_coerce_source(source), sheet_name=SUGGESTION_SHEET_NAME, header=None)
    candidates: list[str] = []
    if len(df.index) > 4 and len(df.columns) > 2 and pd.notna(df.iloc[4, 2]):
        candidates.append(str(df.iloc[4, 2]))

    for candidate in candidates:
        match = re.search(r"mata pelajaran\s+(.+?),?\s+ketika", candidate, flags=re.IGNORECASE)
        if match:
            return match.group(1).strip()
    return "Kejuruan PPLG"


def format_indonesian_date(value: date) -> str:
    months = {
        1: "Januari",
        2: "Februari",
        3: "Maret",
        4: "April",
        5: "Mei",
        6: "Juni",
        7: "Juli",
        8: "Agustus",
        9: "September",
        10: "Oktober",
        11: "November",
        12: "Desember",
    }
    return f"{value.day} {months[value.month]} {value.year}"


def load_reflection_data(source: str | Path | BytesIO | BinaryIO) -> pd.DataFrame:
    coerced_source = _coerce_source(source)

    try:
        raw = pd.read_excel(coerced_source, sheet_name=SHEET_NAME, header=None)
    except ValueError as exc:
        raise ValueError("Sheet 'Refleksi' tidak ditemukan pada file Excel.") from exc

    data = raw.iloc[6:, [0, 1, 2]].copy()
    data.columns = ["no", "indikator", "skor_raw"]
    data["no"] = pd.to_numeric(data["no"], errors="coerce")
    data["skor_raw"] = pd.to_numeric(data["skor_raw"], errors="coerce")
    data["indikator"] = data["indikator"].astype("string").str.strip()
    data = data.dropna(subset=["no", "indikator", "skor_raw"]).copy()
    data["no"] = data["no"].astype(int)

    if len(data) != 28:
        raise ValueError(f"Jumlah indikator tidak sesuai. Ditemukan {len(data)} indikator, seharusnya 28.")

    missing_metadata = sorted(set(data["no"]) - set(INDICATOR_METADATA))
    if missing_metadata:
        raise ValueError(f"Metadata indikator belum lengkap untuk nomor: {missing_metadata}")

    data["polarity"] = data["no"].map(lambda num: INDICATOR_METADATA[num].polarity)
    data["dimension"] = data["no"].map(lambda num: INDICATOR_METADATA[num].dimension)
    data["focus"] = data["no"].map(lambda num: INDICATOR_METADATA[num].focus)
    data["skor_persen"] = data["skor_raw"] * 100
    data["skor_adjusted"] = data.apply(
        lambda row: row["skor_raw"] if row["polarity"] == "positive" else 1 - row["skor_raw"],
        axis=1,
    )
    data["skor_adjusted_persen"] = data["skor_adjusted"] * 100
    data["status"] = data["skor_adjusted_persen"].apply(categorize_status)

    return data


def categorize_status(score: float) -> StatusLabel:
    if score >= 80:
        return "Kekuatan"
    if score >= 60:
        return "Cukup"
    return "Prioritas"


def build_overview_metrics(df: pd.DataFrame) -> dict[str, float | int]:
    strengths = int((df["status"] == "Kekuatan").sum())
    priorities = int((df["status"] == "Prioritas").sum())
    enough = int((df["status"] == "Cukup").sum())
    overall = round(float(df["skor_adjusted_persen"].mean()), 2)

    return {
        "overall_score": overall,
        "strength_count": strengths,
        "priority_count": priorities,
        "enough_count": enough,
        "indicator_count": int(len(df)),
    }


def build_dimension_summary(df: pd.DataFrame) -> pd.DataFrame:
    summary = (
        df.groupby("dimension", as_index=False)
        .agg(
            skor_dimensi=("skor_adjusted_persen", "mean"),
            kekuatan=("status", lambda s: int((s == "Kekuatan").sum())),
            prioritas=("status", lambda s: int((s == "Prioritas").sum())),
            indikator=("no", "count"),
        )
        .sort_values("skor_dimensi", ascending=False)
    )
    summary["skor_dimensi"] = summary["skor_dimensi"].round(2)
    return summary


def build_priority_table(df: pd.DataFrame, top_n: int = 5) -> pd.DataFrame:
    priority = (
        df.sort_values(["skor_adjusted_persen", "skor_persen"], ascending=[True, True])
        .head(top_n)
        .copy()
    )
    priority["rekomendasi"] = priority.apply(build_indicator_recommendation, axis=1)
    return priority[
        [
            "no",
            "dimension",
            "indikator",
            "polarity",
            "skor_persen",
            "skor_adjusted_persen",
            "status",
            "rekomendasi",
        ]
    ]


def build_indicator_recommendation(row: pd.Series) -> str:
    rounded_score = round(float(row["skor_adjusted_persen"]), 1)
    if row["polarity"] == "negative":
        return (
            f"Skor refleksi {rounded_score} menunjukkan perilaku negatif ini masih terasa oleh sebagian siswa. "
            f"Fokus perbaikan: {row['focus']}"
        )

    return (
        f"Skor refleksi {rounded_score} menunjukkan praktik positif ini belum konsisten dirasakan siswa. "
        f"Fokus penguatan: {row['focus']}"
    )


def build_dimension_recommendation(summary_df: pd.DataFrame) -> str:
    weakest = summary_df.sort_values("skor_dimensi", ascending=True).iloc[0]
    return (
        f"Dimensi terendah saat ini adalah {weakest['dimension']} dengan skor rata-rata "
        f"{weakest['skor_dimensi']:.2f}. Jadikan dimensi ini sebagai fokus pengembangan semester berikutnya."
    )


def format_table_for_download(df: pd.DataFrame) -> pd.DataFrame:
    download_df = df.copy()
    for column in ["skor_persen", "skor_adjusted_persen"]:
        download_df[column] = download_df[column].round(2)
    return download_df


def normalize_text(text: str) -> str:
    normalized = re.sub(r"\s+", " ", str(text).strip().lower())
    return normalized


def is_informative_response(text: str) -> bool:
    normalized = normalize_text(text)
    return normalized not in LOW_SIGNAL_RESPONSES and len(normalized.split()) >= 3


def detect_themes(text: str, theme_library: tuple[ThemeMeta, ...]) -> list[str]:
    normalized = normalize_text(text)
    if not is_informative_response(normalized):
        return ["Respons singkat"]

    matches = [theme.label for theme in theme_library if any(keyword in normalized for keyword in theme.keywords)]
    return matches or ["Lainnya"]


def load_suggestion_data(source: str | Path | BytesIO | BinaryIO) -> pd.DataFrame:
    coerced_source = _coerce_source(source)

    try:
        raw = pd.read_excel(coerced_source, sheet_name=SUGGESTION_SHEET_NAME, header=None)
    except ValueError as exc:
        raise ValueError("Sheet 'Saran' tidak ditemukan pada file Excel.") from exc

    data = raw.iloc[5:, [0, 1, 2]].copy()
    data.columns = ["no", "saran_pembelajaran", "saran_guru"]
    data["no"] = pd.to_numeric(data["no"], errors="coerce")
    data = data.dropna(subset=["no"]).copy()
    data["no"] = data["no"].astype(int)

    for column in ["saran_pembelajaran", "saran_guru"]:
        data[column] = data[column].fillna("").astype(str).str.strip()

    data["pembelajaran_informatif"] = data["saran_pembelajaran"].apply(is_informative_response)
    data["guru_informatif"] = data["saran_guru"].apply(is_informative_response)
    data["kata_pembelajaran"] = data["saran_pembelajaran"].str.split().str.len()
    data["kata_guru"] = data["saran_guru"].str.split().str.len()
    data["tema_pembelajaran"] = data["saran_pembelajaran"].apply(lambda text: detect_themes(text, SUGGESTION_THEMES))
    data["tema_guru"] = data["saran_guru"].apply(lambda text: detect_themes(text, GURU_APPRECIATION_THEMES))

    return data


def build_suggestion_overview(df: pd.DataFrame) -> dict[str, float | int]:
    return {
        "total_respon": int(len(df)),
        "saran_informatif": int(df["pembelajaran_informatif"].sum()),
        "apresiasi_informatif": int(df["guru_informatif"].sum()),
        "rata_kata_saran": round(float(df["kata_pembelajaran"].mean()), 1),
        "rata_kata_apresiasi": round(float(df["kata_guru"].mean()), 1),
    }


def build_theme_summary(
    df: pd.DataFrame,
    theme_column: str,
    informative_column: str,
    total_label: str,
) -> pd.DataFrame:
    exploded = df[[theme_column, informative_column]].explode(theme_column)
    summary = (
        exploded.groupby(theme_column, as_index=False)
        .size()
        .rename(columns={theme_column: "tema", "size": "jumlah"})
        .sort_values("jumlah", ascending=False)
    )
    summary = summary[summary["tema"] != "Respons singkat"].copy()
    denominator = max(int(df[informative_column].sum()), 1)
    summary["persentase"] = (summary["jumlah"] / denominator * 100).round(2)
    summary["basis"] = total_label
    return summary


def build_representative_comments(df: pd.DataFrame, text_column: str, theme_column: str, top_n: int = 8) -> pd.DataFrame:
    samples: list[dict[str, str | int]] = []
    seen_themes: set[str] = set()

    exploded = df[["no", text_column, theme_column]].explode(theme_column).copy()
    exploded["panjang"] = exploded[text_column].astype(str).str.len()

    for _, row in exploded.sort_values("panjang", ascending=False).iterrows():
        tema = row[theme_column]
        komentar = str(row[text_column]).strip()
        if tema in seen_themes or tema in {"Respons singkat"} or not is_informative_response(komentar):
            continue
        samples.append({"tema": tema, "no": int(row["no"]), "contoh_komentar": komentar})
        seen_themes.add(tema)
        if len(samples) >= top_n:
            break

    return pd.DataFrame(samples)


def build_suggestion_recommendations(suggestion_summary: pd.DataFrame, appreciation_summary: pd.DataFrame) -> list[str]:
    recommendation_map = {theme.label: theme.recommendation for theme in SUGGESTION_THEMES + GURU_APPRECIATION_THEMES}
    suggestions: list[str] = []

    for tema in suggestion_summary["tema"].head(3):
        if tema in recommendation_map:
            suggestions.append(recommendation_map[tema])

    for tema in appreciation_summary["tema"].head(2):
        if tema in recommendation_map:
            text = recommendation_map[tema]
            if text not in suggestions:
                suggestions.append(text)

    return suggestions


def _pick_related_theme(dimension: str, available_themes: list[str]) -> str:
    preferred = DIMENSION_THEME_PREFERENCE.get(dimension, ())
    for theme in preferred:
        if theme in available_themes:
            return theme
    return available_themes[0] if available_themes else "Variasi metode dan suasana"


def _theme_execution(theme: str) -> dict[str, str]:
    return THEME_EXECUTION_MAP.get(
        theme,
        {
            "strategy": "Gunakan strategi yang relevan dengan kebutuhan kelas dan respons siswa.",
            "support": "Kolaborasi guru, perangkat ajar, dan perencanaan pembelajaran yang konsisten.",
            "success": "Siswa merasakan perbaikan pada proses belajar dan keterlibatan kelas meningkat.",
        },
    )


def build_rtl_table(reflection_df: pd.DataFrame, suggestion_df: pd.DataFrame, top_reflection: int = 5, top_suggestions: int = 3) -> pd.DataFrame:
    priority_df = build_priority_table(reflection_df, top_n=top_reflection)
    suggestion_summary = build_theme_summary(
        suggestion_df,
        theme_column="tema_pembelajaran",
        informative_column="pembelajaran_informatif",
        total_label="Saran pembelajaran informatif",
    )
    appreciation_summary = build_theme_summary(
        suggestion_df,
        theme_column="tema_guru",
        informative_column="guru_informatif",
        total_label="Apresiasi guru informatif",
    )

    top_suggestion_themes = [
        theme for theme in suggestion_summary["tema"].tolist() if theme != "Lainnya"
    ][: top_suggestions + top_reflection]
    top_appreciations = [
        theme for theme in appreciation_summary["tema"].tolist() if theme != "Lainnya"
    ][:2]
    strength_text = ", ".join(top_appreciations) if top_appreciations else "penjelasan yang jelas"

    rows: list[dict[str, str | int]] = []
    used_themes: set[str] = set()

    for index, row in enumerate(priority_df.itertuples(index=False), start=1):
        related_theme = _pick_related_theme(row.dimension, top_suggestion_themes)
        used_themes.add(related_theme)
        execution = _theme_execution(related_theme)

        rows.append(
            {
                "No": index,
                "Permasalahan": f"{row.indikator} Skor refleksi saat ini {row.skor_adjusted_persen:.2f}.",
                "Rencana Perbaikan": (
                    f"{row.rekomendasi} Masukan siswa juga menonjol pada tema {related_theme.lower()}."
                ),
                "Strategi/Metode": (
                    f"{execution['strategy']} Tetap pertahankan kekuatan guru pada aspek {strength_text.lower()}."
                ),
                "Waktu Pelaksanaan": "Mulai diterapkan pada 2-4 pertemuan berikutnya dan dievaluasi tiap akhir pekan.",
                "Indikator Keberhasilan": execution["success"],
                "Dukungan yang Dibutuhkan": execution["support"],
            }
        )

    remaining_themes = [theme for theme in top_suggestion_themes if theme not in used_themes][:top_suggestions]
    for offset, theme in enumerate(remaining_themes, start=len(rows) + 1):
        theme_row = suggestion_summary[suggestion_summary["tema"] == theme].iloc[0]
        execution = _theme_execution(theme)
        rows.append(
            {
                "No": offset,
                "Permasalahan": (
                    f"Siswa banyak menyarankan tema {theme.lower()} dengan {int(theme_row['jumlah'])} respons "
                    f"atau {float(theme_row['persentase']):.2f}% dari respons informatif."
                ),
                "Rencana Perbaikan": (
                    f"Jadikan tema {theme.lower()} sebagai penguatan rutin pembelajaran tanpa menghilangkan "
                    f"kekuatan utama guru pada aspek {strength_text.lower()}."
                ),
                "Strategi/Metode": execution["strategy"],
                "Waktu Pelaksanaan": "Disisipkan secara konsisten dalam perencanaan pembelajaran bulan berjalan.",
                "Indikator Keberhasilan": execution["success"],
                "Dukungan yang Dibutuhkan": execution["support"],
            }
        )

    rtl_df = pd.DataFrame(rows, columns=RTL_COLUMNS)
    return rtl_df

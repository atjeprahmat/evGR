from __future__ import annotations

from datetime import date
import tempfile
import unittest
from pathlib import Path

import pandas as pd

from reflection_analysis import (
    DEFAULT_EXCEL_PATH,
    RTL_COLUMNS,
    build_dimension_summary,
    build_overview_metrics,
    build_priority_table,
    build_representative_comments,
    build_rtl_table,
    build_suggestion_overview,
    build_theme_summary,
    extract_school_name,
    format_indonesian_date,
    infer_subject_name,
    load_reflection_data,
    load_suggestion_data,
)


class ReflectionAnalysisTests(unittest.TestCase):
    def test_missing_sheet_raises_clear_error(self) -> None:
        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
            temp_path = Path(tmp.name)

        try:
            with pd.ExcelWriter(temp_path) as writer:
                pd.DataFrame({"x": [1, 2, 3]}).to_excel(writer, sheet_name="BukanRefleksi", index=False)

            with self.assertRaisesRegex(ValueError, "Sheet 'Refleksi' tidak ditemukan"):
                load_reflection_data(temp_path)
        finally:
            if temp_path.exists():
                temp_path.unlink()

    def test_loads_expected_indicator_count(self) -> None:
        df = load_reflection_data(DEFAULT_EXCEL_PATH)
        self.assertEqual(len(df), 28)

    def test_negative_items_are_reversed_correctly(self) -> None:
        df = load_reflection_data(DEFAULT_EXCEL_PATH).set_index("no")
        self.assertAlmostEqual(df.loc[5, "skor_raw"], 0.0, places=6)
        self.assertAlmostEqual(df.loc[5, "skor_adjusted"], 1.0, places=6)
        self.assertAlmostEqual(df.loc[14, "skor_adjusted"], 1 - df.loc[14, "skor_raw"], places=6)
        self.assertAlmostEqual(df.loc[26, "skor_adjusted"], 1 - df.loc[26, "skor_raw"], places=6)
        self.assertAlmostEqual(df.loc[27, "skor_adjusted"], 1 - df.loc[27, "skor_raw"], places=6)

    def test_adjusted_scores_stay_in_valid_range(self) -> None:
        df = load_reflection_data(DEFAULT_EXCEL_PATH)
        self.assertTrue(df["skor_adjusted_persen"].between(0, 100).all())

    def test_priority_table_and_dimension_summary_are_consistent(self) -> None:
        df = load_reflection_data(DEFAULT_EXCEL_PATH)
        priority = build_priority_table(df, top_n=5)
        dimension_summary = build_dimension_summary(df)
        overview = build_overview_metrics(df)

        self.assertEqual(len(priority), 5)
        self.assertTrue(priority["rekomendasi"].str.len().gt(0).all())
        self.assertEqual(int(dimension_summary["indikator"].sum()), 28)
        self.assertEqual(overview["indicator_count"], 28)

    def test_load_suggestion_data_builds_expected_columns(self) -> None:
        df = load_suggestion_data(DEFAULT_EXCEL_PATH)
        self.assertGreater(len(df), 0)
        self.assertIn("tema_pembelajaran", df.columns)
        self.assertIn("tema_guru", df.columns)
        self.assertIn("pembelajaran_informatif", df.columns)
        self.assertIn("guru_informatif", df.columns)

    def test_suggestion_summary_and_samples_are_non_empty(self) -> None:
        df = load_suggestion_data(DEFAULT_EXCEL_PATH)
        overview = build_suggestion_overview(df)
        suggestion_summary = build_theme_summary(
            df,
            theme_column="tema_pembelajaran",
            informative_column="pembelajaran_informatif",
            total_label="Saran pembelajaran informatif",
        )
        sample_comments = build_representative_comments(df, "saran_pembelajaran", "tema_pembelajaran")

        self.assertGreater(overview["total_respon"], 0)
        self.assertGreaterEqual(overview["saran_informatif"], 1)
        self.assertFalse(suggestion_summary.empty)
        self.assertFalse(sample_comments.empty)
        self.assertTrue(sample_comments["contoh_komentar"].str.len().gt(0).all())

    def test_rtl_table_has_expected_structure(self) -> None:
        reflection_df = load_reflection_data(DEFAULT_EXCEL_PATH)
        suggestion_df = load_suggestion_data(DEFAULT_EXCEL_PATH)
        rtl_df = build_rtl_table(reflection_df, suggestion_df, top_reflection=5, top_suggestions=3)

        self.assertEqual(list(rtl_df.columns), RTL_COLUMNS)
        self.assertGreaterEqual(len(rtl_df), 5)
        self.assertTrue(rtl_df["Permasalahan"].str.len().gt(0).all())
        self.assertTrue(rtl_df["Rencana Perbaikan"].str.len().gt(0).all())
        self.assertTrue(rtl_df["Strategi/Metode"].str.len().gt(0).all())

    def test_profile_helpers_extract_expected_defaults(self) -> None:
        school_name = extract_school_name(DEFAULT_EXCEL_PATH)
        subject_name = infer_subject_name(DEFAULT_EXCEL_PATH)
        formatted_date = format_indonesian_date(date(2026, 5, 1))

        self.assertEqual(school_name, "SMK WIKRAMA BOGOR")
        self.assertIn("PPLG", subject_name)
        self.assertEqual(formatted_date, "1 Mei 2026")


if __name__ == "__main__":
    unittest.main()

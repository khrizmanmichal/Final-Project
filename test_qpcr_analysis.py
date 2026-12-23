import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import pandas as pd
from matplotlib.colors import to_hex
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from qpcr_analysis import (
    COMPARISON_PAIRS,
    analyze_files,
    analysis_output_files,
    available_assay_targets,
    available_sample_names_for_merge,
    build_sample_group_aliases,
    copy_analysis_outputs,
    existing_analysis_outputs,
    export_publication_presentation,
    graph_colors_for_groups,
    mark_tutorial_as_seen,
    paired_annotations_for_pairs,
    paired_tests,
    p_value_significance,
    raw_sample_names_in_files,
    read_assay_file,
    renamed_sample_group,
    restore_sample_group_state,
    sample_aliases_in_files,
    save_analysis_workbook,
    snapshot_sample_group_state,
    split_sample_groups,
    tutorial_has_been_seen,
)


PROJECT_DIR = Path(__file__).resolve().parent
EXAMPLE_FILE = PROJECT_DIR / "input" / "WellResult-2026-11-22-141054.csv"


class SampleNameTests(unittest.TestCase):
    def test_tutorial_is_shown_until_seen_preference_is_saved(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            tutorial_flag = Path(temp_dir) / "settings" / "tutorial_seen"

            self.assertFalse(tutorial_has_been_seen(tutorial_flag))

            mark_tutorial_as_seen(tutorial_flag)

            self.assertTrue(tutorial_has_been_seen(tutorial_flag))
            self.assertEqual(tutorial_flag.read_text(encoding="utf-8"), "seen\n")

            mark_tutorial_as_seen(tutorial_flag, seen=False)

            self.assertFalse(tutorial_has_been_seen(tutorial_flag))
            self.assertFalse(tutorial_flag.exists())

    def test_p_value_significance_uses_conventional_thresholds(self):
        self.assertEqual(p_value_significance(0.00009), "****")
        self.assertEqual(p_value_significance(0.0001), "***")
        self.assertEqual(p_value_significance(0.001), "**")
        self.assertEqual(p_value_significance(0.01), "*")
        self.assertEqual(p_value_significance(0.05), "ns")
        self.assertEqual(p_value_significance(float("nan")), "n/a")

    def test_paired_tests_report_missing_comparisons(self):
        pair_results = pd.DataFrame(
            columns=["Comparison", "Condition dCT", "Baseline dCT"]
        )

        results = paired_tests(pair_results)

        self.assertEqual(
            list(results["Comparison"]),
            [
                f"{baseline} vs {condition}"
                for baseline, condition in COMPARISON_PAIRS.items()
            ],
        )
        self.assertTrue(results["p"].isna().all())
        self.assertTrue(results["Significance"].eq("n/a").all())

    def test_graph_annotations_only_include_paired_deletion_comparisons(self):
        paired_results = pd.DataFrame(
            [
                {"Comparison": "WT vs wt del pub", "p": 0.0001},
                {"Comparison": "hsp150 (+) vs hsp (+) del pub", "p": 0.001},
                {"Comparison": "hsp150 (-) vs hsp (-) del pub", "p": 0.02},
                {"Comparison": "WT vs hsp150 (+)", "p": 0.00001},
            ]
        )

        annotations = paired_annotations_for_pairs(
            paired_results, COMPARISON_PAIRS
        )

        expected_pairs = {
            frozenset((baseline, condition))
            for baseline, condition in COMPARISON_PAIRS.items()
        }
        actual_pairs = {
            frozenset((item["group1"], item["group2"]))
            for item in annotations
        }
        self.assertEqual(actual_pairs, expected_pairs)
        self.assertEqual(len(annotations), len(COMPARISON_PAIRS))
        self.assertEqual(
            [item["p_value"] for item in annotations],
            [0.0001, 0.001, 0.02],
        )

    def test_locked_output_workbook_is_saved_to_numbered_alternative(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            output_workbook = Path(temp_dir) / "HSP150_qPCR_analysis.xlsx"
            output_workbook.write_text("locked", encoding="utf-8")
            actual_excel_writer = pd.ExcelWriter
            writer_attempts = []

            def excel_writer(path, *args, **kwargs):
                writer_attempts.append(Path(path))
                if len(writer_attempts) == 1:
                    raise PermissionError("workbook is in use")
                return actual_excel_writer(path, *args, **kwargs)

            with patch("qpcr_analysis.pd.ExcelWriter", side_effect=excel_writer):
                saved_workbook = save_analysis_workbook(
                    output_workbook,
                    {"Results": pd.DataFrame({"value": [1]})},
                )

            self.assertEqual(
                saved_workbook.name, "HSP150_qPCR_analysis_1.xlsx"
            )
            self.assertEqual(output_workbook.read_text(encoding="utf-8"), "locked")
            self.assertEqual(
                pd.read_excel(saved_workbook, sheet_name="Results")["value"].tolist(),
                [1],
            )

    def test_additional_analysis_copies_use_unique_run_folders(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            output_dir = Path(temp_dir) / "output"
            archive_dir = Path(temp_dir) / "archive"
            workbook, p_values_workbook = analyze_files(
                [EXAMPLE_FILE], output_dir
            )
            comparisons = pd.read_excel(
                workbook, sheet_name="Pairwise comparisons"
            )

            first_copy = copy_analysis_outputs(
                workbook, p_values_workbook, archive_dir
            )
            second_copy = copy_analysis_outputs(
                workbook, p_values_workbook, archive_dir
            )

            expected_files = {
                workbook.name,
                p_values_workbook.name,
                "HSP150_abundance_vs_WT.png",
                "HSP150_abundance_vs_WT.pdf",
            }
            if not comparisons.empty:
                expected_files.update(
                    {
                        "HSP150_paired_comparisons.png",
                        "HSP150_paired_comparisons.pdf",
                    }
                )
            self.assertEqual(
                {
                    path.name
                    for path in analysis_output_files(
                        workbook, p_values_workbook
                    )
                },
                expected_files,
            )
            self.assertNotEqual(first_copy, second_copy)
            self.assertEqual(
                {path.name for path in output_dir.iterdir()}, expected_files
            )
            self.assertEqual(
                {path.name for path in first_copy.iterdir()}, expected_files
            )
            self.assertEqual(
                {path.name for path in second_copy.iterdir()}, expected_files
            )

    def test_permanent_run_outputs_are_copied_to_default_output_folder(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            permanent_run_dir = (
                Path(temp_dir) / "permanent" / "HSP150_qPCR_analysis_run"
            )
            output_dir = Path(temp_dir) / "output"
            workbook, p_values_workbook = analyze_files(
                [EXAMPLE_FILE], permanent_run_dir
            )
            comparisons = pd.read_excel(
                workbook, sheet_name="Pairwise comparisons"
            )

            output_copy = copy_analysis_outputs(
                workbook,
                p_values_workbook,
                output_dir,
                dated_subfolder=False,
            )

            expected_files = {
                workbook.name,
                p_values_workbook.name,
                "HSP150_abundance_vs_WT.png",
                "HSP150_abundance_vs_WT.pdf",
            }
            if not comparisons.empty:
                expected_files.update(
                    {
                        "HSP150_paired_comparisons.png",
                        "HSP150_paired_comparisons.pdf",
                    }
                )
            self.assertEqual(output_copy, output_dir)
            self.assertEqual(
                {path.name for path in output_dir.iterdir()}, expected_files
            )
            self.assertTrue(workbook.is_file())
            self.assertTrue(p_values_workbook.is_file())

    def test_existing_results_require_both_workbooks(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            output_directory = Path(temp_dir)
            workbook = output_directory / "HSP150_qPCR_analysis.xlsx"
            p_values_workbook = output_directory / "HSP150_qPCR_p_values.xlsx"

            self.assertIsNone(existing_analysis_outputs(output_directory))

            workbook.touch()
            self.assertIsNone(existing_analysis_outputs(output_directory))

            p_values_workbook.touch()
            self.assertEqual(
                existing_analysis_outputs(output_directory),
                (workbook, p_values_workbook),
            )

    def test_publication_export_includes_figures_titles_and_captions(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            output_directory = Path(temp_dir) / "results"
            workbook, p_values_workbook = analyze_files(
                [EXAMPLE_FILE], output_directory
            )
            presentation_path = Path(temp_dir) / "publication_figures.pptx"

            exported_path = export_publication_presentation(
                workbook, p_values_workbook, presentation_path
            )
            presentation = Presentation(str(exported_path))

        self.assertEqual(len(presentation.slides), 2)
        slide_texts = [
            "\n".join(
                shape.text
                for shape in slide.shapes
                if shape.has_text_frame
            )
            for slide in presentation.slides
        ]
        self.assertIn(
            "Figure 1. HSP150 mRNA abundance relative to WT",
            slide_texts[0],
        )
        self.assertIn("2^-ΔΔCq", slide_texts[0])
        self.assertIn(
            "Figure 2. HSP150 fold change relative to matched baseline",
            slide_texts[1],
        )
        self.assertTrue(
            all(
                any(
                    shape.shape_type == MSO_SHAPE_TYPE.PICTURE
                    for shape in slide.shapes
                )
                for slide in presentation.slides
            )
        )

    def test_grouped_excel_aliases_keep_all_paired_comparisons(self):
        source_data = pd.read_csv(EXAMPLE_FILE)
        source_data["Sample"] = source_data["Sample"].replace(
            {
                "WT": "wt",
                "hsp150 (+)": "hsp+",
                "hsp (+) del pub": "hsp+ del pub",
                "hsp150 (-)": "hsp-",
                "hsp (-) del pub": "hsp- del pub",
            }
        )

        with tempfile.TemporaryDirectory() as temp_dir:
            variant_file = Path(temp_dir) / "variant_names.csv"
            source_data.to_csv(variant_file, index=False)
            input_files = [EXAMPLE_FILE, variant_file]
            sample_names = raw_sample_names_in_files(input_files)
            group_assignments = {
                "WT": 1,
                "wt": 1,
                "hsp150 (+)": 2,
                "hsp+": 2,
                "hsp150 (-)": 3,
                "hsp-": 3,
                "wt del pub": 4,
                "hsp (+) del pub": 5,
                "hsp+ del pub": 5,
                "hsp (-) del pub": 6,
                "hsp- del pub": 6,
            }
            sample_aliases, _ = build_sample_group_aliases(
                sample_names, group_assignments, 6
            )
            workbook, p_values_workbook = analyze_files(
                input_files,
                temp_dir,
                sample_aliases=sample_aliases,
            )
            comparisons = pd.read_excel(
                workbook, sheet_name="Pairwise comparisons"
            )
            paired_tests = pd.read_excel(workbook, sheet_name="Paired t-tests")
            anova = pd.read_excel(workbook, sheet_name="ANOVA vs WT")
            tukey = pd.read_excel(workbook, sheet_name="Tukey HSD vs WT")
            with pd.ExcelFile(p_values_workbook) as p_values_excel:
                p_value_sheets = {
                    name: pd.read_excel(p_values_workbook, sheet_name=name)
                    for name in p_values_excel.sheet_names
                }
            self.assertTrue(p_values_workbook.exists())
            for graph_name in (
                "HSP150_abundance_vs_WT",
                "HSP150_paired_comparisons",
            ):
                self.assertTrue(
                    (Path(temp_dir) / f"{graph_name}.png").exists(),
                    graph_name,
                )

        self.assertEqual(
            set(comparisons["Comparison"]),
            {
                f"{baseline} vs {condition}"
                for baseline, condition in COMPARISON_PAIRS.items()
            },
        )
        self.assertTrue(
            comparisons.groupby("Comparison")["Biological Replicate"]
            .nunique()
            .eq(2)
            .all()
        )
        self.assertEqual(
            set(paired_tests["Comparison"]),
            {
                f"{baseline} vs {condition}"
                for baseline, condition in COMPARISON_PAIRS.items()
            },
        )
        self.assertTrue(paired_tests["Status"].eq("OK").all())
        self.assertIn("p", paired_tests.columns)
        self.assertIn("Significance", paired_tests.columns)
        self.assertIn("p", anova.columns)
        self.assertIn("Significance", anova.columns)
        self.assertIn("p-adj", tukey.columns)
        self.assertIn("Significance", tukey.columns)
        self.assertEqual(
            set(p_value_sheets),
            {"Paired t-tests", "One-way ANOVA", "Tukey HSD"},
        )
        self.assertIn("p", p_value_sheets["Paired t-tests"].columns)
        self.assertIn("p", p_value_sheets["One-way ANOVA"].columns)
        self.assertIn("p-adj", p_value_sheets["Tukey HSD"].columns)

    def test_abbreviated_minus_groups_match_their_paired_comparison(self):
        source_data = pd.read_csv(EXAMPLE_FILE)
        source_data["Sample"] = source_data["Sample"].replace(
            {
                "hsp150 (+)": "hsp+",
                "hsp (+) del pub": "hsp+ del pub",
                "hsp150 (-)": "hsp-",
                "hsp (-) del pub": "hsp- del pub",
            }
        )

        with tempfile.TemporaryDirectory() as temp_dir:
            input_file = Path(temp_dir) / "abbreviated_names.csv"
            source_data.to_csv(input_file, index=False)
            sample_names = raw_sample_names_in_files([input_file])
            suggested_aliases = sample_aliases_in_files([input_file])
            self.assertEqual(suggested_aliases["hsp+"], "hsp150 (+)")
            self.assertEqual(suggested_aliases["hsp-"], "hsp150 (-)")
            self.assertEqual(
                suggested_aliases["hsp+ del pub"], "hsp (+) del pub"
            )
            self.assertEqual(
                suggested_aliases["hsp- del pub"], "hsp (-) del pub"
            )
            self.assertEqual(len(set(suggested_aliases.values())), 6)
            group_assignments = {
                "WT": 1,
                "wt del pub": 2,
                "hsp+": 3,
                "hsp+ del pub": 4,
                "hsp-": 5,
                "hsp- del pub": 6,
            }
            sample_aliases, canonical_names = build_sample_group_aliases(
                sample_names, group_assignments, 6
            )
            self.assertEqual(canonical_names[5], "hsp150 (-)")
            self.assertEqual(canonical_names[6], "hsp (-) del pub")

            workbook, _ = analyze_files(
                [input_file],
                temp_dir,
                sample_aliases=sample_aliases,
            )
            comparisons = pd.read_excel(
                workbook, sheet_name="Pairwise comparisons"
            )

        self.assertIn(
            "hsp150 (-) vs hsp (-) del pub",
            set(comparisons["Comparison"]),
        )

    def test_checkbox_groups_allow_explicit_alias_merges(self):
        separate_aliases, separate_names = build_sample_group_aliases(
            ["WT", "wt"], {"WT": 1, "wt": 2}, 2
        )
        self.assertEqual(separate_aliases["WT"], "WT")
        self.assertEqual(separate_aliases["wt"], "wt")
        self.assertEqual(separate_names[1], "WT")
        self.assertEqual(separate_names[2], "wt")

        merged_aliases, merged_names = build_sample_group_aliases(
            ["WT", "wt"], {"WT": 1, "wt": 1}, 1
        )
        self.assertEqual(merged_aliases, {"WT": "WT", "wt": "WT"})
        self.assertEqual(merged_names[1], "WT")

        with self.assertRaisesRegex(ValueError, "combines distinct known samples"):
            build_sample_group_aliases(
                ["WT", "hsp150 (+)"],
                {"WT": 1, "hsp150 (+)": 1},
                1,
            )

    def test_separating_checked_names_splits_only_the_selected_members(self):
        groups = [{"WT", "wt", "Wt"}, {"hsp+"}]

        separated_groups, changed = split_sample_groups(groups, {"wt"})

        self.assertTrue(changed)
        self.assertEqual(
            separated_groups,
            [{"wt"}, {"WT", "Wt"}, {"hsp+"}],
        )

    def test_merged_names_are_removed_from_merge_choices(self):
        sample_names = ["WT", "wt", "hsp+", "hsp-"]
        groups = [{"WT", "wt"}, {"hsp+"}, {"hsp-"}]

        available_names = available_sample_names_for_merge(sample_names, groups)

        self.assertEqual(available_names, ["hsp+", "hsp-"])

    def test_merged_group_can_be_renamed_with_unique_result_name(self):
        merged_group = frozenset({"WT", "wt"})
        other_group = frozenset({"hsp+"})
        result_names = {merged_group: "WT", other_group: "hsp150 (+)"}

        renamed = renamed_sample_group(result_names, merged_group, "Wild type")

        self.assertEqual(renamed[merged_group], "Wild type")
        self.assertEqual(result_names[merged_group], "WT")

    def test_merged_group_rejects_empty_or_duplicate_result_names(self):
        merged_group = frozenset({"WT", "wt"})
        other_group = frozenset({"hsp+"})
        result_names = {merged_group: "WT", other_group: "hsp150 (+)"}

        with self.assertRaisesRegex(ValueError, "non-empty"):
            renamed_sample_group(result_names, merged_group, " ")
        with self.assertRaisesRegex(ValueError, "unique"):
            renamed_sample_group(result_names, merged_group, "HSP150 (+)")

    def test_sample_group_snapshot_restores_groups_and_result_names(self):
        groups = [{"WT", "wt"}, {"hsp+"}]
        result_names = {frozenset({"WT", "wt"}): "Wild type"}
        snapshot = snapshot_sample_group_state(groups, result_names)
        groups[:] = [{"WT"}, {"wt"}, {"hsp+"}]
        result_names.clear()

        restored_groups, restored_result_names = restore_sample_group_state(
            snapshot
        )

        self.assertEqual(restored_groups, [{"WT", "wt"}, {"hsp+"}])
        self.assertEqual(
            restored_result_names,
            {frozenset({"WT", "wt"}): "Wild type"},
        )

    def test_custom_labels_are_exported_without_changing_calculations(self):
        with tempfile.TemporaryDirectory() as output_dir:
            default_workbook, _ = analyze_files([EXAMPLE_FILE], output_dir)
            default_replicates = pd.read_excel(
                default_workbook, sheet_name="Biological replicates"
            )
            expected_fold_change = default_replicates.loc[
                default_replicates["Sample"] == "hsp150 (+)",
                "Fold Change (vs WT)",
            ].iloc[0]

        with tempfile.TemporaryDirectory() as output_dir:
            workbook, _ = analyze_files(
                [EXAMPLE_FILE],
                output_dir,
                {"hsp150 (+)": "Sample A"},
                "Earth tones",
                {"hsp150 (+)": "#123456"},
            )
            replicates = pd.read_excel(workbook, sheet_name="Biological replicates")
            summary = pd.read_excel(workbook, sheet_name="Summary vs WT")

        self.assertIn("Sample A", set(replicates["Sample"]))
        self.assertNotIn("hsp150 (+)", set(replicates["Sample"]))
        self.assertIn("Sample A", set(summary["Sample"]))
        actual_fold_change = replicates.loc[
            replicates["Sample"] == "Sample A", "Fold Change (vs WT)"
        ].iloc[0]
        self.assertAlmostEqual(expected_fold_change, actual_fold_change)

    def test_graph_themes_and_custom_colors(self):
        groups = ["WT", "Treatment"]
        soft_colors = graph_colors_for_groups(groups, "Soft")
        vibrant_colors = graph_colors_for_groups(groups, "Vibrant")
        custom_colors = graph_colors_for_groups(
            groups, "Earth tones", {"Treatment": "#123456"}
        )

        self.assertNotEqual(to_hex(soft_colors["WT"]), to_hex(vibrant_colors["WT"]))
        self.assertEqual(custom_colors["Treatment"], "#123456")

    def test_duplicate_result_names_are_rejected(self):
        with tempfile.TemporaryDirectory() as output_dir:
            with self.assertRaisesRegex(ValueError, "must be unique"):
                analyze_files([EXAMPLE_FILE], output_dir, {"hsp150 (+)": "WT"})

    def test_workbook_without_quantstudio_columns_is_rejected(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            workbook = Path(temp_dir) / "unrelated.xlsx"
            pd.DataFrame({"Description": ["example"], "Value": [1]}).to_excel(
                workbook, index=False
            )

            with self.assertRaisesRegex(ValueError, "missing required QuantStudio columns"):
                read_assay_file(workbook)

    def test_workbook_with_other_target_names_is_available_for_gene_selection(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            workbook = Path(temp_dir) / "other_assay.xlsx"
            pd.DataFrame(
                {
                    "Sample": ["WT", "WT"],
                    "Target": ["OTHER1", "OTHER2"],
                    "Cq": [20, 21],
                }
            ).to_excel(workbook, index=False)

            self.assertEqual(
                set(read_assay_file(workbook)["Target"]),
                {"OTHER1", "OTHER2"},
            )

    def test_metadata_csv_supports_multiple_targets_without_wt(self):
        source_file_text = (
            "# File Name: test, exported from QuantStudio\n"
            "# Comment: metadata may contain commas, too\n"
            '"Sample","Target","Cq"\n'
            '"Control","ACTIN",15\n'
            '"Control","ACTIN",15.2\n'
            '"Control","CHD2",20\n'
            '"Control","CHD2",20.2\n'
            '"Control","CHASERR",22\n'
            '"Control","CHASERR",22.2\n'
            '"Treatment","ACTIN",15\n'
            '"Treatment","ACTIN",15.2\n'
            '"Treatment","CHD2",21\n'
            '"Treatment","CHD2",21.2\n'
            '"Treatment","CHASERR",23\n'
            '"Treatment","CHASERR",23.2\n'
        )
        with tempfile.TemporaryDirectory() as temp_dir:
            source_file = Path(temp_dir) / "multi_target.csv"
            source_file.write_text(source_file_text, encoding="utf-8")
            self.assertEqual(
                available_assay_targets([source_file]),
                ["ACTIN", "CHASERR", "CHD2"],
            )

            no_baseline_dir = Path(temp_dir) / "without_baseline"
            workbook, p_values = analyze_files(
                [source_file],
                no_baseline_dir,
                target_genes=["CHD2", "CHASERR"],
                reference_gene="ACTIN",
                baseline_sample=None,
            )
            replicates = pd.read_excel(
                workbook, sheet_name="Biological replicates"
            )
            outputs = {
                path.name for path in analysis_output_files(workbook, p_values)
            }

            self.assertEqual(
                set(replicates["Target"]), {"CHD2", "CHASERR"}
            )
            self.assertTrue(replicates["2^-dCT"].notna().all())
            self.assertTrue(replicates["Fold Change (vs baseline)"].isna().all())
            self.assertIn("CHD2_abundance.png", outputs)
            self.assertIn("CHASERR_abundance.png", outputs)
            presentation = export_publication_presentation(
                workbook,
                p_values,
                no_baseline_dir / "figures.pptx",
            )
            slides = Presentation(str(presentation)).slides
            slide_text = [
                "\n".join(
                    shape.text
                    for shape in slide.shapes
                    if shape.has_text_frame
                )
                for slide in slides
            ]
            self.assertEqual(len(slide_text), 2)
            self.assertIn("2^-ΔCq", slide_text[0])
            self.assertIn("normalized to ACTIN", slide_text[0])
            self.assertNotIn("relative to WT", slide_text[0])

            baseline_dir = Path(temp_dir) / "with_baseline"
            baseline_workbook, _ = analyze_files(
                [source_file],
                baseline_dir,
                target_genes=["CHD2", "CHASERR"],
                reference_gene="ACTIN",
                baseline_sample="Control",
            )
            baseline_replicates = pd.read_excel(
                baseline_workbook, sheet_name="Biological replicates"
            )
            treatment_fold_changes = baseline_replicates.loc[
                baseline_replicates["Sample"] == "Treatment",
                "Fold Change (vs baseline)",
            ]
            self.assertTrue(
                all(abs(value - 0.5) < 1e-10 for value in treatment_fold_changes)
            )

    def test_explicitly_omitting_calibrator_does_not_default_to_wt(self):
        with tempfile.TemporaryDirectory() as output_dir:
            workbook, _ = analyze_files(
                [EXAMPLE_FILE], output_dir, baseline_sample=None
            )
            replicates = pd.read_excel(
                workbook, sheet_name="Biological replicates"
            )

        self.assertTrue(replicates["2^-dCT"].notna().all())
        self.assertTrue(replicates["Fold Change (vs baseline)"].isna().all())


if __name__ == "__main__":
    unittest.main()

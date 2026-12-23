import os
import re
from datetime import datetime
from pathlib import Path
import queue
import shutil
import threading
import warnings

import matplotlib

matplotlib.use("Agg")

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
from scipy.stats import f_oneway, ttest_rel
from statsmodels.stats.multicomp import pairwise_tukeyhsd


# Defaults for the original assay; select genes and calibrator in the app.
TARGET_GENE = "HSP150"
REFERENCE_GENE = "ACT1"
HIGH_CQ_CUTOFF = 30
SAMPLE_ORDER = [
    "WT",
    "wt del pub",
    "hsp150 (+)",
    "hsp (+) del pub",
    "hsp150 (-)",
    "hsp (-) del pub",
]
COMPARISON_PAIRS = {
    "WT": "wt del pub",
    "hsp150 (+)": "hsp (+) del pub",
    "hsp150 (-)": "hsp (-) del pub",
}
SAMPLE_NAME_ALIASES = {
    "hsp+": "hsp150 (+)",
    "hsp-": "hsp150 (-)",
    "hsp+ del pub": "hsp (+) del pub",
    "hsp- del pub": "hsp (-) del pub",
}
EXCLUDED_SAMPLE_PATTERNS = (r"\bno\s*rt\b", r"^\s*del")
SUPPORTED_EXTENSIONS = {".csv", ".xlsx", ".xlsm"}

PROJECT_DIR = Path(__file__).resolve().parent
DEFAULT_OUTPUT_DIR = PROJECT_DIR / "output"
USER_DATA_DIR = Path(
    os.environ.get("LOCALAPPDATA")
    or os.environ.get("APPDATA")
    or (Path.home() / ".local" / "share")
) / "QuantStudio qPCR Analysis"
FIRST_RUN_TUTORIAL_FLAG = USER_DATA_DIR / "first_run_tutorial_seen"
GRAPH_THEMES = {
    "Soft": "Set3",
    "Vibrant": "tab10",
    "Colorblind-safe": (
        "#E69F00",
        "#56B4E9",
        "#009E73",
        "#F0E442",
        "#0072B2",
        "#D55E00",
        "#CC79A7",
        "#000000",
    ),
    "Earth tones": (
        "#7F5539",
        "#A3B18A",
        "#BC6C25",
        "#588157",
        "#DDA15E",
        "#6B705C",
        "#9C6644",
        "#606C38",
    ),
    "Grayscale": (
        "#222222",
        "#444444",
        "#666666",
        "#888888",
        "#AAAAAA",
        "#CCCCCC",
    ),
}
DEFAULT_GRAPH_THEME = "Soft"
_AUTO_BASELINE = object()


def tutorial_has_been_seen(flag_path=FIRST_RUN_TUTORIAL_FLAG):
    return Path(flag_path).is_file()


def mark_tutorial_as_seen(flag_path=FIRST_RUN_TUTORIAL_FLAG, seen=True):
    flag_path = Path(flag_path)
    if not seen:
        if flag_path.is_file():
            flag_path.unlink()
        return
    flag_path.parent.mkdir(parents=True, exist_ok=True)
    flag_path.write_text("seen\n", encoding="utf-8")


def read_assay_file(path):
    """Read a QuantStudio WellResult export and standardize its key columns."""
    if path.suffix.casefold() not in SUPPORTED_EXTENSIONS:
        raise ValueError(
            f"{path.name} has an unsupported file type. Select CSV, XLSX, or XLSM."
        )
    if path.suffix.casefold() == ".csv":
        raw = pd.read_csv(path, encoding="utf-8-sig", comment="#")
    else:
        raw = pd.read_excel(path, sheet_name=0)

    column_lookup = {str(column).strip().casefold(): column for column in raw.columns}
    required = {"sample": "Sample", "target": "Target", "cq": "Cq"}
    missing = [label for key, label in required.items() if key not in column_lookup]
    if missing:
        raise ValueError(
            f"{path.name} is missing required QuantStudio columns: {', '.join(missing)}"
        )

    data = raw[
        [column_lookup["sample"], column_lookup["target"], column_lookup["cq"]]
    ].copy()
    data.columns = ["Sample", "Target", "Cq"]
    data["Sample"] = data["Sample"].fillna("").astype(str).str.strip()
    data["Target"] = data["Target"].fillna("").astype(str).str.strip()
    data = data[(data["Sample"] != "") & (data["Target"] != "")].copy()

    data["Cq"] = pd.to_numeric(data["Cq"], errors="coerce")
    detected = (
        ~is_excluded_sample(data["Sample"])
        & data["Cq"].notna()
        & (data["Cq"] < HIGH_CQ_CUTOFF)
    )
    if not detected.any():
        raise ValueError(
            f"{path.name} is not a compatible QuantStudio WellResult file. "
            f"It must contain detected results below the Cq cutoff "
            f"({HIGH_CQ_CUTOFF}) in included samples."
        )
    return data


def detected_targets(data) -> list[str]:
    detected = data.loc[
        ~is_excluded_sample(data["Sample"])
        & data["Cq"].notna()
        & (data["Cq"] < HIGH_CQ_CUTOFF),
        "Target",
    ]
    return sorted(detected.unique(), key=lambda target: (target.casefold(), target))


def available_assay_targets(input_files) -> list[str]:
    targets_by_file = [
        {
            target.casefold(): target
            for target in detected_targets(read_assay_file(Path(path)))
        }
        for path in input_files
    ]
    if not targets_by_file:
        return []
    shared_target_keys = set.intersection(
        *(set(targets) for targets in targets_by_file)
    )
    first_file_targets = targets_by_file[0]
    return [
        first_file_targets[target_key]
        for target_key in sorted(shared_target_keys)
    ]


def canonical_sample_identity(sample_name):
    sample_key = sample_name.casefold()
    alias = SAMPLE_NAME_ALIASES.get(sample_key)
    if alias is not None:
        return alias
    return next(
        (
            expected_name
            for expected_name in SAMPLE_ORDER
            if expected_name.casefold() == sample_key
        ),
        sample_name,
    )


def sample_aliases_in_files(input_files):
    sample_names_by_key = {}
    for path in input_files:
        data = read_assay_file(Path(path))
        included = data.loc[~is_excluded_sample(data["Sample"]), "Sample"]
        for sample_name in included.unique():
            sample_key = canonical_sample_identity(sample_name).casefold()
            sample_names_by_key.setdefault(sample_key, set()).add(sample_name)

    sample_aliases = {}
    for sample_key, names in sample_names_by_key.items():
        canonical_name = next(
            (
                sample_name
                for sample_name in SAMPLE_ORDER
                if sample_name.casefold() == sample_key
            ),
            min(names, key=lambda name: (name.casefold(), name)),
        )
        sample_aliases.update(
            {sample_name: canonical_name for sample_name in names}
        )
    return sample_aliases


def raw_sample_names_in_files(input_files):
    sample_names = set()
    for path in input_files:
        data = read_assay_file(Path(path))
        included = data.loc[~is_excluded_sample(data["Sample"]), "Sample"]
        sample_names.update(included.unique())
    return sorted(sample_names, key=lambda name: (name.casefold(), name))


def sample_names_in_files(input_files, sample_aliases=None):
    if sample_aliases is None:
        sample_aliases = sample_aliases_in_files(input_files)
    return sorted(
        {
            sample_aliases.get(sample_name, sample_name)
            for sample_name in raw_sample_names_in_files(input_files)
        },
        key=str.casefold,
    )


def build_sample_group_aliases(sample_names, group_assignments, group_count):
    grouped_names = {
        group_number: []
        for group_number in range(1, group_count + 1)
    }
    known_sample_by_name = {}
    for sample_name in sample_names:
        group_number = group_assignments.get(sample_name)
        if group_number not in grouped_names:
            raise ValueError(f"Assign {sample_name!r} to a sample group.")
        grouped_names[group_number].append(sample_name)
        known_sample = canonical_sample_identity(sample_name)
        if known_sample in SAMPLE_ORDER:
            known_sample_by_name[sample_name] = known_sample

    group_numbers_by_sample = {}
    for sample_name, known_sample in known_sample_by_name.items():
        group_numbers_by_sample.setdefault(known_sample, set()).add(
            group_assignments[sample_name]
        )

    known_samples_by_group = {}
    for sample_name, known_sample in known_sample_by_name.items():
        group_number = group_assignments[sample_name]
        known_samples_by_group.setdefault(group_number, set()).add(known_sample)
    mixed_groups = [
        (group_number, sorted(known_samples))
        for group_number, known_samples in known_samples_by_group.items()
        if len(known_samples) > 1
    ]
    if mixed_groups:
        group_number, known_samples = mixed_groups[0]
        raise ValueError(
            f"Group {group_number} combines distinct known samples: "
            + ", ".join(known_samples)
            + "."
        )

    if any(not names for names in grouped_names.values()):
        raise ValueError("Assign at least one Excel name to every sample group.")

    preferred_group_by_sample = {}
    for known_sample, group_numbers in group_numbers_by_sample.items():
        exact_match_group = next(
            (
                group_number
                for group_number, names in grouped_names.items()
                if known_sample in names
            ),
            None,
        )
        preferred_group_by_sample[known_sample] = (
            exact_match_group
            if exact_match_group is not None
            else min(group_numbers)
        )

    aliases = {}
    canonical_names = {}
    for group_number, names in grouped_names.items():
        canonical_candidates = {canonical_sample_identity(name) for name in names}
        known_candidate = next(
            (name for name in SAMPLE_ORDER if name in canonical_candidates),
            None,
        )
        canonical_name = (
            known_candidate
            if known_candidate is not None
            and preferred_group_by_sample[known_candidate] == group_number
            else None
        )
        if canonical_name is None:
            available_names = [
                name
                for name in sorted(names, key=lambda value: (value.casefold(), value))
                if name not in canonical_names.values()
            ]
            if available_names:
                canonical_name = available_names[0]
            else:
                canonical_name = f"__qpcr_sample_group_{group_number}__"
                while (
                    canonical_name in canonical_names.values()
                    or canonical_name in sample_names
                ):
                    canonical_name += "_"
        canonical_names[group_number] = canonical_name
        aliases.update({name: canonical_name for name in names})
    return aliases, canonical_names


def split_sample_groups(groups, selected_names):
    selected = set(selected_names)
    split_groups = []
    changed = False
    for members in groups:
        selected_members = members.intersection(selected)
        if not selected_members or len(members) == 1:
            split_groups.append(set(members))
            continue
        changed = True
        split_groups.extend(
            {sample_name} for sample_name in sorted(selected_members)
        )
        remaining_members = members.difference(selected_members)
        if remaining_members:
            split_groups.append(remaining_members)
    return split_groups, changed


def available_sample_names_for_merge(sample_names, groups):
    group_by_name = {
        sample_name: members
        for members in groups
        for sample_name in members
    }
    return [
        sample_name
        for sample_name in sample_names
        if len(group_by_name[sample_name]) == 1
    ]


def renamed_sample_group(result_names, group_key, new_name):
    normalized_name = new_name.strip()
    if not normalized_name:
        raise ValueError("A sample group needs a non-empty result name.")
    if any(
        existing_key != group_key
        and existing_name.casefold() == normalized_name.casefold()
        for existing_key, existing_name in result_names.items()
    ):
        raise ValueError("Each sample group needs a unique result name.")
    updated_names = dict(result_names)
    updated_names[group_key] = normalized_name
    return updated_names


def snapshot_sample_group_state(groups, result_names):
    return (
        tuple(frozenset(members) for members in groups),
        dict(result_names),
    )


def restore_sample_group_state(snapshot):
    groups_snapshot, result_names_snapshot = snapshot
    return [set(members) for members in groups_snapshot], dict(result_names_snapshot)


def is_excluded_sample(sample_names):
    pattern = "|".join(EXCLUDED_SAMPLE_PATTERNS)
    return sample_names.str.contains(pattern, case=False, regex=True, na=False)


def analyze_file(
    path,
    biological_replicate,
    sample_aliases=None,
    target_genes=None,
    reference_gene=REFERENCE_GENE,
    baseline_sample=None,
    comparison_pairs=None,
) -> tuple[pd.DataFrame, pd.DataFrame, list[dict[str, object]], dict[str, object]]:
    data = read_assay_file(path)
    named_rows = len(data)

    excluded = is_excluded_sample(data["Sample"])
    excluded_rows = int(excluded.sum())
    data = data.loc[~excluded].copy()
    if sample_aliases:
        data["Sample"] = data["Sample"].map(
            lambda sample: sample_aliases.get(sample, sample)
        )

    if target_genes is None:
        target_genes = [TARGET_GENE]
    if not target_genes:
        raise ValueError("Select at least one target gene to analyze.")
    if any(target.casefold() == reference_gene.casefold() for target in target_genes):
        raise ValueError("The reference gene cannot also be a target gene.")
    target_lookup = {reference_gene.casefold(): reference_gene}
    target_lookup.update(
        {target.casefold(): target for target in target_genes}
    )
    data["Target"] = data["Target"].str.casefold().map(target_lookup)
    data = data[data["Target"].notna()].copy()

    high_cq = data["Cq"].notna() & (data["Cq"] >= HIGH_CQ_CUTOFF)
    high_cq_rows = int(high_cq.sum())
    data = data[data["Cq"].notna() & (data["Cq"] < HIGH_CQ_CUTOFF)].copy()

    if data.empty:
        raise ValueError(
            f"{path.name} has no detected Cq values below {HIGH_CQ_CUTOFF} "
            f"for the selected targets or reference gene."
        )

    technical = (
        data.groupby(["Sample", "Target"], as_index=False)
        .agg(mean_Cq=("Cq", "mean"), sd_Cq=("Cq", "std"), technical_wells=("Cq", "count"))
    )
    technical.insert(0, "Biological Replicate", biological_replicate)
    technical.insert(1, "File", path.name)

    available_targets = set(technical["Target"])
    missing_genes = [
        gene
        for gene in [*target_genes, reference_gene]
        if gene not in available_targets
    ]
    if missing_genes:
        raise ValueError(
            f"{path.name} has no detected values for "
            + ", ".join(missing_genes)
            + "."
        )

    reference_values = technical.loc[
        technical["Target"] == reference_gene, ["Sample", "mean_Cq"]
    ].rename(columns={"mean_Cq": "Reference Cq"})
    replicate_tables = []
    pair_rows = []
    missing_pairs = []
    for target_gene in target_genes:
        target_values = technical.loc[
            technical["Target"] == target_gene, ["Sample", "mean_Cq"]
        ].rename(columns={"mean_Cq": "Target Cq"})
        replicate = target_values.merge(reference_values, on="Sample", how="inner")
        if replicate.empty:
            raise ValueError(
                f"{path.name} has no samples with both {target_gene} and "
                f"{reference_gene}."
            )
        replicate.insert(0, "Target", target_gene)
        replicate["dCT"] = replicate["Target Cq"] - replicate["Reference Cq"]
        replicate["2^-dCT"] = 2 ** (-replicate["dCT"])
        replicate.insert(1, "Biological Replicate", biological_replicate)
        replicate.insert(2, "File", path.name)

        baseline_rows = replicate.loc[
            replicate["Sample"] == baseline_sample, "dCT"
        ]
        if not baseline_rows.empty:
            baseline_dct = baseline_rows.iloc[0]
            replicate["ddCT (vs baseline)"] = replicate["dCT"] - baseline_dct
            replicate["Fold Change (vs baseline)"] = 2 ** (
                -replicate["ddCT (vs baseline)"]
            )
        else:
            replicate["ddCT (vs baseline)"] = np.nan
            replicate["Fold Change (vs baseline)"] = np.nan
        if baseline_sample == "WT":
            replicate["ddCT (vs WT)"] = replicate["ddCT (vs baseline)"]
            replicate["Fold Change (vs WT)"] = replicate[
                "Fold Change (vs baseline)"
            ]
        else:
            replicate["ddCT (vs WT)"] = np.nan
            replicate["Fold Change (vs WT)"] = np.nan

        for baseline, condition in (comparison_pairs or {}).items():
            baseline_rows = replicate.loc[replicate["Sample"] == baseline]
            condition_rows = replicate.loc[replicate["Sample"] == condition]
            if baseline_rows.empty and condition_rows.empty:
                continue
            if baseline_rows.empty or condition_rows.empty:
                missing_pairs.append(f"{baseline} / {condition}")
                continue

            baseline_dct = baseline_rows["dCT"].iloc[0]
            condition_dct = condition_rows["dCT"].iloc[0]
            ddct = condition_dct - baseline_dct
            pair_rows.append(
                {
                    "Target": target_gene,
                    "Comparison": f"{baseline} vs {condition}",
                    "Baseline": baseline,
                    "Condition": condition,
                    "Biological Replicate": biological_replicate,
                    "File": path.name,
                    "Baseline dCT": baseline_dct,
                    "Condition dCT": condition_dct,
                    "ddCT": ddct,
                    "Fold Change": 2 ** (-ddct),
                }
            )
        replicate_tables.append(replicate)

    replicates = pd.concat(replicate_tables, ignore_index=True)

    qc = {
        "File": path.name,
        "Biological Replicate": biological_replicate,
        "Named sample wells": named_rows,
        "Excluded control wells": excluded_rows,
        "High Cq wells excluded": high_cq_rows,
        "Detected target/reference wells": len(data),
        "Samples with both target and reference": len(replicates),
        "Missing comparison pairs": "; ".join(missing_pairs),
        "Status": "Warning" if missing_pairs else "OK",
    }
    return technical, replicates, pair_rows, qc


def paired_tests(pair_results, comparison_pairs=None):
    comparison_pairs = (
        COMPARISON_PAIRS if comparison_pairs is None else comparison_pairs
    )
    results = []
    for baseline, condition in comparison_pairs.items():
        comparison = f"{baseline} vs {condition}"
        group = pair_results.loc[pair_results["Comparison"] == comparison]
        n = len(group)
        if n >= 2:
            test = ttest_rel(group["Condition dCT"], group["Baseline dCT"])
            statistic, p_value = test.statistic, test.pvalue
            status = "OK"
        else:
            statistic, p_value = np.nan, np.nan
            status = (
                "Skipped: no complete biological replicate pairs"
                if n == 0
                else "Skipped: need at least 2 biological replicate pairs"
            )
        results.append(
            {
                "Comparison": comparison,
                "Biological replicate pairs": n,
                "Mean ddCT": (group["Condition dCT"] - group["Baseline dCT"]).mean(),
                "t": statistic,
                "p": p_value,
                "Significance": p_value_significance(p_value),
                "Status": status,
            }
        )
    return pd.DataFrame(
        results,
        columns=[
            "Comparison",
            "Biological replicate pairs",
            "Mean ddCT",
            "t",
            "p",
            "Significance",
            "Status",
        ],
    )


def p_value_significance(p_value):
    if pd.isna(p_value):
        return "n/a"
    p_value = float(p_value)
    if p_value < 0.0001:
        return "****"
    if p_value < 0.001:
        return "***"
    if p_value < 0.01:
        return "**"
    if p_value < 0.05:
        return "*"
    return "ns"


def overall_statistics(
    replicates, sample_order=None, metric="Fold Change (vs WT)"
):
    data = replicates[["Sample", metric]].dropna().copy()
    data["Sample"] = data["Sample"].astype(str)
    observed_samples = list(dict.fromkeys(data["Sample"]))
    if all(sample in SAMPLE_ORDER for sample in observed_samples):
        statistical_order = SAMPLE_ORDER
    else:
        statistical_order = sample_order or observed_samples
    groups = {
        sample: data.loc[data["Sample"] == sample, metric].to_numpy()
        for sample in statistical_order
    }
    eligible = {sample: values for sample, values in groups.items() if len(values) >= 2}

    if len(groups) >= 2 and len(eligible) == len(groups):
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", RuntimeWarning)
            f_stat, p_value = f_oneway(*eligible.values())
        anova = pd.DataFrame(
            [
                {
                    "F": f_stat,
                    "p": p_value,
                    "Significance": p_value_significance(p_value),
                    "n_groups": len(eligible),
                    "Status": "OK",
                }
            ]
        )
        tukey = pairwise_tukeyhsd(
            endog=data[metric],
            groups=data["Sample"],
            alpha=0.05,
        )
        tukey_table = pd.DataFrame(
            data=tukey._results_table.data[1:],
            columns=tukey._results_table.data[0],
        )
        tukey_table["Significance"] = tukey_table["p-adj"].map(
            p_value_significance
        )
    else:
        anova = pd.DataFrame(
            [
                {
                    "F": np.nan,
                    "p": np.nan,
                    "Significance": "n/a",
                    "n_groups": len(eligible),
                    "Status": "Skipped: need at least 2 biological replicates in every sample group",
                }
            ]
        )
        tukey_table = pd.DataFrame(
            columns=[
                "group1",
                "group2",
                "meandiff",
                "p-adj",
                "lower",
                "upper",
                "reject",
                "Significance",
            ]
        )
    return anova, tukey_table


def paired_annotations_for_pairs(
    paired_results, comparison_pairs, sample_name_map=None
):
    sample_name_map = sample_name_map or {}
    p_values_by_comparison = paired_results.set_index("Comparison")["p"].to_dict()
    annotations = []
    for baseline, condition in comparison_pairs.items():
        comparison = f"{baseline} vs {condition}"
        if comparison not in p_values_by_comparison:
            continue
        annotations.append(
            {
                "group1": sample_name_map.get(baseline, baseline),
                "group2": sample_name_map.get(condition, condition),
                "p_value": p_values_by_comparison[comparison],
            }
        )
    return annotations


def summary_table(
    replicates, sample_order=None, metric="Fold Change (vs WT)"
):
    data = replicates[["Sample", metric]].dropna()
    summary = (
        data.groupby("Sample")[metric]
        .agg(mean="mean", std="std", n="count")
        .reindex(sample_order or SAMPLE_ORDER)
        .dropna(subset=["mean"])
        .reset_index()
    )
    summary["std"] = summary["std"].fillna(0)
    return summary


def graph_colors_for_groups(groups, theme, custom_colors=None):
    if theme not in GRAPH_THEMES:
        raise ValueError(
            f"Unknown graph theme {theme!r}. Choose from: "
            + ", ".join(GRAPH_THEMES)
        )

    palette = GRAPH_THEMES[theme]
    if isinstance(palette, str):
        palette = plt.get_cmap(palette)(
            np.linspace(0, 1, max(len(groups), 1))
        )
    colors = {}
    custom_colors = custom_colors or {}
    for index, group in enumerate(groups):
        colors[group] = custom_colors.get(group, palette[index % len(palette)])
    return colors


def plot_groups(
    data,
    groups,
    metric,
    ylabel,
    output_stem,
    reference_line=None,
    group_colors=None,
    comparison_p_values=None,
    group_p_values=None,
    annotation_text=None,
):
    comparison_p_values = comparison_p_values or []
    group_p_values = group_p_values or {}
    fig, ax = plt.subplots(
        figsize=(
            max(7, len(groups) * 1.35),
            4.8 + len(comparison_p_values) * 0.12,
        )
    )
    group_colors = group_colors or graph_colors_for_groups(groups, DEFAULT_GRAPH_THEME)
    group_positions = {group: index for index, group in enumerate(groups)}
    group_peaks = {}

    for index, group in enumerate(groups):
        values = data.loc[data["Group"] == group, metric].dropna().to_numpy(dtype=float)
        if len(values) == 0:
            continue
        mean = values.mean()
        sd = values.std(ddof=1) if len(values) > 1 else 0
        group_peaks[group] = mean + sd
        color = group_colors[group]
        ax.bar(
            index,
            mean,
            yerr=sd,
            width=0.68,
            color=color,
            edgecolor="black",
            alpha=0.8,
            capsize=4,
            zorder=2,
        )
        jitter = np.linspace(-0.09, 0.09, len(values)) if len(values) > 1 else np.array([0.0])
        ax.scatter(
            index + jitter,
            values,
            color=color,
            edgecolor="black",
            linewidth=0.8,
            s=35,
            zorder=3,
        )

    plot_values = data[metric].dropna().to_numpy(dtype=float)
    if len(plot_values):
        scale = max(
            float(np.ptp(plot_values)),
            float(np.max(np.abs(plot_values))) * 0.15,
            0.1,
        )
    else:
        scale = 0.1
    highest_y = max(group_peaks.values(), default=0)
    group_annotation_y = {}
    for group, p_value in group_p_values.items():
        if group not in group_peaks:
            continue
        y = group_peaks[group] + scale * 0.08
        group_annotation_y[group] = y + scale * 0.03
        ax.text(
            group_positions[group],
            y,
            p_value_significance(p_value),
            ha="center",
            va="bottom",
            fontsize=9,
        )
    if group_annotation_y:
        highest_y = max(highest_y, max(group_annotation_y.values()))

    valid_comparisons = []
    for comparison in comparison_p_values:
        group1 = comparison["group1"]
        group2 = comparison["group2"]
        if group1 not in group_peaks or group2 not in group_peaks:
            continue
        left, right = sorted((group_positions[group1], group_positions[group2]))
        valid_comparisons.append(
            {
                "left": left,
                "right": right,
                "p_value": comparison["p_value"],
            }
        )

    comparison_base_y = highest_y
    lane_ends = []
    for comparison in sorted(
        valid_comparisons,
        key=lambda item: (
            item["right"] - item["left"],
            item["left"],
            item["right"],
        ),
    ):
        lane = next(
            (
                index
                for index, lane_end in enumerate(lane_ends)
                if comparison["left"] > lane_end
            ),
            len(lane_ends),
        )
        if lane == len(lane_ends):
            lane_ends.append(comparison["right"])
        else:
            lane_ends[lane] = comparison["right"]

        y = comparison_base_y + scale * (0.12 + lane * 0.1)
        bracket_height = scale * 0.025
        ax.plot(
            [
                comparison["left"],
                comparison["left"],
                comparison["right"],
                comparison["right"],
            ],
            [y, y + bracket_height, y + bracket_height, y],
            color="black",
            linewidth=0.9,
            clip_on=False,
        )
        ax.text(
            (comparison["left"] + comparison["right"]) / 2,
            y + bracket_height,
            p_value_significance(comparison["p_value"]),
            ha="center",
            va="bottom",
            fontsize=8,
        )
        highest_y = max(highest_y, y + bracket_height + scale * 0.04)

    if reference_line is not None:
        ax.axhline(reference_line, color="black", linestyle=":", linewidth=1)
    ax.set_xticks(range(len(groups)))
    ax.set_xticklabels(groups, rotation=40, ha="right")
    ax.set_ylabel(ylabel)
    if annotation_text:
        ax.set_title(annotation_text)
    lower_limit, upper_limit = ax.get_ylim()
    ax.set_ylim(lower_limit, max(upper_limit, highest_y + scale * 0.12))
    ax.spines["right"].set_visible(False)
    ax.spines["top"].set_visible(False)
    if comparison_p_values or group_p_values:
        fig.text(
            0.5,
            0.015,
            "ns: p >= 0.05; *: p < 0.05; **: p < 0.01; "
            "***: p < 0.001; ****: p < 0.0001",
            ha="center",
            fontsize=8,
        )
        fig.tight_layout(rect=(0, 0.05, 1, 1))
    else:
        fig.tight_layout()
    fig.savefig(f"{output_stem}.png", dpi=300, bbox_inches="tight")
    fig.savefig(f"{output_stem}.pdf", bbox_inches="tight")
    plt.close(fig)


def main():
    import customtkinter as ctk
    import tkinter as tk
    import webbrowser
    from tkinter import colorchooser, filedialog, messagebox

    ctk.set_appearance_mode("light")
    ctk.set_default_color_theme("blue")
    root = ctk.CTk()
    root.title("QuantStudio qPCR Analysis")
    screen_width = root.winfo_screenwidth()
    screen_height = root.winfo_screenheight()
    window_width = min(1040, max(700, screen_width - 60))
    window_height = min(860, max(600, screen_height - 100))
    root.minsize(min(860, window_width), min(740, window_height))
    root.geometry(f"{window_width}x{window_height}")
    root.rowconfigure(0, weight=1)

    app_background = "#F7F5FA"
    card_background = "#FFFFFF"
    text_color = "#281D34"
    muted_color = "#766D80"
    field_background = "#FCFAFD"
    border_color = "#E6E0EB"
    accent_color = "#7651A8"
    accent_soft = "#EFE8F7"
    control_background = "#F1ECF5"
    control_hover = "#E8DDF2"
    accent_hover = "#633F93"
    scrollbar_color = "#D5C6E4"
    scrollbar_hover = "#BDA7D4"
    checkbox_border_color = "#A99AB4"
    root.configure(fg_color=app_background)

    selected_files = []
    completed_runs = queue.Queue()
    output_directory = tk.StringVar(value=str(DEFAULT_OUTPUT_DIR))
    file_summary = tk.StringVar(
        value="Each file is treated as one biological replicate."
    )
    file_count_text = tk.StringVar(value="0 files selected")
    status_text = tk.StringVar(
        value="Choose result files and a permanent save location to begin."
    )
    graph_theme = tk.StringVar(value=DEFAULT_GRAPH_THEME)
    sample_name_map = {}
    sample_group_aliases = {}
    sample_group_undo_history = []
    custom_graph_colors = {}
    latest_run = {}

    def show_getting_started():
        dialog = ctk.CTkToplevel(root)
        dialog.title("Getting started with qPCR Analysis")
        screen_width = dialog.winfo_screenwidth()
        screen_height = dialog.winfo_screenheight()
        dialog_width = min(700, max(520, screen_width - 80))
        dialog_height = min(740, max(480, screen_height - 120))
        dialog.geometry(f"{dialog_width}x{dialog_height}")
        dialog.minsize(min(620, dialog_width), min(620, dialog_height))
        dialog.configure(fg_color=app_background)
        dialog.transient(root)
        dialog.grab_set()
        dialog.columnconfigure(0, weight=1)
        dialog.rowconfigure(1, weight=1)

        introduction = ctk.CTkFrame(dialog, fg_color="transparent")
        introduction.grid(row=0, column=0, sticky="ew", padx=24, pady=(22, 16))
        introduction.columnconfigure(0, weight=1)
        ctk.CTkLabel(
            introduction,
            text="Welcome to qPCR Analysis",
            text_color=text_color,
            font=("Segoe UI", 26, "bold"),
            anchor="w",
        ).pack(fill="x")
        ctk.CTkLabel(
            introduction,
            text=(
                "Follow these steps to turn QuantStudio results into analysis "
                "spreadsheets and graphs."
            ),
            text_color=muted_color,
            font=("Segoe UI", 13),
            wraplength=640,
            justify="left",
            anchor="w",
        ).pack(fill="x", pady=(4, 0))

        guide = ctk.CTkScrollableFrame(
            dialog,
            fg_color="transparent",
            corner_radius=10,
            scrollbar_button_color=scrollbar_color,
            scrollbar_button_hover_color=scrollbar_hover,
        )
        guide.grid(row=1, column=0, sticky="nsew", padx=18, pady=(0, 10))
        guide.columnconfigure(0, weight=1)

        tutorial_steps = [
            (
                "1",
                "Prepare your QuantStudio files",
                (
                    "Run your qPCR experiment in Thermo Fisher QuantStudio "
                    "Design & Analysis, then export each biological replicate "
                    "as a WellResult CSV or Excel file. The file needs Sample, "
                    "Target, and Cq columns."
                ),
            ),
            (
                "2",
                "Add replicate files",
                (
                    "Use “Add result files…” to select one or more files. "
                    "Each file is one biological replicate; technical wells "
                    "within each file are averaged."
                ),
            ),
            (
                "3",
                "Check sample names",
                (
                    "If Excel uses different spellings for the same sample "
                    "(for example, wt and WT), open “Merge/rename samples…” "
                    "to combine them and choose the label shown in the results. "
                    "This step is optional."
                ),
            ),
            (
                "4",
                "Choose genes and run",
                (
                    "Click “Run analysis” to choose the reference gene, one or "
                    "more target genes, and an optional calibrator sample. "
                    "Without a calibrator, results use 2^-ΔCq normalized to "
                    "the reference gene. Then choose where to keep a permanent "
                    "copy; another copy is saved to the output folder."
                ),
            ),
            (
                "5",
                "Save and review",
                (
                    "Each run gets its own dated folder. The saved files include "
                    "an analysis workbook, a separate p-values workbook, and "
                    "graphs for each selected target gene."
                ),
            ),
            (
                "6",
                "Review your results",
                (
                    "After the calculation finishes, click “View results” to "
                    "open a result file, preview a graph, or open either output "
                    "folder. Export figures for publication to PowerPoint, then "
                    "use “Open PowerPoint” to view the presentation."
                ),
            ),
        ]
        for step_number, title, description in tutorial_steps:
            card = ctk.CTkFrame(
                guide,
                corner_radius=13,
                fg_color=card_background,
                border_width=1,
                border_color=border_color,
            )
            card.pack(fill="x", padx=3, pady=5)
            card.columnconfigure(1, weight=1)
            ctk.CTkLabel(
                card,
                text=step_number,
                width=34,
                height=34,
                corner_radius=10,
                fg_color=accent_soft,
                text_color=accent_color,
                font=("Segoe UI", 14, "bold"),
            ).grid(row=0, column=0, rowspan=2, sticky="nw", padx=13, pady=13)
            ctk.CTkLabel(
                card,
                text=title,
                text_color=text_color,
                font=("Segoe UI", 14, "bold"),
                anchor="w",
            ).grid(row=0, column=1, sticky="ew", padx=(0, 14), pady=(12, 2))
            ctk.CTkLabel(
                card,
                text=description,
                text_color=muted_color,
                font=("Segoe UI", 12),
                wraplength=560,
                justify="left",
                anchor="w",
            ).grid(row=1, column=1, sticky="ew", padx=(0, 14), pady=(0, 12))

        ctk.CTkButton(
            guide,
            text="Open Thermo Fisher QuantStudio software downloads",
            command=lambda: webbrowser.open(
                "https://www.thermofisher.com/us/en/home/"
                "technical-resources/software-downloads.html"
            ),
            height=42,
            corner_radius=11,
            fg_color=control_background,
            hover_color=control_hover,
            text_color=accent_color,
            font=("Segoe UI", 12, "bold"),
            anchor="w",
        ).pack(fill="x", padx=3, pady=(8, 12))

        dont_show_again = tk.BooleanVar(value=True)

        def finish_tutorial():
            try:
                mark_tutorial_as_seen(seen=dont_show_again.get())
            except OSError as error:
                messagebox.showwarning(
                    "Tutorial preference not saved",
                    f"The tutorial display preference could not be saved:\n{error}",
                    parent=dialog,
                )
            dialog.destroy()

        footer = ctk.CTkFrame(dialog, fg_color="transparent")
        footer.grid(row=2, column=0, sticky="ew", padx=24, pady=(0, 20))
        ctk.CTkCheckBox(
            footer,
            text="Don't show again",
            variable=dont_show_again,
            text_color=text_color,
            fg_color=accent_color,
            hover_color=accent_hover,
            border_color=checkbox_border_color,
            corner_radius=6,
            checkbox_width=22,
            checkbox_height=22,
            font=("Segoe UI", 12),
        ).pack(side="left")
        ctk.CTkButton(
            footer,
            text="Got it — start using the app",
            command=finish_tutorial,
            height=46,
            corner_radius=12,
            fg_color=accent_color,
            hover_color=accent_hover,
            text_color="#FFFFFF",
            font=("Segoe UI", 13, "bold"),
        ).pack(side="right")

    container = ctk.CTkScrollableFrame(
        root,
        fg_color="transparent",
        corner_radius=0,
        scrollbar_button_color=scrollbar_color,
        scrollbar_button_hover_color=scrollbar_hover,
    )
    container.pack(fill="both", expand=True, padx=12, pady=8)
    container.columnconfigure(0, weight=1)
    container.rowconfigure(2, weight=1)

    header = ctk.CTkFrame(container, fg_color="transparent")
    header.grid(row=0, column=0, sticky="ew", pady=(0, 8))
    header.columnconfigure(1, weight=1)
    brand_mark = ctk.CTkFrame(
        header,
        width=48,
        height=48,
        corner_radius=15,
        fg_color=accent_color,
    )
    brand_mark.grid(row=0, column=0, rowspan=2, sticky="w", padx=(0, 14))
    brand_mark.grid_propagate(False)
    ctk.CTkLabel(
        brand_mark,
        text="QP",
        text_color="#FFFFFF",
        font=("Segoe UI", 16, "bold"),
    ).place(relx=0.5, rely=0.5, anchor="center")
    ctk.CTkLabel(
        header,
        text="qPCR Analysis",
        text_color=text_color,
        font=("Segoe UI", 30, "bold"),
        anchor="w",
    ).grid(row=0, column=1, sticky="sw")
    ctk.CTkLabel(
        header,
        text="QUANTSTUDIO WORKFLOW",
        text_color=muted_color,
        font=("Segoe UI", 11, "bold"),
        anchor="w",
    ).grid(row=1, column=1, sticky="nw", pady=(1, 0))
    ctk.CTkButton(
        header,
        text="Getting started",
        command=show_getting_started,
        height=40,
        corner_radius=11,
        fg_color=accent_soft,
        hover_color=control_hover,
        text_color=accent_color,
        font=("Segoe UI", 12, "bold"),
    ).grid(row=0, column=2, rowspan=2, sticky="e")
    ctk.CTkLabel(
        container,
        text=(
            "Select replicate files, confirm sample groups, then generate your analysis "
            "and graphs. Technical wells are averaged within each biological replicate."
        ),
        text_color=muted_color,
        font=("Segoe UI", 13),
        wraplength=820,
        justify="left",
        anchor="w",
    ).grid(row=1, column=0, sticky="ew", pady=(4, 20))

    file_card = ctk.CTkFrame(
        container,
        corner_radius=16,
        fg_color=card_background,
        border_width=1,
        border_color=border_color,
    )
    file_card.grid(row=2, column=0, sticky="nsew", pady=(0, 16))
    file_card.columnconfigure(0, weight=1)
    file_card.rowconfigure(2, weight=1)
    file_header = ctk.CTkFrame(file_card, fg_color="transparent")
    file_header.grid(row=0, column=0, sticky="ew", padx=18, pady=(16, 10))
    file_header.columnconfigure(0, weight=1)
    ctk.CTkLabel(
        file_header,
        text="Replicate result files",
        text_color=text_color,
        font=("Segoe UI", 16, "bold"),
        anchor="w",
    ).grid(row=0, column=0, sticky="w")
    ctk.CTkLabel(
        file_header,
        textvariable=file_count_text,
        text_color=accent_color,
        fg_color=accent_soft,
        corner_radius=9,
        font=("Segoe UI", 11, "bold"),
        padx=11,
        pady=6,
    ).grid(row=0, column=1, sticky="e")
    file_controls = ctk.CTkFrame(file_card, fg_color="transparent")
    file_controls.grid(row=1, column=0, sticky="ew", padx=18, pady=(0, 10))
    file_controls.columnconfigure(2, weight=1)

    file_list = ctk.CTkScrollableFrame(
        file_card,
        height=170,
        corner_radius=12,
        fg_color=field_background,
        border_width=1,
        border_color=border_color,
        scrollbar_button_color=scrollbar_color,
        scrollbar_button_hover_color=scrollbar_hover,
    )
    file_list.grid(row=2, column=0, sticky="nsew", padx=18, pady=(0, 6))
    file_list_items = []
    empty_state = ctk.CTkFrame(file_list, fg_color="transparent")
    ctk.CTkLabel(
        empty_state,
        text="No result files added",
        text_color=text_color,
        font=("Segoe UI", 15, "bold"),
    ).pack(pady=(18, 3))
    ctk.CTkLabel(
        empty_state,
        text="Choose one or more QuantStudio files to begin.",
        text_color=muted_color,
        font=("Segoe UI", 12),
    ).pack(pady=(0, 18))
    empty_state.pack(fill="both", expand=True)
    ctk.CTkLabel(
        file_card,
        textvariable=file_summary,
        text_color=muted_color,
        font=("Segoe UI", 11),
        anchor="w",
    ).grid(row=3, column=0, sticky="w", padx=18, pady=(4, 15))

    def update_file_list():
        for widget in file_list_items:
            widget.destroy()
        file_list_items.clear()
        if selected_files:
            empty_state.pack_forget()
        elif not empty_state.winfo_manager():
            empty_state.pack(fill="both", expand=True)
        for file_number, selected_file in enumerate(selected_files, start=1):
            item = ctk.CTkFrame(
                file_list,
                fg_color=card_background,
                corner_radius=9,
            )
            item.pack(fill="x", padx=8, pady=(6, 0))
            ctk.CTkLabel(
                item,
                text=f"{file_number:02}",
                text_color=accent_color,
                fg_color=accent_soft,
                corner_radius=7,
                width=34,
                height=28,
                font=("Segoe UI", 11, "bold"),
            ).pack(side="left", padx=(8, 10), pady=6)
            ctk.CTkLabel(
                item,
                text=selected_file.name,
                text_color=text_color,
                anchor="w",
                font=("Segoe UI", 12),
            ).pack(side="left", fill="x", expand=True, padx=(0, 10), pady=6)
            file_list_items.append(item)
        file_count_text.set(
            f"{len(selected_files)} file"
            f"{'' if len(selected_files) == 1 else 's'} selected"
        )
        if selected_files:
            file_summary.set(
                "Each selected file is treated as one biological replicate."
            )
        else:
            file_summary.set(
                "Technical wells are averaged within each biological replicate."
            )
        run_button.configure(state="normal" if selected_files else "disabled")
        sample_names_button.configure(
            state="normal" if selected_files else "disabled"
        )
        graph_colors_button.configure(
            state="normal" if selected_files else "disabled"
        )

    def browse_files():
        paths = filedialog.askopenfilenames(
            parent=root,
            title="Select QuantStudio result file(s)",
            filetypes=[
                ("QuantStudio results", "*.csv *.xlsx *.xlsm"),
                ("CSV files", "*.csv"),
                ("Excel workbooks", "*.xlsx *.xlsm"),
            ],
        )
        if not paths:
            return

        valid_paths = []
        rejected_files = []
        for selected_path in paths:
            path = Path(selected_path)
            try:
                read_assay_file(path)
            except Exception as error:
                rejected_files.append(f"{path.name}: {error}")
            else:
                valid_paths.append(path)

        selected_files.extend(
            path for path in valid_paths if path not in selected_files
        )
        update_file_list()
        if rejected_files:
            messagebox.showwarning(
                "Some files were not added",
                "Only QuantStudio WellResult files with the required columns and "
                "detected Cq results are accepted.\n\n"
                + "\n".join(rejected_files),
                parent=root,
            )
        if selected_files:
            status_text.set("Ready to analyze the selected QuantStudio result files.")
        else:
            status_text.set("No valid QuantStudio result files selected.")

    def clear_files():
        selected_files.clear()
        update_file_list()
        status_text.set("Choose your QuantStudio result file(s) to begin.")

    def customize_sample_names():
        try:
            sample_names = raw_sample_names_in_files(selected_files)
            default_aliases = sample_aliases_in_files(selected_files)
        except Exception as error:
            messagebox.showerror("Could not read sample names", str(error), parent=root)
            return
        if not sample_names:
            messagebox.showerror(
                "No samples found",
                "The selected files do not contain any samples included in the analysis.",
                parent=root,
            )
            return

        if not messagebox.askyesno(
            "Merge sample names?",
            "Do any Excel names refer to the same biological sample? "
            "Choose Yes to select names to merge. No leaves the current grouping unchanged.",
            parent=root,
        ):
            return

        if set(sample_names).issubset(sample_group_aliases):
            groups_by_alias = {}
            for sample_name in sample_names:
                groups_by_alias.setdefault(
                    sample_group_aliases[sample_name], set()
                ).add(sample_name)
            groups = list(groups_by_alias.values())
        else:
            groups = [{sample_name} for sample_name in sample_names]

        undo_history = (
            list(sample_group_undo_history)
            if set(sample_names).issubset(sample_group_aliases)
            else []
        )

        def group_configuration(current_groups):
            assignments = {
                sample_name: group_number
                for group_number, members in enumerate(current_groups, start=1)
                for sample_name in members
            }
            return build_sample_group_aliases(
                sample_names, assignments, len(current_groups)
            )

        try:
            _, starting_canonical_names = group_configuration(groups)
        except ValueError as error:
            messagebox.showerror(
                "Invalid sample groups", str(error), parent=root
            )
            return

        result_names_by_group = {}
        used_result_names = set()
        for group_number, members in enumerate(groups, start=1):
            group_key = frozenset(members)
            if set(sample_names).issubset(sample_group_aliases):
                old_alias = sample_group_aliases[next(iter(members))]
                result_name = sample_name_map.get(old_alias, old_alias)
            else:
                result_name = starting_canonical_names[group_number]
            unique_name = result_name
            suffix = 2
            while unique_name.casefold() in used_result_names:
                unique_name = f"{result_name} ({suffix})"
                suffix += 1
            result_names_by_group[group_key] = unique_name
            used_result_names.add(unique_name.casefold())

        dialog = ctk.CTkToplevel(root)
        dialog.title("Merge and rename sample names")
        screen_width = dialog.winfo_screenwidth()
        screen_height = dialog.winfo_screenheight()
        dialog_width = min(820, screen_width - 40)
        dialog_height = min(780, max(480, screen_height - 120))
        dialog_x = max(0, (screen_width - dialog_width) // 2)
        dialog_y = max(0, (screen_height - dialog_height) // 2)
        dialog.geometry(
            f"{dialog_width}x{dialog_height}+{dialog_x}+{dialog_y}"
        )
        dialog.minsize(min(700, dialog_width), min(520, dialog_height))
        dialog.configure(fg_color=app_background)
        dialog.transient(root)
        dialog.grab_set()
        dialog.columnconfigure(0, weight=1)
        dialog.rowconfigure(1, weight=1)

        ctk.CTkLabel(
            dialog,
            text=(
                "Tick two or more available Excel names that refer to the same "
                "sample, then select “Merge checked names”. Merged names leave "
                "the merge choices and appear under current groups below. Select "
                "Split beside a merged group to separate it, use “Rename group” "
                "to change its results label, or undo the last change."
            ),
            text_color=text_color,
            font=("Segoe UI", 12),
            wraplength=660,
            justify="left",
            anchor="w",
        ).grid(row=0, column=0, sticky="ew", padx=20, pady=(18, 12))

        available_container = ctk.CTkFrame(
            dialog,
            corner_radius=14,
            fg_color=card_background,
            border_width=1,
            border_color=border_color,
        )
        available_container.grid(row=1, column=0, sticky="nsew", padx=20)
        available_container.columnconfigure(0, weight=1)
        available_container.rowconfigure(1, weight=1)
        ctk.CTkLabel(
            available_container,
            text="Available Excel names to merge",
            text_color=text_color,
            font=("Segoe UI", 14, "bold"),
            anchor="w",
        ).grid(row=0, column=0, sticky="w", padx=14, pady=(12, 6))
        available_rows = ctk.CTkScrollableFrame(
            available_container,
            fg_color="transparent",
            height=min(180, max(80, dialog_height // 5)),
            corner_radius=8,
            scrollbar_button_color=scrollbar_color,
            scrollbar_button_hover_color=scrollbar_hover,
        )
        available_rows.grid(row=1, column=0, sticky="nsew", padx=10, pady=(0, 10))
        available_rows.columnconfigure(0, weight=1)

        current_groups_container = ctk.CTkFrame(
            dialog,
            corner_radius=14,
            fg_color=card_background,
            border_width=1,
            border_color=border_color,
        )
        current_groups_container.grid(
            row=2, column=0, sticky="ew", padx=20, pady=(12, 0)
        )
        current_groups_container.columnconfigure(0, weight=1)
        current_groups_container.rowconfigure(2, weight=1)
        ctk.CTkLabel(
            current_groups_container,
            text="Current sample groups",
            text_color=text_color,
            font=("Segoe UI", 14, "bold"),
            anchor="w",
        ).grid(row=0, column=0, sticky="w", padx=14, pady=(12, 6))
        group_column_headers = ctk.CTkFrame(
            current_groups_container, fg_color="transparent"
        )
        group_column_headers.grid(row=1, column=0, sticky="ew", padx=12)
        group_column_headers.columnconfigure(2, weight=1)
        ctk.CTkLabel(
            group_column_headers,
            text="Split",
            text_color=muted_color,
            font=("Segoe UI", 11, "bold"),
        ).grid(row=0, column=0, sticky="w", padx=(4, 12))
        ctk.CTkLabel(
            group_column_headers,
            text="Excel names in group",
            text_color=muted_color,
            font=("Segoe UI", 11, "bold"),
        ).grid(row=0, column=1, sticky="w", padx=(4, 12))
        ctk.CTkLabel(
            group_column_headers,
            text="Name shown in results",
            text_color=muted_color,
            font=("Segoe UI", 11, "bold"),
        ).grid(row=0, column=2, sticky="w")
        current_rows = ctk.CTkScrollableFrame(
            current_groups_container,
            fg_color="transparent",
            height=min(220, max(80, dialog_height // 5)),
            corner_radius=8,
            scrollbar_button_color=scrollbar_color,
            scrollbar_button_hover_color=scrollbar_hover,
        )
        current_rows.grid(row=2, column=0, sticky="ew", padx=10, pady=(0, 10))
        current_rows.columnconfigure(2, weight=1)
        current_rows.columnconfigure(3, weight=0)

        selected_variables = {
            sample_name: tk.BooleanVar(value=False) for sample_name in sample_names
        }
        result_name_variables = {}
        split_group_variables = {}

        def capture_result_names():
            for group_key, variable in result_name_variables.items():
                result_names_by_group[group_key] = variable.get().strip()

        def remember_groups():
            undo_history.append(
                snapshot_sample_group_state(groups, result_names_by_group)
            )

        def rename_group(group_key):
            capture_result_names()
            rename_dialog = ctk.CTkToplevel(dialog)
            rename_dialog.title("Rename sample group")
            rename_dialog.geometry("460x260")
            rename_dialog.resizable(False, False)
            rename_dialog.configure(fg_color=app_background)
            rename_dialog.transient(dialog)
            rename_dialog.grab_set()
            rename_dialog.columnconfigure(0, weight=1)
            ctk.CTkLabel(
                rename_dialog,
                text="Name shown in results",
                text_color=text_color,
                font=("Segoe UI", 18, "bold"),
                anchor="w",
            ).grid(row=0, column=0, sticky="ew", padx=24, pady=(24, 8))
            ctk.CTkLabel(
                rename_dialog,
                text=", ".join(sorted(group_key)),
                text_color=muted_color,
                font=("Segoe UI", 12),
                anchor="w",
                wraplength=410,
            ).grid(row=1, column=0, sticky="ew", padx=24, pady=(0, 12))
            name_variable = tk.StringVar(value=result_names_by_group[group_key])
            name_entry = ctk.CTkEntry(
                rename_dialog,
                textvariable=name_variable,
                height=42,
                corner_radius=11,
                fg_color=field_background,
                border_color=border_color,
                text_color=text_color,
                font=("Segoe UI", 13),
            )
            name_entry.grid(row=2, column=0, sticky="ew", padx=24, pady=(0, 18))

            def save_group_name():
                new_name = name_variable.get()
                try:
                    updated_names = renamed_sample_group(
                        result_names_by_group, group_key, new_name
                    )
                except ValueError as error:
                    messagebox.showerror(
                        "Invalid result name", str(error), parent=rename_dialog
                    )
                    return
                if updated_names[group_key] != result_names_by_group[group_key]:
                    remember_groups()
                    result_names_by_group.clear()
                    result_names_by_group.update(updated_names)
                    result_name_variables[group_key].set(updated_names[group_key])
                rename_dialog.destroy()

            rename_buttons = ctk.CTkFrame(rename_dialog, fg_color="transparent")
            rename_buttons.grid(row=3, column=0, sticky="e", padx=24, pady=(0, 18))
            ctk.CTkButton(
                rename_buttons,
                text="Cancel",
                width=100,
                height=42,
                corner_radius=11,
                fg_color=control_background,
                hover_color=control_hover,
                text_color=text_color,
                font=("Segoe UI", 12, "bold"),
                command=rename_dialog.destroy,
            ).pack(side="left", padx=(0, 8))
            ctk.CTkButton(
                rename_buttons,
                text="Save name",
                width=120,
                height=42,
                corner_radius=11,
                fg_color=accent_color,
                hover_color=accent_hover,
                text_color="#FFFFFF",
                font=("Segoe UI", 12, "bold"),
                command=save_group_name,
            ).pack(side="left")
            name_entry.focus_set()

            def handle_rename_key(event: tk.Event) -> str:
                if event.keysym == "Return":
                    save_group_name()
                else:
                    rename_dialog.destroy()
                return "break"

            rename_dialog.bind("<Return>", handle_rename_key)
            rename_dialog.bind("<Escape>", handle_rename_key)

        def update_result_names(canonical_names, previous_result_names):
            result_names_by_group.clear()
            used_names = set()
            for group_number, members in enumerate(groups, start=1):
                group_key = frozenset(members)
                result_name = previous_result_names.get(
                    group_key, canonical_names[group_number]
                )
                unique_name = result_name
                suffix = 2
                while unique_name.casefold() in used_names:
                    unique_name = f"{result_name} ({suffix})"
                    suffix += 1
                result_names_by_group[group_key] = unique_name
                used_names.add(unique_name.casefold())

        def refresh_rows():
            for widget in available_rows.winfo_children():
                widget.destroy()
            for widget in current_rows.winfo_children():
                widget.destroy()
            result_name_variables.clear()
            split_group_variables.clear()

            available_names = available_sample_names_for_merge(sample_names, groups)
            if not available_names:
                ctk.CTkLabel(
                    available_rows,
                    text="No unmerged names are available to combine.",
                    text_color=muted_color,
                    anchor="w",
                ).grid(row=0, column=0, sticky="w", pady=4)
            for row_number, sample_name in enumerate(available_names):
                ctk.CTkCheckBox(
                    available_rows,
                    text=sample_name,
                    variable=selected_variables[sample_name],
                    text_color=text_color,
                    fg_color=accent_color,
                    hover_color=accent_hover,
                    border_color=checkbox_border_color,
                    corner_radius=6,
                    checkbox_width=22,
                    checkbox_height=22,
                    font=("Segoe UI", 14),
                ).grid(row=row_number, column=0, sticky="w", pady=2)

            for row_number, members in enumerate(groups):
                group_key = frozenset(members)
                group_label = ", ".join(sorted(members))
                if len(members) > 1:
                    split_variable = tk.BooleanVar(value=False)
                    ctk.CTkCheckBox(
                        current_rows,
                        text="Split",
                        variable=split_variable,
                        text_color=text_color,
                        fg_color=accent_color,
                        hover_color=accent_hover,
                        border_color=checkbox_border_color,
                        corner_radius=6,
                        checkbox_width=22,
                        checkbox_height=22,
                        font=("Segoe UI", 14),
                    ).grid(
                        row=row_number,
                        column=0,
                        sticky="w",
                        padx=(4, 8),
                        pady=4,
                    )
                    split_group_variables[group_key] = split_variable
                else:
                    ctk.CTkLabel(
                        current_rows,
                        text="",
                    ).grid(row=row_number, column=0, sticky="w", padx=(4, 8))
                ctk.CTkLabel(
                    current_rows,
                    text=group_label,
                    text_color=text_color,
                    font=("Segoe UI", 12),
                    wraplength=300,
                    justify="left",
                    anchor="w",
                ).grid(row=row_number, column=1, sticky="w", padx=(4, 12), pady=4)
                variable = tk.StringVar(
                    value=result_names_by_group[group_key]
                )
                ctk.CTkEntry(
                    current_rows,
                    textvariable=variable,
                    height=40,
                    corner_radius=10,
                    fg_color=field_background,
                    border_color=border_color,
                    text_color=text_color,
                ).grid(
                    row=row_number, column=2, sticky="ew", padx=4, pady=4
                )
                result_name_variables[group_key] = variable
                ctk.CTkButton(
                    current_rows,
                    text="Rename group",
                    width=120,
                    height=40,
                    corner_radius=10,
                    fg_color=control_background,
                    hover_color=control_hover,
                    text_color=text_color,
                    command=lambda key=group_key: rename_group(key),
                ).grid(row=row_number, column=3, padx=(4, 0), pady=4)

        def merge_selected_names():
            capture_result_names()
            selected = {
                sample_name
                for sample_name, variable in selected_variables.items()
                if variable.get()
            }
            if len(selected) < 2:
                messagebox.showerror(
                    "Select names to merge",
                    "Tick at least two Excel names to merge them into one sample.",
                    parent=dialog,
                )
                return

            groups_to_merge = [
                members for members in groups if members.intersection(selected)
            ]
            if len(groups_to_merge) < 2:
                messagebox.showinfo(
                    "Already one group",
                    "The selected names are already in the same sample group.",
                    parent=dialog,
                )
                return

            merged_members = set().union(*groups_to_merge)
            first_group_index = min(
                index
                for index, members in enumerate(groups)
                if members in groups_to_merge
            )
            merged_keys = {frozenset(members) for members in groups_to_merge}
            new_groups = [
                members
                for members in groups
                if frozenset(members) not in merged_keys
            ]
            new_groups.insert(first_group_index, merged_members)
            try:
                _, merged_canonical_names = group_configuration(new_groups)
            except ValueError as error:
                messagebox.showerror(
                    "Cannot merge these sample names", str(error), parent=dialog
                )
                return

            previous_result_names = dict(result_names_by_group)
            remember_groups()
            groups[:] = new_groups
            update_result_names(merged_canonical_names, previous_result_names)
            for sample_name in selected:
                selected_variables[sample_name].set(False)
            refresh_rows()

        def separate_selected_names():
            capture_result_names()
            selected = {
                sample_name
                for group_key, variable in split_group_variables.items()
                if variable.get()
                for sample_name in group_key
            }
            if not selected:
                messagebox.showerror(
                    "Select groups to split",
                    "Tick one or more merged groups in the current groups section.",
                    parent=dialog,
                )
                return

            new_groups, changed = split_sample_groups(groups, selected)
            if not changed:
                messagebox.showinfo(
                    "Names already separate",
                    "The selected names are not part of a merged sample group.",
                    parent=dialog,
                )
                return

            try:
                _, split_canonical_names = group_configuration(new_groups)
            except ValueError as error:
                messagebox.showerror(
                    "Could not separate sample names", str(error), parent=dialog
                )
                return

            previous_result_names = dict(result_names_by_group)
            remember_groups()
            groups[:] = new_groups
            update_result_names(split_canonical_names, previous_result_names)
            for sample_name in selected:
                selected_variables[sample_name].set(False)
            refresh_rows()

        def undo_last_change():
            if not undo_history:
                messagebox.showinfo(
                    "Nothing to undo",
                    "There are no earlier merge or separation changes to undo.",
                    parent=dialog,
                )
                return
            restored_groups, restored_result_names = restore_sample_group_state(
                undo_history.pop()
            )
            groups[:] = restored_groups
            result_names_by_group.clear()
            result_names_by_group.update(restored_result_names)
            for variable in selected_variables.values():
                variable.set(False)
            refresh_rows()

        refresh_rows()

        buttons = ctk.CTkFrame(dialog, fg_color="transparent")
        buttons.grid(row=3, column=0, sticky="ew", padx=20, pady=16)
        ctk.CTkButton(
            buttons,
            text="Merge checked names",
            height=42,
            corner_radius=11,
            fg_color=accent_color,
            hover_color=accent_hover,
            text_color="#FFFFFF",
            font=("Segoe UI", 12, "bold"),
            command=merge_selected_names,
        ).pack(side="left")
        ctk.CTkButton(
            buttons,
            text="Split checked groups",
            height=42,
            corner_radius=11,
            fg_color=control_background,
            hover_color=control_hover,
            text_color=text_color,
            font=("Segoe UI", 12, "bold"),
            command=separate_selected_names,
        ).pack(side="left", padx=(8, 0))
        ctk.CTkButton(
            buttons,
            text="Undo last change",
            height=42,
            corner_radius=11,
            fg_color=control_background,
            hover_color=control_hover,
            text_color=text_color,
            font=("Segoe UI", 12, "bold"),
            command=undo_last_change,
        ).pack(side="left", padx=(8, 0))

        def save_sample_names():
            capture_result_names()
            result_names = list(result_names_by_group.values())
            if any(not name for name in result_names):
                messagebox.showerror(
                    "Sample names required",
                    "Each sample group must have a non-empty result name.",
                    parent=dialog,
                )
                return
            if len({name.casefold() for name in result_names}) != len(result_names):
                messagebox.showerror(
                    "Result names must be unique",
                    "Give each sample group a different result name.",
                    parent=dialog,
                )
                return

            assignments = {
                sample_name: group_number
                for group_number, members in enumerate(groups, start=1)
                for sample_name in members
            }
            try:
                new_aliases, canonical_names = build_sample_group_aliases(
                    sample_names, assignments, len(groups)
                )
            except ValueError as error:
                messagebox.showerror(
                    "Invalid sample groups", str(error), parent=dialog
                )
                return

            previous_aliases = sample_group_aliases or default_aliases
            previous_colors = dict(custom_graph_colors)
            colors_by_group = {}
            for sample_name, canonical_name in new_aliases.items():
                previous_name = previous_aliases.get(sample_name, sample_name)
                previous_color = previous_colors.get(previous_name)
                if previous_color is not None:
                    colors_by_group.setdefault(canonical_name, set()).add(
                        previous_color
                    )

            sample_group_aliases.clear()
            sample_group_aliases.update(new_aliases)
            sample_name_map.clear()
            sample_name_map.update(
                {
                    canonical_names[group_number]: result_names_by_group[
                        frozenset(members)
                    ]
                    for group_number, members in enumerate(groups, start=1)
                    if canonical_names[group_number]
                    != result_names_by_group[frozenset(members)]
                }
            )
            custom_graph_colors.clear()
            custom_graph_colors.update(
                {
                    canonical_name: next(iter(colors))
                    for canonical_name, colors in colors_by_group.items()
                    if len(colors) == 1
                }
            )
            sample_group_undo_history[:] = undo_history
            status_text.set(f"Using {len(groups)} sample group(s) in results.")
            dialog.destroy()

        ctk.CTkButton(
            buttons,
            text="Cancel",
            height=42,
            corner_radius=11,
            fg_color=control_background,
            hover_color=control_hover,
            text_color=text_color,
            font=("Segoe UI", 12, "bold"),
            command=dialog.destroy,
        ).pack(side="right", padx=(8, 0))
        ctk.CTkButton(
            buttons,
            text="Apply groups",
            command=save_sample_names,
            height=42,
            corner_radius=11,
            fg_color=accent_color,
            hover_color=accent_hover,
            text_color="#FFFFFF",
            font=("Segoe UI", 12, "bold"),
        ).pack(side="right")

    def customize_graph_colors():
        try:
            sample_names = sample_names_in_files(
                selected_files,
                sample_group_aliases if sample_group_aliases else None,
            )
        except Exception as error:
            messagebox.showerror("Could not read sample names", str(error), parent=root)
            return
        if not sample_names:
            messagebox.showerror(
                "No samples found",
                "The selected files do not contain any samples included in the analysis.",
                parent=root,
            )
            return

        ordered_names = [name for name in SAMPLE_ORDER if name in sample_names]
        ordered_names.extend(name for name in sample_names if name not in SAMPLE_ORDER)
        display_names = [sample_name_map.get(name, name) for name in ordered_names]
        display_custom_colors = {
            sample_name_map.get(name, name): color
            for name, color in custom_graph_colors.items()
        }
        theme_colors = graph_colors_for_groups(display_names, graph_theme.get())
        initial_colors = graph_colors_for_groups(
            display_names, graph_theme.get(), display_custom_colors
        )
        color_values = {
            name: matplotlib.colors.to_hex(initial_colors[display_name])
            for name, display_name in zip(ordered_names, display_names)
        }
        edited_names = set()
        reset_to_theme = [False]

        dialog = ctk.CTkToplevel(root)
        dialog.title("Customize graph colors")
        dialog.geometry("600x470")
        dialog.minsize(500, 320)
        dialog.configure(fg_color=app_background)
        dialog.transient(root)
        dialog.grab_set()
        dialog.columnconfigure(0, weight=1)
        dialog.rowconfigure(1, weight=1)

        ctk.CTkLabel(
            dialog,
            text=(
                "Choose colors for individual samples. The selected graph theme "
                "is used for samples without a custom color."
            ),
            text_color=text_color,
            font=("Segoe UI", 12),
            wraplength=560,
            justify="left",
            anchor="w",
        ).grid(row=0, column=0, sticky="ew", padx=20, pady=(18, 12))

        list_container = ctk.CTkFrame(
            dialog,
            corner_radius=14,
            fg_color=card_background,
            border_width=1,
            border_color=border_color,
        )
        list_container.grid(row=1, column=0, sticky="nsew", padx=20)
        list_container.columnconfigure(0, weight=1)
        list_container.rowconfigure(0, weight=1)
        rows = ctk.CTkScrollableFrame(
            list_container,
            fg_color="transparent",
            corner_radius=8,
            scrollbar_button_color=scrollbar_color,
            scrollbar_button_hover_color=scrollbar_hover,
        )
        rows.grid(row=0, column=0, sticky="nsew", padx=8, pady=8)
        rows.columnconfigure(0, weight=1)
        color_buttons = {}

        def contrasting_text_color(color):
            red, green, blue = matplotlib.colors.to_rgb(color)
            luminance = 0.2126 * red + 0.7152 * green + 0.0722 * blue
            return text_color if luminance > 0.55 else "#FFFFFF"

        def choose_color(sample_name):
            color_choice = colorchooser.askcolor(
                color=color_values[sample_name],
                title=f"Choose color for {sample_name_map.get(sample_name, sample_name)}",
                parent=dialog,
            )
            selected_color = color_choice[1]
            if selected_color:
                color_values[sample_name] = selected_color
                edited_names.add(sample_name)
                color_buttons[sample_name].configure(
                    text=selected_color.upper(),
                    fg_color=selected_color,
                    hover_color=selected_color,
                    text_color=contrasting_text_color(selected_color),
                )

        for row_number, sample_name in enumerate(ordered_names):
            display_name = sample_name_map.get(sample_name, sample_name)
            ctk.CTkLabel(
                rows,
                text=display_name,
                text_color=text_color,
                font=("Segoe UI", 12),
                wraplength=330,
                justify="left",
                anchor="w",
            ).grid(row=row_number, column=0, sticky="w", padx=(4, 12), pady=4)
            color_button = ctk.CTkButton(
                rows,
                text=color_values[sample_name].upper(),
                width=110,
                height=40,
                corner_radius=10,
                fg_color=color_values[sample_name],
                hover_color=color_values[sample_name],
                text_color=contrasting_text_color(color_values[sample_name]),
                font=("Segoe UI", 12, "bold"),
                command=lambda name=sample_name: choose_color(name),
            )
            color_button.grid(row=row_number, column=1, sticky="e", padx=4, pady=4)
            color_buttons[sample_name] = color_button

        buttons = ctk.CTkFrame(dialog, fg_color="transparent")
        buttons.grid(row=2, column=0, sticky="ew", padx=20, pady=16)

        def use_theme_colors():
            reset_to_theme[0] = True
            edited_names.clear()
            for sample_name, display_name in zip(ordered_names, display_names):
                color = matplotlib.colors.to_hex(theme_colors[display_name])
                color_values[sample_name] = color
                color_buttons[sample_name].configure(
                    text=color.upper(),
                    fg_color=color,
                    hover_color=color,
                    text_color=contrasting_text_color(color),
                )

        def save_graph_colors():
            if reset_to_theme[0]:
                custom_graph_colors.clear()
            custom_graph_colors.update(
                {
                    sample_name: color_values[sample_name]
                    for sample_name in edited_names
                }
            )
            status_text.set(
                f"{len(custom_graph_colors)} custom graph color(s) will be used."
                if custom_graph_colors
                else f"Using the {graph_theme.get()} graph theme."
            )
            dialog.destroy()

        ctk.CTkButton(
            buttons,
            text="Use theme colors",
            height=42,
            corner_radius=10,
            fg_color=control_background,
            hover_color=control_hover,
            text_color=text_color,
            font=("Segoe UI", 12, "bold"),
            command=use_theme_colors,
        ).pack(side="left")
        ctk.CTkButton(
            buttons,
            text="Cancel",
            height=42,
            corner_radius=10,
            fg_color=control_background,
            hover_color=control_hover,
            text_color=text_color,
            font=("Segoe UI", 12, "bold"),
            command=dialog.destroy,
        ).pack(side="right", padx=(8, 0))
        ctk.CTkButton(
            buttons,
            text="Save colors",
            command=save_graph_colors,
            height=42,
            corner_radius=10,
            fg_color=accent_color,
            hover_color=accent_hover,
            text_color="#FFFFFF",
            font=("Segoe UI", 12, "bold"),
        ).pack(side="right")

    ctk.CTkButton(
        file_controls,
        text="Add result files…",
        command=browse_files,
        height=40,
        corner_radius=11,
        fg_color=accent_color,
        hover_color=accent_hover,
        text_color="#FFFFFF",
        font=("Segoe UI", 12, "bold"),
    ).grid(row=0, column=0, padx=(0, 8))
    ctk.CTkButton(
        file_controls,
        text="Clear selection",
        command=clear_files,
        height=40,
        corner_radius=11,
        fg_color=control_background,
        hover_color=control_hover,
        text_color=text_color,
        font=("Segoe UI", 12, "bold"),
    ).grid(row=0, column=1, sticky="w")
    sample_names_button = ctk.CTkButton(
        file_controls,
        text="Merge/rename samples…",
        state="disabled",
        command=customize_sample_names,
        height=40,
        corner_radius=11,
        fg_color=control_background,
        hover_color=control_hover,
        text_color=text_color,
        font=("Segoe UI", 12, "bold"),
    )
    sample_names_button.grid(row=0, column=3, sticky="e", padx=(8, 0))
    graph_colors_button = ctk.CTkButton(
        file_controls,
        text="Customize graph colors…",
        state="disabled",
        command=customize_graph_colors,
        height=40,
        corner_radius=11,
        fg_color=control_background,
        hover_color=control_hover,
        text_color=text_color,
        font=("Segoe UI", 12, "bold"),
    )
    graph_colors_button.grid(row=0, column=4, sticky="e", padx=(8, 0))

    settings_card = ctk.CTkFrame(
        container,
        corner_radius=16,
        fg_color=card_background,
        border_width=1,
        border_color=border_color,
    )
    settings_card.grid(row=3, column=0, sticky="ew", pady=(0, 16))
    settings_card.columnconfigure(0, weight=1)
    ctk.CTkLabel(
        settings_card,
        text="Output and graph settings",
        text_color=text_color,
        font=("Segoe UI", 16, "bold"),
        anchor="w",
    ).grid(row=0, column=0, sticky="w", padx=18, pady=(16, 11))
    ctk.CTkLabel(
        settings_card,
        text="Automatic output folder (a copy is always saved here)",
        text_color=muted_color,
        font=("Segoe UI", 12, "bold"),
        anchor="w",
    ).grid(row=1, column=0, sticky="w", padx=18)
    output_controls = ctk.CTkFrame(settings_card, fg_color="transparent")
    output_controls.grid(row=2, column=0, sticky="ew", padx=18, pady=(5, 12))
    output_controls.columnconfigure(0, weight=1)
    ctk.CTkEntry(
        output_controls,
        textvariable=output_directory,
        height=40,
        corner_radius=11,
        fg_color=field_background,
        border_color=border_color,
        text_color=text_color,
        font=("Segoe UI", 13),
    ).grid(
        row=0, column=0, sticky="ew", padx=(0, 8)
    )

    def browse_output():
        path = filedialog.askdirectory(
            parent=root,
            title="Choose where to save analysis results",
            initialdir=output_directory.get(),
            mustexist=False,
        )
        if path:
            output_directory.set(path)

    ctk.CTkButton(
        output_controls,
        text="Browse…",
        command=browse_output,
        height=40,
        corner_radius=11,
        fg_color=control_background,
        hover_color=control_hover,
        text_color=text_color,
        font=("Segoe UI", 12, "bold"),
    ).grid(row=0, column=1)

    ctk.CTkLabel(
        settings_card,
        text=(
            "Choose a permanent save location before each run. A unique dated "
            "folder is created there; the output folder above also receives a copy. "
            "Canceling the location picker cancels the analysis."
        ),
        text_color=muted_color,
        font=("Segoe UI", 11),
        wraplength=700,
        justify="left",
        anchor="w",
    ).grid(row=3, column=0, sticky="ew", padx=18, pady=(0, 12))

    graph_controls = ctk.CTkFrame(settings_card, fg_color="transparent")
    graph_controls.grid(row=4, column=0, sticky="ew", padx=18, pady=(0, 10))
    ctk.CTkLabel(
        graph_controls,
        text="Graph color theme",
        text_color=text_color,
        font=("Segoe UI", 12, "bold"),
    ).pack(side="left")
    ctk.CTkOptionMenu(
        graph_controls,
        variable=graph_theme,
        values=list(GRAPH_THEMES),
        width=190,
        height=42,
        corner_radius=10,
        font=("Segoe UI", 12),
        fg_color=control_background,
        button_color=accent_color,
        button_hover_color=accent_hover,
        text_color=text_color,
        dropdown_fg_color=card_background,
        dropdown_hover_color=control_hover,
        dropdown_text_color=text_color,
    ).pack(side="left", padx=(8, 0))

    instructions = (
        f"Choose the reference gene, one or more target genes, and an optional "
        f"calibrator when you run an analysis. Cq values at or above "
        f"{HIGH_CQ_CUTOFF} and undetermined results are excluded. Samples "
        "labelled 'no rt' or beginning with 'del' are excluded."
    )
    ctk.CTkLabel(
        settings_card,
        text=instructions,
        text_color=muted_color,
        font=("Segoe UI", 11),
        wraplength=700,
        justify="left",
        anchor="w",
    ).grid(row=5, column=0, sticky="ew", padx=18, pady=(0, 16))

    action_row = ctk.CTkFrame(
        container,
        corner_radius=14,
        fg_color=card_background,
        border_width=1,
        border_color=border_color,
    )
    action_row.grid(row=4, column=0, sticky="ew")
    action_row.columnconfigure(1, weight=1)
    run_button = ctk.CTkButton(
        action_row,
        text="Run analysis",
        state="disabled",
        width=170,
        height=52,
        corner_radius=13,
        fg_color=accent_color,
        hover_color=accent_hover,
        text_color="#FFFFFF",
        font=("Segoe UI", 14, "bold"),
    )
    run_button.grid(row=0, column=0, sticky="w", padx=14, pady=12)
    results_button = ctk.CTkButton(
        action_row,
        text="View results",
        state="disabled",
        width=150,
        height=46,
        corner_radius=12,
        fg_color=control_background,
        hover_color=control_hover,
        text_color=text_color,
        font=("Segoe UI", 13, "bold"),
    )
    results_button.grid(row=0, column=2, sticky="e", padx=(0, 14), pady=12)
    results_button.grid_remove()
    publication_button = ctk.CTkButton(
        action_row,
        text="Export for publication",
        state="disabled",
        width=190,
        height=46,
        corner_radius=12,
        fg_color=accent_color,
        hover_color=accent_hover,
        text_color="#FFFFFF",
        font=("Segoe UI", 12, "bold"),
    )
    publication_button.grid(row=0, column=3, sticky="e", padx=(0, 14), pady=12)
    publication_button.grid_remove()
    open_powerpoint_button = ctk.CTkButton(
        action_row,
        text="Open PowerPoint",
        state="disabled",
        width=150,
        height=46,
        corner_radius=12,
        fg_color=control_background,
        hover_color=control_hover,
        text_color=text_color,
        font=("Segoe UI", 12, "bold"),
    )
    open_powerpoint_button.grid(
        row=0, column=4, sticky="e", padx=(0, 14), pady=12
    )
    open_powerpoint_button.grid_remove()
    ctk.CTkLabel(
        action_row,
        textvariable=status_text,
        text_color=muted_color,
        font=("Segoe UI", 12),
        wraplength=600,
        justify="left",
        anchor="w",
    ).grid(row=0, column=1, sticky="ew", padx=(4, 18), pady=12)

    def show_results():
        if not latest_run:
            return
        try:
            result_files = [
                path
                for path in analysis_output_files(*latest_run["output_paths"])
                if path.is_file()
            ]
            presentation_path = latest_run.get("presentation_path")
            if presentation_path is not None and Path(presentation_path).is_file():
                result_files.append(Path(presentation_path))
        except (OSError, ValueError, KeyError) as error:
            messagebox.showerror(
                "Could not load results", str(error), parent=root
            )
            return
        if not result_files:
            messagebox.showwarning(
                "No result files found",
                "The saved results could not be found.",
                parent=root,
            )
            return

        dialog = ctk.CTkToplevel(root)
        dialog.title("View analysis results")
        dialog.geometry("660x480")
        dialog.minsize(540, 380)
        dialog.configure(fg_color=app_background)
        dialog.transient(root)
        dialog.grab_set()
        dialog.columnconfigure(0, weight=1)
        dialog.rowconfigure(2, weight=1)

        ctk.CTkLabel(
            dialog,
            text="Files created for this analysis",
            text_color=text_color,
            font=("Segoe UI", 18, "bold"),
            anchor="w",
        ).grid(row=0, column=0, sticky="ew", padx=20, pady=(18, 4))
        ctk.CTkLabel(
            dialog,
            text=str(latest_run["permanent_directory"]),
            text_color=muted_color,
            font=("Segoe UI", 11),
            anchor="w",
            wraplength=600,
        ).grid(row=1, column=0, sticky="ew", padx=20, pady=(0, 10))

        file_list = tk.Listbox(
            dialog,
            selectmode=tk.SINGLE,
            activestyle="dotbox",
            background=field_background,
            foreground=text_color,
            selectbackground=accent_color,
            selectforeground="#FFFFFF",
            highlightthickness=1,
            highlightbackground=border_color,
            relief="flat",
            font=("Segoe UI", 12),
        )
        file_list.grid(row=2, column=0, sticky="nsew", padx=20, pady=(0, 12))
        for result_file in result_files:
            file_list.insert(tk.END, result_file.name)

        def selected_result():
            selected = file_list.curselection()
            return result_files[selected[0]] if selected else None

        def open_folder(directory):
            try:
                if hasattr(os, "startfile"):
                    os.startfile(str(directory))
                else:
                    webbrowser.open(Path(directory).resolve().as_uri())
            except (OSError, ValueError) as error:
                messagebox.showerror(
                    "Could not open folder", str(error), parent=dialog
                )

        def open_selected_result():
            result_file = selected_result()
            if result_file is None:
                return
            try:
                if hasattr(os, "startfile"):
                    os.startfile(str(result_file))
                else:
                    webbrowser.open(result_file.resolve().as_uri())
            except (OSError, ValueError) as error:
                messagebox.showerror(
                    "Could not open result file", str(error), parent=dialog
                )

        def preview_selected_graph():
            result_file = selected_result()
            if result_file is None or result_file.suffix.casefold() != ".png":
                return
            try:
                from PIL import Image

                with Image.open(result_file) as source_image:
                    image = source_image.copy()
            except OSError as error:
                messagebox.showerror(
                    "Could not preview graph", str(error), parent=dialog
                )
                return

            scale = min(1, 1000 / image.width, 700 / image.height)
            image_size = (
                max(1, round(image.width * scale)),
                max(1, round(image.height * scale)),
            )
            graph_dialog = ctk.CTkToplevel(dialog)
            graph_dialog.title(result_file.name)
            graph_dialog.geometry(
                f"{min(image_size[0] + 36, 1040)}x{min(image_size[1] + 36, 740)}"
            )
            graph_dialog.configure(fg_color=app_background)
            graph_image = ctk.CTkImage(
                light_image=image,
                dark_image=image,
                size=image_size,
            )
            ctk.CTkLabel(graph_dialog, image=graph_image, text="").pack(
                expand=True, padx=18, pady=18
            )

        def update_result_selection(event):
            selection = event.widget.curselection()
            result_file = result_files[selection[0]] if selection else None
            open_button.configure(
                state="normal" if result_file is not None else "disabled"
            )
            preview_button.configure(
                state=(
                    "normal"
                    if result_file is not None
                    and result_file.suffix.casefold() == ".png"
                    else "disabled"
                )
            )

        file_list.bind("<<ListboxSelect>>", update_result_selection)
        actions = ctk.CTkFrame(dialog, fg_color="transparent")
        actions.grid(row=3, column=0, sticky="ew", padx=20, pady=(0, 16))
        open_button = ctk.CTkButton(
            actions,
            text="Open selected",
            command=open_selected_result,
            state="disabled",
            height=38,
            fg_color=accent_color,
            hover_color=accent_hover,
            text_color="#FFFFFF",
            font=("Segoe UI", 11, "bold"),
        )
        open_button.pack(side="left", padx=(0, 8))
        preview_button = ctk.CTkButton(
            actions,
            text="Preview graph",
            command=preview_selected_graph,
            state="disabled",
            height=38,
            fg_color=control_background,
            hover_color=control_hover,
            text_color=text_color,
            font=("Segoe UI", 11, "bold"),
        )
        preview_button.pack(side="left", padx=(0, 8))
        ctk.CTkButton(
            actions,
            text="Open output folder",
            command=lambda: open_folder(latest_run["output_directory"]),
            height=38,
            fg_color=control_background,
            hover_color=control_hover,
            text_color=text_color,
            font=("Segoe UI", 11, "bold"),
        ).pack(side="left", padx=(0, 8))
        ctk.CTkButton(
            actions,
            text="Open this run’s folder",
            command=lambda: open_folder(latest_run["permanent_directory"]),
            height=38,
            fg_color=control_background,
            hover_color=control_hover,
            text_color=text_color,
            font=("Segoe UI", 11, "bold"),
        ).pack(side="left")

    def export_for_publication():
        if not latest_run:
            return
        initial_directory = Path(latest_run["permanent_directory"])
        workbook_stem = Path(latest_run["output_paths"][0]).stem
        publication_name = (
            workbook_stem.replace("_qPCR_analysis", "")
            + "_publication_figures.pptx"
        )
        presentation_path = filedialog.asksaveasfilename(
            parent=root,
            title="Export figures for publication",
            initialdir=str(initial_directory),
            initialfile=publication_name,
            defaultextension=".pptx",
            filetypes=[("PowerPoint presentation", "*.pptx")],
        )
        if not presentation_path:
            return
        try:
            presentation_path = export_publication_presentation(
                *latest_run["output_paths"], presentation_path
            )
        except (OSError, ValueError, KeyError) as error:
            messagebox.showerror(
                "Could not export presentation", str(error), parent=root
            )
            return
        latest_run["presentation_path"] = presentation_path
        enable_result_actions()
        status_text.set(f"Publication presentation saved to {presentation_path}")
        messagebox.showinfo(
            "Publication export complete",
            f"PowerPoint presentation saved to:\n{presentation_path}",
            parent=root,
        )

    def open_powerpoint():
        presentation_path = latest_run.get("presentation_path")
        if presentation_path is None or not Path(presentation_path).is_file():
            messagebox.showwarning(
                "PowerPoint file unavailable",
                "Export the publication presentation before opening it.",
                parent=root,
            )
            return
        try:
            if hasattr(os, "startfile"):
                os.startfile(str(presentation_path))
            else:
                webbrowser.open(Path(presentation_path).resolve().as_uri())
        except (OSError, ValueError) as error:
            messagebox.showerror(
                "Could not open PowerPoint file", str(error), parent=root
            )

    def enable_result_actions():
        results_button.configure(state="normal", command=show_results)
        results_button.grid()
        publication_button.configure(
            state="normal", command=export_for_publication
        )
        publication_button.grid()
        presentation_path = latest_run.get("presentation_path")
        if presentation_path is not None and Path(presentation_path).is_file():
            open_powerpoint_button.configure(
                state="normal", command=open_powerpoint
            )
            open_powerpoint_button.grid()
        else:
            open_powerpoint_button.configure(state="disabled")
            open_powerpoint_button.grid_remove()

    def analysis_finished(run_results=None, error=None):
        run_button.configure(state="normal")
        if error is not None:
            if latest_run:
                enable_result_actions()
            status_text.set("Analysis failed. See the error message for details.")
            messagebox.showerror("Analysis failed", str(error), parent=root)
            return
        output_paths, permanent_run_directory, output_copy_directory, copy_error = (
            run_results
        )
        latest_run.update(
            output_paths=output_paths,
            permanent_directory=permanent_run_directory,
            output_directory=(
                output_copy_directory or latest_run["configured_output_directory"]
            ),
        )
        latest_run.pop("presentation_path", None)
        enable_result_actions()
        output_path, p_values_path = output_paths
        status_text.set(
            f"Permanent results saved to {permanent_run_directory}"
        )
        result_message = (
            "Analysis finished successfully.\n\n"
            f"Permanent results saved to:\n{permanent_run_directory}\n\n"
            f"Analysis workbook:\n{output_path}\n\n"
            f"P-values workbook:\n{p_values_path}"
        )
        if output_copy_directory is not None:
            result_message += (
                "\n\nAn additional copy was saved to the automatic output folder:\n"
                f"{output_copy_directory}"
            )
        if copy_error is not None:
            status_text.set(
                "Permanent results were saved, but the automatic output copy failed."
            )
            result_message += (
                "\n\nThe permanent results are available, but the automatic output "
                f"copy could not be saved:\n{copy_error}"
            )
            messagebox.showwarning(
                "Analysis complete; output copy failed",
                result_message,
                parent=root,
            )
            return
        messagebox.showinfo("Analysis complete", result_message, parent=root)

    def check_for_completion():
        try:
            output_paths, error = completed_runs.get_nowait()
        except queue.Empty:
            root.after(100, check_for_completion)
            return
        analysis_finished(run_results=output_paths, error=error)

    def choose_analysis_settings():
        try:
            targets = available_assay_targets(selected_files)
            sample_names = sample_names_in_files(
                selected_files,
                sample_group_aliases if sample_group_aliases else None,
            )
        except Exception as error:
            messagebox.showerror(
                "Could not read assay settings", str(error), parent=root
            )
            return None
        if len(targets) < 2:
            messagebox.showerror(
                "Not enough detected genes",
                "Each selected file must contain at least one reference gene "
                "and one target gene with detected Cq values below the cutoff.",
                parent=root,
            )
            return None

        target_keys = {target.casefold(): target for target in targets}
        preferred_reference = next(
            (
                target_keys[name.casefold()]
                for name in (REFERENCE_GENE, "ACTIN")
                if name.casefold() in target_keys
            ),
            targets[0],
        )
        reference_var = tk.StringVar(value=preferred_reference)
        target_vars = {
            target: tk.BooleanVar(value=target != preferred_reference)
            for target in targets
        }
        no_baseline = "None (report 2^-ΔCq only)"
        baseline_values = [no_baseline, *sample_names]
        default_baseline = next(
            (
                sample
                for sample in sample_names
                if sample.casefold() == "wt"
            ),
            no_baseline,
        )
        baseline_var = tk.StringVar(value=default_baseline)
        selection = {}

        dialog = ctk.CTkToplevel(root)
        dialog.title("Choose assay genes and normalization")
        dialog.geometry("620x700")
        dialog.minsize(540, 520)
        dialog.configure(fg_color=app_background)
        dialog.transient(root)
        dialog.grab_set()
        dialog.columnconfigure(0, weight=1)
        dialog.rowconfigure(2, weight=1)

        ctk.CTkLabel(
            dialog,
            text="Configure this analysis",
            text_color=text_color,
            font=("Segoe UI", 20, "bold"),
            anchor="w",
        ).grid(row=0, column=0, sticky="ew", padx=20, pady=(18, 4))
        ctk.CTkLabel(
            dialog,
            text=(
                "Select the reference gene and every gene of interest to analyze. "
                "When no calibrator is selected, results are reported as 2^-ΔCq."
            ),
            text_color=muted_color,
            font=("Segoe UI", 12),
            wraplength=570,
            justify="left",
            anchor="w",
        ).grid(row=1, column=0, sticky="ew", padx=20, pady=(0, 12))

        choices = ctk.CTkFrame(
            dialog,
            corner_radius=13,
            fg_color=card_background,
            border_width=1,
            border_color=border_color,
        )
        choices.grid(row=2, column=0, sticky="nsew", padx=20)
        choices.columnconfigure(0, weight=1)
        choices.rowconfigure(3, weight=1)
        ctk.CTkLabel(
            choices,
            text="Reference gene",
            text_color=text_color,
            font=("Segoe UI", 12, "bold"),
            anchor="w",
        ).grid(row=0, column=0, sticky="w", padx=14, pady=(14, 3))
        reference_menu = ctk.CTkOptionMenu(
            choices,
            variable=reference_var,
            values=targets,
            width=220,
            height=38,
            fg_color=control_background,
            button_color=accent_color,
            button_hover_color=accent_hover,
            text_color=text_color,
        )
        reference_menu.grid(row=1, column=0, sticky="w", padx=14, pady=(0, 12))
        ctk.CTkLabel(
            choices,
            text="Target genes",
            text_color=text_color,
            font=("Segoe UI", 12, "bold"),
            anchor="w",
        ).grid(row=2, column=0, sticky="w", padx=14, pady=(0, 4))
        target_list = ctk.CTkScrollableFrame(
            choices,
            height=180,
            fg_color=field_background,
            corner_radius=9,
            scrollbar_button_color=scrollbar_color,
            scrollbar_button_hover_color=scrollbar_hover,
        )
        target_list.grid(row=3, column=0, sticky="nsew", padx=12, pady=(0, 12))
        target_controls = {}
        for row_number, target in enumerate(targets):
            checkbox = ctk.CTkCheckBox(
                target_list,
                text=target,
                variable=target_vars[target],
                text_color=text_color,
                fg_color=accent_color,
                hover_color=accent_hover,
                border_color=checkbox_border_color,
                font=("Segoe UI", 12),
            )
            checkbox.grid(
                row=row_number, column=0, sticky="w", padx=8, pady=5
            )
            target_controls[target] = checkbox

        def update_reference_selection(selected_reference=None):
            selected_reference = (
                selected_reference or reference_var.get()
            ).casefold()
            for target, checkbox in target_controls.items():
                if target.casefold() == selected_reference:
                    target_vars[target].set(False)
                    checkbox.configure(state="disabled")
                else:
                    checkbox.configure(state="normal")

        reference_menu.configure(command=update_reference_selection)
        update_reference_selection()

        ctk.CTkLabel(
            choices,
            text="Optional baseline / calibrator",
            text_color=text_color,
            font=("Segoe UI", 12, "bold"),
            anchor="w",
        ).grid(row=4, column=0, sticky="w", padx=14, pady=(0, 3))
        ctk.CTkOptionMenu(
            choices,
            variable=baseline_var,
            values=baseline_values,
            width=390,
            height=38,
            fg_color=control_background,
            button_color=accent_color,
            button_hover_color=accent_hover,
            text_color=text_color,
        ).grid(row=5, column=0, sticky="w", padx=14, pady=(0, 12))

        buttons = ctk.CTkFrame(dialog, fg_color="transparent")
        buttons.grid(row=3, column=0, sticky="ew", padx=20, pady=16)

        def apply_settings():
            selected_targets = [
                target
                for target in targets
                if target_vars[target].get()
                and target.casefold() != reference_var.get().casefold()
            ]
            if not selected_targets:
                messagebox.showerror(
                    "Target gene required",
                    "Select at least one target gene other than the reference.",
                    parent=dialog,
                )
                return
            selected_baseline = baseline_var.get()
            selection.update(
                target_genes=selected_targets,
                reference_gene=reference_var.get(),
                baseline_sample=(
                    None if selected_baseline == no_baseline else selected_baseline
                ),
            )
            dialog.destroy()

        ctk.CTkButton(
            buttons,
            text="Cancel",
            command=dialog.destroy,
            height=42,
            fg_color=control_background,
            hover_color=control_hover,
            text_color=text_color,
        ).pack(side="right", padx=(8, 0))
        ctk.CTkButton(
            buttons,
            text="Use these settings",
            command=apply_settings,
            height=42,
            fg_color=accent_color,
            hover_color=accent_hover,
            text_color="#FFFFFF",
            font=("Segoe UI", 12, "bold"),
        ).pack(side="right")
        root.wait_window(dialog)
        return selection or None

    def run_analysis():
        if not selected_files:
            return
        analysis_settings = choose_analysis_settings()
        if analysis_settings is None:
            return
        if sample_group_aliases:
            try:
                current_sample_names = set(raw_sample_names_in_files(selected_files))
            except Exception as error:
                messagebox.showerror(
                    "Could not read sample names", str(error), parent=root
                )
                return
            if current_sample_names != set(sample_group_aliases):
                messagebox.showerror(
                    "Sample groups need updating",
                    "The selected files have changed since sample groups were set. "
                    "Use “Merge/rename samples” to update the assignments.",
                    parent=root,
                )
                return
        output_path_text = output_directory.get().strip()
        if not output_path_text:
            messagebox.showerror(
                "Output folder required",
                "Choose a folder for the analysis results.",
                parent=root,
            )
            return
        initial_directory = (
            Path(output_path_text).expanduser()
            if output_path_text
            else Path.home()
        )
        if not initial_directory.is_dir():
            initial_directory = Path.home()
        permanent_directory_text = filedialog.askdirectory(
            parent=root,
            title=(
                "Choose a permanent save location "
                "(a unique dated folder will be created inside)"
            ),
            initialdir=str(initial_directory),
            mustexist=True,
        )
        if not permanent_directory_text:
            status_text.set(
                "Analysis canceled. Choose a permanent save location to continue."
            )
            return
        permanent_destination = Path(permanent_directory_text).expanduser()
        try:
            destination = Path(output_path_text).expanduser()
            if not destination.is_dir():
                create_directory = messagebox.askyesno(
                    "Create output folder?",
                    f"This folder does not exist:\n{destination}\n\nCreate it?",
                    parent=root,
                )
                if not create_directory:
                    return
                destination.mkdir(parents=True, exist_ok=True)
        except (OSError, ValueError) as error:
            messagebox.showerror("Invalid output folder", str(error), parent=root)
            return

        try:
            permanent_run_directory = create_unique_analysis_directory(
                permanent_destination,
                analysis_settings["target_genes"],
            )
        except OSError as error:
            messagebox.showerror(
                "Could not create permanent save location",
                str(error),
                parent=root,
            )
            return

        files_to_analyze = list(selected_files)
        names_for_analysis = dict(sample_name_map)
        aliases_for_analysis = dict(sample_group_aliases)
        colors_for_analysis = dict(custom_graph_colors)
        theme_for_analysis = graph_theme.get()
        targets_for_analysis = analysis_settings["target_genes"]
        reference_for_analysis = analysis_settings["reference_gene"]
        baseline_for_analysis = analysis_settings["baseline_sample"]
        run_button.configure(state="disabled")
        results_button.configure(state="disabled")
        results_button.grid_remove()
        publication_button.configure(state="disabled")
        publication_button.grid_remove()
        open_powerpoint_button.configure(state="disabled")
        open_powerpoint_button.grid_remove()
        status_text.set("Analyzing files and creating both copies… Please wait.")
        latest_run["configured_output_directory"] = destination

        def worker():
            try:
                result_paths = analyze_files(
                    files_to_analyze,
                    permanent_run_directory,
                    names_for_analysis,
                    theme_for_analysis,
                    colors_for_analysis,
                    sample_aliases=aliases_for_analysis or None,
                    target_genes=targets_for_analysis,
                    reference_gene=reference_for_analysis,
                    baseline_sample=baseline_for_analysis,
                )
            except Exception as error:
                completed_runs.put((None, error))
            else:
                output_copy_directory = None
                copy_error = None
                try:
                    output_copy_directory = copy_analysis_outputs(
                        result_paths[0],
                        result_paths[1],
                        destination,
                        dated_subfolder=False,
                    )
                except Exception as error:
                    copy_error = error
                completed_runs.put(
                    (
                        (
                            result_paths,
                            permanent_run_directory,
                            output_copy_directory,
                            copy_error,
                        ),
                        None,
                    )
                )

        root.after(100, check_for_completion)
        threading.Thread(target=worker, daemon=True).start()

    run_button.configure(command=run_analysis)
    existing_output_paths = existing_analysis_outputs(DEFAULT_OUTPUT_DIR)
    if existing_output_paths is not None:
        latest_run.update(
            output_paths=existing_output_paths,
            permanent_directory=DEFAULT_OUTPUT_DIR,
            output_directory=DEFAULT_OUTPUT_DIR,
        )
        enable_result_actions()
        status_text.set(f"Previous results are available in {DEFAULT_OUTPUT_DIR}")
    update_file_list()
    if not tutorial_has_been_seen():
        root.after(250, show_getting_started)
    root.mainloop()


def filename_component(value):
    component = re.sub(r"[^A-Za-z0-9._-]+", "_", str(value)).strip("._")
    return component or "analysis"


def analysis_file_prefix(target_genes):
    return "_".join(filename_component(target) for target in target_genes)


def analysis_figure_stems(target_gene, baseline_sample):
    safe_target = filename_component(target_gene)
    if target_gene == TARGET_GENE and baseline_sample == "WT":
        return f"{safe_target}_abundance_vs_WT", f"{safe_target}_paired_comparisons"
    if baseline_sample is None:
        return f"{safe_target}_abundance", ""
    safe_baseline = filename_component(baseline_sample)
    return (
        f"{safe_target}_abundance_vs_{safe_baseline}",
        f"{safe_target}_paired_comparisons_vs_{safe_baseline}",
    )


def analyze_files(
    input_files,
    output_dir,
    sample_name_map=None,
    graph_theme=DEFAULT_GRAPH_THEME,
    custom_graph_colors=None,
    sample_aliases=None,
    target_genes=None,
    reference_gene=REFERENCE_GENE,
    baseline_sample=_AUTO_BASELINE,
) -> tuple[Path, Path]:
    output_dir = Path(output_dir).expanduser()
    output_dir.mkdir(parents=True, exist_ok=True)
    if graph_theme not in GRAPH_THEMES:
        raise ValueError(
            f"Unknown graph theme {graph_theme!r}. Choose from: "
            + ", ".join(GRAPH_THEMES)
        )
    custom_graph_colors = custom_graph_colors or {}
    invalid_colors = [
        f"{sample}: {color}"
        for sample, color in custom_graph_colors.items()
        if not matplotlib.colors.is_color_like(color)
    ]
    if invalid_colors:
        raise ValueError("Invalid graph color(s): " + ", ".join(invalid_colors))
    input_files = [Path(path) for path in input_files]
    if not input_files:
        raise ValueError("Select at least one QuantStudio result file.")
    unsupported = [
        path.name
        for path in input_files
        if path.suffix.casefold() not in SUPPORTED_EXTENSIONS
    ]
    if unsupported:
        raise ValueError(
            "Unsupported file type(s): "
            + ", ".join(unsupported)
            + ". Select CSV, XLSX, or XLSM files."
        )

    if target_genes is None:
        target_genes = [TARGET_GENE]
    target_genes = list(dict.fromkeys(target_genes))
    if not target_genes:
        raise ValueError("Select at least one target gene to analyze.")
    if reference_gene.casefold() in {target.casefold() for target in target_genes}:
        raise ValueError("The reference gene cannot also be a target gene.")
    shared_targets = {target.casefold() for target in available_assay_targets(input_files)}
    missing_genes = [
        gene
        for gene in [*target_genes, reference_gene]
        if gene.casefold() not in shared_targets
    ]
    if missing_genes:
        raise ValueError(
            "The selected file(s) do not have detected results for every "
            "selected target and the reference gene: "
            + ", ".join(missing_genes)
            + "."
        )

    if sample_aliases is None:
        sample_aliases = sample_aliases_in_files(input_files)
    observed_samples = sample_names_in_files(input_files, sample_aliases)
    if baseline_sample is _AUTO_BASELINE:
        baseline_sample = next(
            (sample for sample in observed_samples if sample.casefold() == "wt"),
            None,
        )
    elif baseline_sample is not None and sample_aliases:
        baseline_sample = sample_aliases.get(baseline_sample, baseline_sample)

    if baseline_sample is None:
        comparison_pairs = {}
    elif baseline_sample.casefold() == "wt":
        comparison_pairs = COMPARISON_PAIRS
    else:
        comparison_pairs = {
            baseline_sample: sample
            for sample in observed_samples
            if sample.casefold() != baseline_sample.casefold()
        }

    output_prefix = analysis_file_prefix(target_genes)
    output_workbook = output_dir / f"{output_prefix}_qPCR_analysis.xlsx"
    p_values_workbook = output_dir / f"{output_prefix}_qPCR_p_values.xlsx"

    technical_tables = []
    replicate_tables = []
    pair_rows = []
    qc_rows = []
    for replicate_number, path in enumerate(input_files, start=1):
        technical, replicate, pairs, qc = analyze_file(
            path,
            replicate_number,
            sample_aliases,
            target_genes,
            reference_gene,
            baseline_sample,
            comparison_pairs,
        )
        technical_tables.append(technical)
        replicate_tables.append(replicate)
        pair_rows.extend(pairs)
        qc_rows.append(qc)

    technical_results = pd.concat(technical_tables, ignore_index=True)
    replicates = pd.concat(replicate_tables, ignore_index=True)
    pair_results = pd.DataFrame(
        pair_rows,
        columns=[
            "Target",
            "Comparison",
            "Baseline",
            "Condition",
            "Biological Replicate",
            "File",
            "Baseline dCT",
            "Condition dCT",
            "ddCT",
            "Fold Change",
        ],
    )
    qc_results = pd.DataFrame(qc_rows)
    sample_name_map = sample_name_map or {}
    observed_samples = list(dict.fromkeys(replicates["Sample"].astype(str)))
    sample_order = [sample for sample in SAMPLE_ORDER if sample in observed_samples]
    sample_order.extend(
        sample for sample in observed_samples if sample not in SAMPLE_ORDER
    )
    display_names = [sample_name_map.get(sample, sample) for sample in sample_order]
    if len({name.casefold() for name in display_names}) != len(display_names):
        raise ValueError(
            "Sample result names must be unique. Check the custom sample names."
        )
    display_custom_colors = {
        sample_name_map.get(sample, sample): color
        for sample, color in custom_graph_colors.items()
    }
    group_colors = graph_colors_for_groups(
        display_names, graph_theme, display_custom_colors
    )

    metric = (
        "Fold Change (vs baseline)"
        if baseline_sample is not None
        else "2^-dCT"
    )
    metric_label = (
        f"Fold change relative to "
        f"{sample_name_map.get(baseline_sample, baseline_sample)}"
        if baseline_sample is not None
        else f"2^-ΔCq (normalized to {reference_gene})"
    )
    paired_tables = []
    anova_tables = []
    tukey_tables = []
    summary_tables = []
    settings_rows = []
    for target_gene in target_genes:
        target_replicates = replicates.loc[
            replicates["Target"] == target_gene
        ].copy()
        target_pairs = pair_results.loc[
            pair_results["Target"] == target_gene
        ].copy()

        if baseline_sample is None:
            target_paired_results = pd.DataFrame(
                [
                    {
                        "Comparison": "No baseline selected",
                        "Biological replicate pairs": 0,
                        "Mean ddCT": np.nan,
                        "t": np.nan,
                        "p": np.nan,
                        "Significance": "n/a",
                        "Status": "Skipped: no calibrator selected",
                    }
                ]
            )
        else:
            target_paired_results = paired_tests(target_pairs, comparison_pairs)
        target_paired_results.insert(0, "Target", target_gene)
        paired_tables.append(target_paired_results)

        target_anova, target_tukey = overall_statistics(
            target_replicates, sample_order, metric
        )
        target_anova.insert(0, "Target", target_gene)
        target_tukey.insert(0, "Target", target_gene)
        anova_tables.append(target_anova)
        tukey_tables.append(target_tukey)

        target_summary = summary_table(target_replicates, sample_order, metric)
        target_summary.insert(0, "Target", target_gene)
        summary_tables.append(target_summary)

        abundance_stem, paired_stem = analysis_figure_stems(
            target_gene, baseline_sample
        )
        paired_comparison_p_values = paired_annotations_for_pairs(
            target_paired_results, comparison_pairs, sample_name_map
        )
        target_sample_data = target_replicates[
            ["Sample", "Biological Replicate", "File", metric]
        ].rename(columns={"Sample": "Group"})
        target_sample_data["Group"] = target_sample_data["Group"].map(
            lambda sample: sample_name_map.get(sample, sample)
        )
        plot_groups(
            target_sample_data,
            display_names,
            metric,
            metric_label,
            output_dir / abundance_stem,
            group_colors=group_colors,
            comparison_p_values=paired_comparison_p_values,
        )

        has_pair_figure = bool(baseline_sample and not target_pairs.empty)
        if has_pair_figure:
            pair_plot_data = target_pairs[
                ["Condition", "Biological Replicate", "File", "Fold Change"]
            ].rename(columns={"Condition": "Group"})
            pair_plot_data["Group"] = pair_plot_data["Group"].map(
                lambda sample: sample_name_map.get(sample, sample)
            )
            condition_order = [
                sample_name_map.get(condition, condition)
                for condition in comparison_pairs.values()
            ]
            condition_p_values = {
                sample_name_map.get(condition, condition): row.p
                for row in target_paired_results.itertuples(index=False)
                for baseline, condition in comparison_pairs.items()
                if row.Comparison == f"{baseline} vs {condition}"
            }
            plot_groups(
                pair_plot_data,
                condition_order,
                "Fold Change",
                f"{target_gene} fold change relative to matched baseline",
                output_dir / paired_stem,
                reference_line=1,
                group_colors=group_colors,
                group_p_values=condition_p_values,
                annotation_text="Paired t-tests vs selected baseline",
            )
        else:
            paired_stem = ""

        settings_rows.append(
            {
                "Target gene": target_gene,
                "Reference gene": reference_gene,
                "Baseline sample": baseline_sample or "",
                "Expression metric": metric,
                "Abundance figure": abundance_stem,
                "Paired figure": paired_stem,
            }
        )

    paired_results = pd.concat(paired_tables, ignore_index=True)
    anova_results = pd.concat(anova_tables, ignore_index=True)
    tukey_results = pd.concat(tukey_tables, ignore_index=True)
    summary = pd.concat(summary_tables, ignore_index=True)

    for table, columns in (
        (technical_results, ("Sample",)),
        (replicates, ("Sample",)),
        (pair_results, ("Baseline", "Condition")),
        (summary, ("Sample",)),
        (tukey_results, ("group1", "group2")),
    ):
        for column in columns:
            if column in table:
                table[column] = table[column].replace(sample_name_map)

    comparison_name_map = {
        f"{baseline} vs {condition}": (
            f"{sample_name_map.get(baseline, baseline)} vs "
            f"{sample_name_map.get(condition, condition)}"
        )
        for baseline, condition in comparison_pairs.items()
    }
    for table in (pair_results, paired_results):
        if "Comparison" in table:
            table["Comparison"] = table["Comparison"].map(
                lambda comparison: comparison_name_map.get(comparison, comparison)
            )
    missing_pair_name_map = {
        f"{baseline} / {condition}": (
            f"{sample_name_map.get(baseline, baseline)} / "
            f"{sample_name_map.get(condition, condition)}"
        )
        for baseline, condition in comparison_pairs.items()
    }
    qc_results["Missing comparison pairs"] = qc_results[
        "Missing comparison pairs"
    ].map(
        lambda missing: "; ".join(
            missing_pair_name_map.get(pair, pair)
            for pair in missing.split("; ")
            if pair
        )
    )

    legacy_wt_sheets = baseline_sample == "WT"
    summary_sheet = "Summary vs WT" if legacy_wt_sheets else "Summary"
    anova_sheet = "ANOVA vs WT" if legacy_wt_sheets else "ANOVA"
    tukey_sheet = "Tukey HSD vs WT" if legacy_wt_sheets else "Tukey HSD"
    sheets = {
        "Analysis settings": pd.DataFrame(settings_rows),
        "Technical replicates": technical_results,
        "Biological replicates": replicates,
        "Pairwise comparisons": pair_results,
        "Paired t-tests": paired_results,
        summary_sheet: summary,
        anova_sheet: anova_results,
        tukey_sheet: tukey_results,
        "QC": qc_results,
    }
    output_workbook = save_analysis_workbook(output_workbook, sheets)
    p_values_workbook = save_analysis_workbook(
        p_values_workbook,
        {
            "Paired t-tests": paired_results,
            "One-way ANOVA": anova_results,
            "Tukey HSD": tukey_results,
        },
    )

    for row in paired_results.itertuples(index=False):
        if row.Status != "OK":
            print(f"{row.Target} / {row.Comparison}: {row.Status}")
    for row in anova_results.itertuples(index=False):
        if row.Status != "OK":
            print(f"{row.Target} / overall ANOVA: {row.Status}")
    print(f"Analyzed {len(input_files)} biological replicate file(s).")
    print(f"Saved results to {output_workbook}")
    print(f"Saved p-values to {p_values_workbook}")
    print(f"Saved figures to {output_dir}")
    return output_workbook, p_values_workbook


def create_unique_analysis_directory(destination, target_genes=None):
    destination = Path(destination).expanduser()
    destination.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    target_prefix = analysis_file_prefix(target_genes or [TARGET_GENE])
    folder_name = f"{target_prefix}_qPCR_analysis_{timestamp}"
    suffix = 1
    while True:
        run_name = (
            folder_name if suffix == 1 else f"{folder_name}_{suffix}"
        )
        run_directory = destination / run_name
        try:
            run_directory.mkdir()
        except FileExistsError:
            suffix += 1
        else:
            return run_directory


def analysis_output_files(output_workbook, p_values_workbook):
    output_workbook = Path(output_workbook)
    p_values_workbook = Path(p_values_workbook)
    try:
        settings = pd.read_excel(output_workbook, sheet_name="Analysis settings")
    except ValueError:
        comparisons = pd.read_excel(
            output_workbook, sheet_name="Pairwise comparisons"
        )
        graph_stems = [f"{TARGET_GENE}_abundance_vs_WT"]
        if not comparisons.empty:
            graph_stems.append(f"{TARGET_GENE}_paired_comparisons")
    else:
        graph_stems = []
        for _, row in settings.iterrows():
            abundance_figure = row["Abundance figure"]
            paired_figure = row["Paired figure"]
            if pd.notna(abundance_figure) and abundance_figure:
                graph_stems.append(abundance_figure)
            if pd.notna(paired_figure) and paired_figure:
                graph_stems.append(paired_figure)

    return [
        output_workbook,
        p_values_workbook,
        *(
            output_workbook.parent / f"{stem}.{extension}"
            for stem in graph_stems
            for extension in ("png", "pdf")
        ),
    ]


def existing_analysis_outputs(output_directory):
    output_directory = Path(output_directory).expanduser()
    analysis_workbooks = sorted(
        output_directory.glob("*_qPCR_analysis.xlsx"),
        key=lambda path: path.stat().st_mtime,
        reverse=True,
    )
    for workbook in analysis_workbooks:
        p_values_workbook = workbook.with_name(
            workbook.name.replace("_qPCR_analysis.xlsx", "_qPCR_p_values.xlsx")
        )
        if p_values_workbook.is_file():
            return workbook, p_values_workbook
    return None


def export_publication_presentation(
    output_workbook, p_values_workbook, presentation_path
):
    output_files = [
        path
        for path in analysis_output_files(output_workbook, p_values_workbook)
        if path.suffix.casefold() == ".png"
    ]
    if not output_files:
        raise FileNotFoundError("No analysis PNG figures are available to export.")
    missing_files = [path for path in output_files if not path.is_file()]
    if missing_files:
        raise FileNotFoundError(
            "Could not export the presentation; missing figure(s): "
            + ", ".join(str(path) for path in missing_files)
        )

    try:
        settings = pd.read_excel(
            output_workbook, sheet_name="Analysis settings"
        )
    except ValueError:
        settings = pd.DataFrame(
            [
                {
                    "Target gene": TARGET_GENE,
                    "Reference gene": REFERENCE_GENE,
                    "Baseline sample": "WT",
                    "Abundance figure": f"{TARGET_GENE}_abundance_vs_WT",
                    "Paired figure": f"{TARGET_GENE}_paired_comparisons",
                }
            ]
        )
    figure_descriptions = {}
    for _, row in settings.iterrows():
        target_gene = row["Target gene"]
        reference_gene = row["Reference gene"]
        baseline_sample = row["Baseline sample"]
        if pd.isna(baseline_sample):
            baseline_sample = ""
        if target_gene == TARGET_GENE and baseline_sample == "WT":
            abundance_title = f"{target_gene} mRNA abundance relative to WT"
            abundance_description = (
                "Relative abundance was calculated as 2^-ΔΔCq using WT as the "
                "reference. Bars show mean ± SD; points represent individual "
                "biological-replicate files. Significance annotations, when "
                "present, are from paired t-tests on ΔCq values."
            )
        elif baseline_sample:
            abundance_title = (
                f"{target_gene} mRNA abundance relative to {baseline_sample}"
            )
            abundance_description = (
                f"Relative abundance was calculated as 2^-ΔΔCq using "
                f"{baseline_sample} as the calibrator and {reference_gene} "
                "for normalization. Bars show mean ± SD; points represent "
                "individual biological-replicate files. Significance "
                "annotations, when present, are from paired t-tests on ΔCq."
            )
        else:
            abundance_title = (
                f"{target_gene} relative expression normalized to {reference_gene}"
            )
            abundance_description = (
                f"Expression is shown as 2^-ΔCq normalized to {reference_gene}; "
                "no sample calibrator was selected. Bars show mean ± SD; "
                "points represent individual biological-replicate files."
            )
        figure_descriptions[row["Abundance figure"]] = (
            abundance_title,
            abundance_description,
        )
        paired_figure = row["Paired figure"]
        if isinstance(paired_figure, str) and paired_figure:
            if target_gene == TARGET_GENE and baseline_sample == "WT":
                figure_descriptions[paired_figure] = (
                    f"{target_gene} fold change relative to matched baseline",
                    (
                        "Fold change is shown for each deletion condition relative "
                        "to its matched baseline within each biological-replicate "
                        "file. Bars show mean ± SD; points represent individual "
                        "biological-replicate files. Significance annotations, "
                        "when present, are from paired t-tests on ΔCq values."
                    ),
                )
            else:
                figure_descriptions[paired_figure] = (
                    f"{target_gene} fold change relative to {baseline_sample}",
                    (
                        f"Fold change was calculated relative to {baseline_sample} "
                        f"within each biological-replicate file, using {reference_gene} "
                        "for normalization. Bars show mean ± SD; points represent "
                        "individual biological-replicate files."
                    ),
                )

    presentation = Presentation()
    presentation.slide_width = Inches(13.333)
    presentation.slide_height = Inches(7.5)
    target_names = ", ".join(settings["Target gene"].astype(str))
    presentation.core_properties.title = f"{target_names} qPCR publication figures"
    presentation.core_properties.subject = (
        "Publication figures generated by QuantStudio qPCR Analysis"
    )
    max_image_width = Inches(11.8)
    max_image_height = Inches(4.75)

    for figure_number, figure_path in enumerate(output_files, start=1):
        try:
            figure_title, figure_description = figure_descriptions[figure_path.stem]
        except KeyError as error:
            raise ValueError(
                f"No publication title and description are defined for "
                f"{figure_path.name}."
            ) from error

        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = RGBColor(255, 255, 255)

        title_box = slide.shapes.add_textbox(
            Inches(0.65), Inches(0.35), Inches(12.0), Inches(0.7)
        )
        title_paragraph = title_box.text_frame.paragraphs[0]
        title_paragraph.alignment = PP_ALIGN.LEFT
        title_run = title_paragraph.add_run()
        title_run.text = f"Figure {figure_number}. {figure_title}"
        title_run.font.name = "Arial"
        title_run.font.size = Pt(25)
        title_run.font.bold = True
        title_run.font.color.rgb = RGBColor(40, 29, 52)

        picture = slide.shapes.add_picture(str(figure_path), 0, 0)
        scale = min(
            max_image_width / picture.width,
            max_image_height / picture.height,
        )
        picture.width = int(picture.width * scale)
        picture.height = int(picture.height * scale)
        picture.left = int((presentation.slide_width - picture.width) / 2)
        picture.top = Inches(1.25) + int((max_image_height - picture.height) / 2)

        caption_box = slide.shapes.add_textbox(
            Inches(0.65), Inches(6.15), Inches(12.0), Inches(0.9)
        )
        caption_box.text_frame.word_wrap = True
        caption_paragraph = caption_box.text_frame.paragraphs[0]
        caption_paragraph.alignment = PP_ALIGN.LEFT
        caption_run = caption_paragraph.add_run()
        caption_run.text = figure_description
        caption_run.font.name = "Arial"
        caption_run.font.size = Pt(13)
        caption_run.font.color.rgb = RGBColor(72, 64, 78)

    presentation.save(presentation_path)
    return Path(presentation_path)


def copy_analysis_outputs(
    output_workbook,
    p_values_workbook,
    destination,
    *,
    dated_subfolder=True,
):
    output_workbook = Path(output_workbook)
    p_values_workbook = Path(p_values_workbook)
    destination = Path(destination).expanduser()
    output_files = analysis_output_files(output_workbook, p_values_workbook)
    missing_files = [path for path in output_files if not path.is_file()]
    if missing_files:
        raise FileNotFoundError(
            "Could not create an additional copy; missing analysis output(s): "
            + ", ".join(str(path) for path in missing_files)
        )

    if dated_subfolder:
        copy_directory = create_unique_analysis_directory(destination)
    else:
        destination.mkdir(parents=True, exist_ok=True)
        copy_directory = destination
    for output_file in output_files:
        target_file = copy_directory / output_file.name
        if target_file.resolve() == output_file.resolve():
            continue
        try:
            shutil.copy2(output_file, target_file)
        except PermissionError:
            if dated_subfolder or target_file.suffix.casefold() != ".xlsx":
                raise
            suffix = 1
            while True:
                alternate_file = target_file.with_name(
                    f"{target_file.stem}_{suffix}{target_file.suffix}"
                )
                if not alternate_file.exists():
                    break
                suffix += 1
            shutil.copy2(output_file, alternate_file)
    return copy_directory


def save_analysis_workbook(output_workbook, sheets):
    def write_workbook(path):
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            for name, table in sheets.items():
                table.to_excel(writer, sheet_name=name, index=False)
                worksheet = writer.sheets[name]
                for cells in worksheet.columns:
                    width = max(
                        (len(str(cell.value)) if cell.value is not None else 0)
                        for cell in cells
                    )
                    worksheet.column_dimensions[
                        cells[0].column_letter
                    ].width = min(width + 2, 48)
                for header in worksheet[1]:
                    if header.value in {"p", "p-adj"}:
                        for row in worksheet.iter_rows(
                            min_row=2,
                            min_col=header.column,
                            max_col=header.column,
                        ):
                            row[0].number_format = "0.0000E+00"

    try:
        write_workbook(output_workbook)
    except PermissionError:
        suffix = 1
        while True:
            alternate_path = output_workbook.with_name(
                f"{output_workbook.stem}_{suffix}{output_workbook.suffix}"
            )
            if not alternate_path.exists():
                break
            suffix += 1
        write_workbook(alternate_path)
        return alternate_path
    return output_workbook


if __name__ == "__main__":
    main()

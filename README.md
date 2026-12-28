# QuantStudio qPCR analysis

Quantitative PCR (qPCR) estimates how much of a chosen gene is in a sample. In
RT-qPCR, the lab first converts RNA into DNA so it can be measured. The
instrument reports a Cq value: roughly, a lower Cq means the gene was detected
sooner and generally indicates more starting DNA. In RT-qPCR, this can mean
there was more RNA in the original sample, since the RNA was converted to DNA
before measurement.

**Why analyze the results?** Raw Cq values alone can be misleading because
samples may start with different amounts of RNA or DNA. The program
averages repeated wells, then compares the target gene with a reference gene
measured in the same sample. This reference is often a housekeeping gene: a
gene expected to stay active at a similar level across the samples. It acts as
an internal yardstick, helping account for differences in starting RNA or how
much DNA was made from it. A housekeeping gene is not automatically stable in
every experiment, so researchers should choose one known to be suitable for
their samples and conditions.

**How the calculation works:** The program compares the target gene's Cq with
the reference gene's Cq; their difference is the normalized result (ΔCq). With
no calibrator, it reports expression relative to the reference gene (2^-ΔCq).
To calculate fold change, choose a separate calibrator sample, such as a
control: the program compares each sample's normalized result with that
sample's, then converts that comparison to fold change (2^-ΔΔCq). The
housekeeping gene is the within-sample yardstick; the calibrator is the
between-sample comparison point. A fold change of 1 means about the same as
the calibrator, 2 means about twice as much, and 0.5 means about half as much.
These are relative comparisons, not absolute gene-copy counts. The program
reads sample, gene, and Cq measurements from QuantStudio Design & Analysis
WellResult files; it ignores undetermined values and values at or above the Cq
cutoff (30 by default).

## Getting started

The program turns exported qPCR results into analysis spreadsheets and graphs;
it does not collect data from the PCR instrument itself. First run your
experiment and export the results from Thermo Fisher's QuantStudio
**Design & Analysis** software.

### Sample data (testing only)

The files in [`input/sample_data`](input/sample_data) are real experimental
data provided by the project owner. They are included only for testing the
application and must not be used for research, scientific analysis or
conclusions, publication, or any other purpose.

- [qpcr hsp150 delpub1 22.11.26 (2).csv](<input/sample_data/qpcr hsp150 delpub1 22.11.26 (2).csv>)
- [qpcr hsp150 delpub1 7.12.26 (1).csv](<input/sample_data/qpcr hsp150 delpub1 7.12.26 (1).csv>)
- [qpcr hsp150 delpub1 1.12.26 (1).csv](<input/sample_data/qpcr hsp150 delpub1 1.12.26 (1).csv>)

If you do not have that software, visit the [official Thermo Fisher QuantStudio
software downloads page](https://www.thermofisher.com/us/en/home/technical-resources/software-downloads.html)
and choose the software for your QuantStudio instrument. In Design & Analysis,
export each biological replicate as a **WellResult** CSV or Excel file
(`.csv`, `.xlsx`, or `.xlsm`). The export must include the `Sample`, `Target`,
and `Cq` columns.

### Use the program

1. Install **64-bit Python 3.12** if it is not already installed. Use Python
   3.12 for this project; do not create the environment with Python 3.15.
2. Open PowerShell in this project folder and install the program's required
   packages once. If `.venv` already exists and was created with another Python
   version, remove it first:

```powershell
Remove-Item -Recurse -Force .venv
```

Then create the environment and install its packages:

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe --version
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\python.exe -m pip install -r .\requirements.txt
```

The version command should report Python 3.12.x. `requirements.txt` lists the
packages used by the program; install them into this virtual environment as
shown above so pip selects components compatible with its Python version.

3. Start the program:

```powershell
.\.venv\Scripts\python.exe .\qpcr_analysis.py
```

After setup, you can also double-click **Run qPCR Analysis.bat** in File
Explorer to open it. The first time you open the app, a short getting-started
tutorial appears. You can reopen it any time with the **Getting started**
button in the main window. **Don't show again** is checked by default; uncheck
it if you want the tutorial to appear on the next launch.

In the window:

1. Add one or more WellResult files. Use one file per biological replicate;
   the program averages technical wells within each file.
2. If the same sample has slightly different names in Excel (for example
   `wt` and `WT`), use **Merge/rename samples** to combine them and choose the
   label to show in the results.
3. Choose graph colors if you want to, then click **Run analysis**. Select the
   reference gene, one or more target genes, and an optional calibrator sample.
4. Choose a folder for a permanent copy. The program creates a new dated
   subfolder there for this run and also saves a copy to the configured
   `output` folder. Canceling the folder picker cancels the run.
5. After the calculation finishes, click **View results** to select a result
   file to open, preview a graph in the app, or open either results folder.
   Use **Export for publication** to create a PowerPoint with a titled slide
   and explanatory caption for each PNG figure; **Open PowerPoint** opens the
   exported presentation in your default PowerPoint application.
   When you reopen the program, **View results** is also available if the
   default `output` folder contains a previous completed result set.

The results include Excel workbooks with analysis and p-values, plus graphs in
PNG and PDF formats. The example WellResult file in `input` can be used to try
the program. After a successful calculation, **View results** lists that run's
files from its permanent folder and provides shortcuts to the configured
output folder and the permanent run folder.

If `py -3.12` is not available, install Python 3.12 and use its full
executable path in place of `py -3.12` when creating the virtual environment.
Use the `.venv\Scripts\python.exe` commands above to install packages and
launch the program.

## More about the program

The program accepts CSV and Excel (`.xlsx` or `.xlsm`) WellResult exports.
Column capitalization is ignored. QuantStudio CSV metadata lines are skipped
automatically. Files must contain detected results below the Cq cutoff in
included samples for the selected reference gene and target genes.

After selecting files, the analysis settings dialog lists genes detected in all
selected files. Choose one reference gene and one or more target genes. The
program analyzes every selected target in the same run and records the target
gene on each workbook row.

When a `WT` sample is present, it is selected as the default calibrator. Without
a calibrator, results are reported as `2^-ΔCq` normalized to the chosen
reference gene; the program does not invent a WT or another control. You can
instead select any sample group as a calibrator to calculate `2^-ΔΔCq` fold
changes and paired comparisons against it.

For example, a plate with `CHD2`, `CHASERR`, and `ACTIN` can be analyzed in one
run by choosing `ACTIN` as the reference and selecting both `CHD2` and
`CHASERR` as target genes. Confirm that the selected reference gene is
appropriate for your experiment. If the plate has no WT or other calibrator,
choose the no-baseline option; the results are reference-normalized expression,
not fold changes versus WT.

Use **Merge/rename samples** to optionally combine sample labels. By default,
the labels from Excel are used. Custom labels affect presentation only; the
original sample identities continue to determine normalization and comparisons.

Choose a **Graph color theme** in the window to use the Soft, Vibrant,
Colorblind-safe, Earth tones, or Grayscale palette. Use **Customize graph
colors** to pick colors for individual samples; **Use theme colors** clears
those overrides and restores the selected palette.

## Analysis settings

The analysis settings dialog lets you select genes and an optional baseline
without editing the code. The Cq cutoff, default sample ordering, legacy
comparison pairs, and excluded control sample labels can still be configured
near the top of `qpcr_analysis.py`. `Undetermined` values are treated as
non-detections, and Cq values at or above the configured cutoff are excluded.
Samples whose names contain `no rt` or begin with `del` are excluded from the
abundance analysis.

Statistical tests use biological replicate files, never individual technical
wells. When a calibrator is selected, paired comparisons use paired t-tests on
ΔCq values. One-way ANOVA and Tukey HSD run only when every included sample has
at least two biological replicate files. With only one biological replicate,
the workbook and figures are still created, but inferential tests are marked
as skipped. Use a separate result file for each biological replicate; technical
wells in one file are averaged and do not count as separate replicates.

## Output

Every run is saved in two places: a unique dated folder inside the permanent
location you choose when you click **Run analysis**, and the configured output
folder (by default, `output` inside this project). The permanent folder keeps
separate results for each run; the output folder contains the latest standard
copy.

- `<targets>_qPCR_analysis.xlsx` contains technical-well summaries, per-file
  biological-replicate values, normalized expression, optional baseline-relative
  fold changes, statistics, and QC for all selected targets.
- `<targets>_qPCR_p_values.xlsx` contains the analysis p-values.
- Each selected target has its own PNG and PDF expression figure; calibrator
  runs also include paired-comparison figures.
- **Export for publication** optionally creates a PowerPoint presentation with
  one titled, captioned slide per available PNG figure.

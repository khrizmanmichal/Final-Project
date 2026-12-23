# QuantStudio qPCR analysis

## Getting started

This program turns QuantStudio qPCR result files into analysis spreadsheets
and graphs. It does not collect data from the PCR instrument itself: first run
your experiment and export the results from Thermo Fisher's QuantStudio
**Design & Analysis** software.

If you do not have that software, visit the [official Thermo Fisher QuantStudio
software downloads page](https://www.thermofisher.com/us/en/home/technical-resources/software-downloads.html)
and choose the software for your QuantStudio instrument. In Design & Analysis,
export each biological replicate as a **WellResult** CSV or Excel file
(`.csv`, `.xlsx`, or `.xlsm`). The export must include the `Sample`, `Target`,
and `Cq` columns.

### Use the program

1. Install Python 3 if it is not already installed.
2. Open PowerShell in this project folder and install the program's required
   packages once:

```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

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
3. Choose graph colors if you want to, then click **Run analysis**.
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

If `py` is not available, install Python 3 and use its full executable path
for the setup and launch commands.

## More about the program

The program accepts CSV and Excel (`.xlsx` or `.xlsm`) WellResult exports.
Column capitalization is ignored. Files must contain detected results for
the configured target and reference genes below the Cq cutoff in included
samples.

After selecting files, use **Customize sample names** to optionally change the
labels shown in the workbook and figures. By default, the labels from Excel are
used. Custom labels affect presentation only; the original sample identities
continue to determine the WT reference and configured comparisons.

Choose a **Graph color theme** in the window to use the Soft, Vibrant,
Colorblind-safe, Earth tones, or Grayscale palette. Use **Customize graph
colors** to pick colors for individual samples; **Use theme colors** clears
those overrides and restores the selected palette.

## Analysis settings

Edit the settings at the top of `qpcr_analysis.py` to change the target and
reference genes, Cq cutoff, sample order, comparison pairs, or excluded control
sample labels. `Undetermined` values are treated as non-detections, and Cq
values at or above the configured cutoff are excluded. Samples whose names
contain `no rt` or `delhsp` are excluded from the abundance analysis.

Statistical tests use biological replicate files, never individual technical
wells. Paired comparisons use a paired t-test on ΔCT values. The one-way ANOVA
and Tukey HSD for WT-relative abundance run only when every configured sample
has at least two biological replicate files. With the single example file,
the workbook and figures are still created, but inferential tests are marked
as skipped because there is only one biological replicate.

## Output

Every run is saved in two places: a unique dated folder inside the permanent
location you choose when you click **Run analysis**, and the configured output
folder (by default, `output` inside this project). The permanent folder keeps
separate results for each run; the output folder contains the latest standard
copy.

- `HSP150_qPCR_analysis.xlsx` contains technical-well summaries, per-file
  biological-replicate values, pairwise ΔΔCT/fold changes, statistics, and QC.
- `HSP150_qPCR_p_values.xlsx` contains the analysis p-values.
- PNG and PDF figures show abundance relative to WT and the paired deletion
  comparisons.
- **Export for publication** optionally creates a PowerPoint presentation with
  one titled, captioned slide per available PNG figure.

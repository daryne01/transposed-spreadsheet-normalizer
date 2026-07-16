# transposed-spreadsheet-normalizer

A Python ETL pipeline that turns messy, transposed Excel workbooks into clean,
tidy time-series data — built to survive real-world spreadsheet chaos: shifting
row positions, inconsistent labels, multiple tables hiding on one sheet, and
formula-filled "future" cells that look like real data but aren't.

## The problem

Source data lived in a multi-year Excel workbook where each month was its own
sheet, laid out **transposed** — metrics ran down the rows, calendar days ran
across the columns. That layout wasn't consistent month to month: the same
metric could sit on a different row depending on the month, get relabelled
("ACS Downtime" vs "SBG Downtime"), or have an entire extra row inserted above
it in some months but not others.

Reading a spreadsheet like this by fixed cell coordinates (`row 69, column E`)
silently breaks the moment the layout shifts — no error, just wrong data
attributed to the wrong metric. That's the specific failure mode this project
is built to eliminate.

## The approach

**Everything is label-driven, nothing is position-driven.** The pipeline never
assumes a value lives at a specific row or column — it reads the text label
sitting next to each value and matches it against a controlled vocabulary
(`config/aliases.yaml`), which maps every known spelling of a metric name to
one canonical field. Wherever that label happens to be sitting that month, the
value gets found and correctly attributed.

Key design points:

- **Controlled vocabulary, not hardcoded logic** — new label variants get
  added as one line in a YAML config, not a code change.
- **Automated drift detection** — every label that doesn't match anything
  known gets logged to its own report, every run, rather than silently
  dropped or guessed at.
- **Multi-table sheet discovery** — one particularly messy sheet in the source
  data turned out to contain four separate tables stacked and side-by-side
  within what looked like a single block. The pipeline scans a sheet's full
  width and height rather than assuming the first visible table is the whole
  story — this is what surfaced a table of real figures sitting in columns
  the naive version never looked at.
- **Sanity-checking derived data, not just raw values** — the workbook's
  "current" month was pre-filled with spreadsheet formulas for every day of
  the month, including days that hadn't happened yet. Those cells looked like
  real data (no error, no blank) but were actually just the last real entry
  echoed forward. Caught by checking a cumulative counter that can only ever
  increase — if it's flat for multiple days, those days aren't real. Confirmed
  against the workbook's own last-saved timestamp, then filtered out.
- **Format matters** — output is tidy CSV/Parquet, both a long format (one row
  per date+metric, the source of truth) and a wide format (one row per date,
  one column per metric, generated from the same long table so they can never
  disagree with each other).

## Stack

Python 3.11+, pandas, openpyxl, PyYAML, pyarrow (Parquet output).

## Structure

```
config/aliases.yaml          controlled vocabulary — label → canonical name
src/label_utils.py           label normalisation, date reconstruction, alias resolution
src/loaders/                 one loader per distinct sheet type/shape
run_pipeline.py              orchestrates loading, writes outputs + reports
```

## Running it

```bash
pip install pandas openpyxl pyyaml pyarrow
python run_pipeline.py --workbook path/to/workbook.xlsx
```

Outputs land in `data/processed/`. `reports/unmapped_labels.csv` is written
every run, even when empty — an empty file is the proof the check ran and
found nothing, not just an absence of a warning.

---

*Built as part of a freelance data engineering engagement. Source data and
outputs are excluded from this repository for confidentiality — this repo
contains the pipeline code only.*

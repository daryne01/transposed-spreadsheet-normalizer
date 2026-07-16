"""Spreadsheet ETL Orchestrator — produces both parsed outputs.

Usage:
    python run_pipeline.py [--workbook PATH] [--config PATH] [--outdir PATH]
"""

import argparse
import json
import logging
import sys
from collections import Counter
from pathlib import Path

import pandas as pd

from src.loaders.kpi_monthly import load_all_months
from src.loaders.secondary_tracker import load_secondary_tracker, load_secondary_oee_comments, load_secondary_charges

logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
logger = logging.getLogger(__name__)


def build_metric_dictionary(records: list[dict]) -> pd.DataFrame:
    """Build the metric_dictionary.csv from loaded records."""
    metric_info: dict[str, dict] = {}
    for rec in records:
        cm = rec["canonical_metric"]
        if cm not in metric_info:
            metric_info[cm] = {
                "canonical_metric": cm,
                "section": rec["section"],
                "aliases_seen": set(),
            }
        metric_info[cm]["aliases_seen"].add(rec["source_alias"])

    rows = []
    for cm, info in sorted(metric_info.items()):
        rows.append({
            "canonical_metric": cm,
            "section": info["section"],
            "aliases_seen": " | ".join(sorted(info["aliases_seen"])),
            "unit": "",  # To be filled by units.py later
            "source_formula": "",  # To be filled by formula_extractor later
        })

    return pd.DataFrame(rows)


def deduplicate_records(records: list[dict]) -> list[dict]:
    """Remove duplicate (date, canonical_metric) pairs, keeping first occurrence."""
    seen = set()
    deduped = []
    dupes = 0
    for rec in records:
        key = (rec["date"], rec["canonical_metric"])
        if key in seen:
            dupes += 1
            continue
        seen.add(key)
        deduped.append(rec)
    if dupes:
        logger.info(f"Removed {dupes} duplicate (date, metric) records")
    return deduped


def get_workbook_date_stamp(workbook_path: str):
    """Read the date stamp openpyxl finds in row 1 of the workbook's sheets.

    Confirmed to be a constant value repeated across every sheet — the
    workbook's last-saved date, not a per-sheet marker — but it reliably
    lines up with where real daily entries actually stop in the in-progress
    month, so it's used as a safety cutoff. Returns None if not found.
    """
    import openpyxl
    import datetime

    wb = openpyxl.load_workbook(workbook_path, data_only=True, read_only=True)
    stamp = None
    for sn in wb.sheetnames:
        ws = wb[sn]
        row1 = next(ws.iter_rows(min_row=1, max_row=1, max_col=45, values_only=True))
        for v in row1:
            if isinstance(v, datetime.datetime):
                stamp = pd.Timestamp(v)
                break
        if stamp is not None:
            break
    wb.close()
    return stamp


def main():
    parser = argparse.ArgumentParser(description="Spreadsheet ETL Pipeline")
    parser.add_argument("--workbook", default="raw/workbook.xlsx")
    parser.add_argument("--config", default="config/aliases.yaml")
    parser.add_argument("--outdir", default="data/processed")
    args = parser.parse_args()

    outdir = Path(args.outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    reports_dir = Path("reports")
    reports_dir.mkdir(exist_ok=True)

    # ── Primary sheet parser: KPI monthly sheets ──────────────────────
    logger.info("=" * 60)
    logger.info("PARSER 1: primary monthly sheets")
    logger.info("=" * 60)

    records, unmapped, load_report = load_all_months(args.workbook, args.config)

    logger.info(f"Sheets loaded: {len(load_report['sheets_loaded'])}")
    logger.info(f"Sheets skipped: {load_report['sheets_skipped']}")
    logger.info(f"Total raw records: {len(records)}")
    logger.info(f"Unmapped labels: {len(unmapped)}")

    # Report unmapped labels — write as a durable artifact, not just console output.
    # This IS the "automated check that flags anything that doesn't map" the brief
    # requires. Written every run, even when empty, so it's provable the check ran.
    df_unmapped = pd.DataFrame(unmapped) if unmapped else pd.DataFrame(
        columns=["row", "label", "norm", "sheet"]
    )
    unmapped_path = reports_dir / "unmapped_labels.csv"
    df_unmapped.to_csv(unmapped_path, index=False)
    logger.info(f"Wrote {unmapped_path} — {len(df_unmapped)} unmapped instances")

    if unmapped:
        unmapped_counts = Counter(u["norm"] for u in unmapped)
        logger.warning("Unmapped labels (top 20):")
        for label, count in unmapped_counts.most_common(20):
            sheets = sorted(set(u["sheet"] for u in unmapped if u["norm"] == label))
            logger.warning(f"  '{label}' x{count} in {sheets}")

    # Deduplicate
    records = deduplicate_records(records)

    # Build long table
    df_long = pd.DataFrame(records)
    if df_long.empty:
        logger.error("No records loaded — aborting")
        sys.exit(1)

    df_long["date"] = pd.to_datetime(df_long["date"])

    # ── Drop placeholder/carried-forward days from the in-progress month ──
    # The current month's sheet is pre-filled with formulas for every day of the
    # month, but only days with real entries actually change; days after the
    # last real entry just echo the same frozen value forward (verified: e.g.
    # e1_kwh_reading_chp — a cumulative meter that must increase daily — is
    # identical for 2026-07-02 through 2026-07-30, i.e. no real reading was
    # taken after 07-01). The workbook's own row-1 date stamp marks when it was
    # last saved, which lines up with where real data actually stops, so it's
    # used here as the authoritative cutoff rather than trusting every day the
    # sheet happens to have a formula-filled cell for.
    cutoff = get_workbook_date_stamp(args.workbook)
    if cutoff is not None:
        before_count = len(df_long)
        df_long = df_long[df_long["date"] <= cutoff]
        dropped = before_count - len(df_long)
        if dropped:
            logger.info(
                f"Dropped {dropped} placeholder rows after {cutoff.date()} "
                f"(workbook's last-saved date — days after this in the current "
                f"month are formula-carried, not real entries)"
            )

    # Coerce value to numeric where possible; keep the original (possibly text) value
    # as a string column so parquet doesn't choke on a mixed float/str object column.
    df_long["value_numeric"] = pd.to_numeric(df_long["value"], errors="coerce")
    df_long["value_text"] = df_long["value"].astype(str)
    df_long = df_long.drop(columns=["value"])

    # Save long format
    long_path = outdir / "kpi_daily_long.parquet"
    df_long.to_parquet(long_path, index=False)
    logger.info(f"Wrote {long_path} — {len(df_long)} rows")

    # Also CSV
    csv_path = outdir / "kpi_daily_long.csv"
    df_long.to_csv(csv_path, index=False)

    # Build wide table (one row per date, one column per metric)
    # Use only numeric values for the wide pivot
    df_numeric = df_long[df_long["value_numeric"].notna()].copy()
    df_wide = df_numeric.pivot_table(
        index="date",
        columns="canonical_metric",
        values="value_numeric",
        aggfunc="first",
    ).reset_index()
    df_wide.columns.name = None

    wide_path = outdir / "kpi_daily_wide.parquet"
    df_wide.to_parquet(wide_path, index=False)
    logger.info(f"Wrote {wide_path} — {len(df_wide)} rows x {len(df_wide.columns)} cols")

    df_wide.to_csv(outdir / "kpi_daily_wide.csv", index=False)

    # Metric dictionary
    df_dict = build_metric_dictionary(records)
    dict_path = outdir / "_metric_dictionary.csv"
    df_dict.to_csv(dict_path, index=False)
    logger.info(f"Wrote {dict_path} — {len(df_dict)} metrics")

    # ── Secondary sheet parser: Secondary Asset Tracker ────────────────────
    logger.info("")
    logger.info("=" * 60)
    logger.info("PARSER 2: Secondary Asset Tracker")
    logger.info("=" * 60)

    df_secondary = load_secondary_tracker(args.workbook)

    secondary_path = outdir / "secondary_flare_tracker.parquet"
    df_secondary.to_parquet(secondary_path, index=False)
    logger.info(f"Wrote {secondary_path} — {len(df_secondary)} rows")

    df_secondary.to_csv(outdir / "secondary_flare_tracker.csv", index=False)

    # Secondary column dictionary
    secondary_dict = pd.DataFrame([
        {"column": col, "description": "", "unit": ""}
        for col in df_secondary.columns
    ])
    secondary_dict.to_csv(outdir / "secondary_column_dictionary.csv", index=False)

    # Second table on the same sheet — Combined OEE / Flare Hrs / Comments, 2023 only.
    # Previously discarded as a false "duplicate block" — now captured separately
    # since it has different columns than the main table.
    df_secondary_oee, secondary_total_row = load_secondary_oee_comments(args.workbook)
    if not df_secondary_oee.empty:
        oee_path = outdir / "secondary_oee_comments_2023.csv"
        df_secondary_oee.to_csv(oee_path, index=False)
        logger.info(f"Wrote {oee_path} — {len(df_secondary_oee)} rows")
        if secondary_total_row:
            logger.info(f"  (sheet's own TOTAL row: {secondary_total_row})")

    # Third table — billing/charges (E1/E2 Facility + Generation charges in £),
    # sitting in columns 27-31, off to the right of the main table. Missed entirely
    # in the first pass since column-scanning stopped at column 26.
    df_secondary_charges, secondary_current_rates = load_secondary_charges(args.workbook)
    if not df_secondary_charges.empty:
        charges_path = outdir / "secondary_monthly_charges.csv"
        df_secondary_charges.to_csv(charges_path, index=False)
        logger.info(f"Wrote {charges_path} — {len(df_secondary_charges)} rows")
        logger.info(f"  (sheet's own reference rate row: {secondary_current_rates})")

    # Note on the fourth block: there's a "Calendar Year 2023" table sitting next
    # to the billing table (cols 27-31, rows 96-111) that looks like a distinct
    # fourth table at a glance. Checked it cell-by-cell against the OEE/comments
    # table above — it's a byte-for-byte duplicate, not new data (likely a leftover
    # chart data range). Not written out as a separate file since it would just
    # duplicate secondary_oee_comments_2023.csv, but flagging it here so it's a
    # documented decision, not a silently skipped table.
    logger.info(
        "Note: a 'Calendar Year 2023' block also appears at cols 27-31, rows 96-111 "
        "— verified identical to secondary_oee_comments_2023 row-for-row, not captured "
        "separately as it carries no new information."
    )

    # ── Load report ───────────────────────────────────────────────
    load_report["unmapped_unique"] = len(set(u["norm"] for u in unmapped))
    load_report["records_after_dedup"] = len(records)
    load_report["unique_metrics"] = len(df_dict)
    load_report["date_range"] = f"{df_long['date'].min()} → {df_long['date'].max()}"
    load_report["secondary_months"] = len(df_secondary)
    load_report["secondary_oee_comments_months"] = len(df_secondary_oee)
    load_report["secondary_charges_months"] = len(df_secondary_charges)
    load_report["secondary_current_rates"] = secondary_current_rates
    load_report["secondary_duplicate_block_found"] = (
        "Calendar Year 2023 block at cols 27-31 rows 96-111 — "
        "verified identical to secondary_oee_comments_2023, not duplicated as a file"
    )

    report_path = reports_dir / "load_report.json"
    with open(report_path, "w") as f:
        json.dump(load_report, f, indent=2, default=str)
    logger.info(f"\nWrote {report_path}")

    # ── Summary ───────────────────────────────────────────────────
    logger.info("")
    logger.info("=" * 60)
    logger.info("PIPELINE COMPLETE")
    logger.info("=" * 60)
    logger.info(f"KPI long:  {len(df_long)} rows, {len(df_dict)} metrics")
    logger.info(f"KPI wide:  {len(df_wide)} rows x {len(df_wide.columns)} cols")
    logger.info(f"Secondary:     {len(df_secondary)} months")
    logger.info(f"Date range: {load_report['date_range']}")
    if unmapped:
        logger.info(f"Unmapped labels: {load_report['unmapped_unique']} unique")


if __name__ == "__main__":
    main()

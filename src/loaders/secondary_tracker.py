"""Loader for the Secondary Asset Tracker sheet (Secondary sheet parser).

The sheet actually contains two separate tables, stacked vertically:
- Rows 1-79ish: the main table — monthly E1/E2 hours, downtime, flare stats, 2020-2026
- Rows 95-108: a second, smaller table — monthly Combined OEE, Flare Hours, and a
  free-text comment on what caused downtime that month, 2023 only, with a TOTAL row

An earlier version of this loader treated the second table as a leftover duplicate
block and discarded it. It's not a duplicate — it's a genuinely different table with
different columns, and is now loaded separately by load_secondary_oee_comments().
"""

import datetime
import logging
from typing import Optional

import openpyxl
import pandas as pd

logger = logging.getLogger(__name__)

# Column mapping: (col_index, canonical_name)
# Based on inspected structure
COLUMN_MAP = {
    2: "e1_hours",
    3: "e1_exempt_hours",
    4: "e1_secondary_hours_downtime",
    5: "e1_gross_hrs",
    6: "e1_gross_kw",
    7: "e1_total_kw",
    8: "e1_availability",
    9: "e1_utilisation",
    10: "e2_hours",
    11: "e2_exempt_hours",
    12: "e2_secondary_hours_downtime",
    13: "e2_gross_hrs",
    14: "e2_gross_kw",
    15: "e2_total_kw",
    16: "e2_availability",
    17: "e2_utilisation",
    18: "flare_hrs_actual",
    19: "flare_hrs_monthly",
    20: "flare_flow_actual",
    21: "flare_flow_monthly",
    22: "flared_generation",
    23: "flared_revenue_gbp",
    24: "comments",
    25: "oee",
    26: "year_end",
}

# Columns that hold free text, not numbers — must not be coerced to float
TEXT_COLUMNS = {"comments"}


def load_secondary_tracker(
    workbook_path: str,
    sheet_name: str = "Secondary Asset Tracker",
) -> pd.DataFrame:
    """Load the Secondary Asset Tracker into a clean DataFrame.

    Stops reading at the first non-datetime row after data starts,
    or when dates stop being monotonically increasing (secondary block).
    """
    wb = openpyxl.load_workbook(workbook_path, data_only=True, read_only=True)
    ws = wb[sheet_name]

    # Materialise sequentially — random ws.cell(r, c) access is slow in read_only mode.
    raw_rows = list(ws.iter_rows(min_row=1, max_row=200, max_col=27, values_only=True))
    wb.close()

    rows = []
    prev_date = None
    data_start_row = 3  # Row 3 is first data row (1-indexed)

    for r in range(data_start_row, len(raw_rows) + 1):
        row_values = raw_rows[r - 1]
        cell_val = row_values[0] if len(row_values) > 0 else None

        # Stop at non-datetime
        if not isinstance(cell_val, datetime.datetime):
            # If we already have data and hit a non-datetime, we've left the block
            if rows:
                break
            continue

        dt = cell_val

        # Monotonic check: stop if date goes backwards (secondary summary block)
        if prev_date is not None and dt <= prev_date:
            logger.info(f"Secondary: stopping at row {r} — date {dt} <= previous {prev_date}")
            break
        prev_date = dt

        row_data = {"period": dt.date().replace(day=1)}  # Normalise to first of month
        for col, name in COLUMN_MAP.items():
            val = row_values[col - 1] if col - 1 < len(row_values) else None
            if isinstance(val, str):
                val_s = val.strip()
                if not val_s or val_s.startswith("#"):
                    val = None
                elif name in TEXT_COLUMNS:
                    val = val_s  # keep as text — e.g. "comments"
                else:
                    try:
                        val = float(val_s)
                    except ValueError:
                        val = None
            row_data[name] = val

        rows.append(row_data)

    df = pd.DataFrame(rows)

    if df.empty:
        logger.warning("Secondary tracker: no data loaded")
        return df

    # Ensure period is datetime for parquet compatibility
    df["period"] = pd.to_datetime(df["period"])

    logger.info(f"Secondary tracker: {len(df)} months loaded ({df['period'].min()} → {df['period'].max()})")
    return df


def load_secondary_oee_comments(
    workbook_path: str,
    sheet_name: str = "Secondary Asset Tracker",
) -> pd.DataFrame:
    """Load the second table on the Secondary Asset Tracker sheet.

    A separate, smaller table sits below the main one (found starting around
    row 95, header text "Month" / "Combined OEE" / "Flare Hrs" / "Comments").
    It's monthly, 2023 only, and ends in a "TOTAL" row rather than a date —
    that row is captured separately, not as a monthly record.
    """
    wb = openpyxl.load_workbook(workbook_path, data_only=True, read_only=True)
    ws = wb[sheet_name]

    raw_rows = list(ws.iter_rows(min_row=1, max_row=250, max_col=8, values_only=True))
    wb.close()

    # Find the header row by looking for "Month" in column A
    header_row_idx = None
    for i, row in enumerate(raw_rows):
        if row and isinstance(row[0], str) and row[0].strip().lower() == "month":
            header_row_idx = i
            break

    if header_row_idx is None:
        logger.warning("Secondary OEE/comments table: header row not found")
        return pd.DataFrame(), None

    rows = []
    total_row = None

    for row in raw_rows[header_row_idx + 1:]:
        first = row[0] if row else None

        if isinstance(first, datetime.datetime):
            rows.append({
                "period": first.date().replace(day=1),
                "combined_oee": row[1] if len(row) > 1 else None,
                "flare_hrs": row[2] if len(row) > 2 else None,
                "comments": row[5] if len(row) > 5 else None,
            })
        elif isinstance(first, str) and first.strip().upper() == "TOTAL":
            total_row = {
                "combined_oee": row[1] if len(row) > 1 else None,
                "flare_hrs": row[2] if len(row) > 2 else None,
            }
            break
        elif first is None and not rows:
            continue
        else:
            break

    df = pd.DataFrame(rows)
    if not df.empty:
        df["period"] = pd.to_datetime(df["period"])

    logger.info(f"Secondary OEE/comments table: {len(df)} months loaded, total row: {total_row}")
    return df, total_row


def load_secondary_charges(
    workbook_path: str,
    sheet_name: str = "Secondary Asset Tracker",
) -> tuple[pd.DataFrame, dict]:
    """Load the billing/charges table — a third table on the same sheet, sitting
    in columns 27-31, to the right of the main table (which uses columns 1-26).

    Two parts:
    - A single reference row (row 43-44): the current daily/hourly charge rates.
    - A monthly table (row 45 onward): E1/E2 Facility and Generation charges in £,
      one row per month, Aug 2023 -> May 2026, with its own date column.
    """
    wb = openpyxl.load_workbook(workbook_path, data_only=True, read_only=True)
    ws = wb[sheet_name]

    # Reference rate row
    rate_labels = [ws.cell(43, c).value for c in range(27, 31)]
    rate_values = [ws.cell(44, c).value for c in range(27, 31)]
    current_rates = dict(zip(rate_labels, rate_values)) if all(rate_labels) else {}

    # Monthly charges table — header on row 45, date lives in column 31
    rows = []
    for r in range(46, 200):
        vals = [ws.cell(r, c).value for c in range(27, 32)]
        date_val = vals[4]
        if not isinstance(date_val, datetime.datetime):
            if rows:
                break
            continue
        rows.append({
            "period": date_val.date().replace(day=1),
            "e1_facility_charge_gbp": vals[0],
            "e1_generation_charge_gbp": vals[1],
            "e2_facility_charge_gbp": vals[2],
            "e2_generation_charge_gbp": vals[3],
        })

    wb.close()

    df = pd.DataFrame(rows)
    if not df.empty:
        df["period"] = pd.to_datetime(df["period"])

    logger.info(f"Secondary charges table: {len(df)} months loaded, current rates: {current_rates}")
    return df, current_rates

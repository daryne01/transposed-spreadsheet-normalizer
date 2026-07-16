"""Label-driven loader for AD Master KPI monthly sheets (Primary sheet parser).

Extracts daily KPI values from monthly sheets where:
- Column A has metric labels (with section headers, engine blocks)
- Row 2 (or auto-detected) has day headers: "Last Month", "1st"..."31st", "Average"
- Layout drifts between months — extraction is entirely label-driven
"""

import logging
from datetime import date
from pathlib import Path
from typing import Optional

import openpyxl

from ..label_utils import (
    build_alias_map,
    find_header_row,
    is_engine_header,
    is_section_header,
    load_config,
    normalise_label,
    parse_day_header,
    parse_sheet_name,
    reconstruct_date,
)

logger = logging.getLogger(__name__)


def load_monthly_sheet(
    ws,
    sheet_name: str,
    alias_map: dict[str, str],
    config: dict,
    max_row: int = 150,
) -> tuple[list[dict], list[dict]]:
    """Load one monthly sheet into a list of row dicts.

    Returns:
        (records, unmapped) where records is a list of
        {date, canonical_metric, value, source_alias, section, engine, sheet}
        and unmapped is a list of {row, label, sheet} for labels not in vocabulary.

    NOTE: uses ws.iter_rows(values_only=True) to materialise the sheet once —
    random ws.cell(r, c) access in openpyxl's read_only mode can be pathologically
    slow on some sheets (seek-per-call), so we never use it here.
    """
    ym = parse_sheet_name(sheet_name)
    if ym is None:
        logger.warning(f"Cannot parse sheet name: {sheet_name}")
        return [], []

    year, month = ym

    # Materialise rows 1..max_row once via sequential iteration (fast in read_only mode)
    rows: list[tuple] = []
    for row in ws.iter_rows(min_row=1, max_row=max_row, max_col=50, values_only=True):
        rows.append(row)

    # Auto-detect header row (handles April 26 where headers are on row 3)
    header_row = find_header_row(rows)

    # Build column → day mapping from the header row (1-indexed columns)
    header_row_values = rows[header_row - 1] if header_row - 1 < len(rows) else ()
    col_to_day: dict[int, int] = {}
    for c, val in enumerate(header_row_values, start=1):
        if isinstance(val, str):
            day = parse_day_header(val)
            if day is not None:
                col_to_day[c] = day

    if not col_to_day:
        logger.warning(f"No day columns found in {sheet_name} (header_row={header_row})")
        return [], []

    # Track current section & engine context
    current_section = "unknown"
    current_engine = ""  # "", "e1", "e2"
    in_combined = False

    section_names = {
        "generation:": "generation",
        "feed": "feed",
        "gas produced / olr:": "gas_olr",
        "biology:": "biology",
        "consumables:": "consumables",
        "meter readings:": "meter_readings",
        "levels & process:": "levels_process",
        "digestate store levels:": "digestate_store",
    }

    records = []
    unmapped = []

    # Digestate store metrics whose immediately-following blank-label row holds
    # a "Max Capacity" reading (confirmed against real data: Jan 25 rows 115-132).
    STORE_METRICS = {
        "storage_site_f", "storage_site_g", "storage_site_h", "storage_site_i",
        "storage_site_a", "storage_site_b", "storage_site_c", "storage_site_d", "storage_site_e",
    }
    last_store_canonical: Optional[str] = None
    last_was_digestate_space = False

    for r in range(1, len(rows) + 1):
        row_values = rows[r - 1]
        raw_label = row_values[0] if len(row_values) > 0 else None

        if raw_label is None:
            # Blank col-A label — usually a spacer row, but two known exceptions
            # in the Digestate Store Levels section carry real data with no label:
            #   1) the row right after a store's "Actual" row → "Max Capacity"
            #   2) the row right after "Space" → an unlabeled fill-rate figure
            if r <= header_row:
                continue
            has_data = any(
                row_values[c - 1] is not None
                for c in col_to_day
                if c - 1 < len(row_values)
            )
            if has_data and current_section == "digestate_store":
                if last_store_canonical is not None:
                    full_metric = f"{last_store_canonical}_max_capacity"
                elif last_was_digestate_space:
                    full_metric = "digestate_store_fill_rate_unconfirmed"
                else:
                    continue
                for col, day in col_to_day.items():
                    dt = reconstruct_date(year, month, day)
                    if dt is None:
                        continue
                    cell_val = row_values[col - 1] if col - 1 < len(row_values) else None
                    if cell_val is None:
                        continue
                    if isinstance(cell_val, str):
                        s = cell_val.strip()
                        if not s or s.startswith("#") or s.upper() in ("N/A", "NA", "-"):
                            continue
                        try:
                            cell_val = float(s)
                        except ValueError:
                            pass
                    records.append({
                        "date": dt,
                        "canonical_metric": full_metric,
                        "value": cell_val,
                        "source_alias": f"(unlabelled row {r}, follows '{last_store_canonical or 'Space'}')",
                        "section": current_section,
                        "engine": "",
                        "sheet": sheet_name,
                    })
            last_store_canonical = None
            last_was_digestate_space = False
            continue

        # Skip row 1 if it contains numeric values (Digester Usage targets)
        if r <= header_row:
            continue

        norm = normalise_label(str(raw_label))
        if not norm:
            continue

        # Skip known free-text/note rows (not metrics, not worth reporting as unmapped)
        if norm in [normalise_label(x) for x in config.get("excluded_labels", [])]:
            continue

        # Check section headers
        if is_section_header(norm, config):
            current_section = section_names.get(norm, norm)
            current_engine = ""
            in_combined = False
            last_store_canonical = None
            last_was_digestate_space = False
            continue

        # Check engine sub-headers
        if is_engine_header(norm, config):
            current_engine = norm  # "e1" or "e2"
            in_combined = False
            last_store_canonical = None
            last_was_digestate_space = False
            continue

        # Detect combined/OEE block (starts with "mtd average oee" or similar)
        if norm in ("mtd average oee", "combined oee (daily)", "combined oee"):
            in_combined = True
            current_engine = ""

        # Try to resolve the label
        canonical = alias_map.get(norm)

        if canonical is None:
            # Not in vocabulary — record for the unmapped report
            unmapped.append({"row": r, "label": str(raw_label).strip(), "norm": norm, "sheet": sheet_name})
            last_store_canonical = None
            last_was_digestate_space = False
            continue

        # Determine the full metric name with engine prefix
        if current_section == "generation" and current_engine and not in_combined:
            # Metrics in E1/E2 blocks get prefixed
            if canonical not in (
                "mtd_average_oee", "combined_oee_daily", "combined_kwh_daily",
                "combined_losses_daily", "secondary_downtime", "acs_downtime",
            ) or not in_combined:
                # Only prefix if we're truly in an engine block
                full_metric = f"{current_engine}_{canonical}"
            else:
                full_metric = canonical
        elif in_combined and current_section == "generation":
            full_metric = f"combined_{canonical}" if canonical in (
                "secondary_downtime", "acs_downtime"
            ) else canonical
        else:
            full_metric = canonical

        # Track context for the blank-label "Max Capacity" / fill-rate rows that follow
        last_store_canonical = canonical if canonical in STORE_METRICS else None
        last_was_digestate_space = (canonical == "digestate_store_space")

        # Extract daily values from each day column
        for col, day in col_to_day.items():
            dt = reconstruct_date(year, month, day)
            if dt is None:
                continue  # e.g. Feb 30

            cell_val = row_values[col - 1] if col - 1 < len(row_values) else None
            # Skip None, skip error strings
            if cell_val is None:
                continue
            if isinstance(cell_val, str):
                s = cell_val.strip()
                if not s or s.startswith("#") or s.upper() in ("N/A", "NA", "-"):
                    continue
                # Try to convert numeric strings
                try:
                    cell_val = float(s)
                except ValueError:
                    pass  # keep as string (e.g. text notes)

            records.append({
                "date": dt,
                "canonical_metric": full_metric,
                "value": cell_val,
                "source_alias": str(raw_label).strip(),
                "section": current_section,
                "engine": current_engine,
                "sheet": sheet_name,
            })

    return records, unmapped


def load_all_months(
    workbook_path: str,
    config_path: Optional[str] = None,
) -> tuple[list[dict], list[dict], dict]:
    """Load all configured monthly sheets from the workbook.

    Returns:
        (all_records, all_unmapped, load_report)
    """
    config = load_config(config_path)
    alias_map = build_alias_map(config)
    month_sheets = config.get("month_sheets", [])

    wb = openpyxl.load_workbook(workbook_path, data_only=True, read_only=True)
    available = set(wb.sheetnames)

    all_records = []
    all_unmapped = []
    load_report = {
        "sheets_loaded": [],
        "sheets_skipped": [],
        "total_records": 0,
        "total_unmapped": 0,
    }

    for sn in month_sheets:
        if sn not in available:
            logger.warning(f"Sheet not found: {sn}")
            load_report["sheets_skipped"].append(sn)
            continue

        ws = wb[sn]
        records, unmapped = load_monthly_sheet(ws, sn, alias_map, config)
        all_records.extend(records)
        all_unmapped.extend(unmapped)
        load_report["sheets_loaded"].append(sn)
        logger.info(f"  {sn}: {len(records)} records, {len(unmapped)} unmapped")

    wb.close()

    load_report["total_records"] = len(all_records)
    load_report["total_unmapped"] = len(all_unmapped)

    return all_records, all_unmapped, load_report

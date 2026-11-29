#!/usr/bin/env python3
"""RideTracker CSV importer: parse each CSV once, load/save workbook once per batch."""
from __future__ import annotations

import csv
import re
from copy import copy
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl.worksheet.worksheet import Worksheet

CONDITION_MAP = {
    "weather": {
        "sunny": "Sunny", "low sun": "Low Sun", "cloudy": "Cloudy",
        "rain": "Rain", "fog": "Fog", "snow": "Snow",
    },
    "road type": {
        "city": "City (intense traffic)", "country": "Country",
        "highway": "Highway", "construction": "Construction Site",
        "construction site": "Construction Site", "tunnel": "Tunnel",
    },
    "lighting": {
        "day": "Day", "dawn": "Dawn", "dusk": "Dusk",
        "lit night": "Lit Night", "dark night": "Dark Night",
    },
    "traffic": {"flow": "Flow", "jam": "Jam"},
    "speed": {
        "3-18mph": "03_18 mph", "3-18 mph": "03_18 mph",
        "19-37mph": "18_37 mph", "19-37 mph": "18_37 mph",
        "18-37mph": "18_37 mph", "18-37 mph": "18_37 mph",
        "38-55mph": "37_55 mph", "38-55 mph": "37_55 mph",
        "37-55mph": "37_55 mph", "37-55 mph": "37_55 mph",
        "56-80mph": "55_80 mph", "56-80 mph": "55_80 mph",
        "55-80mph": "55_80 mph", "55-80 mph": "55_80 mph",
        "81-155mph": "81_155 mph", "81-155 mph": "81_155 mph",
    },
}

META_ALIASES = {
    "driver": ["driver"],
    "annotator": ["annotator"],
    "date": ["date"],
    "vehicle": ["vehicle", "vehicle name"],
    "rsu_start_date": ["rsu startdate", "rsu start date"],
    "rsu_no": ["rsu no", "rsu number"],
    "rsu_storage": ["rsu storage", "rsu storage %"],
    "drive_id": ["drive id", "driveid"],
    "route": ["route no", "route number", "route"],
    "session_start": ["session starttime", "session start time"],
    "session_end": ["session endtime", "session end time"],
    "session_total": ["overall sessiontime", "overall session time", "session time"],
    "comments": ["comments", "comment"],
}

# Excel destination header candidates are checked in order.
META_TO_EXCEL = {
    "driver": ["Driver"],
    "annotator": ["Annotator"],
    "date": ["Date"],
    "vehicle": ["Vehicle"],
    "rsu_start_date": ["RSU Start Date"],
    "rsu_no": ["RSU Number", "RSU No"],
    "rsu_storage": ["RSU Storage %", "RSU Storage"],
    "drive_id": ["Drive ID"],
    "route": ["Route"],
    "session_start": ["Drive Cycle Start Time"],
    "session_end": ["Drive Cycle End Time"],
    "session_total": ["Overall Session Time", "Drive cycle minutes", "Overall SessionTime"],
    "comments": ["Comments"],
}

def norm(value: Any) -> str:
    return re.sub(r"\s+", " ", str(value or "").strip().lower().replace("_", " "))

def parse_date(value: str):
    value = (value or "").strip()
    for fmt in ("%m/%d/%Y", "%m/%d/%y", "%Y-%m-%d"):
        try:
            return datetime.strptime(value, fmt).date()
        except ValueError:
            continue
    return value or None

def _read_csv_rows(path: Path):
    # Decode the whole file before parsing so the fallback also catches decode
    # errors that occur during iteration, not just when opening the file.
    raw = path.read_bytes()
    try:
        content = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        content = raw.decode("cp1252")
    import io
    return list(csv.reader(io.StringIO(content, newline="")))

def _duration_seconds(value: str) -> int | None:
    value = (value or "").strip()
    if not value:
        return None
    parts = value.split(":")
    try:
        nums = [int(p) for p in parts]
        if len(nums) == 3:
            h, m, s = nums
        elif len(nums) == 2:
            h, m, s = 0, nums[0], nums[1]
        else:
            return None
        if m >= 60 or s >= 60 or min(h, m, s) < 0:
            return None
        return h * 3600 + m * 60 + s
    except (TypeError, ValueError):
        return None

def _format_duration(seconds: int) -> str:
    h, remainder = divmod(seconds, 3600)
    m, s = divmod(remainder, 60)
    return f"{h:02d}:{m:02d}:{s:02d}"

def parse_csv(path: Path) -> dict[str, Any]:
    rows = _read_csv_rows(path)

    if not rows:
        raise ValueError("CSV file is empty.")

    aliases = {norm(alias): key for key, names in META_ALIASES.items() for alias in names}
    meta: dict[str, str] = {}

    for row in rows:
        if len(row) < 2:
            continue
        key = norm(row[0]).rstrip(":")
        if key in aliases:
            meta[aliases[key]] = row[1].strip()

    # Locate the wide category header. Requiring at least two category labels
    # avoids accidentally treating a metadata/value row as the table header.
    category_row = None
    for i, row in enumerate(rows):
        labels = [norm(cell) for cell in row]
        found = sum(label in CONDITION_MAP for label in labels)
        if found >= 2:
            category_row = i
            break

    category_values: dict[str, str | None] = {}
    if category_row is not None:
        header = rows[category_row]
        group_cols = [
            (norm(cell), idx)
            for idx, cell in enumerate(header)
            if norm(cell) in CONDITION_MAP
        ]
        accumulated: dict[str, int] = {}
        raw_values: dict[str, str] = {}
        occurrence_count: dict[str, int] = {}
        nonstandard_values: dict[str, str] = {}
        for row in rows[category_row + 1:]:
            for category, idx in group_cols:
                if idx >= len(row):
                    continue
                condition = norm(row[idx])
                target = CONDITION_MAP[category].get(condition)
                if not target:
                    continue
                raw = row[idx + 1].strip() if idx + 1 < len(row) else ""
                if raw == "":
                    category_values[target] = None
                    continue
                occurrence_count[target] = occurrence_count.get(target, 0) + 1
                seconds = _duration_seconds(raw)
                if seconds is None:
                    nonstandard_values[target] = raw
                else:
                    accumulated[target] = accumulated.get(target, 0) + seconds
                    raw_values.setdefault(target, raw)

        for target, seconds in accumulated.items():
            # Preserve a single source value exactly; sum repeated entries.
            category_values[target] = (
                raw_values[target] if occurrence_count.get(target, 0) == 1
                else _format_duration(seconds)
            )
        for target, raw in nonstandard_values.items():
            # Do not silently discard unusual source text. If multiple values
            # for the same condition are nonstandard, flag the last raw value.
            category_values[target] = raw

    usable = any(str(v).strip() for v in meta.values()) or bool(category_values)
    if not usable:
        raise ValueError("No recognizable Data Logger fields were found.")

    result: dict[str, Any] = dict(meta)
    result["date"] = parse_date(meta.get("date", ""))
    result["rsu_start_date"] = parse_date(meta.get("rsu_start_date", ""))
    result["category_values"] = category_values
    result["source_file"] = path.name
    return result

def _header_columns(ws: Worksheet) -> dict[str, int]:
    return {
        norm(cell.value): cell.column
        for cell in ws[1]
        if cell.value is not None
    }

def _find_column(headers: dict[str, int], candidates: list[str]) -> int | None:
    for candidate in candidates:
        col = headers.get(norm(candidate))
        if col:
            return col
    return None

def _style_new_row(ws: Worksheet, row_num: int, source_row: int):
    if source_row < 1 or source_row > ws.max_row:
        return
    for col in range(1, ws.max_column + 1):
        source = ws.cell(source_row, col)
        target = ws.cell(row_num, col)
        if source.has_style:
            target._style = copy(source._style)
        if source.number_format:
            target.number_format = source.number_format
        if source.alignment:
            target.alignment = copy(source.alignment)
        if source.protection:
            target.protection = copy(source.protection)

def import_reports(wb, reports: list[dict[str, Any]], initial_results: list[tuple[str, str, str]],
                   sheet_name: str = "DailyTracker") -> tuple[int, list[tuple[str, str, str]]]:
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"Worksheet '{sheet_name}' not found.")
    ws = wb[sheet_name]
    headers = _header_columns(ws)

    drive_id_col = headers.get(norm("Drive ID"))
    existing_ids: set[str] = set()
    if drive_id_col:
        for row_num in range(2, ws.max_row + 1):
            value = ws.cell(row_num, drive_id_col).value
            if value is not None and str(value).strip():
                existing_ids.add(str(value).strip().casefold())

    # Map parsed reports to their original file names; reject duplicates both
    # against the workbook and within this upload batch.
    result_by_name = {name: (name, status, detail) for name, status, detail in initial_results}
    accepted: list[dict[str, Any]] = []
    seen_batch: set[str] = set()

    for report in reports:
        name = report.get("source_file", "unknown.csv")
        drive_id = str(report.get("drive_id") or "").strip()
        if drive_id:
            key = drive_id.casefold()
            if key in existing_ids:
                result_by_name[name] = (name, "SKIPPED_DUPLICATE", f"Drive ID already exists: {drive_id}")
                continue
            if key in seen_batch:
                result_by_name[name] = (name, "SKIPPED_DUPLICATE", f"Duplicate Drive ID in this upload: {drive_id}")
                continue
            seen_batch.add(key)
        else:
            # No Drive ID means safe duplicate detection is impossible.
            result_by_name[name] = (name, "VALIDATED", "No Drive ID found; duplicate check unavailable.")
        accepted.append(report)

    total_row = next(
        (r for r in range(2, ws.max_row + 1)
         if str(ws.cell(r, 1).value or "").strip().upper() == "TOTAL"),
        None,
    )

    # Reuse genuinely empty rows above TOTAL; insert only the additional rows.
    end_row = total_row if total_row else ws.max_row + 1
    empty_rows = [
        r for r in range(2, end_row)
        if all(ws.cell(r, c).value is None for c in range(1, ws.max_column + 1))
    ]
    needed = max(0, len(accepted) - len(empty_rows))
    if needed and total_row:
        ws.insert_rows(total_row, needed)
        insert_start = total_row
    elif needed:
        insert_start = ws.max_row + 1
    else:
        insert_start = None

    available_rows = empty_rows[:]
    if needed:
        available_rows.extend(range(insert_start, insert_start + needed))

    # Use the nearest existing data row as a style template for inserted rows.
    style_source = max(2, min((total_row or ws.max_row + 1) - 1, ws.max_row))
    imported = 0
    for report, target_row in zip(accepted, available_rows):
        if target_row >= 2 and target_row not in empty_rows:
            _style_new_row(ws, target_row, style_source)

        for source_key, candidates in META_TO_EXCEL.items():
            col = _find_column(headers, candidates)
            if not col:
                continue
            value = report.get(source_key)
            if source_key == "rsu_storage" and value is not None:
                value = str(value).strip()
            if value == "":
                value = None
            ws.cell(target_row, col).value = value

        for excel_header, raw_duration in report["category_values"].items():
            col = headers.get(norm(excel_header))
            if col:
                ws.cell(target_row, col).value = raw_duration

        date_value = report.get("date")
        week_col = headers.get(norm("Calendar Week"))
        if date_value and hasattr(date_value, "isocalendar") and week_col:
            ws.cell(target_row, week_col).value = date_value.isocalendar().week

        drive_id = report.get("drive_id") or "(Drive ID missing)"
        result_by_name[report.get("source_file", "unknown.csv")] = (
            report.get("source_file", "unknown.csv"),
            "IMPORTED",
            f"Drive ID: {drive_id} | Excel row: {target_row}",
        )
        if report.get("drive_id"):
            existing_ids.add(str(report["drive_id"]).strip().casefold())
        imported += 1

    # Preserve the order in which files were selected.
    final_results = list(result_by_name.values())
    return imported, final_results

# Backward-compatible single-file entry point for the separate local folder
# watcher described in the user's existing setup. The web app uses the faster
# batch path above; this wrapper keeps older `from datalog_csvsync import sync_one`
# integrations working.
def sync_one(csv_path: Path, workbook_path: Path,
             sheet_name: str = "DailyTracker") -> str:
    from openpyxl import load_workbook

    report = parse_csv(Path(csv_path))
    report["source_file"] = Path(csv_path).name
    wb = load_workbook(workbook_path)
    imported, results = import_reports(
        wb, [report], [(report["source_file"], "VALIDATED", "CSV structure recognized.")],
        sheet_name=sheet_name,
    )
    wb.save(workbook_path)
    wb.close()
    if results:
        _name, status, detail = results[0]
        return f"{status} | {report['source_file']} | {detail}"
    return f"IMPORTED | {report['source_file']}"

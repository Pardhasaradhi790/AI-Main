"""
helpers.py — Shared utilities for all state strategies.

Contains:
  - DB connection helpers
  - State config and segment loaders (read from SQL, not from files)
  - DB write helpers (is_already_downloaded, record_download, upload_excel)
  - File/URL/date processing utilities shared by all strategies
  - Data retention / purge helper
"""

from __future__ import annotations

import json
import logging
import os
import re
from datetime import datetime
from urllib.parse import urlparse

import pyodbc

from config import (
    SQL_DATABASE,
    SQL_DRIVER,
    SQL_PASSWORD,
    SQL_SERVER,
    SQL_TRUSTED,
    SQL_USERNAME,
)
from excel_extractor import extract_workbook_rows

DATA_RETENTION_DAYS = 365

log = logging.getLogger(__name__)

# ─────────────────────────── DB connection ───────────────────────────


def _conn_str() -> str:
    base = f"DRIVER={SQL_DRIVER};SERVER={SQL_SERVER};DATABASE={SQL_DATABASE};"
    if SQL_TRUSTED:
        base += "Trusted_Connection=yes;"
    else:
        base += f"UID={SQL_USERNAME};PWD={SQL_PASSWORD};"
    return base


def get_db_connection():
    return pyodbc.connect(_conn_str())


# ─────────────────────────── State config loaders ────────────────────


def load_state_configs(conn, state_abbrs: list[str] | None = None) -> list[dict]:
    """
    Load active state configurations from dbo.state_config.

    Each row becomes a dict with keys:
      state_abbr, state_name, nav_strategy, root_url,
      download_root, headless, timeout_ms, extra_config (dict)

    All runtime configuration lives here — no code changes are needed
    when a field changes; only a DB UPDATE is required.
    """
    cursor = conn.cursor()
    if state_abbrs:
        placeholders = ",".join("?" * len(state_abbrs))
        cursor.execute(
            f"SELECT state_abbr, state_name, nav_strategy, root_url, "
            f"download_root, headless, timeout_ms, extra_config "
            f"FROM dbo.state_config "
            f"WHERE is_active = 1 AND state_abbr IN ({placeholders}) "
            f"ORDER BY state_abbr",
            state_abbrs,
        )
    else:
        cursor.execute(
            "SELECT state_abbr, state_name, nav_strategy, root_url, "
            "download_root, headless, timeout_ms, extra_config "
            "FROM dbo.state_config "
            "WHERE is_active = 1 "
            "ORDER BY state_abbr"
        )
    rows = cursor.fetchall()
    if not rows:
        raise RuntimeError(
            "No active states found in dbo.state_config. "
            "Run sql/seed_data.sql to populate state configuration."
        )
    configs = []
    for row in rows:
        configs.append({
            "state_abbr":   row.state_abbr,
            "state_name":   row.state_name,
            "nav_strategy": row.nav_strategy,
            "root_url":     row.root_url,
            "download_root": row.download_root,
            "headless":     bool(row.headless),
            "timeout_ms":   row.timeout_ms,
            "extra_config": json.loads(row.extra_config) if row.extra_config else {},
        })
    return configs


def load_segments_from_db(conn, state_abbr: str) -> list[dict]:
    """
    Load active fee schedule segments for a state from dbo.fee_schedule_segments.
    Replaces reading the per-state CSRA_FeeID_Master*.xlsx Excel files.
    """
    cursor = conn.cursor()
    cursor.execute(
        "SELECT fee_id, primary_fs, fs_segment "
        "FROM dbo.fee_schedule_segments "
        "WHERE state_abbr = ? AND is_active = 1 "
        "ORDER BY ISNULL(sort_order, 9999), id",
        state_abbr,
    )
    rows = cursor.fetchall()
    return [
        {"fee_id": r.fee_id, "primary_fs": r.primary_fs, "fs_segment": r.fs_segment}
        for r in rows
    ]


def group_segments(segments: list[dict]) -> list[dict]:
    """
    Group segments by (fee_id, primary_fs).
    Each unique pair becomes one page group — equivalent to what
    load_master_excel() produced from the Excel file.
    """
    groups: dict[tuple, dict] = {}
    for seg in segments:
        key = (seg["fee_id"], seg["primary_fs"])
        if key not in groups:
            groups[key] = {
                "fee_id":    seg["fee_id"],
                "primary_fs": seg["primary_fs"],
                "segments":  [],
            }
        groups[key]["segments"].append(seg["fs_segment"])
    return list(groups.values())


# ─────────────────────────── DB write helpers ────────────────────────


def is_already_downloaded(conn, state_abbr: str, fee_id: str, primary_fs: str,
                          fs_segment: str, file_url: str,
                          file_name: str = "") -> bool:
    """Return True when this file was already processed for the same segment."""
    cursor = conn.cursor()
    cursor.execute(
        "SELECT TOP 1 1 FROM dbo.downloaded_files "
        "WHERE state_abbr = ? AND fee_id = ? AND primary_fs = ? AND fs_segment = ? "
        "AND (file_url = ? OR (? <> '' AND file_name = ?))",
        state_abbr, fee_id, primary_fs, fs_segment, file_url, file_name, file_name,
    )
    if cursor.fetchone() is not None:
        return True
    cursor.execute(
        "SELECT TOP 1 1 FROM dbo.extraction_metadata "
        "WHERE state_abbr = ? AND fee_id = ? AND primary_fs = ? AND fs_segment = ? "
        "AND (file_url = ? OR (? <> '' AND file_name = ?))",
        state_abbr, fee_id, primary_fs, fs_segment, file_url, file_name, file_name,
    )
    return cursor.fetchone() is not None


def record_download(conn, state_abbr: str, section_name: str, file_label: str,
                    file_url: str, file_name: str, local_path: str,
                    fee_id: str = "", primary_fs: str = "",
                    fs_segment: str = "", direct_link: str = ""):
    cursor = conn.cursor()
    cursor.execute(
        """INSERT INTO dbo.downloaded_files
           (state_abbr, section_name, file_label, file_url, file_name, local_path,
            fee_id, primary_fs, fs_segment, direct_link)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
        state_abbr, section_name, file_label, file_url, file_name, local_path,
        fee_id, primary_fs, fs_segment, direct_link,
    )
    conn.commit()


def record_extraction_metadata(conn, state_abbr: str, fee_id: str, primary_fs: str,
                               fs_segment: str, file_url: str, file_name: str,
                               sheet_count: int, table_count: int, row_count: int,
                               status: str = "success", error_message: str = None,
                               file_size_bytes: int = None):
    cursor = conn.cursor()
    cursor.execute(
        "DELETE FROM dbo.extraction_metadata "
        "WHERE state_abbr = ? AND fee_id = ? AND primary_fs = ? "
        "AND fs_segment = ? AND file_url = ?",
        state_abbr, fee_id, primary_fs, fs_segment, file_url,
    )
    cursor.execute(
        """INSERT INTO dbo.extraction_metadata
           (state_abbr, fee_id, primary_fs, fs_segment, file_url, file_name,
            sheet_count, table_count, row_count,
            extraction_status, error_message, file_size_bytes)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
        state_abbr, fee_id, primary_fs, fs_segment, file_url, file_name,
        sheet_count, table_count, row_count,
        status, error_message, file_size_bytes,
    )
    conn.commit()


def upload_excel_to_db(conn, state_abbr: str, section_name: str, file_name: str,
                       local_path: str, fee_id: str = "", primary_fs: str = "",
                       fs_segment: str = "", file_url: str = "",
                       sheet_filter: list[str] | None = None):
    """Extract structured rows from the workbook and insert them into fee_schedule_data.

    sheet_filter -- optional list of sheet-name substrings (case-insensitive).
                    When provided, only sheets whose name contains at least one
                    of the substrings are processed.  Pass segment-specific tab
                    keywords (e.g. ["Continence", "Nutritional"]) from the FL
                    strategy so that each segment only loads its own data.
    """
    file_size = os.path.getsize(local_path) if os.path.exists(local_path) else None
    try:
        extracted_rows = extract_workbook_rows(
            local_path,
            fee_id=fee_id,
            primary_fs=primary_fs,
            fs_segment=fs_segment or section_name,
            file_url=file_url,
            sheet_filter=sheet_filter,
        )
    except Exception as exc:
        record_extraction_metadata(
            conn, state_abbr, fee_id, primary_fs, fs_segment or section_name, file_url,
            file_name, sheet_count=0, table_count=0, row_count=0,
            status="error", error_message=str(exc)[:4000],
            file_size_bytes=file_size,
        )
        raise

    if not extracted_rows:
        record_extraction_metadata(
            conn, state_abbr, fee_id, primary_fs, fs_segment or section_name, file_url,
            file_name, sheet_count=0, table_count=0, row_count=0,
            status="empty", file_size_bytes=file_size,
        )
        log.warning("No extractable rows found in %s.", file_name)
        return
        return

    sheet_names = {r["sheet_name"] for r in extracted_rows if r.get("sheet_name")}
    table_indexes = {(r["sheet_name"], r["table_index"]) for r in extracted_rows
                     if r.get("table_index") is not None}

    cursor = conn.cursor()
    records = []
    for row in extracted_rows:
        records.append((
            state_abbr,
            section_name,
            file_name,
            row["sheet_name"],
            row["row_number"],
            json.dumps(row["row_data"], ensure_ascii=False),
            row["fee_id"],
            row["primary_fs"],
            row["fs_segment"],
            row["file_url"],
            row["table_index"],
            row["source_row_number"],
            row["code_type"],
            row["code_value"],
            row["short_description"],
            row["modifier"],
            row["age_range"],
            row["non_fac_fee"],
            row["fac_fee"],
            row["rate"],
            row["effective_date_text"],
            row["comments"],
            json.dumps(row["extra_fields"], ensure_ascii=False),
        ))

    cursor.executemany(
        """INSERT INTO dbo.fee_schedule_data
           (state_abbr, section_name, file_name, sheet_name, row_number, row_data,
            fee_id, primary_fs, fs_segment, file_url,
            table_index, source_row_number, code_type, code_value,
            short_description, modifier, age_range,
            non_fac_fee, fac_fee, rate, effective_date_text,
            comments, extra_fields)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
        records,
    )
    conn.commit()
    log.info("Uploaded %s (%d row(s)) to fee_schedule_data.", file_name, len(records))

    record_extraction_metadata(
        conn, state_abbr, fee_id, primary_fs, fs_segment or section_name, file_url,
        file_name, sheet_count=len(sheet_names),
        table_count=len(table_indexes), row_count=len(records),
        status="success", file_size_bytes=file_size,
    )


def upload_fl_excel_to_db(conn, state_abbr: str, file_name: str, local_path: str,
                          fee_id: str = "", primary_fs: str = "",
                          fs_segment: str = "", file_url: str = "",
                          sheet_filter: list[str] | None = None) -> None:
    """
    Extract rows from a Florida fee schedule workbook using fl_excel_extractor
    and insert them into dbo.fl_fee_schedule_data.

    Uses FL-specific layout detection (layouts A / B / C) instead of the
    generic excel_extractor used for MI/NJ.

    sheet_filter -- optional list of sheet-name substrings (case-insensitive).
                    Passed through to extract_fl_rows() to scope extraction
                    to the segment-relevant tab(s).
    """
    from fl_excel_extractor import extract_fl_rows

    file_size = os.path.getsize(local_path) if os.path.exists(local_path) else None

    try:
        rows = extract_fl_rows(
            local_path,
            fee_id=fee_id,
            primary_fs=primary_fs,
            fs_segment=fs_segment,
            file_url=file_url,
            sheet_filter=sheet_filter,
        )
    except Exception as exc:
        record_extraction_metadata(
            conn, state_abbr, fee_id, primary_fs, fs_segment, file_url,
            file_name, sheet_count=0, table_count=0, row_count=0,
            status="error", error_message=str(exc)[:4000],
            file_size_bytes=file_size,
        )
        raise

    if not rows:
        record_extraction_metadata(
            conn, state_abbr, fee_id, primary_fs, fs_segment, file_url,
            file_name, sheet_count=0, table_count=0, row_count=0,
            status="empty", file_size_bytes=file_size,
        )
        log.warning("No extractable FL rows found in %s (segment=%s).", file_name, fs_segment)
        return

    sheet_names = {r["sheet_name"] for r in rows}

    cursor = conn.cursor()
    cursor.executemany(
        """INSERT INTO dbo.fl_fee_schedule_data
           (state_abbr, fee_id, primary_fs, fs_segment,
            file_name, file_url, sheet_name,
            row_number, source_row_number, layout_type,
            code, modifier, age,
            maximum_rate, fsi, facility, pci, tci,
            orthopedic_specialty, rental_only, rental_amount, daily_rental,
            units, manually_priced, bundled_code, by_report, time_limited,
            prior_authorization, limit_value, extra_fields, raw_row)
           VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
        [
            (
                state_abbr,
                r["fee_id"], r["primary_fs"], r["fs_segment"],
                r["file_name"], r["file_url"], r["sheet_name"],
                r["row_number"], r["source_row_number"], r["layout_type"],
                r["code"], r["modifier"], r["age"],
                r["maximum_rate"], r["fsi"], r["facility"], r["pci"], r["tci"],
                r["orthopedic_specialty"], r["rental_only"], r["rental_amount"],
                r["daily_rental"], r["units"], r["manually_priced"],
                r["bundled_code"], r["by_report"], r["time_limited"],
                r["prior_authorization"], r["limit_value"],
                r.get("extra_fields"), r["raw_row"],
            )
            for r in rows
        ],
    )
    conn.commit()
    log.info("Uploaded %s → fl_fee_schedule_data (%d row(s), segment=%s).",
             file_name, len(rows), fs_segment)

    record_extraction_metadata(
        conn, state_abbr, fee_id, primary_fs, fs_segment, file_url,
        file_name, sheet_count=len(sheet_names), table_count=len(sheet_names),
        row_count=len(rows), status="success", file_size_bytes=file_size,
    )


def upload_fl_sop_rules(conn, state_abbr: str, local_path: str,
                        fee_id: str = "", primary_fs: str = "",
                        file_url: str = "") -> None:
    """
    Extract SOP rules from the notes/information sheets of a FL workbook and
    insert them into dbo.fl_sop_rules.

    Replaces any previously loaded rules for the same (state_abbr, fee_id,
    primary_fs, file_url) combination so re-runs stay idempotent.
    """
    from fl_excel_extractor import extract_fl_sop_rules

    file_name = os.path.basename(local_path)

    rules = extract_fl_sop_rules(
        local_path,
        fee_id=fee_id,
        primary_fs=primary_fs,
        file_url=file_url,
    )

    if not rules:
        log.warning("No SOP rules found in %s.", file_name)
        return

    cursor = conn.cursor()
    # Delete stale rows for this exact file version before re-inserting
    cursor.execute(
        "DELETE FROM dbo.fl_sop_rules "
        "WHERE state_abbr=? AND fee_id=? AND primary_fs=? AND file_url=?",
        state_abbr, fee_id, primary_fs, file_url,
    )
    cursor.executemany(
        """INSERT INTO dbo.fl_sop_rules
           (state_abbr, fee_id, primary_fs, file_name, file_url,
            sheet_name, sort_order, rule_number, rule_title, rule_details)
           VALUES (?,?,?,?,?,?,?,?,?,?)""",
        [
            (
                state_abbr,
                r["fee_id"], r["primary_fs"], r["file_name"], r["file_url"],
                r["sheet_name"], r["sort_order"],
                r["rule_number"], r["rule_title"], r["rule_details"],
            )
            for r in rules
        ],
    )
    conn.commit()
    log.info("Uploaded %d SOP rule(s) → fl_sop_rules (primary_fs=%s).",
             len(rules), primary_fs)


# ─────────────────────────── Date / file utilities ───────────────────

MONTH_MAP = {
    "jan": 1, "january": 1,
    "feb": 2, "february": 2,
    "mar": 3, "march": 3,
    "apr": 4, "april": 4,
    "may": 5,
    "jun": 6, "june": 6,
    "jul": 7, "july": 7,
    "aug": 8, "august": 8,
    "sep": 9, "september": 9,
    "oct": 10, "october": 10,
    "nov": 11, "november": 11,
    "dec": 12, "december": 12,
}


def parse_file_date(text: str):
    """Extract date info from a label or filename. Returns a dict or None."""
    text = text or ""

    month_name_match = re.search(
        r"(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec|"
        r"january|february|march|april|june|july|august|"
        r"september|october|november|december)\s+(\d{4})",
        text, re.IGNORECASE,
    )
    if month_name_match:
        month = MONTH_MAP[month_name_match.group(1).lower()]
        year = int(month_name_match.group(2))
        return {"year": year, "month": month, "has_month": True,
                "date": datetime(year, month, 1),
                "display": datetime(year, month, 1).strftime("%B %Y")}

    month_first = re.search(r"(?<!\d)(0?[1-9]|1[0-2])[-_/ ]?(20\d{2})(?!\d)", text)
    if month_first:
        month, year = int(month_first.group(1)), int(month_first.group(2))
        return {"year": year, "month": month, "has_month": True,
                "date": datetime(year, month, 1),
                "display": datetime(year, month, 1).strftime("%B %Y")}

    year_first = re.search(r"(?<!\d)(20\d{2})[-_/ ]?(0?[1-9]|1[0-2])(?!\d)", text)
    if year_first:
        year, month = int(year_first.group(1)), int(year_first.group(2))
        return {"year": year, "month": month, "has_month": True,
                "date": datetime(year, month, 1),
                "display": datetime(year, month, 1).strftime("%B %Y")}

    year_only = re.search(r"(?<!\d)(20\d{2})(?!\d)", text)
    if year_only:
        year = int(year_only.group(1))
        return {"year": year, "month": None, "has_month": False,
                "date": datetime(year, 1, 1), "display": str(year)}

    return None


def is_excel_link(url: str) -> bool:
    return urlparse(url).path.lower().endswith((".xlsx", ".xls"))


def is_pdf_link(url: str) -> bool:
    return urlparse(url).path.lower().endswith(".pdf")


def _is_current_quarter(date_info: dict, today: datetime = None) -> bool:
    if not date_info or not date_info.get("has_month"):
        return False
    today = today or datetime.utcnow()
    current_quarter = ((today.month - 1) // 3) + 1
    entry_quarter = ((date_info["month"] - 1) // 3) + 1
    return date_info["year"] == today.year and entry_quarter == current_quarter


def _choose_preferred_entry(items: list[dict]):
    if not items:
        return None
    excels = [item for item in items if is_excel_link(item["url"])]
    if excels:
        return excels[0]
    pdfs = [item for item in items if is_pdf_link(item["url"])]
    if pdfs:
        return pdfs[0]
    return items[0]


def _is_instruction_like(label: str) -> bool:
    return "instruction" in (label or "").lower()


def classify_entries(entries: list[dict]) -> list[dict]:
    """
    Choose only the newest eligible file for a section.
    Prefers Excel over PDF for the same release.
    Returns a list with at most one item.
    """
    dated_groups: dict[tuple, list[dict]] = {}
    undated_entries = []

    for position, entry in enumerate(entries):
        candidate = {**entry, "position": position}
        date_info = parse_file_date(
            f"{entry.get('label', '')} {filename_from_url(entry.get('url', ''))}"
        )
        if date_info is None:
            if not _is_instruction_like(entry.get("label", "")):
                undated_entries.append(candidate)
            continue

        candidate["date_info"] = date_info
        candidate["date"] = date_info["date"]
        candidate["date_display"] = date_info["display"]
        key = (date_info["year"], date_info["month"] or 0, date_info["has_month"])
        dated_groups.setdefault(key, []).append(candidate)

    dated_entries = []
    for group_items in dated_groups.values():
        chosen = _choose_preferred_entry(group_items)
        if chosen:
            dated_entries.append(chosen)

    if dated_entries:
        current_quarter_entries = [e for e in dated_entries if _is_current_quarter(e["date_info"])]
        pool = current_quarter_entries or dated_entries
        latest = max(
            pool,
            key=lambda e: (
                e["date_info"]["year"],
                e["date_info"]["month"] or 0,
                1 if e["date_info"]["has_month"] else 0,
            ),
        )
        latest["selection_reason"] = (
            "latest file in the current quarter"
            if current_quarter_entries else
            "latest available file"
        )
        return [latest]

    fallback = _choose_preferred_entry(undated_entries)
    if fallback:
        fallback["date"] = None
        fallback["date_display"] = None
        fallback["selection_reason"] = "latest undated file"
        return [fallback]

    return []


def heading_to_folder(heading: str) -> str:
    name = heading.strip().lower()
    name = re.sub(r"[/\\]+", "_", name)
    name = re.sub(r"[^a-z0-9]+", "_", name)
    return name.strip("_")


def filename_from_url(url: str) -> str:
    from urllib.parse import unquote
    path = urlparse(url).path
    return os.path.basename(unquote(path)).split("?")[0]


# ─────────────────────────── DB maintenance ──────────────────────────


def purge_expired_data(conn, retention_days: int = DATA_RETENTION_DAYS,
                       state_abbr: str = None):
    """Delete fee_schedule_data rows older than retention_days."""
    cursor = conn.cursor()
    if state_abbr:
        cursor.execute(
            "DELETE FROM dbo.fee_schedule_data "
            "WHERE state_abbr = ? AND loaded_at < DATEADD(DAY, ?, SYSUTCDATETIME())",
            state_abbr, -retention_days,
        )
    else:
        cursor.execute(
            "DELETE FROM dbo.fee_schedule_data "
            "WHERE loaded_at < DATEADD(DAY, ?, SYSUTCDATETIME())",
            -retention_days,
        )
    deleted = cursor.rowcount
    conn.commit()
    if deleted:
        log.info("Purged %s expired row(s) from fee_schedule_data (older than %d days).",
                 f"{deleted:,}", retention_days)
    else:
        log.info("No expired fee_schedule_data rows to purge.")

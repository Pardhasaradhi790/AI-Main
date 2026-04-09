"""
seed_from_excel.py — Sync state_config and fee_schedule_segments from Excel to DB
-----------------------------------------------------------------------------------
Edit  config_data.xlsx  (two sheets: state_config, fee_schedule_segments) and
run this script whenever anything changes.  The database is updated immediately.

Behaviour per run
  • Rows in Excel that DO NOT exist in DB  →  INSERT
  • Rows in Excel that DO exist in DB      →  UPDATE (all editable columns)
  • Rows in DB that are NOT in Excel       →  SET is_active = 0  (soft-delete)

First run (config_data.xlsx missing):
  The file is created automatically with the full MI + NJ seed data,
  then synced to the database.

Usage:
    python seed_from_excel.py              # sync Excel → DB
    python seed_from_excel.py --dry-run   # preview changes, no DB writes
"""

from __future__ import annotations

import logging
import os
import sys

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

import pyodbc

from config import (
    SQL_DATABASE,
    SQL_DRIVER,
    SQL_PASSWORD,
    SQL_SERVER,
    SQL_TRUSTED,
    SQL_USERNAME,
)
from logger import setup_logging

log = logging.getLogger(__name__)

EXCEL_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config_data.xlsx")

# ─── DB connection ────────────────────────────────────────────────────────────


def _conn_str() -> str:
    base = f"DRIVER={SQL_DRIVER};SERVER={SQL_SERVER};DATABASE={SQL_DATABASE};"
    if SQL_TRUSTED:
        base += "Trusted_Connection=yes;"
    else:
        base += f"UID={SQL_USERNAME};PWD={SQL_PASSWORD};"
    return base


# ─── Excel creation (first-run seed data) ────────────────────────────────────

_STATE_CONFIG_HEADERS = [
    "state_abbr", "state_name", "is_active", "nav_strategy",
    "root_url", "download_root", "headless", "timeout_ms", "extra_config",
]

_SEGMENT_HEADERS = [
    "state_abbr", "fee_id", "primary_fs", "fs_segment", "is_active", "sort_order",
]

_STATE_CONFIG_SEED = [
    # state_abbr  state_name   is_active  nav_strategy  root_url                       download_root                                                              headless  timeout_ms  extra_config
    ["MI", "Michigan",    1, "MI", "https://www.michigan.gov/",
     r"C:\Users\hemas\Downloads\Fee Schedule Combined\downloads\MI",
     1, 100000, '{"search_term_1": "mdhhs", "billing_url_keyword": "billingreimbursement"}'],
    ["NJ", "New Jersey",  1, "NJ", "https://www.njmmis.com",
     r"C:\Users\hemas\Downloads\Fee Schedule Combined\downloads\NJ",
     1, 100000, '{"terms_checkbox_id": "chkbx", "terms_button_id": "agreedToTermsBtn"}'],
    ["FL", "Florida",     1, "FL", "https://ahca.myflorida.com/",
     r"C:\Users\hemas\Downloads\Fee Schedule Combined\downloads\FL",
     1, 120000, '{"search_term": "fee schedule", "result_keyword": "Provider Reimbursement Schedules"}'],
]

_SEGMENT_SEED = [
    # state  fee_id          primary_fs                                             fs_segment                                    is_active  sort_order
    # ── MI DZ00006245 ──────────────────────────────────────────────────────────────
    ["MI","DZ00006245","Physicians/Practitioners/Medical Clinics","Anesthesia",1,1],
    ["MI","DZ00006245","Physicians/Practitioners/Medical Clinics","Certified Nurse Midwife",1,2],
    ["MI","DZ00006245","Physicians/Practitioners/Medical Clinics","Oral/Maxillofacial Surgeon",1,3],
    ["MI","DZ00006245","Physicians/Practitioners/Medical Clinics","Podiatry",1,4],
    ["MI","DZ00006245","Physicians/Practitioners/Medical Clinics","Physician Primary Care Rate Increase",1,5],
    ["MI","DZ00006245","Physicians/Practitioners/Medical Clinics","Practitioner",1,6],
    ["MI","DZ00006245","Telemedicine","Telemedicine Audio-Only",1,7],
    ["MI","DZ00006245","Telemedicine","Telemedicine Audio-Visual",1,8],
    # ── MI CZ00034402 ──────────────────────────────────────────────────────────────
    ["MI","CZ00034402","Chiropractor","Chiropractor Fee Databases",1,10],
    ["MI","CZ00034402","Clinical Laboratory","Clinical Laboratory Fee Databases",1,11],
    ["MI","CZ00034402","Medical Suppliers / Orthotists / Prosthetists / DME Dealers","DMEPOS Database",1,12],
    ["MI","CZ00034402","Family Planning","Title X Family Planning Clinics",1,13],
    ["MI","CZ00034402","Behavioral Health/Substance Abuse","PIHP/CMHSP Physician Injectable Drugs Carve-Out",1,14],
    ["MI","CZ00034402","Behavioral Health/Substance Abuse","Serious Emotional Disturbance (SED)",1,15],
    ["MI","CZ00034402","Behavioral Health/Substance Abuse","Non-Physician Behavioral Health",1,16],
    ["MI","CZ00034402","Behavioral Health/Substance Abuse","Children's Waiver Program",1,17],
    ["MI","CZ00034402","Behavioral Health/Substance Abuse","Targeted Case Management - Flint Waiver",1,18],
    ["MI","CZ00034402","Behavioral Health/Substance Abuse","Applied Behavior Analysis",1,19],
    ["MI","CZ00034402","Clinic Institutional Billing","Federally Qualified Health Center (FQHC)",1,20],
    ["MI","CZ00034402","Clinic Institutional Billing","Rural Health Clinic (RHC)",1,21],
    ["MI","CZ00034402","Clinic Institutional Billing","Tribal Health Center (THC)",1,22],
    ["MI","CZ00034402","Urgent Care Centers","Urgent Care Center Fee Databases",1,23],
    ["MI","CZ00034402","Vision","Vision Fee Database",1,24],
    ["MI","CZ00034402","Maternal Infant Health Program","Maternal Infant Health",1,25],
    ["MI","CZ00034402","Local Health Department","Local Health Department Fee Databases",1,26],
    ["MI","CZ00034402","Hearing Services and Devices","Hearing Aid Devices and Services Database(Formerly  Hearing Aid Dealers)",1,27],
    ["MI","CZ00034402","Hearing Services and Devices","Hearing Services Fee Databases",1,28],
    ["MI","CZ00034402","Therapies","Physical Therapy Fee Databases",1,29],
    ["MI","CZ00034402","Therapies","Occupational Therapy Fee Databases",1,30],
    ["MI","CZ00034402","Therapies","Speech Therapy Fee Databases",1,31],
    # ── MI CZ00046142 ──────────────────────────────────────────────────────────────
    ["MI","CZ00046142","Physicians/Practitioners/Medical Clinics","Anesthesia",1,40],
    ["MI","CZ00046142","Physicians/Practitioners/Medical Clinics","Certified Nurse Midwife",1,41],
    ["MI","CZ00046142","Physicians/Practitioners/Medical Clinics","Oral/Maxillofacial Surgeon",1,42],
    ["MI","CZ00046142","Physicians/Practitioners/Medical Clinics","Podiatry",1,43],
    ["MI","CZ00046142","Physicians/Practitioners/Medical Clinics","Physician Primary Care Rate Increase",1,44],
    ["MI","CZ00046142","Physicians/Practitioners/Medical Clinics","Practitioner",1,45],
    ["MI","CZ00046142","Telemedicine","Telemedicine Audio-Only",1,46],
    ["MI","CZ00046142","Telemedicine","Telemedicine Audio-Visual",1,47],
    # ── NJ ─────────────────────────────────────────────────────────────────────────
    ["NJ","DZ00024649","Procedure Master Listing -","MCO Behavioral Health Integration",1,1],
    ["NJ","DZ00024652","Procedure Master Listing -","MCO Behavioral Health Integration",1,2],
    # ── FL CZ00073855 (Practitioner Fee Schedule) ──────────────────────────────────
    ["FL","CZ00073855","Practitioner Fee Schedule","Practitioner Fee Schedule",1,1],
    # ── FL CZ00073481 (DME — multi-tab workbook) ───────────────────────────────────
    ["FL","CZ00073481","Durable Medical Equipment and Medical Supply Services Provider Fee Schedule for All Medicaid Recipients","Continence",1,2],
    ["FL","CZ00073481","Durable Medical Equipment and Medical Supply Services Provider Fee Schedule for All Medicaid Recipients","Nutritional",1,3],
    ["FL","CZ00073481","Durable Medical Equipment and Medical Supply Services Provider Fee Schedule for All Medicaid Recipients","Accessibility",1,4],
    ["FL","CZ00073481","Durable Medical Equipment and Medical Supply Services Provider Fee Schedule for All Medicaid Recipients","Respiratory",1,5],
    ["FL","CZ00073481","Durable Medical Equipment and Medical Supply Services Provider Fee Schedule for All Medicaid Recipients","Orthotics-Prosthetics",1,6],
    ["FL","CZ00073481","Durable Medical Equipment and Medical Supply Services Provider Fee Schedule for All Medicaid Recipients","Specialized",1,7],
    ["FL","CZ00073481","Durable Medical Equipment and Medical Supply Services Provider Fee Schedule for All Medicaid Recipients","Surgically Implantable Devices",1,8],
    # ── FL CZ00072919 (Radiology) ──────────────────────────────────────────────────
    ["FL","CZ00072919","Radiology Fee Schedule","Radiology Fee Schedule",1,9],
    ["FL","CZ00072919","Radiology Fee Schedule","Radiology Under 21 Fee Schedule",1,10],
]


def _style_header_row(ws, n_cols: int) -> None:
    """Bold + blue background for header row."""
    fill = PatternFill("solid", fgColor="1F4E79")
    font = Font(bold=True, color="FFFFFF")
    for col in range(1, n_cols + 1):
        cell = ws.cell(row=1, column=col)
        cell.font = font
        cell.fill = fill


def _auto_width(ws) -> None:
    for col_cells in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col_cells), default=10)
        ws.column_dimensions[get_column_letter(col_cells[0].column)].width = min(max_len + 4, 80)


def create_excel() -> None:
    """Write config_data.xlsx with seed data for MI and NJ."""
    wb = openpyxl.Workbook()

    # ── Sheet 1: state_config ──────────────────────────────────────
    ws1 = wb.active
    ws1.title = "state_config"
    ws1.append(_STATE_CONFIG_HEADERS)
    for row in _STATE_CONFIG_SEED:
        ws1.append(row)
    _style_header_row(ws1, len(_STATE_CONFIG_HEADERS))
    _auto_width(ws1)

    # ── Sheet 2: fee_schedule_segments ────────────────────────────
    ws2 = wb.create_sheet("fee_schedule_segments")
    ws2.append(_SEGMENT_HEADERS)
    for row in _SEGMENT_SEED:
        ws2.append(row)
    _style_header_row(ws2, len(_SEGMENT_HEADERS))
    _auto_width(ws2)

    wb.save(EXCEL_FILE)
    log.info("Created %s with seed data (MI + NJ).", EXCEL_FILE)


# ─── Excel reader ─────────────────────────────────────────────────────────────


def _read_sheet(path: str, sheet_name: str, headers: list[str]) -> list[dict]:
    wb  = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"Sheet '{sheet_name}' not found in {path}.")
    ws   = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []

    file_headers = [str(h).strip().lower() if h is not None else "" for h in rows[0]]
    col_index = {}
    for h in headers:
        if h in file_headers:
            col_index[h] = file_headers.index(h)
        else:
            raise ValueError(f"Expected column '{h}' not found in sheet '{sheet_name}'. "
                             f"Found: {file_headers}")

    records = []
    for row in rows[1:]:
        if all(v is None for v in row):
            continue
        record = {h: row[col_index[h]] for h in headers}
        records.append(record)
    wb.close()
    return records


# ─── DB sync helpers ──────────────────────────────────────────────────────────


def _sync_state_config(cursor, rows: list[dict], dry_run: bool) -> None:
    """Upsert state_config rows; deactivate states not in Excel."""
    excel_abbrs = {r["state_abbr"] for r in rows}

    inserted = updated = deactivated = 0

    for row in rows:
        abbr = row["state_abbr"]

        cursor.execute("SELECT 1 FROM dbo.state_config WHERE state_abbr = ?", abbr)
        exists = cursor.fetchone() is not None

        if exists:
            if not dry_run:
                cursor.execute("""
                    UPDATE dbo.state_config SET
                        state_name   = ?,
                        is_active    = ?,
                        nav_strategy = ?,
                        root_url     = ?,
                        download_root = ?,
                        headless     = ?,
                        timeout_ms   = ?,
                        extra_config = ?,
                        updated_at   = SYSUTCDATETIME()
                    WHERE state_abbr = ?
                """,
                    row["state_name"], int(row["is_active"] or 1),
                    row["nav_strategy"], row["root_url"], row["download_root"],
                    int(row["headless"] or 1), int(row["timeout_ms"] or 100000),
                    row["extra_config"], abbr,
                )
            log.info("  [UPDATE] state_config: %s", abbr)
            updated += 1
        else:
            if not dry_run:
                cursor.execute("""
                    INSERT INTO dbo.state_config
                        (state_abbr, state_name, is_active, nav_strategy,
                         root_url, download_root, headless, timeout_ms, extra_config)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                    abbr, row["state_name"], int(row["is_active"] or 1),
                    row["nav_strategy"], row["root_url"], row["download_root"],
                    int(row["headless"] or 1), int(row["timeout_ms"] or 100000),
                    row["extra_config"],
                )
            log.info("  [INSERT] state_config: %s", abbr)
            inserted += 1

    # Soft-delete states no longer in Excel
    cursor.execute("SELECT state_abbr FROM dbo.state_config WHERE is_active = 1")
    db_abbrs = {r[0] for r in cursor.fetchall()}
    to_deactivate = db_abbrs - excel_abbrs
    for abbr in to_deactivate:
        if not dry_run:
            cursor.execute(
                "UPDATE dbo.state_config SET is_active = 0, updated_at = SYSUTCDATETIME() "
                "WHERE state_abbr = ?", abbr,
            )
        log.info("  [DEACTIVATE] state_config: %s (no longer in Excel)", abbr)
        deactivated += 1

    log.info("state_config — %d inserted, %d updated, %d deactivated%s.",
             inserted, updated, deactivated, "  [DRY RUN]" if dry_run else "")


def _seg_key(row: dict) -> tuple:
    return (
        (row["state_abbr"] or "").strip(),
        (row["fee_id"]     or "").strip(),
        (row["primary_fs"] or "").strip(),
        (row["fs_segment"] or "").strip(),
    )


def _sync_segments(cursor, rows: list[dict], dry_run: bool) -> None:
    """Upsert fee_schedule_segments rows; deactivate segments not in Excel."""
    excel_keys = {_seg_key(r) for r in rows}

    inserted = updated = deactivated = 0

    for row in rows:
        sa, fid, pfs, seg = _seg_key(row)
        is_active  = int(row["is_active"]  if row["is_active"]  is not None else 1)
        sort_order = int(row["sort_order"] if row["sort_order"] is not None else 0)

        cursor.execute(
            "SELECT 1 FROM dbo.fee_schedule_segments "
            "WHERE state_abbr = ? AND fee_id = ? AND primary_fs = ? AND fs_segment = ?",
            sa, fid, pfs, seg,
        )
        exists = cursor.fetchone() is not None

        if exists:
            if not dry_run:
                cursor.execute("""
                    UPDATE dbo.fee_schedule_segments
                    SET is_active = ?, sort_order = ?
                    WHERE state_abbr = ? AND fee_id = ? AND primary_fs = ? AND fs_segment = ?
                """, is_active, sort_order, sa, fid, pfs, seg)
            log.info("  [UPDATE] segment [%s] %s / %s / %s", sa, fid, pfs, seg)
            updated += 1
        else:
            if not dry_run:
                cursor.execute("""
                    INSERT INTO dbo.fee_schedule_segments
                        (state_abbr, fee_id, primary_fs, fs_segment, is_active, sort_order)
                    VALUES (?, ?, ?, ?, ?, ?)
                """, sa, fid, pfs, seg, is_active, sort_order)
            log.info("  [INSERT] segment [%s] %s / %s / %s", sa, fid, pfs, seg)
            inserted += 1

    # Soft-delete segments no longer in Excel
    cursor.execute(
        "SELECT state_abbr, fee_id, primary_fs, fs_segment "
        "FROM dbo.fee_schedule_segments WHERE is_active = 1"
    )
    db_keys = {(r[0].strip(), r[1].strip(), r[2].strip(), r[3].strip())
               for r in cursor.fetchall()}
    to_deactivate = db_keys - excel_keys
    for sa, fid, pfs, seg in to_deactivate:
        if not dry_run:
            cursor.execute(
                "UPDATE dbo.fee_schedule_segments SET is_active = 0 "
                "WHERE state_abbr = ? AND fee_id = ? AND primary_fs = ? AND fs_segment = ?",
                sa, fid, pfs, seg,
            )
        log.info("  [DEACTIVATE] segment [%s] %s / %s / %s (no longer in Excel)", sa, fid, pfs, seg)
        deactivated += 1

    log.info("fee_schedule_segments — %d inserted, %d updated, %d deactivated%s.",
             inserted, updated, deactivated, "  [DRY RUN]" if dry_run else "")


# ─── Main ─────────────────────────────────────────────────────────────────────


def sync(dry_run: bool = False) -> None:
    setup_logging("seed")

    # Create Excel with seed data if it doesn't exist yet
    if not os.path.exists(EXCEL_FILE):
        log.info("config_data.xlsx not found — creating with MI + NJ seed data ...")
        create_excel()
        log.info("Open config_data.xlsx to review or edit, then re-run this script.")
    else:
        log.info("Reading %s ...", EXCEL_FILE)

    # Read both sheets
    state_rows   = _read_sheet(EXCEL_FILE, "state_config",          _STATE_CONFIG_HEADERS)
    segment_rows = _read_sheet(EXCEL_FILE, "fee_schedule_segments",  _SEGMENT_HEADERS)

    log.info("Loaded %d state_config row(s) and %d segment row(s) from Excel.",
             len(state_rows), len(segment_rows))

    if dry_run:
        log.info("=== DRY RUN — no changes will be written to the database ===")

    conn   = pyodbc.connect(_conn_str(), autocommit=False)
    cursor = conn.cursor()
    try:
        log.info("--- Syncing state_config ---")
        _sync_state_config(cursor, state_rows, dry_run)

        log.info("--- Syncing fee_schedule_segments ---")
        _sync_segments(cursor, segment_rows, dry_run)

        if not dry_run:
            conn.commit()
            log.info("All changes committed to %s.", SQL_DATABASE)
        else:
            conn.rollback()
            log.info("Dry run complete — nothing written.")
    except Exception:
        conn.rollback()
        log.exception("Sync failed — transaction rolled back.")
        raise
    finally:
        conn.close()


if __name__ == "__main__":
    dry = "--dry-run" in sys.argv
    sync(dry_run=dry)

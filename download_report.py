"""
download_report.py — Multi-State Fee Schedule Status Report
------------------------------------------------------------
Generates a report comparing expected segments (from dbo.fee_schedule_segments)
with what was actually downloaded (from dbo.downloaded_files and
dbo.extraction_metadata).

Usage:
    python download_report.py               # report for all active states
    python download_report.py --state MI    # Michigan only
    python download_report.py --state NJ    # New Jersey only
"""

import logging
import os
import sys
from datetime import datetime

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

REPORT_FILE = os.path.join(
    os.path.dirname(os.path.abspath(__file__)), "download_status_report.txt"
)


def _conn_str() -> str:
    base = f"DRIVER={SQL_DRIVER};SERVER={SQL_SERVER};DATABASE={SQL_DATABASE};"
    if SQL_TRUSTED:
        base += "Trusted_Connection=yes;"
    else:
        base += f"UID={SQL_USERNAME};PWD={SQL_PASSWORD};"
    return base


# ─── Data loaders ─────────────────────────────────────────────────────────────


def load_active_states(conn, state_abbrs: list[str] | None = None) -> list[dict]:
    cursor = conn.cursor()
    if state_abbrs:
        placeholders = ",".join("?" * len(state_abbrs))
        cursor.execute(
            f"SELECT state_abbr, state_name, download_root "
            f"FROM dbo.state_config "
            f"WHERE is_active = 1 AND state_abbr IN ({placeholders}) "
            f"ORDER BY state_abbr",
            state_abbrs,
        )
    else:
        cursor.execute(
            "SELECT state_abbr, state_name, download_root "
            "FROM dbo.state_config WHERE is_active = 1 ORDER BY state_abbr"
        )
    return [
        {"state_abbr": r.state_abbr, "state_name": r.state_name,
         "download_root": r.download_root}
        for r in cursor.fetchall()
    ]


def load_expected_segments(conn, state_abbr: str) -> list[dict]:
    """Load active segments for a state from dbo.fee_schedule_segments."""
    cursor = conn.cursor()
    cursor.execute(
        "SELECT fee_id, primary_fs, fs_segment "
        "FROM dbo.fee_schedule_segments "
        "WHERE state_abbr = ? AND is_active = 1 "
        "ORDER BY ISNULL(sort_order, 9999), id",
        state_abbr,
    )
    return [
        {"fee_id": r.fee_id, "primary_fs": r.primary_fs, "segment": r.fs_segment}
        for r in cursor.fetchall()
    ]


def query_downloaded(conn, state_abbr: str) -> dict:
    """Return dict keyed by (fee_id, primary_fs, fs_segment) → list of file info."""
    cursor = conn.cursor()
    cursor.execute(
        "SELECT fee_id, primary_fs, fs_segment, file_name, file_url, downloaded_at "
        "FROM dbo.downloaded_files WHERE state_abbr = ?",
        state_abbr,
    )
    results: dict = {}
    for row in cursor.fetchall():
        key = (row.fee_id.strip(), row.primary_fs.strip(), row.fs_segment.strip())
        results.setdefault(key, []).append({
            "file_name":     row.file_name,
            "file_url":      row.file_url,
            "downloaded_at": str(row.downloaded_at),
        })
    return results


def query_metadata(conn, state_abbr: str) -> dict:
    """Return dict keyed by (fee_id, primary_fs, fs_segment) → list of metadata."""
    cursor = conn.cursor()
    cursor.execute(
        "SELECT fee_id, primary_fs, fs_segment, file_name, "
        "extraction_status, row_count, error_message "
        "FROM dbo.extraction_metadata WHERE state_abbr = ?",
        state_abbr,
    )
    results: dict = {}
    for row in cursor.fetchall():
        key = (row.fee_id.strip(), row.primary_fs.strip(), row.fs_segment.strip())
        results.setdefault(key, []).append({
            "file_name": row.file_name,
            "status":    row.extraction_status,
            "row_count": row.row_count,
            "error":     row.error_message,
        })
    return results


def check_local_files(download_root: str) -> dict:
    """Walk the download folder; return (fee_id_dir, pfs_dir, seg_dir) → [filenames]."""
    results: dict = {}
    if not os.path.isdir(download_root):
        return results
    for fee_id_dir in os.listdir(download_root):
        fee_path = os.path.join(download_root, fee_id_dir)
        if not os.path.isdir(fee_path):
            continue
        for pfs_dir in os.listdir(fee_path):
            pfs_path = os.path.join(fee_path, pfs_dir)
            if not os.path.isdir(pfs_path):
                continue
            for seg_dir in os.listdir(pfs_path):
                seg_path = os.path.join(pfs_path, seg_dir)
                if not os.path.isdir(seg_path):
                    continue
                files = [f for f in os.listdir(seg_path)
                         if os.path.isfile(os.path.join(seg_path, f))]
                if files:
                    results[(fee_id_dir, pfs_dir, seg_dir)] = files
    return results


# ─── Report generation ────────────────────────────────────────────────────────


def generate_report(state_abbrs: list[str] | None = None) -> None:
    setup_logging("report")
    now   = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    lines = []
    lines.append("=" * 72)
    lines.append("  MULTI-STATE FEE SCHEDULE DOWNLOAD STATUS REPORT")
    lines.append(f"  Generated: {now}")
    lines.append("=" * 72)

    try:
        conn = pyodbc.connect(_conn_str())
    except Exception as exc:
        lines.append(f"\n[ERROR] Could not connect to SQL Server: {exc}")
        log.error("Could not connect to SQL Server: %s", exc)
        _write_and_print(lines)
        return

    states = load_active_states(conn, state_abbrs)
    if not states:
        lines.append("\n[WARN] No active states found in dbo.state_config.")
        _write_and_print(lines)
        conn.close()
        return

    grand_expected = 0
    grand_found    = 0
    grand_errors   = 0
    grand_missing  = 0

    for state in states:
        abbr         = state["state_abbr"]
        name         = state["state_name"]
        download_root = state["download_root"]

        lines.append("")
        lines.append("=" * 72)
        lines.append(f"  STATE: {name} ({abbr})")
        lines.append("=" * 72)

        expected      = load_expected_segments(conn, abbr)
        downloaded_db = query_downloaded(conn, abbr)
        metadata_db   = query_metadata(conn, abbr)
        local_files   = check_local_files(download_root)

        lines.append(f"  Download root    : {download_root}")
        lines.append(f"  Expected segments: {len(expected)}")
        lines.append("")

        found_count   = 0
        missing_count = 0
        error_count   = 0
        missing_list  = []
        error_list    = []

        lines.append("-" * 72)
        lines.append("  DETAILED STATUS PER SEGMENT")
        lines.append("-" * 72)

        current_group = ""
        for exp in expected:
            fid = exp["fee_id"]
            pfs = exp["primary_fs"]
            seg = exp["segment"]
            key = (fid, pfs, seg)

            group_label = f"{pfs} (Fee ID: {fid})"
            if group_label != current_group:
                current_group = group_label
                lines.append("")
                lines.append(f"  [{fid}] {pfs}")
                lines.append(f"  {'~' * min(len(fid) + len(pfs) + 4, 68)}")

            db_files   = downloaded_db.get(key, [])
            meta_files = metadata_db.get(key, [])
            has_dl      = bool(db_files)
            has_success = any(m["status"] == "success" for m in meta_files)
            has_error   = any(m["status"] == "error" for m in meta_files)

            if has_dl or has_success:
                found_count += 1
                detail = ", ".join(
                    f"{f['file_name']} ({f['downloaded_at']})" for f in db_files
                ) or "in metadata"
                lines.append(f"    [OK]      {seg}")
                lines.append(f"              File: {detail}")
                if has_error:
                    errs = [m["error"][:80] for m in meta_files
                            if m["status"] == "error" and m["error"]]
                    if errs:
                        lines.append(f"              Note: also had errors: {'; '.join(errs)}")
            elif has_error:
                error_count += 1
                errs = [m["error"][:100] for m in meta_files if m["error"]]
                lines.append(f"    [ERROR]   {seg}")
                lines.append(f"              Error: {'; '.join(errs) or 'unknown error'}")
                error_list.append({"fee_id": fid, "primary_fs": pfs,
                                   "segment": seg,
                                   "error": "; ".join(errs or [])})
            else:
                missing_count += 1
                lines.append(f"    [MISSING] {seg}")
                lines.append("              No files found in DB for this segment.")
                missing_list.append({"fee_id": fid, "primary_fs": pfs, "segment": seg})

        # State summary
        lines.append("")
        lines.append(f"  Summary for {abbr}:")
        lines.append(f"    Expected  : {len(expected)}")
        lines.append(f"    OK        : {found_count}")
        lines.append(f"    Errors    : {error_count}")
        lines.append(f"    Missing   : {missing_count}")

        if missing_list:
            lines.append("")
            lines.append("  MISSING SEGMENTS:")
            for ms in missing_list:
                lines.append(f"    • [{ms['fee_id']}] {ms['primary_fs']} / {ms['segment']}")

        if error_list:
            lines.append("")
            lines.append("  ERROR SEGMENTS:")
            for es in error_list:
                lines.append(f"    • [{es['fee_id']}] {es['primary_fs']} / {es['segment']}")
                lines.append(f"      {es['error'][:120]}")

        grand_expected += len(expected)
        grand_found    += found_count
        grand_errors   += error_count
        grand_missing  += missing_count

    # Grand total across all states
    lines.append("")
    lines.append("=" * 72)
    lines.append("  OVERALL SUMMARY (ALL STATES)")
    lines.append("=" * 72)
    lines.append(f"  Expected segments : {grand_expected}")
    lines.append(f"  Downloaded (OK)   : {grand_found}")
    lines.append(f"  Errors            : {grand_errors}")
    lines.append(f"  Missing           : {grand_missing}")
    lines.append("")

    conn.close()
    _write_and_print(lines)


def _write_and_print(lines: list[str]) -> None:
    report_text = "\n".join(lines)
    print(report_text)
    with open(REPORT_FILE, "w", encoding="utf-8") as f:
        f.write(report_text + "\n")
    log.info("Report written to: %s", REPORT_FILE)
    print(f"\n[+] Report written to: {REPORT_FILE}")


# ─── Entry point ─────────────────────────────────────────────────────────────


if __name__ == "__main__":
    state_filter: list[str] | None = None
    if "--state" in sys.argv:
        idx = sys.argv.index("--state")
        if idx + 1 < len(sys.argv):
            state_filter = [sys.argv[idx + 1].upper()]
    generate_report(state_abbrs=state_filter)

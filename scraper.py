"""
scraper.py — Multi-State Fee Schedule Scraper (DB-driven)
----------------------------------------------------------
All configuration is loaded from SQL Server at runtime.  Adding a new state
requires only database changes — no code modifications:

  1. INSERT a row into dbo.state_config  (URL, strategy, download path, etc.)
  2. INSERT rows into dbo.fee_schedule_segments (fee_id / primary_fs / segment)
  3. If the new state uses an entirely new portal structure, create a strategy
     class in strategies/ and register it in STRATEGY_REGISTRY below.
     States that share UI patterns with an existing strategy can reuse it
     by setting nav_strategy = 'MI' or 'NJ' (or any registered key) in DB.

Usage:
    python scraper.py                      # run all active states
    python scraper.py --state MI           # run Michigan only
    python scraper.py --state NJ           # run New Jersey only
    python scraper.py --state FL           # run Florida only
    python scraper.py --status             # daily status for all states
    python scraper.py --status --state NJ  # daily status for NJ only
    python scraper.py --schedule           # repeat every 24 h (all states)
    python scraper.py --schedule --state MI  # repeat, Michigan only
"""

import logging
import sys
import time
from datetime import datetime

from playwright.sync_api import sync_playwright

from logger import setup_logging
from helpers import (
    get_db_connection,
    group_segments,
    load_segments_from_db,
    load_state_configs,
    purge_expired_data,
)
from strategies.mi_strategy import MIStrategy
from strategies.nj_strategy import NJStrategy
from strategies.fl_strategy import FLStrategy

log = logging.getLogger(__name__)

# ─── Strategy registry ───────────────────────────────────────────────────────
#
# Maps the nav_strategy value stored in dbo.state_config to the Python class
# that implements that portal's scraping logic.
#
# To add a NEW STATE that has the same site structure as an existing state,
# you only need a DB INSERT — no change here.
#
# To add a NEW STATE with a unique portal structure:
#   1. Create strategies/<abbr>_strategy.py (subclass BaseStrategy)
#   2. Import it below and add an entry to STRATEGY_REGISTRY
#   3. INSERT dbo.state_config with nav_strategy = '<abbr>'
#
STRATEGY_REGISTRY = {
    "MI": MIStrategy,
    "NJ": NJStrategy,
    "FL": FLStrategy,
}


# ─── Main scraper ────────────────────────────────────────────────────────────


def main(state_abbrs: list[str] | None = None) -> None:
    setup_logging("scraper")
    log.info("Multi-State Fee Schedule Scraper")
    log.info("=" * 60)

    conn = get_db_connection()
    log.info("Connected to SQL Server.")

    try:
        states = load_state_configs(conn, state_abbrs)
    except RuntimeError as exc:
        log.critical("%s", exc)
        conn.close()
        return

    log.info("Running for %d state(s): %s", len(states), [s['state_abbr'] for s in states])

    # Purge fee_schedule_data rows older than one year
    purge_expired_data(conn)

    for state_cfg in states:
        abbr          = state_cfg["state_abbr"]
        name          = state_cfg["state_name"]
        strategy_name = state_cfg["nav_strategy"]

        log.info("=" * 60)
        log.info("  Processing : %s (%s)", name, abbr)
        log.info("  Strategy   : %s", strategy_name)
        log.info("=" * 60)

        if strategy_name not in STRATEGY_REGISTRY:
            log.error(
                "Unknown nav_strategy '%s' for %s. "
                "Register it in STRATEGY_REGISTRY in scraper.py and create the strategy class.",
                strategy_name, abbr,
            )
            continue

        # Load segments from DB (replaces the per-state Excel files)
        segments = load_segments_from_db(conn, abbr)
        if not segments:
            log.warning("No active segments in dbo.fee_schedule_segments for %s – skipping.", abbr)
            continue

        page_groups = group_segments(segments)
        log.info("Loaded %d page group(s) for %s:", len(page_groups), abbr)
        for g in page_groups:
            log.info("    Fee ID=%s  Primary FS=%s", g['fee_id'], g['primary_fs'])
            log.debug("      Segments (%d): %s", len(g['segments']), g['segments'])

        strategy_class = STRATEGY_REGISTRY[strategy_name]
        strategy       = strategy_class(state_cfg, conn)

        with sync_playwright() as pw:
            browser = pw.chromium.launch(headless=state_cfg["headless"])
            context = browser.new_context(accept_downloads=True)
            page    = context.new_page()
            page.set_default_timeout(state_cfg["timeout_ms"])
            try:
                strategy.run(page, page_groups)
            except Exception as exc:
                log.critical("State %s failed: %s", abbr, exc)
            finally:
                browser.close()

    conn.close()
    log.info("=" * 60)
    log.info("Done.")


# ─── Daily status check ──────────────────────────────────────────────────────


def check_daily_status(state_abbrs: list[str] | None = None) -> None:
    conn   = get_db_connection()
    cursor = conn.cursor()

    # Build optional WHERE filter
    where_state = ""
    params_state: list = []
    if state_abbrs:
        placeholders  = ",".join("?" * len(state_abbrs))
        where_state   = f"AND state_abbr IN ({placeholders})"
        params_state  = list(state_abbrs)

    cursor.execute(
        f"SELECT state_abbr, extraction_status, COUNT(*) AS cnt, "
        f"SUM(row_count) AS total_rows "
        f"FROM dbo.extraction_metadata "
        f"WHERE 1=1 {where_state} "
        f"GROUP BY state_abbr, extraction_status "
        f"ORDER BY state_abbr, extraction_status",
        params_state,
    )
    rows = cursor.fetchall()

    log.info("=" * 60)
    log.info("  DAILY STATUS CHECK  (from extraction_metadata)")
    log.info("=" * 60)

    current_state = None
    grand_files   = 0
    grand_rows    = 0
    for state_abbr, status, cnt, total_rows in rows:
        if state_abbr != current_state:
            current_state = state_abbr
            log.info("  [%s]", state_abbr)
        total_rows = total_rows or 0
        log.info("    %10s: %d file(s), %d row(s)", status, cnt, total_rows)
        grand_files += cnt
        grand_rows  += total_rows

    log.info("  %10s: %d file(s), %d row(s)", "TOTAL", grand_files, grand_rows)

    # Files processed today
    cursor.execute(
        f"SELECT state_abbr, fee_id, fs_segment, file_name, row_count, extraction_status "
        f"FROM dbo.extraction_metadata "
        f"WHERE CAST(extracted_at AS DATE) = CAST(SYSUTCDATETIME() AS DATE) {where_state} "
        f"ORDER BY state_abbr, extracted_at DESC",
        params_state,
    )
    today_rows = cursor.fetchall()
    if today_rows:
        log.info("  Files processed today: %d", len(today_rows))
        for sa, fee_id, seg, fname, rc, st in today_rows:
            log.info("    [%s][%s] %s / %s / %s  (%s rows)", sa, st, fee_id, seg, fname, rc)
    else:
        log.info("  No new files processed today.")

    # Recent errors
    cursor.execute(
        f"SELECT TOP 10 state_abbr, fee_id, fs_segment, file_name, "
        f"error_message, extracted_at "
        f"FROM dbo.extraction_metadata "
        f"WHERE extraction_status = 'error' {where_state} "
        f"ORDER BY extracted_at DESC",
        params_state,
    )
    errors = cursor.fetchall()
    if errors:
        log.warning("  Recent errors (%d):", len(errors))
        for sa, fee_id, seg, fname, err, ts in errors:
            log.warning("    %s | [%s] %s/%s/%s", ts, sa, fee_id, seg, fname)
            log.warning("      -> %s", err[:200] if err else 'unknown')

    log.info("=" * 60)
    conn.close()


# ─── Scheduler ───────────────────────────────────────────────────────────────


def run_scheduler(interval_hours: int = 24,
                  state_abbrs: list[str] | None = None) -> None:
    """Run main() immediately, then repeat every interval_hours hours."""
    while True:
        start = datetime.now()
        log.info("=" * 60)
        log.info("  Scheduled run started at %s", start.strftime("%Y-%m-%d %H:%M:%S"))
        log.info("=" * 60)
        try:
            main(state_abbrs)
        except Exception as exc:
            log.critical("Scraper failed: %s", exc)

        try:
            check_daily_status(state_abbrs)
        except Exception as exc:
            log.warning("Status check failed: %s", exc)

        elapsed  = (datetime.now() - start).total_seconds()
        wait     = max(0, interval_hours * 3600 - elapsed)
        next_run = datetime.now().timestamp() + wait
        log.info("[SCHEDULER] Next run at %s", datetime.fromtimestamp(next_run).strftime("%Y-%m-%d %H:%M:%S"))
        log.info("[SCHEDULER] Sleeping for %.1f hours ...", wait / 3600)
        time.sleep(wait)


# ─── Entry point ─────────────────────────────────────────────────────────────


if __name__ == "__main__":
    # --state <ABBR> filters to a single state
    state_filter: list[str] | None = None
    if "--state" in sys.argv:
        idx = sys.argv.index("--state")
        if idx + 1 < len(sys.argv):
            state_filter = [sys.argv[idx + 1].upper()]

    if "--schedule" in sys.argv:
        run_scheduler(interval_hours=24, state_abbrs=state_filter)
    elif "--status" in sys.argv:
        check_daily_status(state_abbrs=state_filter)
    else:
        main(state_abbrs=state_filter)

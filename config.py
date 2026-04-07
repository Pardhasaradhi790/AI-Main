"""
config.py — SQL Server connection only.

All other configuration (state URLs, download paths, nav strategies,
fee schedule segments, Playwright settings) is loaded at runtime from
dbo.state_config and dbo.fee_schedule_segments.

To add a new state:  INSERT into those tables in SQL Server — no code changes.
"""

# ─── SQL Server connection ───
SQL_SERVER   = "LAPTOP-OODE0JO9"        # e.g., "localhost\\SQLEXPRESS"
SQL_DATABASE = "FeeScheduleDB"
SQL_DRIVER   = "{ODBC Driver 17 for SQL Server}"
SQL_TRUSTED  = True                     # Windows authentication
SQL_USERNAME = "LAPTOP-OODE0JO9\\hemas" # used only when SQL_TRUSTED = False
SQL_PASSWORD = "Hemasri@16"             # used only when SQL_TRUSTED = False

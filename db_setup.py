"""
db_setup.py — Multi-State Fee Schedule Scraper
-----------------------------------------------
Creates the SQL Server database and all required tables.
Run once before first use:  python db_setup.py

New tables (multi-state support):
  dbo.state_config          — per-state configuration loaded at runtime
  dbo.fee_schedule_segments — replaces Excel master files; one row per segment

Existing tables (extended with state_abbr):
  dbo.downloaded_files      — tracks every downloaded file
  dbo.extraction_metadata   — lightweight daily-check tracking
  dbo.fee_schedule_data     — extracted fee-schedule rows

After running db_setup.py, populate state_config and fee_schedule_segments
by executing:  sql/seed_data.sql  in SSMS or via sqlcmd.
"""

import pyodbc

from config import (
    SQL_DATABASE,
    SQL_DRIVER,
    SQL_PASSWORD,
    SQL_SERVER,
    SQL_TRUSTED,
    SQL_USERNAME,
)


def _conn_str(database: str = "master") -> str:
    base = f"DRIVER={SQL_DRIVER};SERVER={SQL_SERVER};DATABASE={database};"
    if SQL_TRUSTED:
        base += "Trusted_Connection=yes;"
    else:
        base += f"UID={SQL_USERNAME};PWD={SQL_PASSWORD};"
    return base


# ─── Database ─────────────────────────────────────────────────────────────────


def create_database() -> None:
    conn = pyodbc.connect(_conn_str("master"), autocommit=True)
    cursor = conn.cursor()
    cursor.execute(
        f"IF DB_ID(?) IS NULL CREATE DATABASE [{SQL_DATABASE}]", SQL_DATABASE
    )
    conn.close()
    print(f"[+] Database '{SQL_DATABASE}' ensured.")


# ─── Tables ───────────────────────────────────────────────────────────────────


def create_tables() -> None:
    conn   = pyodbc.connect(_conn_str(SQL_DATABASE), autocommit=True)
    cursor = conn.cursor()

    # ── state_config ─────────────────────────────────────────────────
    # All runtime configuration lives here.  Adding a new state means
    # only an INSERT here plus rows in fee_schedule_segments below.
    cursor.execute("""
        IF OBJECT_ID('dbo.state_config', 'U') IS NULL
        CREATE TABLE dbo.state_config (
            id              INT IDENTITY(1,1) PRIMARY KEY,
            state_abbr      NVARCHAR(10)    NOT NULL,
            state_name      NVARCHAR(100)   NOT NULL,
            is_active       BIT             NOT NULL DEFAULT 1,
            nav_strategy    NVARCHAR(50)    NOT NULL,
            root_url        NVARCHAR(500)   NOT NULL,
            download_root   NVARCHAR(1000)  NOT NULL,
            headless        BIT             NOT NULL DEFAULT 1,
            timeout_ms      INT             NOT NULL DEFAULT 100000,
            extra_config    NVARCHAR(MAX)   NULL,
            created_at      DATETIME2       NOT NULL DEFAULT SYSUTCDATETIME(),
            updated_at      DATETIME2       NOT NULL DEFAULT SYSUTCDATETIME(),
            CONSTRAINT uq_state_abbr UNIQUE (state_abbr)
        );
    """)

    # ── fee_schedule_segments ─────────────────────────────────────────
    # Replaces all per-state CSRA_FeeID_Master*.xlsx files.
    # Segments are managed via SQL — no code/Excel changes needed.
    cursor.execute("""
        IF OBJECT_ID('dbo.fee_schedule_segments', 'U') IS NULL
        CREATE TABLE dbo.fee_schedule_segments (
            id              INT IDENTITY(1,1) PRIMARY KEY,
            state_abbr      NVARCHAR(10)    NOT NULL,
            fee_id          NVARCHAR(50)    NOT NULL,
            primary_fs      NVARCHAR(500)   NOT NULL,
            fs_segment      NVARCHAR(500)   NOT NULL,
            is_active       BIT             NOT NULL DEFAULT 1,
            sort_order      INT             NULL,
            created_at      DATETIME2       NOT NULL DEFAULT SYSUTCDATETIME(),
            CONSTRAINT uq_state_segment
                UNIQUE (state_abbr, fee_id, primary_fs, fs_segment)
        );
    """)

    # ── downloaded_files ──────────────────────────────────────────────
    cursor.execute("""
        IF OBJECT_ID('dbo.downloaded_files', 'U') IS NULL
        CREATE TABLE dbo.downloaded_files (
            id              INT IDENTITY(1,1) PRIMARY KEY,
            state_abbr      NVARCHAR(10)    NOT NULL,
            section_name    NVARCHAR(200)   NOT NULL,
            file_label      NVARCHAR(200)   NOT NULL,
            file_url        NVARCHAR(1000)  NOT NULL,
            file_name       NVARCHAR(500)   NOT NULL,
            local_path      NVARCHAR(1000)  NOT NULL,
            fee_id          NVARCHAR(50)    NULL,
            primary_fs      NVARCHAR(500)   NULL,
            fs_segment      NVARCHAR(500)   NULL,
            direct_link     NVARCHAR(1000)  NULL,
            downloaded_at   DATETIME2       NOT NULL DEFAULT SYSUTCDATETIME(),
            CONSTRAINT uq_downloaded_files
                UNIQUE (state_abbr, fee_id, primary_fs, fs_segment, file_url)
        );
    """)

    # ── extraction_metadata ───────────────────────────────────────────
    cursor.execute("""
        IF OBJECT_ID('dbo.extraction_metadata', 'U') IS NULL
        CREATE TABLE dbo.extraction_metadata (
            id               INT IDENTITY(1,1) PRIMARY KEY,
            state_abbr       NVARCHAR(10)   NOT NULL,
            fee_id           NVARCHAR(50)   NOT NULL,
            primary_fs       NVARCHAR(500)  NOT NULL,
            fs_segment       NVARCHAR(500)  NOT NULL,
            file_url         NVARCHAR(1000) NOT NULL,
            file_name        NVARCHAR(500)  NOT NULL,
            sheet_count      INT            NULL,
            table_count      INT            NULL,
            row_count        INT            NOT NULL DEFAULT 0,
            extraction_status NVARCHAR(20)  NOT NULL DEFAULT 'success',
            error_message    NVARCHAR(MAX)  NULL,
            file_size_bytes  BIGINT         NULL,
            extracted_at     DATETIME2      NOT NULL DEFAULT SYSUTCDATETIME(),
            CONSTRAINT uq_extraction_meta
                UNIQUE (state_abbr, fee_id, primary_fs, fs_segment, file_url)
        );
    """)

    # ── fee_schedule_data ────────────────────────────────────────────
    cursor.execute("""
        IF OBJECT_ID('dbo.fee_schedule_data', 'U') IS NULL
        CREATE TABLE dbo.fee_schedule_data (
            id                  INT IDENTITY(1,1) PRIMARY KEY,
            state_abbr          NVARCHAR(10)    NOT NULL,
            section_name        NVARCHAR(200)   NOT NULL,
            file_name           NVARCHAR(500)   NOT NULL,
            sheet_name          NVARCHAR(200)   NULL,
            row_number          INT             NOT NULL,
            row_data            NVARCHAR(MAX)   NOT NULL,
            fee_id              NVARCHAR(50)    NULL,
            primary_fs          NVARCHAR(500)   NULL,
            fs_segment          NVARCHAR(500)   NULL,
            file_url            NVARCHAR(1000)  NULL,
            table_index         INT             NULL,
            source_row_number   INT             NULL,
            code_type           NVARCHAR(20)    NULL,
            code_value          NVARCHAR(50)    NULL,
            short_description   NVARCHAR(1000)  NULL,
            modifier            NVARCHAR(200)   NULL,
            age_range           NVARCHAR(100)   NULL,
            non_fac_fee         DECIMAL(18,4)   NULL,
            fac_fee             DECIMAL(18,4)   NULL,
            rate                DECIMAL(18,4)   NULL,
            effective_date_text NVARCHAR(100)   NULL,
            comments            NVARCHAR(MAX)   NULL,
            extra_fields        NVARCHAR(MAX)   NULL,
            loaded_at           DATETIME2       NOT NULL DEFAULT SYSUTCDATETIME()
        );
    """)

    conn.close()
    print("[+] All tables ensured.")


# ─── Migration helpers (for existing single-state DBs) ────────────────────────


def migrate_existing_db() -> None:
    """
    Upgrade an existing single-state FeeScheduleDB (created by the original
    MI or NJ project) to the multi-state schema:

      1. Add state_abbr column to the three main tables (nullable migration).
      2. Back-fill state_abbr = 'MI' for all existing rows (safe assumption
         because the original DB only contained Michigan data).
      3. Drop old UNIQUE constraints and recreate them to include state_abbr.
      4. Create state_config and fee_schedule_segments tables.
    """
    conn   = pyodbc.connect(_conn_str(SQL_DATABASE), autocommit=True)
    cursor = conn.cursor()

    # ── downloaded_files ──────────────────────────────────────────────
    _add_column_if_missing(cursor, "dbo.downloaded_files", "state_abbr", "NVARCHAR(10) NULL")
    cursor.execute("UPDATE dbo.downloaded_files SET state_abbr = 'MI' WHERE state_abbr IS NULL")

    _drop_constraint_if_exists(cursor, "dbo.downloaded_files", "uq_downloaded_files")
    cursor.execute("""
        ALTER TABLE dbo.downloaded_files
        ADD CONSTRAINT uq_downloaded_files
            UNIQUE (state_abbr, fee_id, primary_fs, fs_segment, file_url);
    """)

    # ── extraction_metadata ───────────────────────────────────────────
    _add_column_if_missing(cursor, "dbo.extraction_metadata", "state_abbr", "NVARCHAR(10) NULL")
    cursor.execute("UPDATE dbo.extraction_metadata SET state_abbr = 'MI' WHERE state_abbr IS NULL")

    _drop_constraint_if_exists(cursor, "dbo.extraction_metadata", "uq_extraction_meta")
    cursor.execute("""
        ALTER TABLE dbo.extraction_metadata
        ADD CONSTRAINT uq_extraction_meta
            UNIQUE (state_abbr, fee_id, primary_fs, fs_segment, file_url);
    """)

    # ── fee_schedule_data ────────────────────────────────────────────
    _add_column_if_missing(cursor, "dbo.fee_schedule_data", "state_abbr", "NVARCHAR(10) NULL")
    cursor.execute("UPDATE dbo.fee_schedule_data SET state_abbr = 'MI' WHERE state_abbr IS NULL")

    conn.close()

    # Ensure new tables exist
    create_tables()
    print("[+] Migration complete. Run sql/seed_data.sql to populate state_config.")


def _add_column_if_missing(cursor, table: str, column: str, data_type: str) -> None:
    cursor.execute(
        f"IF COL_LENGTH('{table}', '{column}') IS NULL "
        f"ALTER TABLE {table} ADD {column} {data_type};"
    )
    print(f"    Column {table}.{column} ensured.")


def _drop_constraint_if_exists(cursor, table: str, constraint: str) -> None:
    cursor.execute(f"""
        IF EXISTS (
            SELECT 1 FROM sys.key_constraints
            WHERE name = '{constraint}'
              AND parent_object_id = OBJECT_ID('{table}')
        )
        ALTER TABLE {table} DROP CONSTRAINT [{constraint}];
    """)


# ─── Entry point ─────────────────────────────────────────────────────────────


def run_setup() -> None:
    create_database()
    create_tables()
    print(
        "\n[+] Setup complete.\n"
        "Next step: run  sql/seed_data.sql  in SSMS (or via sqlcmd) to\n"
        "populate dbo.state_config and dbo.fee_schedule_segments."
    )


if __name__ == "__main__":
    import sys
    if "--migrate" in sys.argv:
        migrate_existing_db()
    else:
        run_setup()

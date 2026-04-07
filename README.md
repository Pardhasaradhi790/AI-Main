# Multi-State Fee Schedule Scraper

A combined, DB-driven Playwright scraper that downloads and extracts fee
schedule data from state Medicaid portals. Currently supports **Michigan
(MI)** and **New Jersey (NJ)**.

---

## Design Principle: Zero Code Changes for New States

All configuration lives in SQL Server:

| What changes                       | Where                                                    |
| ---------------------------------- | -------------------------------------------------------- |
| Add / change a URL, path, timeout  | `UPDATE dbo.state_config`                              |
| Enable / disable a segment         | `UPDATE dbo.fee_schedule_segments SET is_active = 0/1` |
| Add a new segment                  | `INSERT INTO dbo.fee_schedule_segments`                |
| Add a new state (same portal type) | `INSERT INTO dbo.state_config` + segments              |
| Add a new state (new portal type)  | Above + new strategy class + one registry entry          |

---

## Project Structure

```
Fee Schedule Combined/
├── config.py               ← SQL connection ONLY (server, database, auth)
├── helpers.py              ← Shared DB helpers, date/file utilities
├── excel_extractor.py      ← Shared Excel parsing (state-agnostic)
├── scraper.py              ← Entry point: loads config from DB, runs strategies
├── db_setup.py             ← Creates / migrates all SQL tables
├── download_report.py      ← Status report (all states or one)
├── requirements.txt
├── strategies/
│   ├── base_strategy.py    ← Abstract base class
│   ├── mi_strategy.py      ← Michigan MDHHS portal logic
│   └── nj_strategy.py      ← New Jersey NJMMIS portal logic
└── sql/
    └── seed_data.sql       ← State config + segment data for MI and NJ
```

---

## First-Time Setup

```bash
# 1. Install dependencies
pip install -r requirements.txt
playwright install chromium

# 2. Create DB tables (reads connection from config.py)
python db_setup.py

# 3. Populate state configs and segments
#    Run sql/seed_data.sql in SSMS or:
sqlcmd -S LAPTOP-OODE0JO9 -d FeeScheduleDB -i sql/seed_data.sql
```

### Migrating an Existing Single-State DB

If you already have a `FeeScheduleDB` from the original MI or NJ project:

```bash
python db_setup.py --migrate
# Then run sql/seed_data.sql
```

This adds the `state_abbr` column to existing tables, back-fills `'MI'` for
all existing rows, updates UNIQUE constraints, and creates the two new tables.

---

## Usage

```bash
python scraper.py                      # all active states
python scraper.py --state MI           # Michigan only
python scraper.py --state NJ           # New Jersey only
python scraper.py --status             # daily status (all states)
python scraper.py --status --state NJ  # daily status (NJ only)
python scraper.py --schedule           # run every 24 h (all states)
python scraper.py --schedule --state MI  # scheduled, MI only

python download_report.py              # full report (all states)
python download_report.py --state MI   # MI report only
```

---

## Database Schema

### `dbo.state_config` — Runtime configuration per state

| Column        | Type           | Description                               |
| ------------- | -------------- | ----------------------------------------- |
| state_abbr    | NVARCHAR(10)   | e.g.`'MI'`, `'NJ'`                    |
| state_name    | NVARCHAR(100)  | e.g.`'Michigan'`                        |
| is_active     | BIT            | 0 = skip this state                       |
| nav_strategy  | NVARCHAR(50)   | maps to strategy class:`'MI'`, `'NJ'` |
| root_url      | NVARCHAR(500)  | portal starting URL                       |
| download_root | NVARCHAR(1000) | local folder for downloaded files         |
| headless      | BIT            | Playwright headless mode                  |
| timeout_ms    | INT            | Playwright page timeout                   |
| extra_config  | NVARCHAR(MAX)  | JSON: state-specific params               |

### `dbo.fee_schedule_segments` — Segment master (replaces Excel files)

| Column     | Type          | Description                          |
| ---------- | ------------- | ------------------------------------ |
| state_abbr | NVARCHAR(10)  | state filter                         |
| fee_id     | NVARCHAR(50)  | CSRA fee identifier                  |
| primary_fs | NVARCHAR(500) | fee schedule page / category         |
| fs_segment | NVARCHAR(500) | specific dropdown / download section |
| is_active  | BIT           | 0 = skip this segment                |
| sort_order | INT           | processing order (lower = first)     |

### `dbo.downloaded_files` — Deduplication tracker

### `dbo.extraction_metadata` — Daily-check lightweight metadata

### `dbo.fee_schedule_data` — Extracted structured fee rows

All three tables include `state_abbr` to isolate state data.

---

## Adding a New State

### Case A: New state, same portal structure as MI or NJ

Only DB changes:

```sql
-- 1. State config
INSERT INTO dbo.state_config
    (state_abbr, state_name, is_active, nav_strategy,
     root_url, download_root, headless, timeout_ms, extra_config)
VALUES ('TX', 'Texas', 1, 'MI',          -- reuse MI strategy if same portal
        'https://example.tx.gov/', 'C:\downloads\TX', 1, 100000, '{}');

-- 2. Segments
INSERT INTO dbo.fee_schedule_segments
    (state_abbr, fee_id, primary_fs, fs_segment, sort_order)
VALUES ('TX', 'TX00001234', 'Physician Services', 'Anesthesia', 1);
```

### Case B: New state with a unique portal structure

1. Create `strategies/tx_strategy.py` (subclass `BaseStrategy`)
2. Register it in `scraper.py`:
   ```python
   from strategies.tx_strategy import TXStrategy
   STRATEGY_REGISTRY = {
       "MI": MIStrategy,
       "NJ": NJStrategy,
       "TX": TXStrategy,   # ← add this line
   }
   ```
3. Insert DB rows as in Case A with `nav_strategy = 'TX'`

**This is the only code change ever needed when adding a new type of portal.**

---

## `extra_config` JSON Reference

### Michigan (`nav_strategy = 'MI'`)

```json
{
  "search_term_1": "mdhhs",
  "billing_url_keyword": "billingreimbursement"
}
```

### New Jersey (`nav_strategy = 'NJ'`)

```json
{
  "terms_checkbox_id": "chkbx",
  "terms_button_id": "agreedToTermsBtn"
}
```

All fields have sensible defaults so the JSON can be `{}` or `NULL` if
the defaults are acceptable.


mkdir "Fee Schedule Combined" && cd "Fee Schedule Combined" && mkdir downloads\MI downloads\NJ logs strategies && type nul > config.py && type nul > config_data.xlsx && type nul > db_setup.py && type nul > download_report.py && type nul > excel_extractor.py && type nul > helpers.py && type nul > logger.py && type nul > README.md && type nul > requirements.txt && type nul > scraper.py && type nul > seed_from_excel.py && type nul > .gitignore && type nul > strategies\__init__.py && type nul > strategies\base_strategy.py && type nul > strategies\mi_strategy.py && type nul > strategies\nj_strategy.py

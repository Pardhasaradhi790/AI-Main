"""
fl_excel_extractor.py — Florida-specific Excel extractor.

Florida AHCA fee schedule workbooks use three distinct column layouts that
are not compatible with the generic excel_extractor used for MI/NJ.  This
module detects the layout from the sheet header row and extracts rows
into a uniform dict shape for insertion into dbo.fl_fee_schedule_data.

Layout A — DME Standard (14 columns)
--------------------------------------
Sheets: Continence, Nutritional, Accessibility, Respiratory,
        Orthotics-Prosthetics, Specialized, Ostomy/Wound/Diabetic
Columns:
  Code | Age | Orthopedic Specialty | Maximum Rate (alias: Maximum Fee /
  Updated Fee) | Rental Only | Rental Amount (alias: Rental Fee) |
  Daily Rental | Units | Manually Priced | Bundled Code | By Report |
  Prior Authorization | Time Limited | Limit

  Flag columns (Rental Only, Daily Rental, Manually Priced, Bundled Code,
  By Report, Orthopedic Specialty, Prior Authorization) contain a short
  abbreviation when set ('RO', 'DR', 'MP', 'BC', 'BR', 'OS', 'PA') or
  are None when not applicable.

Layout B — Surgically Implantable Devices (6 columns)
-------------------------------------------------------
Sheet: Surgically Implantable Devices
Columns:
  Code | Modifier | Age | Maximum Fee | Prior Authorization | Limit

Layout C — Practitioner / Radiology (6–7 columns)
---------------------------------------------------
Sheets: Practitioner Fee Schedule 20xx, 20xx Radiology
Columns (Practitioner): Procedure | Mod | FSI | Facility | PCI | TCI | PA
Columns (Radiology):    Procedure | MOD | FSI | PCI | TCI | PA
  FSI     = Florida Standard rate
  Facility = Facility-adjusted rate (Practitioner only)
  PCI     = Professional Component
  TCI     = Technical Component
  PA      = Prior Authorization flag ('Y' or blank)

Layout detection order:
  1. 'FSI' in header → Layout C
  2. 'Modifier' (full word) in header → Layout B
  3. Otherwise, if 'Rental' or 'Orthopedic' keyword found → Layout A

Sheets skipped automatically:
  Any sheet whose name contains 'notes', 'information', 'qio',
  'enteral', or 'pricing guide' (case-insensitive).
"""

from __future__ import annotations

import json
import os
import re
import warnings

import openpyxl


# ─── Helpers ─────────────────────────────────────────────────────────────────

_HCPCS_RE = re.compile(r"^[A-Za-z]\d{4}", re.IGNORECASE)

_SKIP_KEYWORDS = ("notes", "information", "qio", "enteral", "pricing guide")


def _norm_header(cell) -> str:
    """Normalize a header cell: collapse whitespace, strip."""
    if cell is None:
        return ""
    return re.sub(r"\s+", " ", str(cell)).strip()


def _norm_text(value) -> str | None:
    """Normalize a text cell to a single-line stripped string, or None."""
    if value is None:
        return None
    text = re.sub(r"\s+", " ", str(value)).strip()
    return text if text else None


def _clean_code(value) -> str | None:
    """
    Clean a code/procedure value.
    - Numeric values (Practitioner / Radiology procedure codes) → zero-padded
      to 5 digits to match standard CPT format.
    - Text HCPCS codes → strip trailing '*', uppercase.
    """
    if value is None:
        return None
    if isinstance(value, float):
        if value != int(value):
            return None
        value = int(value)
    if isinstance(value, int):
        return str(value)
    text = str(value).strip().rstrip("*").upper()
    return text if text else None


def _parse_decimal(value) -> float | None:
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        if value != value:  # NaN
            return None
        return float(value)
    text = str(value).strip().replace(",", "").replace("$", "")
    if not text or text in ("-", "N/A", "n/a"):
        return None
    try:
        return float(text)
    except ValueError:
        return None


def _parse_int(value) -> int | None:
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        return int(value) if value == int(value) else None
    try:
        return int(str(value).strip())
    except ValueError:
        return None


# ─── Layout detection ─────────────────────────────────────────────────────────

def _is_skip_sheet(sheet_name: str) -> bool:
    lower = sheet_name.lower()
    return any(kw in lower for kw in _SKIP_KEYWORDS)


def _detect_layout(headers: list[str]) -> str | None:
    """
    Detect layout type from a list of normalized (whitespace-collapsed) header
    strings.  Returns 'A', 'B', 'C', or None if unrecognized.
    """
    lower = {h.lower() for h in headers if h}
    # Layout C: has FSI column
    if "fsi" in lower:
        return "C"
    # Layout B: has full word 'modifier' (SID) — never in Layout A
    if "modifier" in lower:
        return "B"
    # Layout A: DME standard — always has 'rental' or 'orthopedic specialty'
    if any("rental" in h or "orthopedic" in h or "manually priced" in h
           for h in lower):
        return "A"
    return None


def _find_header_row(rows: list[tuple], max_scan: int = 30) -> tuple[int, list[str]] | None:
    """
    Scan up to *max_scan* rows looking for a recognizable FL header.
    Returns (row_index, normalized_headers) or None.
    """
    for i, row in enumerate(rows[:max_scan]):
        normed = [_norm_header(c) for c in row]
        non_empty = [h for h in normed if h]
        if len(non_empty) < 3:
            continue
        if _detect_layout(non_empty) is not None:
            return i, normed
    return None


# ─── Column mapping ───────────────────────────────────────────────────────────

# All canonical field names that get their own dedicated column.
# Any header that doesn't match one of these will be stored in extra_fields.
_KNOWN_FIELDS = frozenset({
    "code", "modifier", "age",
    "maximum_rate", "fsi", "facility", "pci", "tci",
    "orthopedic_specialty", "rental_only", "rental_amount", "daily_rental",
    "units", "manually_priced", "bundled_code", "by_report", "time_limited",
    "prior_authorization", "limit_value",
})

def _build_col_map(headers: list[str]) -> dict[str, int]:
    """
    Map each canonical field name to its column index in the row tuple.
    Handles all three layouts and the various header-text aliases that appear
    across sheets (e.g. 'Maximum Rate' vs 'Maximum Fee' vs 'Updated Fee').
    Returns a dict where keys are canonical field names AND the literal header
    text for any unrecognized columns (prefixed with 'extra:') so callers can
    detect and store them separately.
    """
    mapping: dict[str, int] = {}

    for i, h in enumerate(headers):
        if not h:
            continue
        low = h.lower()

        # ── shared identifiers ──
        if low == "code":
            mapping.setdefault("code", i)
        elif low == "procedure":
            mapping.setdefault("code", i)

        elif low in ("mod", "modifier"):
            mapping.setdefault("modifier", i)

        elif low == "age":
            mapping.setdefault("age", i)

        # ── rate columns ──
        elif low in ("maximum rate", "maximum fee", "updated fee"):
            mapping.setdefault("maximum_rate", i)

        elif low == "fsi":
            mapping.setdefault("fsi", i)

        elif low == "facility":
            mapping.setdefault("facility", i)

        elif low == "pci":
            mapping.setdefault("pci", i)

        elif low == "tci":
            mapping.setdefault("tci", i)

        # ── Layout A flag / value columns ──
        elif "orthopedic" in low and "specialty" in low:
            mapping.setdefault("orthopedic_specialty", i)

        elif low == "rental only":
            mapping.setdefault("rental_only", i)

        elif low in ("rental amount", "rental fee"):
            mapping.setdefault("rental_amount", i)

        elif "daily" in low and "rental" in low:
            mapping.setdefault("daily_rental", i)

        elif low == "units":
            mapping.setdefault("units", i)

        elif "manually" in low and "priced" in low:
            mapping.setdefault("manually_priced", i)

        elif "bundled" in low and "code" in low:
            mapping.setdefault("bundled_code", i)

        elif "by" in low and "report" in low:
            mapping.setdefault("by_report", i)

        elif "time" in low and "limited" in low:
            mapping.setdefault("time_limited", i)

        elif low == "limit":
            mapping.setdefault("limit_value", i)

        # ── prior authorization — multiple alias forms ──
        elif ("prior" in low and "authorization" in low) or low == "pa":
            mapping.setdefault("prior_authorization", i)

        else:
            # Unrecognized column — preserve under its original header text
            # so extra_fields can be built at extraction time.
            mapping[f"extra:{h}"] = i

    return mapping


# ─── Row validators ───────────────────────────────────────────────────────────

def _is_data_row_a_b(row: tuple, code_idx: int) -> bool:
    """Layout A/B: code column must start with a letter followed by 4 digits."""
    if code_idx >= len(row):
        return False
    val = row[code_idx]
    if val is None:
        return False
    return bool(_HCPCS_RE.match(str(val).strip()))


def _is_data_row_c(row: tuple, code_idx: int) -> bool:
    """Layout C: procedure column must be a positive integer."""
    if code_idx >= len(row):
        return False
    val = row[code_idx]
    if val is None:
        return False
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return val > 0 and val == int(val)
    return bool(re.match(r"^\d+$", str(val).strip()))


# ─── Public API ───────────────────────────────────────────────────────────────

def extract_fl_rows(
    file_path: str,
    fee_id: str,
    primary_fs: str,
    fs_segment: str,
    file_url: str,
    sheet_filter: list[str] | None = None,
) -> list[dict]:
    """
    Extract structured rows from a Florida fee schedule Excel workbook.

    Parameters
    ----------
    file_path   : absolute path to the .xlsx file
    fee_id      : e.g. 'CZ00073481'
    primary_fs  : fee schedule name row title from the AHCA page
    fs_segment  : individual segment being processed (e.g. 'Continence')
    file_url    : source download URL (stored for provenance)
    sheet_filter: when provided, only sheets whose name contains at least one
                  substring (case-insensitive) are processed.  Used by
                  FLStrategy._segment_to_sheet_filter().

    Returns
    -------
    List of dicts — one per data row — ready for bulk insert into
    dbo.fl_fee_schedule_data.  All keys match the column names of that table.
    """
    file_name = os.path.basename(file_path)
    results: list[dict] = []
    row_counter = 0

    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)

    try:
        for sheet_name in wb.sheetnames:
            # Skip metadata / reference sheets
            if _is_skip_sheet(sheet_name):
                continue

            # Apply caller-supplied sheet filter
            if sheet_filter is not None:
                low = sheet_name.lower()
                if not any(f.lower() in low for f in sheet_filter):
                    continue

            all_rows = list(wb[sheet_name].iter_rows(values_only=True))

            result = _find_header_row(all_rows)
            if result is None:
                continue

            hdr_idx, headers = result
            layout = _detect_layout([h for h in headers if h])
            if layout is None:
                continue

            col_map = _build_col_map(headers)
            code_idx = col_map.get("code")
            if code_idx is None:
                continue

            # Build a raw-row key list (non-empty header cells only)
            raw_keys = [(i, h) for i, h in enumerate(headers) if h]

            # Identify extra (unrecognized) columns for this sheet
            extra_col_items = [
                (v, k[len("extra:"):])   # (col_index, original_header_text)
                for k, v in col_map.items()
                if k.startswith("extra:")
            ]

            for rel_i, row in enumerate(all_rows[hdr_idx + 1:]):
                src_row = hdr_idx + rel_i + 2  # 1-based Excel row number

                if layout in ("A", "B"):
                    if not _is_data_row_a_b(row, code_idx):
                        continue
                else:
                    if not _is_data_row_c(row, code_idx):
                        continue

                row_counter += 1

                def get(field):
                    idx = col_map.get(field)
                    return row[idx] if idx is not None and idx < len(row) else None

                raw_row = {
                    h: _norm_text(row[i]) if i < len(row) else None
                    for i, h in raw_keys
                }

                # Collect any unrecognized columns into extra_fields
                extra_fields: dict[str, str] = {}
                for col_idx, col_header in extra_col_items:
                    val = _norm_text(row[col_idx]) if col_idx < len(row) else None
                    if val:
                        extra_fields[col_header] = val

                results.append({
                    # Provenance
                    "fee_id":              fee_id,
                    "primary_fs":          primary_fs,
                    "fs_segment":          fs_segment,
                    "file_name":           file_name,
                    "file_url":            file_url,
                    "sheet_name":          sheet_name,
                    "row_number":          row_counter,
                    "source_row_number":   src_row,
                    "layout_type":         layout,
                    # Shared identifiers
                    "code":                _clean_code(get("code")),
                    "modifier":            _norm_text(get("modifier")),
                    "age":                 _norm_text(get("age")),
                    # Rate columns
                    "maximum_rate":        _parse_decimal(get("maximum_rate")),
                    "fsi":                 _parse_decimal(get("fsi")),
                    "facility":            _parse_decimal(get("facility")),
                    "pci":                 _parse_decimal(get("pci")),
                    "tci":                 _parse_decimal(get("tci")),
                    # Layout A flags / values
                    "orthopedic_specialty": _norm_text(get("orthopedic_specialty")),
                    "rental_only":          _norm_text(get("rental_only")),
                    "rental_amount":        _parse_decimal(get("rental_amount")),
                    "daily_rental":         _norm_text(get("daily_rental")),
                    "units":                _parse_int(get("units")),
                    "manually_priced":      _norm_text(get("manually_priced")),
                    "bundled_code":         _norm_text(get("bundled_code")),
                    "by_report":            _norm_text(get("by_report")),
                    "time_limited":         _norm_text(get("time_limited")),
                    # Shared A/B/C
                    "prior_authorization":  _norm_text(get("prior_authorization")),
                    "limit_value":          _norm_text(get("limit_value")),
                    # Extra / future columns not in the known layout
                    "extra_fields":         json.dumps(extra_fields, ensure_ascii=False) if extra_fields else None,
                    # Full raw row for debugging
                    "raw_row":              json.dumps(raw_row, ensure_ascii=False),
                })
    finally:
        wb.close()

    return results


# ─── SOP / Notes extractor ───────────────────────────────────────────────────

# Sheet-name substrings that identify SOP/notes sheets (opposite of _SKIP_KEYWORDS
# used in extract_fl_rows — here we *only* want these sheets).
_SOP_KEYWORDS = ("notes", "information")


def extract_fl_sop_rules(
    file_path: str,
    fee_id: str,
    primary_fs: str,
    file_url: str,
) -> list[dict]:
    """
    Extract SOP rules from the notes / information sheets inside a FL workbook.

    Handles three formats automatically:
      Format DME   — 'Fee Schedule Information': Column Letter | Column Title | Details
      Format PRAC  — 'Practitioner Notes':       Number | Title | Details
                     (continuation lines appended to the previous rule)
      Format RAD   — '20xx Radiology Notes':     Title | Details  (no header row)

    Returns a list of dicts ready for bulk insert into dbo.fl_sop_rules.
    """
    file_name = os.path.basename(file_path)
    results: list[dict] = []

    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)

    try:
        for sheet_name in wb.sheetnames:
            if not any(kw in sheet_name.lower() for kw in _SOP_KEYWORDS):
                continue

            all_rows = [
                tuple(row)
                for row in wb[sheet_name].iter_rows(values_only=True)
            ]

            rules = _parse_sop_sheet(all_rows)
            for sort_i, rule in enumerate(rules):
                results.append({
                    "fee_id":       fee_id,
                    "primary_fs":   primary_fs,
                    "file_name":    file_name,
                    "file_url":     file_url,
                    "sheet_name":   sheet_name,
                    "rule_number":  rule.get("rule_number"),
                    "rule_title":   rule.get("rule_title"),
                    "rule_details": rule.get("rule_details"),
                    "sort_order":   sort_i + 1,
                })
    finally:
        wb.close()

    return results


def _parse_sop_sheet(all_rows: list[tuple]) -> list[dict]:
    """Detect format and dispatch to the correct parser."""
    for i, row in enumerate(all_rows[:20]):
        normed = [_norm_header(c) for c in row]
        lowers = {h.lower() for h in normed if h}
        if not lowers:
            continue
        if "column letter" in lowers or "column title" in lowers:
            return _parse_dme_info(all_rows[i + 1:])
        if "number" in lowers and "title" in lowers and "details" in lowers:
            return _parse_practitioner_notes(all_rows[i + 1:])

    # No structured header found → Radiology 2-column format
    return _parse_radiology_notes(all_rows)


def _parse_dme_info(data_rows: list[tuple]) -> list[dict]:
    """
    DME 'Fee Schedule Information' format:
      Column Letter (A-N) | Column Title | Details
    """
    rules = []
    for row in data_rows:
        cells = [_norm_text(c) for c in row] + [None, None, None]
        rule_num, rule_title, rule_details = cells[0], cells[1], cells[2]
        if not any([rule_num, rule_title, rule_details]):
            continue
        rules.append({
            "rule_number":  rule_num,
            "rule_title":   rule_title,
            "rule_details": rule_details,
        })
    return rules


def _parse_practitioner_notes(data_rows: list[tuple]) -> list[dict]:
    """
    Practitioner Notes format: Number | Title | Details.
    Rows without a numeric first cell are continuation lines appended to the
    previous rule's details with a newline separator.
    """
    rules: list[dict] = []
    current: dict | None = None

    for row in data_rows:
        cells = [_norm_text(c) for c in row] + [None, None, None]
        c0, c1, c2 = cells[0], cells[1], cells[2]

        if not any([c0, c1, c2]):
            continue

        # Main rule: first cell is a pure integer string
        if c0 and re.match(r"^\d+$", c0.strip()):
            current = {
                "rule_number":  c0.strip(),
                "rule_title":   c1,
                "rule_details": c2 or "",
            }
            rules.append(current)
        elif current is not None:
            # Continuation: merge all non-None cells into previous rule's details
            extra = " ".join(t for t in [c0, c1, c2] if t)
            if extra:
                sep = "\n" if current["rule_details"] else ""
                current["rule_details"] = current["rule_details"] + sep + extra

    return rules


def _parse_radiology_notes(all_rows: list[tuple]) -> list[dict]:
    """
    Radiology Notes format: Title | Details  (no header; skip single-cell rows).
    """
    rules = []
    for row in all_rows:
        non_none = [_norm_text(c) for c in row if _norm_text(c)]
        if len(non_none) < 2:
            continue  # title-only row (e.g. "Radiology Fee Schedule")
        rules.append({
            "rule_number":  None,
            "rule_title":   non_none[0],
            "rule_details": non_none[1],
        })
    return rules


"""
strategies/fl_strategy.py — Florida AHCA fee schedule scraper strategy.

Navigation flow (loaded from dbo.state_config):
  1. navigate_initial:
       a. Go to ahca.myflorida.com.
       b. Hover/click the "Medicaid" nav button to reveal the dropdown.
       c. Click "Go to Medicaid" (href /medicaid).
       d. On the Medicaid landing page, type "fee schedule" into the search bar
          and submit.
       e. From the search results, click the first link whose text contains
          "Provider Reimbursement Schedules" (Rule 59G-4.002 page).
       f. Store the URL of that landing page in self._fs_page_url.

  2. run_group:
       For each group the page navigates back to self._fs_page_url, finds the
       table row whose first-cell text matches primary_fs, collects all download
       links in the second cell, picks the newest Excel (or PDF) via
       classify_entries(), downloads it once per primary_fs group, then calls
       upload_excel_to_db() once per segment with the segment-specific
       sheet_filter so only the relevant tabs are loaded into the DB.

Page structure on Rule 59G-4.002 page:
  <table>
    <tr>
      <td>Practitioner Fee Schedule</td>
      <td>
        <a href="https://ahca.myflorida.com/content/download/.../2026 Practitioner Fee Schedule.xlsx">
          Updated XLS
        </a> January 1, 2026
        <a href="...2026 Practitioner Fee Schedule.pdf">Updated Fee Schedule</a> ...
        ...
      </td>
    </tr>
    ...
  </table>

  Each primary_fs row has multiple versioned links (Updated, Promulgated, archived).
  classify_entries() picks the latest Excel.

  The Excel workbook for some primary_fs values (e.g. DME) has multiple tabs,
  one per segment (e.g. "Continence", "Nutritional").  sheet_filter is used to
  scope the DB load to the matching tab(s) per segment.

State-specific parameters read from extra_config JSON column:
  search_term    -- term typed into AHCA search bar (default: "fee schedule")
  result_keyword -- substring identifying the correct search result
                    (default: "Provider Reimbursement Schedules")
"""

from __future__ import annotations

import logging
import os
from datetime import datetime
from urllib.parse import urljoin, urlparse

from playwright.sync_api import Page

from helpers import (
    classify_entries,
    filename_from_url,
    heading_to_folder,
    is_already_downloaded,
    is_excel_link,
    record_download,
    upload_fl_excel_to_db,
    upload_fl_sop_rules,
)
from strategies.base_strategy import BaseStrategy

log = logging.getLogger(__name__)


class FLStrategy(BaseStrategy):
    """Florida AHCA fee schedule scraper strategy."""

    def __init__(self, state_cfg: dict, conn):
        super().__init__(state_cfg, conn)
        self.root_url       = state_cfg["root_url"]
        self.search_term    = self.extra.get("search_term", "fee schedule")
        self.result_keyword = self.extra.get("result_keyword", "Provider Reimbursement Schedules")
        self._fs_page_url: str | None = None   # set by navigate_initial

    # ─── Initial navigation ──────────────────────────────────────────

    def navigate_initial(self, page: Page) -> None:
        """
        AHCA home → Medicaid nav → Go to Medicaid → search → click fee schedule result.
        Stores the landing page URL for reuse across groups.
        """
        log.info("[%s] Navigating to %s ...", self.state_abbr, self.root_url)
        page.goto(self.root_url, wait_until="domcontentloaded")
        page.wait_for_timeout(2000)

        # ── Step 1: open the Medicaid dropdown ──────────────────────
        log.info("Opening Medicaid nav dropdown ...")
        medicaid_btn = page.locator(
            "button:has-text('Medicaid'), "
            "a:has-text('Medicaid')"
        ).first
        medicaid_btn.click()
        page.wait_for_timeout(800)

        # ── Step 2: click "Go to Medicaid" ──────────────────────────
        log.info("Clicking 'Go to Medicaid' ...")
        go_medicaid = page.locator(
            "a:has-text('Go to Medicaid')"
        ).first
        go_medicaid.click()
        page.wait_for_load_state("domcontentloaded")
        page.wait_for_timeout(2000)
        log.info("Medicaid landing page: %s", page.url)

        # ── Step 3: search for "fee schedule" ───────────────────────
        log.info("Searching for '%s' ...", self.search_term)
        search_input = page.locator(
            "input[type='search'], "
            "input[name='q'], "
            "input[id*='search']"
        ).first
        search_input.click()
        search_input.fill(self.search_term)
        search_input.press("Enter")
        page.wait_for_load_state("domcontentloaded")
        page.wait_for_timeout(2000)
        log.info("Search results page: %s", page.url)

        # ── Step 4: click the first result containing result_keyword ─
        log.info("Looking for result containing '%s' ...", self.result_keyword)
        result_link = page.locator(f"a:has-text('{self.result_keyword}')").first
        if result_link.count() == 0:
            # fallback: scan all links
            all_links = page.locator("a[href]")
            found = False
            for i in range(all_links.count()):
                try:
                    a = all_links.nth(i)
                    txt = a.inner_text(timeout=3000).strip()
                    if self.result_keyword.lower() in txt.lower():
                        log.info("Found via scan: '%s'", txt)
                        a.click()
                        found = True
                        break
                except Exception:
                    continue
            if not found:
                raise RuntimeError(
                    f"Could not find a link containing '{self.result_keyword}' "
                    f"in search results. Current URL: {page.url}"
                )
        else:
            txt = result_link.inner_text(timeout=5000).strip()
            log.info("Clicking result: '%s'", txt)
            result_link.click()

        page.wait_for_load_state("domcontentloaded")
        page.wait_for_timeout(2000)
        self._fs_page_url = page.url
        log.info("Fee schedule page: %s", self._fs_page_url)

    # ─── Group processing ────────────────────────────────────────────

    def run_group(self, page: Page, group: dict) -> None:
        """
        For each primary_fs group:
          1. Navigate to the fee schedule page (reload on each group).
          2. Find the table row matching primary_fs.
          3. Collect all download links from that row.
          4. Pick the latest Excel (or PDF) via classify_entries().
          5. Download the file once.
          6. For each segment in the group, call upload_excel_to_db()
             with a sheet_filter so only the segment's tab(s) are loaded.
        """
        fee_id     = group["fee_id"]
        primary_fs = group["primary_fs"]
        segments   = group["segments"]
        log.info("  Segments: %s", segments)

        # Return to the fee schedule page for each group
        if self._fs_page_url:
            page.goto(self._fs_page_url, wait_until="domcontentloaded")
            page.wait_for_timeout(2000)

        entries = self._discover_download_links(page, primary_fs)
        if not entries:
            log.warning("No download links found for '%s' — skipping.", primary_fs)
            return

        to_download = classify_entries(entries)
        if not to_download:
            log.warning("No eligible entries after classification for '%s'.", primary_fs)
            return

        chosen = to_download[0]
        log.info("Selected: %s  (%s)",
                 chosen["label"], chosen.get("selection_reason", "latest"))

        # Build the download path at primary_fs level (shared across all segments)
        safe_fee_id  = fee_id.strip() or "unknown_fee_id"
        safe_primary = heading_to_folder(primary_fs) if primary_fs else "unknown_primary"
        group_dir    = os.path.join(self.download_root, safe_fee_id, safe_primary)
        os.makedirs(group_dir, exist_ok=True)

        file_url   = chosen["url"]
        file_label = chosen["label"]
        raw_href   = chosen.get("href", "")
        fname      = filename_from_url(file_url) or f"{safe_primary}_{datetime.now():%Y%m%d}.bin"
        local_path = os.path.join(group_dir, fname)

        # Check if already downloaded for ANY segment in this group
        already = any(
            is_already_downloaded(
                self.conn, self.state_abbr, fee_id, primary_fs, seg, file_url, fname
            )
            for seg in segments
        )
        if already:
            log.info("SKIP '%s' – already processed.", fname)
        else:
            log.info("Downloading %s -> %s", file_label, fname)
            try:
                # Dismiss any EULA modal left over from a previous download attempt
                self._accept_eula_if_present(page)
                with page.expect_download(timeout=self.timeout_ms) as dl_info:
                    if raw_href:
                        page.locator(f"a[href='{raw_href}']").first.click()
                    else:
                        page.goto(file_url, wait_until="commit")
                    # Handle EULA modal that may appear after the click
                    self._accept_eula_if_present(page)
                download = dl_info.value
                if download.failure():
                    log.error("Download failed: %s", download.failure())
                    return
                download.save_as(local_path)
                log.info("Saved %s (%s bytes).", fname,
                         f"{os.path.getsize(local_path):,}")
            except Exception as exc:
                log.error("Download error for '%s': %s", file_label, exc)
                return
        # ── SOP rules: extract notes sheet once per primary_fs group ───
        if is_excel_link(file_url) or fname.lower().endswith((".xlsx", ".xls")):
            try:
                upload_fl_sop_rules(
                    self.conn, self.state_abbr, local_path,
                    fee_id=fee_id, primary_fs=primary_fs, file_url=file_url,
                )
            except Exception as exc:
                log.warning("  Could not extract SOP rules: %s", exc)
        # ── Per-segment: load only the relevant sheets into DB ───────
        for segment in segments:
            log.info("  Processing segment: %s", segment)

            # Record the download against each segment
            record_download(
                self.conn, self.state_abbr,
                segment, file_label, file_url, fname, local_path,
                fee_id=fee_id, primary_fs=primary_fs,
                fs_segment=segment, direct_link=page.url,
            )

            if not (is_excel_link(file_url) or fname.lower().endswith((".xlsx", ".xls"))):
                log.info("  Non-Excel file – saved locally, DB parsing skipped.")
                continue

            # sheet_filter: the segment name itself (and any common abbreviation).
            # extract_fl_rows matches if the sheet name CONTAINS the filter word.
            sheet_filter = _segment_to_sheet_filter(segment)
            log.info("  sheet_filter for '%s': %s", segment, sheet_filter)
            try:
                upload_fl_excel_to_db(
                    self.conn, self.state_abbr,
                    fname, local_path,
                    fee_id=fee_id, primary_fs=primary_fs,
                    fs_segment=segment, file_url=file_url,
                    sheet_filter=sheet_filter,
                )
            except Exception as exc:
                log.warning("  Could not parse/upload Excel for segment '%s': %s",
                            segment, exc)

    # ─── Site-specific helpers ────────────────────────────────────────

    def _accept_eula_if_present(self, page: Page) -> None:
        """
        Handle the AHCA EULA (End User License Agreement) modal that appears
        when clicking CPT-licensed fee schedule files (e.g. Practitioner).

        Flow:
          1. Check if the overlay is visible.
          2. Scroll the scroll-container to the bottom (required to enable the checkbox).
          3. Check the 'I have read and agree' checkbox (#eula-agree-checkbox).
          4. Click the 'Accept' button (#eula-continue-btn).
        """
        overlay = page.locator("#eula-modal-overlay")
        try:
            # Give it a moment to appear after the click was intercepted
            overlay.wait_for(state="visible", timeout=3000)
        except Exception:
            return  # no modal, nothing to do

        log.info("EULA modal detected — accepting ...")

        # Scroll to bottom of the agreement text to enable the checkbox
        scroll_container = page.locator(".eula-modal__scroll-container")
        if scroll_container.count() > 0:
            page.evaluate(
                "el => el.scrollTop = el.scrollHeight",
                scroll_container.element_handle(),
            )
            page.wait_for_timeout(500)

        # Check the agreement checkbox
        checkbox = page.locator("#eula-agree-checkbox")
        if checkbox.count() > 0:
            page.evaluate(
                "el => { el.disabled = false; el.checked = true; el.dispatchEvent(new Event('change', {bubbles:true})); }",
                checkbox.element_handle(),
            )
            page.wait_for_timeout(300)

        # Enable and click the Accept button
        accept_btn = page.locator("#eula-continue-btn")
        if accept_btn.count() > 0:
            page.evaluate(
                "el => { el.disabled = false; }",
                accept_btn.element_handle(),
            )
            accept_btn.click()
            page.wait_for_timeout(500)
            log.info("EULA accepted.")
        else:
            log.warning("EULA accept button not found.")

    def _discover_download_links(self, page: Page, primary_fs: str) -> list[dict]:
        """
        Find the table row on the Rule 59G-4.002 page whose first cell matches
        primary_fs, then collect all <a href> download links from the second cell.

        The page structure is a plain <table> where:
          col 1 = fee schedule name  (e.g. "Practitioner Fee Schedule")
          col 2 = links + dates      (multiple versioned downloads)

        Each link text is descriptive: "Updated XLS", "Promulgated Fee Schedule",
        "Promulgated XLS", etc.  Dates appear as inline text after the links
        ("January 1, 2026").  classify_entries() picks the newest by date.
        """
        parsed = urlparse(page.url)
        domain = f"{parsed.scheme}://{parsed.netloc}"

        log.info("Looking for table row matching: %r", primary_fs)

        # Find all table rows
        rows = page.locator("table tr")
        count = rows.count()
        log.debug("Found %d <tr> elements on page.", count)

        target_row = None
        for i in range(count):
            try:
                row = rows.nth(i)
                cells = row.locator("td")
                if cells.count() < 2:
                    continue
                cell_text = cells.nth(0).inner_text(timeout=3000).strip()
                if primary_fs.lower() in cell_text.lower():
                    target_row = row
                    log.info("Matched row #%d: %r", i, cell_text[:80])
                    break
            except Exception:
                continue

        if target_row is None:
            log.warning("No table row found for '%s'.", primary_fs)
            return []

        # Collect all download links from the second cell
        link_cell = target_row.locator("td").nth(1)
        anchors   = link_cell.locator("a[href]")
        a_count   = anchors.count()
        log.info("Found %d link(s) in row for '%s'.", a_count, primary_fs)

        entries = []
        for i in range(a_count):
            try:
                anchor = anchors.nth(i)
                href   = anchor.get_attribute("href", timeout=3000) or ""
                label  = anchor.inner_text(timeout=3000).strip()
            except Exception:
                continue

            if not href:
                continue

            if href.startswith("http"):
                full_url = href
            elif href.startswith("/"):
                full_url = f"{domain}{href}"
            else:
                full_url = urljoin(page.url, href)

            is_download = full_url.lower().endswith(
                (".xlsx", ".xls", ".pdf", ".csv", ".zip")
            ) or "/content/download/" in full_url

            if not is_download:
                continue

            if not label:
                label = filename_from_url(full_url)

            log.info("    Found: %r  ->  %s", label, full_url)
            entries.append({"label": label, "url": full_url, "href": href})

        log.info("Found %d downloadable link(s) for '%s'.", len(entries), primary_fs)
        return entries


# ─── Sheet-filter helper ──────────────────────────────────────────────────────

# Maps segment names to the sheet-name substrings that identify their tabs.
# For most DME segments the sheet name IS the segment name (or a close prefix).
# Add entries here if the tab name differs significantly from the segment name.
_SHEET_FILTER_OVERRIDES: dict[str, list[str]] = {
    # DME / HL segments
    "Continence":                   ["Continence"],
    "Nutritional":                  ["Nutritional"],
    "Accessibility":                ["Accessibility"],
    "Respiratory":                  ["Respiratory"],
    "Orthotics-Prosthetics":        ["Orthotics", "Prosthetics"],
    "Specialized":                  ["Specialized"],
    "Surgically Implantable Devices": ["Surgically Implantable", "SID"],
    # Practitioner / Radiology – single data tab, no filter needed → None
    "Practitioner Fee Schedule":    None,
    "2026 Radiology":               None,
}


def _segment_to_sheet_filter(segment: str) -> list[str] | None:
    """
    Return a list of sheet-name substrings to pass as sheet_filter, or None
    to load all sheets.  Looks up overrides first, then falls back to using
    the segment name itself as a filter keyword.
    """
    if segment in _SHEET_FILTER_OVERRIDES:
        return _SHEET_FILTER_OVERRIDES[segment]
    # Generic fallback: use the first "word" of the segment that is long enough
    words = [w for w in segment.split() if len(w) > 4]
    if words:
        return [words[0]]
    return [segment]

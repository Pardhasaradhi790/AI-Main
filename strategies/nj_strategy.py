"""
strategies/nj_strategy.py — New Jersey NJMMIS fee schedule scraper strategy.

Navigation flow (loaded from dbo.state_config):
  1. navigate_initial: Go to njmmis.com → click 'Rate and Code Information'
     → accept the Terms of Use modal (checkbox + Continue button).
     The Rate Information page that loads contains all downloadable files;
     no further navigation is needed for any segment.
  2. run_group: Iterate over all segments for the group.  For each segment,
     _discover_download_links() finds the matching <li class="body"> element
     whose plain text contains the segment name, then collects only the
     download links (<a href="documentDownload.aspx?..."> ) inside that <li>.
     The latest file is selected by classify_entries() and downloaded by
     clicking the anchor element directly (page.expect_download + .click()),
     which carries the browser session/cookies so the server accepts the request.

Page structure on RateInformation.aspx:
  <li class="body">
    Procedure Master Listing - MCO Behavioral Health Integration
    <a href="documentDownload.aspx?document=MCOBHIPhase1...pdf">- CY2025</a>
  </li>

  The segment name is PLAIN TEXT inside the <li> — NOT inside the <a> tag.
  Link labels are generic (e.g. "- CY2025") and URLs use abbreviations
  (e.g. MCOBHIPhase1...), so keyword matching on labels/URLs does not work.
  Matching is done on the <li> text node instead.

State-specific parameters read from extra_config JSON column:
  terms_checkbox_id   -- id of the Terms of Use checkbox  (default: "chkbx")
  terms_button_id     -- id of the Continue button        (default: "agreedToTermsBtn")
"""

from __future__ import annotations

import logging
import os
from datetime import datetime
from urllib.parse import parse_qs, urljoin, urlparse

from playwright.sync_api import Page

from helpers import (
    classify_entries,
    filename_from_url,
    heading_to_folder,
    is_already_downloaded,
    is_excel_link,
    record_download,
    upload_excel_to_db,
)
from strategies.base_strategy import BaseStrategy

log = logging.getLogger(__name__)


class NJStrategy(BaseStrategy):
    """New Jersey NJMMIS fee schedule scraper strategy."""

    def __init__(self, state_cfg: dict, conn):
        super().__init__(state_cfg, conn)
        self.root_url = state_cfg["root_url"]

    # ─── Initial navigation ──────────────────────────────────────────

    def navigate_initial(self, page: Page) -> None:
        """Go to njmmis.com → Rate and Code Information → accept Terms of Use."""
        log.info("[%s] Navigating to %s ...", self.state_abbr, self.root_url)
        page.goto(self.root_url, wait_until="domcontentloaded")
        page.wait_for_timeout(3000)
        log.info("Root page loaded: %s", page.url)

        # Find the Rate and Code Information link
        rate_link = page.locator(
            "a:has-text('Rate and Code Information'), "
            "a:has-text('Rate & Code Information'), "
            "a:has-text('rate and code information'), "
            "a:has-text('Rate Information')"
        )

        if rate_link.count() == 0:
            # Fallback: scan all links for "rate" + "code"
            all_links = page.locator("a[href]")
            found = False
            for i in range(all_links.count()):
                try:
                    anchor = all_links.nth(i)
                    text   = anchor.inner_text(timeout=3000).strip().lower()
                    if "rate" in text and "code" in text:
                        log.info("Found link by fallback scan: '%s'", anchor.inner_text(timeout=3000).strip())
                        anchor.click()
                        found = True
                        break
                except Exception:
                    continue
            if not found:
                raise RuntimeError(
                    "Could not find 'Rate and Code Information' link on the root page. "
                    f"Current URL: {page.url}"
                )
        else:
            link_text = rate_link.first.inner_text(timeout=3000).strip()
            log.info("Found link: '%s' — clicking ...", link_text)
            rate_link.first.click()

        page.wait_for_load_state("domcontentloaded")
        page.wait_for_timeout(3000)
        log.info("Navigated to: %s", page.url)
        self._accept_terms_of_use(page)

    def _accept_terms_of_use(self, page: Page) -> None:
        """Accept the NJMMIS Terms of Use (checkbox + Continue button)."""
        checkbox_id = self.extra.get("terms_checkbox_id", "chkbx")
        button_id   = self.extra.get("terms_button_id", "agreedToTermsBtn")

        log.info("Checking for Terms of Use agreement ...")
        agree_checkbox = page.locator(
            f"input[type='checkbox']#{checkbox_id}, "
            "input[type='checkbox'][id*='chk'], "
            "input[type='checkbox'][id*='Agree'], "
            "input[type='checkbox'][name*='Agree']"
        )
        if agree_checkbox.count() > 0:
            log.info("Clicking 'I Agree' checkbox ...")
            agree_checkbox.first.check()
            page.wait_for_timeout(500)
        else:
            log.info("No Terms of Use checkbox found — may already be past it.")
            return

        continue_btn = page.locator(
            f"input#{button_id}, "
            "input[type='button'][value*='Continue'], "
            "input[type='submit'][value*='Continue'], "
            "input[type='submit'][value*='ACCEPT'], "
            "button:has-text('Continue'), "
            "button:has-text('Accept'), "
            "a:has-text('Continue')"
        )
        if continue_btn.count() > 0:
            log.info("Clicking 'Continue' button ...")
            continue_btn.first.click()
            page.wait_for_load_state("domcontentloaded")
            page.wait_for_timeout(3000)
            log.info("Landed on: %s", page.url)
        else:
            log.info("No Continue button found — already past Terms of Use.")

    # ─── Group processing ────────────────────────────────────────────

    def run_group(self, page: Page, group: dict) -> None:
        """
        Process all segments for this group.  NJ keeps a single page loaded
        throughout; no re-navigation is required per group.
        """
        fee_id     = group["fee_id"]
        primary_fs = group["primary_fs"]
        segments   = group["segments"]
        log.info("  Segments: %s", segments)

        for segment in segments:
            try:
                self._scrape_segment(
                    page,
                    fee_id=fee_id,
                    primary_fs=primary_fs,
                    fs_segment=segment,
                )
            except Exception as exc:
                log.error("Segment '%s' failed: %s", segment, exc)

    # ─── Site-specific helpers ────────────────────────────────────────

    def _discover_download_links(self, page: Page,
                                 primary_fs: str,
                                 fs_segment: str) -> list[dict]:
        """
        Collect downloadable links scoped to the <li class="body"> whose text
        contains the segment name.

        The NJMMIS page structure is:
            <li class="body">
              Procedure Master Listing - MCO Behavioral Health Integration
              <a href="documentDownload.aspx?document=MCOBHIPhase1...pdf">- CY2025</a>
            </li>

        The segment name appears as PLAIN TEXT inside the <li>, not in the link.
        Links in that <li> have generic labels like "- CY2025".
        We must scope the link collection to the matching <li> container.
        """
        parsed = urlparse(page.url)
        domain = f"{parsed.scheme}://{parsed.netloc}"

        # Build the full heading text as it appears on the page
        # e.g. "Procedure Master Listing - MCO Behavioral Health Integration"
        full_heading = f"{primary_fs} {fs_segment}".strip()
        log.info("Looking for <li> containing: %r", full_heading)

        # Find all <li class="body"> elements
        li_items = page.locator("li.body")
        count = li_items.count()
        log.debug("Found %d <li class='body'> elements on page.", count)

        target_li = None
        for i in range(count):
            try:
                li = li_items.nth(i)
                text = li.inner_text(timeout=3000)
                # Check if this <li> contains the segment name (case-insensitive)
                if fs_segment.lower() in text.lower():
                    target_li = li
                    log.info("Matched <li> #%d with text preview: %r", i,
                             text[:100].replace("\n", " "))
                    break
            except Exception:
                continue

        if target_li is None:
            log.warning("No <li class='body'> found containing %r — "
                        "falling back to full-page link scan.", fs_segment)
            # Fallback: return empty so _scrape_segment skips safely
            return []

        # Collect links from within the matched <li> only
        entries = []
        anchors = target_li.locator("a[href]")
        a_count = anchors.count()
        log.info("Found %d link(s) inside the matched <li>.", a_count)

        for i in range(a_count):
            try:
                anchor = anchors.nth(i)
                href   = anchor.get_attribute("href", timeout=3000) or ""
                label  = anchor.inner_text(timeout=3000).strip()
            except Exception:
                continue

            if not href:
                continue

            if href.startswith("/"):
                full_url = f"{domain}{href}"
            elif href.startswith("http"):
                full_url = href
            elif "documentDownload" in href or href.endswith((".xlsx", ".xls", ".pdf")):
                full_url = urljoin(page.url, href)
            else:
                continue

            is_download = (
                "documentDownload" in full_url
                or full_url.lower().endswith((".xlsx", ".xls", ".pdf", ".csv"))
            )
            if not is_download:
                continue

            if not label:
                label = filename_from_url(full_url)

            log.info("    Found: %r  ->  %s", label, full_url)
            entries.append({"label": label, "url": full_url, "href": href})

        log.info("Found %d downloadable link(s) for segment '%s'.", len(entries), fs_segment)
        return entries

    def _scrape_segment(self, page: Page, fee_id: str,
                        primary_fs: str, fs_segment: str) -> None:
        """Filter links, classify, download the latest eligible file."""
        log.info("=" * 60)
        log.info("  Segment: %s", fs_segment)
        log.info("  Fee ID: %s | Primary FS: %s", fee_id, primary_fs)
        log.info("=" * 60)

        entries = self._discover_download_links(page, primary_fs, fs_segment)
        if not entries:
            log.warning("No downloadable entries found for segment '%s' – skipping.", fs_segment)
            return

        to_download = classify_entries(entries)
        if not to_download:
            log.warning("No eligible entries after classification – skipping.")
            return

        chosen = to_download[0]
        log.info("%d file selected (%s).", len(to_download), chosen.get('selection_reason', 'latest'))

        safe_fee_id  = fee_id.strip() or "unknown_fee_id"
        safe_primary = heading_to_folder(primary_fs) if primary_fs else "unknown_primary"
        safe_segment = heading_to_folder(fs_segment) if fs_segment else "unknown_segment"
        section_dir  = os.path.join(self.download_root, safe_fee_id, safe_primary, safe_segment)
        os.makedirs(section_dir, exist_ok=True)

        downloaded_count = 0
        skipped_count    = 0

        for entry in to_download:
            file_url  = entry["url"]
            file_label = entry["label"]

            # NJMMIS uses documentDownload.aspx?document= URLs
            fname = filename_from_url(file_url)
            if not fname or fname == "documentDownload.aspx":
                parsed_url = urlparse(file_url)
                params     = parse_qs(parsed_url.query)
                doc_param  = params.get("document", [""])[0]
                fname = doc_param if doc_param else (
                    f"{heading_to_folder(fs_segment)}_{datetime.now():%Y%m%d}.bin"
                )

            local_path = os.path.join(section_dir, fname)

            if is_already_downloaded(
                self.conn, self.state_abbr, fee_id, primary_fs, fs_segment, file_url, fname
            ):
                log.info("SKIP %s – already processed for this segment.", file_label)
                skipped_count += 1
                continue

            date_str = f" ({entry['date_display']})" if entry.get("date_display") else ""
            log.info("Downloading %s%s -> %s", file_label, date_str, fname)

            try:
                raw_href = entry.get("href", "")
                with page.expect_download(timeout=self.timeout_ms) as dl_info:
                    page.locator(f"a[href='{raw_href}']").first.click()
                download = dl_info.value
                if download.failure():
                    log.error("Download failed: %s", download.failure())
                    continue
                download.save_as(local_path)
                log.info("Saved (%s bytes).", f"{os.path.getsize(local_path):,}")
            except Exception as exc:
                log.error("Download failed: %s", exc)
                continue

            if is_excel_link(file_url) or fname.lower().endswith((".xlsx", ".xls")):
                try:
                    upload_excel_to_db(
                        self.conn, self.state_abbr,
                        fs_segment, fname, local_path,
                        fee_id=fee_id, primary_fs=primary_fs,
                        fs_segment=fs_segment, file_url=file_url,
                    )
                except Exception as exc:
                    log.warning("Could not parse/upload Excel: %s", exc)
            else:
                log.info("Non-Excel file – saved locally, DB parsing skipped.")

            record_download(
                self.conn, self.state_abbr,
                fs_segment, file_label, file_url, fname, local_path,
                fee_id=fee_id, primary_fs=primary_fs,
                fs_segment=fs_segment, direct_link=page.url,
            )
            downloaded_count += 1

        log.info("Summary: %d downloaded, %d skipped.", downloaded_count, skipped_count)

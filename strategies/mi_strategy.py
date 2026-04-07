"""
strategies/mi_strategy.py — Michigan MDHHS fee schedule scraper strategy.

Navigation flow (loaded from dbo.state_config):
  1. navigate_initial: Go to michigan.gov → search for
     extra_config.search_term_1 (default: "mdhhs") → click first result
     → store MDHHS home URL.
  2. run_group: Return to MDHHS home → search for primary_fs → click
     billing result → discover wrapper-quicklist dropdowns → scrape each
     allowed segment.

State-specific parameters read from extra_config JSON column:
  search_term_1           -- first search term (default: "mdhhs")
  billing_url_keyword     -- substring that marks billing pages
                             (default: "billingreimbursement")
"""

from __future__ import annotations

import logging
import os
import re
from urllib.parse import urljoin, urlparse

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


class MIStrategy(BaseStrategy):
    """Michigan MDHHS fee schedule scraper strategy."""

    def __init__(self, state_cfg: dict, conn):
        super().__init__(state_cfg, conn)
        self.root_url         = state_cfg["root_url"]
        self.search_term_1    = self.extra.get("search_term_1", "mdhhs")
        self.billing_keyword  = self.extra.get("billing_url_keyword", "billingreimbursement")
        self._mdhhs_url: str | None = None  # set after navigate_initial

    # ─── Initial navigation ──────────────────────────────────────────

    def navigate_initial(self, page: Page) -> None:
        """Go to michigan.gov, search for 'mdhhs', land on MDHHS home page."""
        log.info("[%s] Navigating to %s ...", self.state_abbr, self.root_url)
        page.goto(self.root_url, wait_until="domcontentloaded")
        page.wait_for_timeout(2000)

        log.info("Searching for '%s' ...", self.search_term_1)
        search_button = page.locator(
            "button.header-search-button, button[aria-label*='Search'], "
            ".search-toggle, header button:has(svg)"
        )
        if search_button.count() > 0:
            search_button.first.click()
            page.wait_for_timeout(500)

        search_input = page.locator(
            "input[type='search'], input[name='q'], input.search-input, "
            "input[placeholder*='Search'], #search-input"
        ).first
        search_input.fill(self.search_term_1)
        search_input.press("Enter")
        page.wait_for_load_state("domcontentloaded")
        page.wait_for_timeout(3000)

        log.info("Clicking first search result ...")
        first_result = page.locator(
            ".CoveoResultLink, .search-results a, .result-link a, "
            f"a[href*='{self.search_term_1}']"
        ).first
        first_result.click()
        page.wait_for_load_state("domcontentloaded")
        page.wait_for_timeout(3000)
        self._mdhhs_url = page.url
        log.info("Landed on MDHHS home: %s", self._mdhhs_url)

    # ─── Group processing ────────────────────────────────────────────

    def run_group(self, page: Page, group: dict) -> None:
        """Return to MDHHS home, search primary_fs, scrape allowed segments."""
        fee_id          = group["fee_id"]
        primary_fs      = group["primary_fs"]
        allowed_segments = set(group["segments"])

        page.goto(self._mdhhs_url, wait_until="domcontentloaded")
        page.wait_for_timeout(1000)
        self._navigate_to_page_via_search(page, primary_fs)

        all_sections = self._discover_sections(page, allowed_segments)

        def _norm(s: str) -> str:
            return re.sub(r"\s+", " ", s.strip().lower())

        norm_allowed = {_norm(seg): seg for seg in allowed_segments}

        for sec in all_sections:
            matched_segment = norm_allowed.get(_norm(sec["heading"]))
            if matched_segment is None:
                log.info("SKIP '%s' – not in master segments.", sec['heading'])
                continue
            try:
                self._scrape_section(
                    page, sec["heading"], sec["folder"],
                    fee_id=fee_id, primary_fs=primary_fs,
                    fs_segment=matched_segment,
                    direct_link=page.url,
                    wrapper_index=sec.get("wrapper_index"),
                )
            except Exception as exc:
                log.error("Section '%s' failed: %s", sec['heading'], exc)

    # ─── Site-specific helpers ────────────────────────────────────────────────

    def _navigate_to_page_via_search(self, page: Page, search_term: str) -> None:
        """Search MDHHS site for search_term and click the matching billing result."""
        log.info("Searching MDHHS site for '%s' ...", search_term)
        search_button = page.locator(
            "button.header-search-button, button[aria-label*='Search'], "
            ".search-toggle, header button:has(svg)"
        )
        if search_button.count() > 0:
            search_button.first.click()
            page.wait_for_timeout(500)

        search_input = page.locator(
            "input[type='search'], input[name='q'], input.search-input, "
            "input[placeholder*='Search'], #search-input"
        ).first
        search_input.fill(search_term)
        search_input.press("Enter")
        page.wait_for_load_state("domcontentloaded")
        page.wait_for_timeout(5000)

        log.debug("Search URL: %s", page.url)
        all_links = page.locator("#content a[href]")
        link_count = all_links.count()
        log.debug("Found %d links in #content", link_count)

        all_link_data = []
        for i in range(link_count):
            txt  = all_links.nth(i).inner_text(timeout=3000).strip()
            href = all_links.nth(i).get_attribute("href") or ""
            if txt:
                log.debug("  [%d] %r  ->  %s", i, txt, href)
            all_link_data.append({"index": i, "text": txt, "href": href})

        matched_link = None
        st_lower = search_term.lower()
        billing_kw = self.billing_keyword

        def _text_match(txt_lower: str, exact: bool) -> bool:
            if exact:
                return txt_lower == st_lower
            return st_lower in txt_lower or txt_lower in st_lower

        # Priority order — billing URLs tried before non-billing
        fallback_chain = [
            ("exact text + billing",   True,  True),
            ("partial text + billing", False, True),
            ("any billing link",       None,  True),
            ("exact text",             True,  False),
            ("partial text",           False, False),
            ("any mdhhs link",         None,  False),
        ]
        for label, exact, require_billing in fallback_chain:
            if matched_link is not None:
                break
            for ld in all_link_data:
                txt, href = ld["text"], ld["href"]
                if not txt or not href.startswith("http"):
                    continue
                if exact is not None and not _text_match(txt.lower(), exact=exact):
                    continue
                if require_billing and billing_kw not in href:
                    continue
                if exact is None and "michigan.gov/mdhhs" not in href:
                    continue
                if exact is None and href.endswith((".pdf", ".dotx", ".docx")):
                    continue
                matched_link = all_links.nth(ld["index"])
                log.info("Matched (%s): %r -> %s", label, txt, href)
                break

        if matched_link is None:
            raise RuntimeError(
                f"Could not find a search result matching '{search_term}' on {page.url}"
            )

        log.info("Clicking matched search result ...")
        matched_link.click()
        page.wait_for_load_state("domcontentloaded")
        page.wait_for_timeout(3000)
        log.info("Landed on: %s", page.url)

    def _discover_sections(self, page: Page,
                           allowed_segments: set[str]) -> list[dict]:
        """
        Auto-discover fee-schedule dropdown sections (div.wrapper-quicklist).

        Handles three page layouts:
          A) Non-empty <h3> heading inside wrapper.
          B) Empty <h3>; name in nearest preceding <p><strong>.
          C) No heading; assigns from allowed_segments in order.

        Returns list of {'heading', 'folder', 'wrapper_index'}.
        """
        wrappers = page.locator("div.wrapper-quicklist")
        count    = wrappers.count()
        sections = []
        unnamed  = []

        for i in range(count):
            wrapper = wrappers.nth(i)
            h3      = wrapper.locator("h3")
            heading = ""
            if h3.count() > 0:
                heading = h3.first.inner_text().strip()

            if not heading:
                heading = wrapper.evaluate(
                    """el => {
                        let node = el.closest('.link-list-dropdown');
                        while (node) {
                            node = node.previousElementSibling;
                            if (!node) break;
                            const strong = node.querySelector('strong');
                            if (strong && strong.textContent.trim())
                                return strong.textContent.trim();
                        }
                        return '';
                    }"""
                )

            if heading:
                sections.append({
                    "heading":       heading,
                    "folder":        heading_to_folder(heading),
                    "wrapper_index": i,
                })
            else:
                unnamed.append(i)

        if unnamed and allowed_segments:
            unmatched = sorted(allowed_segments - {s["heading"] for s in sections})
            for idx, wrapper_i in enumerate(unnamed):
                seg_name = unmatched[idx] if idx < len(unmatched) else f"Unnamed Section {wrapper_i + 1}"
                sections.append({
                    "heading":       seg_name,
                    "folder":        heading_to_folder(seg_name),
                    "wrapper_index": wrapper_i,
                })
                log.info("Unnamed dropdown #%d assigned heading: '%s'", wrapper_i, seg_name)

        log.info("Discovered %d section(s): %s", len(sections), [s['heading'] for s in sections])
        return sections

    def _scrape_section(self, page: Page, section_heading: str, folder_name: str,
                        fee_id: str = "", primary_fs: str = "",
                        fs_segment: str = "", direct_link: str = "",
                        wrapper_index: int | None = None) -> None:
        """Open dropdown, collect links, download the latest eligible file."""
        log.info("=" * 60)
        log.info("  Section: %s", section_heading)
        log.info("=" * 60)

        parsed = urlparse(page.url)
        domain  = f"{parsed.scheme}://{parsed.netloc}"

        # Locate wrapper by index (preferred) or by h3 text (fallback)
        wrapper = None
        if wrapper_index is not None:
            all_wrappers = page.locator("div.wrapper-quicklist")
            if wrapper_index < all_wrappers.count():
                wrapper = all_wrappers.nth(wrapper_index)
        if wrapper is None:
            escaped = section_heading.replace("'", "\\'")
            h3_loc  = page.locator(f"div.link-list-dropdown h3:text-is('{escaped}')")
            if h3_loc.count() > 0:
                wrapper = h3_loc.locator(
                    "xpath=ancestor::div[contains(@class,'wrapper-quicklist')]"
                )
        if wrapper is None or wrapper.count() == 0:
            log.warning("Could not find dropdown for '%s' – skipping.", section_heading)
            return

        dd_button = wrapper.locator("button.dd-title-button")
        dd_button.scroll_into_view_if_needed()
        dd_button.click()
        page.wait_for_timeout(500)

        items = wrapper.locator("ul.dropdown li.link-list-dropdown-item a")
        count = items.count()
        log.info("Found %d dropdown item(s).", count)

        entries = []
        for i in range(count):
            anchor    = items.nth(i)
            label     = anchor.inner_text().strip()
            data_link = anchor.get_attribute("data-link") or ""
            if data_link:
                entries.append({"label": label, "url": urljoin(domain, data_link)})

        if not entries:
            log.warning("No downloadable entries found – skipping.")
            dd_button.click()
            return

        to_download = classify_entries(entries)
        if not to_download:
            log.warning("No downloadable entries – skipping.")
            dd_button.click()
            return

        chosen = to_download[0]
        log.info("%d file selected (%s).", len(to_download), chosen.get('selection_reason', 'latest'))

        safe_fee_id  = fee_id.strip() or "unknown_fee_id"
        safe_primary = heading_to_folder(primary_fs) if primary_fs else "unknown_primary"
        safe_segment = heading_to_folder(fs_segment) if fs_segment else folder_name
        section_dir  = os.path.join(self.download_root, safe_fee_id, safe_primary, safe_segment)
        os.makedirs(section_dir, exist_ok=True)

        downloaded_count = 0
        skipped_count    = 0

        for entry in to_download:
            file_url  = entry["url"]
            file_label = entry["label"]
            fname      = filename_from_url(file_url)
            local_path = os.path.join(section_dir, fname)

            if is_already_downloaded(
                self.conn, self.state_abbr, fee_id, primary_fs, fs_segment, file_url, fname
            ):
                log.info("SKIP %s – already processed for this segment.", file_label)
                skipped_count += 1
                continue

            date_str = f" ({entry['date_display']})" if entry.get("date_display") else ""
            log.info("Downloading %s%s -> %s", file_label, date_str, fname)
            response = page.request.get(file_url)
            if not response.ok:
                log.error("HTTP %d – skipping.", response.status)
                continue

            with open(local_path, "wb") as f:
                f.write(response.body())
            log.info("Saved (%s bytes).", f"{os.path.getsize(local_path):,}")

            if is_excel_link(file_url):
                try:
                    upload_excel_to_db(
                        self.conn, self.state_abbr,
                        section_heading, fname, local_path,
                        fee_id=fee_id, primary_fs=primary_fs,
                        fs_segment=fs_segment, file_url=file_url,
                    )
                except Exception as exc:
                    log.warning("Could not parse/upload Excel: %s", exc)
            else:
                log.info("PDF file – saved locally, DB parsing skipped.")

            record_download(
                self.conn, self.state_abbr,
                section_heading, file_label, file_url, fname, local_path,
                fee_id=fee_id, primary_fs=primary_fs,
                fs_segment=fs_segment, direct_link=direct_link,
            )
            downloaded_count += 1

        log.info("Summary: %d downloaded, %d skipped.", downloaded_count, skipped_count)
        dd_button.click()

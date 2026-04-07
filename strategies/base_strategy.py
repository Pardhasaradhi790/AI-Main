"""
strategies/base_strategy.py — Abstract base class for all state strategies.

Every state strategy must inherit from BaseStrategy and implement:
  - navigate_initial(page): one-time navigation from root URL to the fee
    schedule landing area (differs per state portal).
  - run_group(page, group): process one (fee_id, primary_fs, segments) group.

The base class provides the run() orchestration loop so each strategy
only needs to implement the two state-specific methods above.
"""

from __future__ import annotations

import logging
import os
from abc import ABC, abstractmethod

from playwright.sync_api import Page

log = logging.getLogger(__name__)


class BaseStrategy(ABC):
    """
    Abstract base for all fee-schedule scraper state strategies.

    Attributes loaded from dbo.state_config via state_cfg dict:
      state_abbr   -- two-letter abbreviation, e.g. 'MI', 'NJ'
      download_root -- local folder root for downloaded files
      timeout_ms   -- Playwright page timeout in milliseconds
      extra        -- dict of extra state-specific params from extra_config JSON column
    """

    def __init__(self, state_cfg: dict, conn):
        self.state_cfg   = state_cfg
        self.conn        = conn
        self.state_abbr  = state_cfg["state_abbr"]
        self.download_root = state_cfg["download_root"]
        self.timeout_ms  = state_cfg["timeout_ms"]
        self.extra       = state_cfg.get("extra_config", {})

    @abstractmethod
    def navigate_initial(self, page: Page) -> None:
        """
        Navigate from root_url to the main fee schedule area.
        Called once per state at the start of a run.
        """

    @abstractmethod
    def run_group(self, page: Page, group: dict) -> None:
        """
        Process one page group: navigate (if needed) and scrape all
        segments defined in group['segments'].

        group keys: fee_id, primary_fs, segments (list of str)
        """

    def run(self, page: Page, page_groups: list[dict]) -> None:
        """
        Main orchestration: ensure download root exists, navigate to
        the state portal, then iterate over every page group.
        """
        os.makedirs(self.download_root, exist_ok=True)

        log.info("Starting %s — %d page group(s)", self.state_abbr, len(page_groups))
        self.navigate_initial(page)

        for group in page_groups:
            fee_id    = group["fee_id"]
            primary_fs = group["primary_fs"]
            log.info("%s", "#" * 60)
            log.info("  [%s] Page group : %s", self.state_abbr, primary_fs)
            log.info("  Fee ID     : %s", fee_id)
            log.info("  Segments   : %s", group['segments'])
            log.info("%s", "#" * 60)
            try:
                self.run_group(page, group)
            except Exception as exc:
                log.error("Group '%s' failed: %s", primary_fs, exc)

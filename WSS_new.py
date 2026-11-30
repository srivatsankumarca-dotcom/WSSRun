from __future__ import annotations

import logging
import re
import sys
from datetime import date
from pathlib import Path

from playwright.sync_api import (
    Browser,
    BrowserContext,
    Page,
    Playwright,
    sync_playwright,
)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-8s | %(message)s",
)

log = logging.getLogger("rbi")

BASE_URL = (
    "https://data.rbi.org.in/"
    "#/dbie/reports/"
    "Publication/"
    "Time-Series%20Publications/"
    "Weekly%20Statistical%20Supplement"
)

BASE_REPORTS = [
    (1, "Reserve Bank of India - Liabilities and Assets"),
    (2, "Foreign Exchange Reserves - Weekly"),
    (3, "Cash Balances of Scheduled Commercial Banks (excluding Regional Rural Banks) with Reserve Bank of India"),
    (4, "Scheduled Commercial Banks - Business in India"),
    (5, "Ratios and Rates"),
    (6, "Money Stock : Components and Sources"),
    (7, "Reserve Money : Components and Sources"),
    (8, "Liquidity Operations by RBI"),
    (9, "Major Price Indices"),
    # FIX: previous version had a typo here ("Certificate of  posit"), so the
    # text locator never matched the listing and table 10 always failed.
    (10, "Certificates of Deposit"),
    (11, "Commercial Paper"),
    (12, "Average Daily Turnover in Select Money Markets"),
    (13, "Government of India : Treasury Bills Outstanding"),
    (14, "Market Borrowings by the Government of India and State Governments"),
]

FOREX_URL = (
    "https://data.rbi.org.in/"
    "#/dbie/reports/Statistics/Financial%20Market/Forex%20Market"
)

FOREX_REPORTS = [
    (15, "Sale/ Purchase of U.S. Dollar by the RBI"),
]

GSEC_URL = (
    "https://data.rbi.org.in/"
    "#/dbie/reports/Statistics/Financial%20Market/Government%20Securities%20Market"
)

GSEC_REPORTS = [
    (16, "Ownership of Central and State Government Securities"),
    (17, "Details of State Governments Market Borrowings"),
    (18, "Details of Central Government Market Borrowings"),
]

HANDBOOK_URL = (
    "https://data.rbi.org.in/"
    "#/dbie/reports/Publication/Time-Series%20Publications/"
    "Handbook%20of%20Statistics%20on%20the%20Indian%20Economy/"
    "PART%20II%20:%20QUARTERLY%2F%20MONTHLY%20SERIES/MONEY%20AND%20BANKING"
)

HANDBOOK_REPORTS = [
    (19, "Deployment of Bank Credit by Major Sectors"),
    (20, "Industry - Wise Deployment of Bank Credit"),
]

# Each entry is (url, list_of_(table_no, report_name)). bootstrap() opens
# each url in turn and downloads every report listed for it.
SOURCES = [
    (BASE_URL, BASE_REPORTS),
    (FOREX_URL, FOREX_REPORTS),
    (GSEC_URL, GSEC_REPORTS),
    (HANDBOOK_URL, HANDBOOK_REPORTS),
]

# Output file names (without extension) as per filedeatils.xlsx.
# The extension is taken from the downloaded file itself (normally .xlsx).
# Tables not listed here (16-20) fall back to the old "NN_Report_Name" style.
FILE_NAMES = {
    1: "WSS Table No. 01 _ Reserve Bank of India - Liabilities and Assets",
    2: "WSS Table No. 02 _ Foreign Exchange Reserves - Weekly",
    3: "WSS Table No. 03 _ Cash Balances of Scheduled Commercial Banks (excluding Regional Rural Banks) with Reserve Bank of India",
    4: "WSS Table No. 04 _ Scheduled Commercial Banks - Business in India_SBDMS",
    5: "WSS Table No. 05 _ Ratios and Rates",
    6: "WSS Table No. 06 _ Money Stock _ Components and Sources",
    7: "WSS Table No. 07 _ Reserve Money _ Components and Sources",
    8: "WSS Table No. 08 _ Liquidity Operations by RBI",
    9: "WSS Table No. 09 _ Major Price Indices",
    10: "WSS Table No. 10 _ Certificates of Deposit",
    11: "WSS Table No. 11 _ Commercial Paper",
    12: "WSS Table No. 12 _ Average Daily Turnover in Select Money Markets",
    13: "WSS Table No. 13 _ Government of India _ Treasury Bills Outstanding",
    14: "WSS Table No. 14 _ Market Borrowings by the Government of India and State Governments",
    15: "RBIB Table No. 4 Sale Purchase of U.S. Dollar by the RBI",
}

# Fallback regex patterns used only if the exact report title is not found
# on the listing page (guards against small wording changes on DBIE, e.g.
# "Certificate of Deposit" vs "Certificates of Deposit").
REPORT_ALIASES = {
    10: r"Certificates?\s+of\s+Deposits?",
}

DOWNLOAD_DIR = Path("downloads") / date.today().isoformat()
HEADLESS = False
DEFAULT_TIMEOUT = 60000
EXACT_MATCH_TIMEOUT = 20000  # ms to wait for the exact title before trying aliases


def sniff_extension(path) -> str:
    try:
        with open(path, "rb") as f:
            head = f.read(8)
    except (OSError, TypeError):
        return ".xlsx"

    if head[:4] == b"PK\x03\x04":
        return ".xlsx"
    if head[:4] == b"%PDF":
        return ".pdf"
    if head[:2] == b"\xd0\xcf":
        return ".xls"
    return ".xlsx"


def output_stem(table_no, report_name) -> str:
    """Target file name (no extension) for a table, per filedeatils.xlsx."""
    name = FILE_NAMES.get(table_no)
    if name:
        # Strip only characters Windows forbids in file names.
        return re.sub(r'[<>:"/\\|?*]', "_", name).strip()
    safe_name = re.sub(r"[^\w\- ]", "_", report_name).strip().replace(" ", "_")[:80]
    return f"{table_no:02d}_{safe_name}"


class RBIDownloader:
    def __init__(self, only_tables: set[int] | None = None):
        self.playwright: Playwright | None = None
        self.browser: Browser | None = None
        self.context: BrowserContext | None = None
        self.page: Page | None = None
        self.only_tables = only_tables

    def start(self):
        self.playwright = sync_playwright().start()

        self.browser = self.playwright.chromium.launch(
            headless=HEADLESS,
            slow_mo=150,
        )

        self.context = self.browser.new_context(
            accept_downloads=True,
            viewport={"width": 1600, "height": 950},
        )
        self.context.set_default_timeout(DEFAULT_TIMEOUT)
        self.page = self.context.new_page()

    def stop(self):
        if self.context:
            self.context.close()
        if self.browser:
            self.browser.close()
        if self.playwright:
            self.playwright.stop()

    def open_site(self, url):
        log.info(f"Opening {url}")
        self.page.goto(url, wait_until="domcontentloaded")
        self.page.wait_for_load_state("networkidle")
        log.info(self.page.url)

    def wait_for_angular(self):
        log.info("Waiting for Angular...")
        self.page.wait_for_timeout(5000)
        self.page.wait_for_load_state("networkidle")

    def reload_listing(self):
        log.info("Reloading listing page...")
        self.page.reload(wait_until="domcontentloaded")
        self.wait_for_angular()

    def find_report_link(self, table_no, report_name):
        """Locate the report link on the listing page: exact title first,
        then the regex alias (if any) for that table."""
        report = self.page.locator(f"text={report_name}").first
        try:
            report.wait_for(state="visible", timeout=EXACT_MATCH_TIMEOUT)
            return report
        except Exception:
            pattern = REPORT_ALIASES.get(table_no)
            if not pattern:
                raise
            log.info(
                f"[{table_no}] Exact title not found, trying alias pattern: {pattern}"
            )

        report = self.page.get_by_text(re.compile(pattern, re.IGNORECASE)).first
        report.scroll_into_view_if_needed()
        report.wait_for(state="visible")
        log.info(f"[{table_no}] Matched listing entry: {report.inner_text().strip()}")
        return report

    def download_report(self, table_no, report_name):
        log.info(f"[{table_no}] Finding report: {report_name}")

        report = self.find_report_link(table_no, report_name)

        log.info(f"[{table_no}] Opening report...")

        with self.context.expect_page() as new_page_info:
            report.click()

        report_page = new_page_info.value
        report_page.wait_for_load_state("domcontentloaded")
        report_page.wait_for_load_state("networkidle")

        self.page = report_page
        log.info(f"[{table_no}] Switched to report page: {self.page.url}")

        self.page.wait_for_timeout(26000)

        frame = self.page.frame_locator("#openDocChildFrame")

        log.info(f"[{table_no}] Waiting for report toolbar...")

        toolbar_export = frame.locator("button[title='Export (Ctrl+E)']")
        toolbar_export.wait_for(timeout=120000)

        log.info(f"[{table_no}] Clicking toolbar Export...")
        toolbar_export.click()

        excel_option = frame.locator(
            "span.sapWiseExportMasterTitle",
            has_text="Excel",
        )
        excel_option.wait_for(timeout=30000)

        log.info(f"[{table_no}] Selecting Excel...")
        excel_option.click()

        # Some reports (e.g. 3 and 5) require "All reports" to be selected
        # in the export dialog before clicking Export.
        try:
            row = frame.locator("tr:has-text('All reports')").first
            row.wait_for(state="visible", timeout=10000)

            clicked = False

            checkbox = row.locator("input[type='checkbox']").first
            if checkbox.count():
                try:
                    if not checkbox.is_checked():
                        checkbox.check(force=True)
                        log.info(f"[{table_no}] Checked HTML checkbox.")
                    else:
                        log.info(f"[{table_no}] Already checked.")
                    clicked = True
                except Exception:
                    pass

            if not clicked:
                sap_checkbox = row.locator(".sapMCb,.sapMCbBg").first
                if sap_checkbox.count():
                    try:
                        sap_checkbox.click(force=True)
                        log.info(f"[{table_no}] Clicked SAP checkbox.")
                        clicked = True
                    except Exception:
                        pass

            if not clicked:
                try:
                    row.locator("td").first.click(force=True)
                    log.info(f"[{table_no}] Clicked first cell.")
                    clicked = True
                except Exception:
                    pass

            if not clicked:
                row.click(force=True)
                log.info(f"[{table_no}] Clicked row.")

            self.page.wait_for_timeout(750)

        except Exception as e:
            log.info(f"[{table_no}] 'All reports' row not found: {e}")

        popup_export = frame.get_by_role("button", name="Export", exact=True).last
        popup_export.wait_for(state="visible")
        popup_export.scroll_into_view_if_needed()

        self.page.wait_for_timeout(1000)
        log.info(f"[{table_no}] Clicking popup Export...")

        def try_download(trigger, label, wait_ms=15000):
            log.info(f"[{table_no}] Attempting export via: {label}")
            try:
                with self.page.expect_download(timeout=wait_ms) as dl_info:
                    trigger()
                log.info(f"[{table_no}]   -> '{label}' triggered the download.")
                return dl_info.value
            except Exception:
                log.info(f"[{table_no}]   -> '{label}' did not trigger a download.")
                return None

        download = None

        if download is None:
            download = try_download(
                lambda: popup_export.click(force=True, timeout=10000),
                "force click",
            )

        if download is None:
            download = try_download(
                lambda: (popup_export.focus(), self.page.keyboard.press("Enter")),
                "keyboard enter",
            )

        if download is None:
            download = try_download(
                lambda: popup_export.dblclick(force=True, timeout=10000),
                "double click",
            )

        if download is None:
            raise Exception(
                f"[{table_no}] Could not trigger the export download after "
                "trying force click, keyboard Enter, and double-click."
            )

        DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)

        tmp_path = download.path()
        ext = sniff_extension(tmp_path)

        out_path = DOWNLOAD_DIR / f"{output_stem(table_no, report_name)}{ext}"

        # Fixed names are the contract for downstream loaders, so a same-day
        # re-run replaces the earlier file rather than creating "_1" copies.
        if out_path.exists():
            log.info(f"[{table_no}] Overwriting existing file {out_path}")
            out_path.unlink()

        download.save_as(out_path)
        log.info(f"[{table_no}] Saved download to {out_path}")

        report_page.close()

    def bootstrap(self):
        self.start()
        results = []

        main_page = self.page  # the original tab created in start(); never closed

        try:
            for url, reports in SOURCES:

                if self.only_tables:
                    reports = [r for r in reports if r[0] in self.only_tables]
                    if not reports:
                        continue

                # self.page may be left pointing at a closed report tab from
                # the previous source's last download - always reset to the
                # persistent main tab before navigating to a new source.
                self.page = main_page

                self.open_site(url)
                self.wait_for_angular()
                self.reload_listing()

                listing_page = self.page

                for table_no, report_name in reports:
                    self.page = listing_page
                    self.reload_listing()

                    try:
                        self.download_report(table_no, report_name)
                        results.append((table_no, report_name, True, None))
                    except Exception as e:
                        log.error(f"[{table_no}] FAILED - {report_name}: {e}")
                        results.append((table_no, report_name, False, str(e)))

                        for p in list(self.context.pages):
                            if p != listing_page:
                                try:
                                    p.close()
                                except Exception:
                                    pass

                    listing_page.wait_for_timeout(3000)

        finally:
            self.stop()

        log.info("\nSummary")
        for table_no, report_name, ok, err in results:
            status = "OK" if ok else f"FAILED ({err})"
            log.info(f"  [{table_no:02d}] {report_name}: {status}")


if __name__ == "__main__":
    # Optional: pass table numbers to download only those, e.g.
    #   python WSS_new.py 10        -> Certificates of Deposit only
    #   python WSS_new.py 10 11     -> CD and CP
    # With no arguments, all 20 reports are downloaded as before.
    only = {int(a) for a in sys.argv[1:] if a.isdigit()} or None
    downloader = RBIDownloader(only_tables=only)
    downloader.bootstrap()

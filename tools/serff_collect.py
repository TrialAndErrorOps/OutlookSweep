from __future__ import annotations

import calendar
import csv
import hashlib
import json
import os
import re
import shutil
import sys
import time
import zipfile
from collections import Counter, defaultdict
from dataclasses import dataclass, asdict
from datetime import date, datetime
from pathlib import Path
from typing import Any

from playwright.sync_api import Page, TimeoutError as PlaywrightTimeoutError, sync_playwright

PORTAL = "https://serff-sfa.naic.org/serff/sfa/home/KS"
SEARCH_URL = "https://serff-sfa.naic.org/serff/sfa/search/filingSearch.xhtml"
DETAIL_URL = "https://serff-sfa.naic.org/serff/sfa/search/filingSummary.xhtml?filingId={filing_id}"
OUT = Path(os.environ.get("SERFF_OUTPUT", "serff_output"))
MODE = os.environ.get("SERFF_MODE", "scan").strip().lower()
CANDIDATE_TARGET = int(os.environ.get("SERFF_CANDIDATE_TARGET", "50"))
START_YEAR = int(os.environ.get("SERFF_START_YEAR", "2012"))
CURRENT_DATE = date.fromisoformat(os.environ.get("SERFF_CURRENT_DATE", "2026-08-23"))

OUT.mkdir(parents=True, exist_ok=True)


def log(message: str) -> None:
    stamp = datetime.utcnow().strftime("%H:%M:%S")
    line = f"[{stamp}Z] {message}"
    print(line, flush=True)
    with (OUT / "collector.log").open("a", encoding="utf-8") as fh:
        fh.write(line + "\n")


def clean(text: str | None) -> str:
    return re.sub(r"\s+", " ", text or "").strip()


def normalized_status(text: str) -> str:
    return clean(text).lower().replace("–", "-").replace("—", "-")


def is_adverse_status(text: str) -> bool:
    value = normalized_status(text)
    adverse = any(term in value for term in ("disapproved", "rejected", "denied"))
    excluded = any(term in value for term in ("withdrawn", "abrogated", "no action", "approved"))
    return adverse and not excluded


def month_windows_descending(current: date, start_year: int):
    year, month = current.year, current.month
    while year >= start_year:
        first = date(year, month, 1)
        last_day = calendar.monthrange(year, month)[1]
        last = min(current, date(year, month, last_day)) if year == current.year and month == current.month else date(year, month, last_day)
        yield first, last
        month -= 1
        if month == 0:
            month = 12
            year -= 1


@dataclass
class FilingRow:
    company: str
    naic: str
    product: str
    subtype: str
    filing_type: str
    filing_status: str
    tracking: str
    business_type: str
    disposition_window_start: str
    disposition_window_end: str

    @property
    def filing_id(self) -> str:
        return self.tracking.rsplit("-", 1)[-1]


def start_session(page: Page) -> None:
    log("Opening Kansas SERFF Filing Access")
    page.goto(PORTAL, wait_until="domcontentloaded", timeout=90_000)
    page.wait_for_timeout(1_500)
    page.get_by_text("Begin Search", exact=False).first.click(timeout=30_000)
    page.wait_for_load_state("domcontentloaded", timeout=60_000)
    page.get_by_text("Accept", exact=True).first.click(timeout=30_000)
    page.wait_for_load_state("domcontentloaded", timeout=60_000)
    page.wait_for_timeout(1_000)
    page.locator("#simpleSearch\\:businessType_input").wait_for(timeout=30_000)


def open_search(page: Page) -> None:
    page.goto(SEARCH_URL, wait_until="domcontentloaded", timeout=90_000)
    page.wait_for_timeout(700)
    page.locator("#simpleSearch\\:businessType_input").wait_for(timeout=30_000)


def parse_results_page(page: Page, business_type: str, window_start: date, window_end: date) -> list[FilingRow]:
    rows: list[FilingRow] = []
    table = page.locator("[id$='filingTable']").first
    if table.count() == 0:
        return rows
    for tr in table.locator("tbody tr").all():
        cells = [clean(td.inner_text()) for td in tr.locator("td").all()]
        if len(cells) < 7:
            continue
        rows.append(
            FilingRow(
                company=cells[0],
                naic=cells[1],
                product=cells[2],
                subtype=cells[3],
                filing_type=cells[4],
                filing_status=cells[5],
                tracking=cells[6],
                business_type=business_type,
                disposition_window_start=window_start.isoformat(),
                disposition_window_end=window_end.isoformat(),
            )
        )
    return rows


def search_window(page: Page, business_type: str, window_start: date, window_end: date) -> tuple[list[FilingRow], Counter[str]]:
    open_search(page)
    page.locator("#simpleSearch\\:businessType_input").select_option(business_type)
    page.wait_for_timeout(650)
    page.locator("#simpleSearch\\:dispositionStartDate_input").fill(window_start.strftime("%m/%d/%Y"))
    page.locator("#simpleSearch\\:dispositionEndDate_input").fill(window_end.strftime("%m/%d/%Y"))
    page.locator("#simpleSearch\\:saveBtn").click(timeout=30_000)
    page.wait_for_url("**/filingSearchResults.xhtml", timeout=120_000)
    page.wait_for_timeout(1_200)

    body_text = clean(page.locator("body").inner_text())
    if "No records" in body_text or "No filings" in body_text:
        return [], Counter()

    table = page.locator("[id$='filingTable']").first
    try:
        table.wait_for(state="visible", timeout=30_000)
    except PlaywrightTimeoutError:
        return [], Counter()

    rpp = page.locator(".ui-paginator-rpp-options").first
    if rpp.count():
        try:
            rpp.select_option("100")
            page.wait_for_timeout(1_300)
        except Exception as exc:
            log(f"Rows-per-page selector warning: {exc}")

    all_rows: list[FilingRow] = []
    statuses: Counter[str] = Counter()
    seen_page_signatures: set[str] = set()
    page_number = 0
    while True:
        page_number += 1
        current = parse_results_page(page, business_type, window_start, window_end)
        signature = "|".join(r.tracking for r in current[:3]) + f"::{len(current)}"
        if signature in seen_page_signatures:
            log(f"Pagination repeated at page {page_number}; stopping this window")
            break
        seen_page_signatures.add(signature)
        all_rows.extend(current)
        statuses.update(r.filing_status for r in current)

        next_button = page.locator(".ui-paginator-next").first
        if next_button.count() == 0:
            break
        classes = next_button.get_attribute("class") or ""
        aria_disabled = next_button.get_attribute("aria-disabled") or ""
        if "ui-state-disabled" in classes or aria_disabled.lower() == "true":
            break
        previous_first = current[0].tracking if current else ""
        next_button.click(timeout=30_000)
        try:
            page.wait_for_function(
                """prev => {
                  const table = document.querySelector('[id$="filingTable"]');
                  if (!table) return false;
                  const cells = table.querySelectorAll('tbody tr:first-child td');
                  return cells.length >= 7 && (cells[6].innerText || '').trim() !== prev;
                }""",
                arg=previous_first,
                timeout=30_000,
            )
        except PlaywrightTimeoutError:
            page.wait_for_timeout(1_000)
        if page_number >= 100:
            log("Safety stop: 100 result pages in one monthly window")
            break
    return all_rows, statuses


def write_scan(candidates: list[FilingRow], status_counts: Counter[str], scanned_windows: list[dict[str, Any]]) -> None:
    payload = {
        "generated_utc": datetime.utcnow().isoformat() + "Z",
        "portal": PORTAL,
        "inclusion_logic": "Filing status contains disapproved, rejected, or denied; excludes approved, withdrawn, abrogated, and no-action outcomes. Detail-page verification is required before inclusion.",
        "candidate_count": len(candidates),
        "status_counts": dict(status_counts.most_common()),
        "scanned_windows": scanned_windows,
        "candidates": [asdict(row) | {"filing_id": row.filing_id} for row in candidates],
    }
    (OUT / "candidate_scan.json").write_text(json.dumps(payload, indent=2), encoding="utf-8")
    with (OUT / "candidate_scan.csv").open("w", encoding="utf-8", newline="") as fh:
        writer = csv.DictWriter(fh, fieldnames=list(asdict(candidates[0]).keys()) + ["filing_id"] if candidates else ["tracking"])
        writer.writeheader()
        for row in candidates:
            writer.writerow(asdict(row) | {"filing_id": row.filing_id})


def run_scan(page: Page) -> list[FilingRow]:
    candidate_by_tracking: dict[str, FilingRow] = {}
    status_counts: Counter[str] = Counter()
    scanned_windows: list[dict[str, Any]] = []

    for window_start, window_end in month_windows_descending(CURRENT_DATE, START_YEAR):
        for business_type in ("P", "L"):
            try:
                rows, statuses = search_window(page, business_type, window_start, window_end)
            except Exception as exc:
                log(f"ERROR {business_type} {window_start}..{window_end}: {type(exc).__name__}: {exc}")
                scanned_windows.append({
                    "business_type": business_type,
                    "start": window_start.isoformat(),
                    "end": window_end.isoformat(),
                    "error": f"{type(exc).__name__}: {exc}",
                })
                start_session(page)
                continue
            status_counts.update(statuses)
            adverse = [row for row in rows if is_adverse_status(row.filing_status)]
            for row in adverse:
                candidate_by_tracking.setdefault(row.tracking, row)
            scanned_windows.append({
                "business_type": business_type,
                "start": window_start.isoformat(),
                "end": window_end.isoformat(),
                "rows": len(rows),
                "adverse_rows": len(adverse),
            })
            log(
                f"{window_start:%Y-%m} {business_type}: {len(rows)} filings, "
                f"{len(adverse)} adverse, {len(candidate_by_tracking)} unique candidates total"
            )
            write_scan(list(candidate_by_tracking.values()), status_counts, scanned_windows)
        if len(candidate_by_tracking) >= CANDIDATE_TARGET:
            break

    candidates = list(candidate_by_tracking.values())
    candidates.sort(key=lambda r: (r.disposition_window_end, r.business_type, r.tracking), reverse=True)
    write_scan(candidates, status_counts, scanned_windows)
    return candidates


def main() -> int:
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(
            accept_downloads=True,
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/151.0.0.0 Safari/537.36",
            viewport={"width": 1600, "height": 1000},
        )
        page = context.new_page()
        page.set_default_timeout(45_000)
        start_session(page)
        candidates = run_scan(page)
        log(f"Scan complete: {len(candidates)} unique adverse candidates")
        browser.close()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

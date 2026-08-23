from __future__ import annotations

import csv
import json
import re
from collections import Counter
from dataclasses import asdict
from datetime import datetime
from pathlib import Path
from typing import Any

from playwright.sync_api import sync_playwright

import serff_collect as sc

OUT = sc.OUT


def clean(text: str | None) -> str:
    return sc.clean(text)


def extract_detail_fields(body: str) -> dict[str, str]:
    fields: dict[str, str] = {}
    patterns = {
        "tracking_from_detail": r"SERFF Tracking Number\s+([^\s]+)",
        "filing_status_from_detail": r"Filing Status\s+(.+?)\s+State Tracking Number",
        "disposition_status": r"Disposition Status\s+(.+?)\s+Disposition Date",
        "disposition_date": r"Disposition Date\s+([0-9]{1,2}/[0-9]{1,2}/[0-9]{4})",
        "filing_submitted_date": r"Filing Submitted Date\s+([0-9]{1,2}/[0-9]{1,2}/[0-9]{4})",
    }
    for key, pattern in patterns.items():
        m = re.search(pattern, body, flags=re.IGNORECASE | re.DOTALL)
        fields[key] = clean(m.group(1)) if m else ""
    return fields


def table_snapshot(page) -> list[dict[str, Any]]:
    return page.evaluate(
        """
        () => {
          const clean = s => (s || '').replace(/\\s+/g, ' ').trim();
          return [...document.querySelectorAll('table')].map(t => ({
            id: t.id || '',
            headings: [...t.querySelectorAll('thead th')].map(th => clean(th.textContent)),
            rows: [...t.querySelectorAll('tbody tr')].map(tr => [...tr.querySelectorAll(':scope > td')].map(td => clean(td.textContent)))
          }));
        }
        """
    )


def row_dicts(table: dict[str, Any]) -> list[dict[str, str]]:
    headings = table.get("headings") or []
    out: list[dict[str, str]] = []
    for cells in table.get("rows") or []:
        if headings and len(cells) >= min(2, len(headings)):
            record = {headings[i] if i < len(headings) and headings[i] else f"column_{i+1}": cell for i, cell in enumerate(cells)}
            out.append(record)
    return out


def inspect_candidate(page, candidate: sc.FilingRow) -> dict[str, Any]:
    url = sc.DETAIL_URL.format(filing_id=candidate.filing_id)
    page.goto(url, wait_until="domcontentloaded", timeout=90_000)
    page.wait_for_timeout(1_000)
    body = clean(page.locator("body").inner_text())
    fields = extract_detail_fields(body)
    tables = table_snapshot(page)

    correspondence_rows: list[dict[str, str]] = []
    attachment_tables: dict[str, list[dict[str, str]]] = {}
    for table in tables:
        tid = (table.get("id") or "").lower()
        headings_lower = "|".join((h or "").lower() for h in table.get("headings") or [])
        records = row_dicts(table)
        if "correspondence" in tid or ("created by" in headings_lower and "subject" in headings_lower and "type" in headings_lower):
            correspondence_rows.extend(records)
        elif any(term in tid for term in ("formattachment", "rateruleattachment", "supportingdocumentattachment")):
            attachment_tables[table.get("id") or "unknown"] = records

    correspondence_texts = [" | ".join(record.values()) for record in correspondence_rows]
    attachment_rows = [record for records in attachment_tables.values() for record in records]
    attachment_texts = [" | ".join(record.values()) for record in attachment_rows]

    disposition_hits = [text for text in correspondence_texts if re.search(r"\bdisposition\b|disapprov|reject", text, re.I)]
    objection_hits = [text for text in correspondence_texts if re.search(r"objection|note to filer|deficien|question", text, re.I)]
    response_hits = [text for text in correspondence_texts + attachment_texts if re.search(r"response|reply|revised|revision|resubmission|amend", text, re.I)]

    exact_rejected = sc.normalized_status(candidate.filing_status) == "closed - rejected"
    disposition_verified = bool(re.search(r"disapproved|rejected|denied", fields.get("disposition_status", ""), re.I))
    score = 0.0
    score += 100.0 if exact_rejected else 0.0
    score += 30.0 if disposition_verified else 0.0
    score += min(len(disposition_hits), 3) * 10.0
    score += min(len(objection_hits), 5) * 8.0
    score += min(len(response_hits), 5) * 5.0
    score += min(len(correspondence_rows), 20) * 1.5
    score += min(len(attachment_rows), 100) * 0.2

    return {
        **asdict(candidate),
        "filing_id": candidate.filing_id,
        "detail_url": url,
        **fields,
        "exact_closed_rejected": exact_rejected,
        "disposition_verified_adverse": disposition_verified,
        "correspondence_count": len(correspondence_rows),
        "attachment_row_count": len(attachment_rows),
        "disposition_hit_count": len(disposition_hits),
        "objection_hit_count": len(objection_hits),
        "response_hit_count": len(response_hits),
        "quality_score": round(score, 2),
        "correspondence_rows": correspondence_rows,
        "attachment_tables": attachment_tables,
        "disposition_hits": disposition_hits,
        "objection_hits": objection_hits,
        "response_hits": response_hits[:20],
    }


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
        sc.start_session(page)
        candidates = sc.run_scan(page)
        inspected: list[dict[str, Any]] = []
        for index, candidate in enumerate(candidates, 1):
            try:
                record = inspect_candidate(page, candidate)
                inspected.append(record)
                sc.log(
                    f"Inspect {index}/{len(candidates)} {candidate.tracking}: "
                    f"score={record['quality_score']} corr={record['correspondence_count']} "
                    f"obj={record['objection_hit_count']} resp={record['response_hit_count']} "
                    f"detailDisposition={record['disposition_status']!r}"
                )
            except Exception as exc:
                sc.log(f"INSPECT ERROR {candidate.tracking}: {type(exc).__name__}: {exc}")
                inspected.append({**asdict(candidate), "filing_id": candidate.filing_id, "error": f"{type(exc).__name__}: {exc}"})
        browser.close()

    inspected.sort(key=lambda x: (x.get("quality_score", -1), x.get("tracking", "")), reverse=True)
    summary = {
        "generated_utc": datetime.utcnow().isoformat() + "Z",
        "candidate_count": len(candidates),
        "inspected_count": len(inspected),
        "exact_closed_rejected_count": sum(bool(x.get("exact_closed_rejected")) for x in inspected),
        "verified_adverse_count": sum(bool(x.get("disposition_verified_adverse")) for x in inspected),
        "records": inspected,
    }
    (OUT / "candidate_inspection.json").write_text(json.dumps(summary, indent=2), encoding="utf-8")

    compact_fields = [
        "tracking", "filing_id", "business_type", "company", "product", "subtype", "filing_type",
        "filing_status", "disposition_status", "disposition_date", "exact_closed_rejected",
        "disposition_verified_adverse", "correspondence_count", "attachment_row_count",
        "disposition_hit_count", "objection_hit_count", "response_hit_count", "quality_score", "error",
    ]
    with (OUT / "candidate_inspection.csv").open("w", encoding="utf-8", newline="") as fh:
        writer = csv.DictWriter(fh, fieldnames=compact_fields, extrasaction="ignore")
        writer.writeheader()
        for record in inspected:
            writer.writerow(record)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

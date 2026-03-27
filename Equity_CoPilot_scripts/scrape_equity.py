#!/usr/bin/env python3
"""
Equity Apartments unit availability scraper.

Fetches any equityapartments.com property page via Chrome (attach mode to
bypass bot detection), extracts the embedded ea5.unitAvailability JSON blob,
and outputs structured unit data as JSON, CSV, or Excel (.xlsx).

Usage:
    # Single property → JSON to stdout
    python3 .github/skills/equity-apartments/scripts/scrape_equity.py \\
        "https://www.equityapartments.com/maryland/rockville/westchester-rockville-station-apartments"

    # Batch from config file → CSV to file
    python3 .github/skills/equity-apartments/scripts/scrape_equity.py \\
        --config .github/skills/equity-apartments/templates/properties.json \\
        --format csv --output out/equity_units.csv

    # Single property → Excel workbook (saved to EquityApartments_CoPilot/)
    python3 .github/skills/equity-apartments/scripts/scrape_equity.py \\
        "https://www.equityapartments.com/..." --format xlsx

    # Batch → Excel with all lease terms and fees
    python3 .github/skills/equity-apartments/scripts/scrape_equity.py \\
        --config .github/skills/equity-apartments/templates/properties.json \\
        --format xlsx --all-terms --fees

Run from the project root (the _ _SCRIPTS folder) with the .venv active.
"""

import argparse
import csv
import json
import os
import re
import sys
import time
from datetime import datetime

try:
    import requests
    from bs4 import BeautifulSoup
except ImportError:
    print("ERROR: Missing dependencies.")
    print("  source .venv/bin/activate && pip install requests beautifulsoup4 lxml selenium")
    sys.exit(1)

# ---------------------------------------------------------------------------
# Path setup — import fetch_page_attach from the sibling web-scraping skill
# ---------------------------------------------------------------------------
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
WEB_SCRAPING_SCRIPTS = os.path.join(
    SCRIPT_DIR, "..", "..", "web-scraping", "scripts"
)
sys.path.insert(0, os.path.abspath(WEB_SCRAPING_SCRIPTS))

try:
    from scrape_page import fetch_page_attach
except ImportError:
    print("ERROR: Could not import scrape_page from the web-scraping skill.")
    print(f"  Expected location: {os.path.abspath(WEB_SCRAPING_SCRIPTS)}/scrape_page.py")
    sys.exit(1)


# ---------------------------------------------------------------------------
# Core extraction
# ---------------------------------------------------------------------------

def fetch_html(url: str, wait: int = 8, port: int = 9222) -> str:
    """Fetch fully-rendered HTML via Chrome attach mode."""
    print(f"  Fetching: {url}", file=sys.stderr)
    _response, soup = fetch_page_attach(url, wait_seconds=wait, debug_port=port)
    html = str(soup)
    if not html:
        raise RuntimeError(f"No HTML returned for {url}")
    return html


def extract_ea5_json(html: str, variable: str) -> dict | None:
    """
    Extract an ea5.<variable> = {...}; assignment from rendered HTML.
    The assignment spans one long line inside a <script> tag.
    """
    # Match: ea5.unitAvailability = { ... };  (greedy, single-line)
    pattern = re.compile(
        rf'ea5\.{re.escape(variable)}\s*=\s*(\{{.*?\}});',
        re.DOTALL
    )
    match = pattern.search(html)
    if not match:
        return None
    try:
        return json.loads(match.group(1))
    except json.JSONDecodeError as exc:
        print(f"  WARNING: JSON parse error for ea5.{variable}: {exc}", file=sys.stderr)
        return None


# ---------------------------------------------------------------------------
# Data flattening
# ---------------------------------------------------------------------------

def _join_amenities(amenities: list) -> str:
    return ", ".join(a.get("Name", "") for a in amenities if a.get("Name"))


def _estimated_monthly_total(unit: dict) -> str:
    """Pull the TTL estimated monthly cost for the unit."""
    for fee in unit.get("EstimatedMonthlyCosts", []):
        if fee.get("CHGCODE") == "TTL":
            return fee.get("AMOUNT", "")
    return ""


def flatten_units(
    availability: dict,
    property_info: dict,
    url: str,
    include_all_terms: bool = False,
    include_fees: bool = False,
    scraped_at: str = "",
) -> list[dict]:
    """Flatten BedroomTypes[].AvailableUnits[] into a list of row dicts."""
    prop_name = property_info.get("Name", "")
    address_parts = [
        property_info.get("Address", ""),
        property_info.get("City", ""),
        property_info.get("State", ""),
        property_info.get("Zip", ""),
    ]
    full_address = " ".join(p for p in address_parts if p)

    rows = []
    for bedroom_type in availability.get("BedroomTypes", []):
        for unit in bedroom_type.get("AvailableUnits", []):
            best = unit.get("BestTerm") or {}
            row = {
                "scraped_at": scraped_at,
                "property_name": prop_name,
                "property_url": url,
                "address": full_address,
                "ledger_id": unit.get("LedgerId", "").strip(),
                "building_id": unit.get("BuildingId", "").strip(),
                "unit_id": unit.get("UnitId", "").strip(),
                "floorplan_name": unit.get("FloorplanName", ""),
                "floorplan_id": unit.get("FloorplanId", ""),
                "beds": unit.get("Bed", ""),
                "baths": unit.get("Bath", ""),
                "sqft": unit.get("SqFt", ""),
                "floor": unit.get("Floor", ""),
                "available_date": unit.get("AvailableDate", ""),
                "best_term_months": best.get("Length", ""),
                "best_price": best.get("Price", ""),
                "description": unit.get("Description", "").strip(),
                "amenities": _join_amenities(unit.get("Amenities", [])),
                "special_active": unit.get("Special", {}).get("Active", False),
                "special_title": unit.get("Special", {}).get("Title") or "",
                "estimated_monthly_total": _estimated_monthly_total(unit),
                "floorplan_img_url": unit.get("Floorplan", ""),
            }

            if include_all_terms:
                terms = [
                    {"months": t.get("Length"), "price": t.get("Price")}
                    for t in unit.get("Terms", [])
                ]
                row["terms_json"] = json.dumps(terms)

            if include_fees:
                row["move_in_fees_json"] = json.dumps(unit.get("OneTimeMoveInFees", []))
                row["monthly_fees_json"] = json.dumps(unit.get("MonthlyRecurringFees", []))
                row["optional_fees_json"] = json.dumps(unit.get("AdditionalOptionsFees", []))

            rows.append(row)

    return rows


# ---------------------------------------------------------------------------
# Scrape one property
# ---------------------------------------------------------------------------

def scrape_property(
    url: str,
    wait: int = 8,
    port: int = 9222,
    include_all_terms: bool = False,
    include_fees: bool = False,
    scraped_at: str = "",
) -> list[dict]:
    html = fetch_html(url, wait=wait, port=port)

    availability = extract_ea5_json(html, "unitAvailability")
    if not availability:
        print(f"  WARNING: ea5.unitAvailability not found in {url}", file=sys.stderr)
        print("    Try increasing --wait (e.g. --wait 12)", file=sys.stderr)
        return []

    property_info = extract_ea5_json(html, "property") or {}

    units = flatten_units(
        availability,
        property_info,
        url,
        include_all_terms=include_all_terms,
        include_fees=include_fees,
        scraped_at=scraped_at,
    )
    print(f"  Found {len(units)} available unit(s) at {property_info.get('Name', url)}", file=sys.stderr)
    return units


# ---------------------------------------------------------------------------
# Output helpers
# ---------------------------------------------------------------------------

def output_json(rows: list[dict], output_path: str | None):
    text = json.dumps(rows, indent=2)
    if output_path:
        with open(output_path, "w", encoding="utf-8") as f:
            f.write(text)
        print(f"Saved JSON → {output_path}", file=sys.stderr)
    else:
        print(text)


def output_csv(rows: list[dict], output_path: str | None):
    if not rows:
        print("No rows to write.", file=sys.stderr)
        return

    fieldnames = list(rows[0].keys())

    if output_path:
        os.makedirs(os.path.dirname(output_path) if os.path.dirname(output_path) else ".", exist_ok=True)
        f = open(output_path, "w", newline="", encoding="utf-8")
        close_after = True
    else:
        f = sys.stdout
        close_after = False

    writer = csv.DictWriter(f, fieldnames=fieldnames)
    writer.writeheader()
    writer.writerows(rows)

    if close_after:
        f.close()
        print(f"Saved CSV ({len(rows)} rows) → {output_path}", file=sys.stderr)


# Default output folder for Excel files
XLSX_OUTPUT_DIR = os.path.join(
    os.path.dirname(os.path.abspath(__file__)), "..", "..", "..", "..",
    "EquityApartments_CoPilot"
)


def output_xlsx(rows: list[dict], output_path: str | None):
    """
    Write rows to an Excel workbook (.xlsx).

    - If output_path is given, saves there.
    - Otherwise auto-generates a timestamped filename inside
      EquityApartments_CoPilot/ (sibling of the .github folder).

    The workbook contains two sheets:
      • Units       — one row per available unit (all flat fields)
      • Lease Terms — one row per (unit, lease_length) with price (if --all-terms used)
    """
    try:
        import openpyxl
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.utils import get_column_letter
    except ImportError:
        print("ERROR: openpyxl is required for Excel output.")
        print("  source .venv/bin/activate && pip install openpyxl")
        sys.exit(1)

    if not rows:
        print("No rows to write.", file=sys.stderr)
        return

    # Resolve output path
    if not output_path:
        out_dir = os.path.abspath(XLSX_OUTPUT_DIR)
        os.makedirs(out_dir, exist_ok=True)
        timestamp = datetime.now().strftime("%Y-%m-%d_%H%M%S")
        output_path = os.path.join(out_dir, f"equity_units_{timestamp}.xlsx")
    else:
        parent = os.path.dirname(output_path)
        if parent:
            os.makedirs(parent, exist_ok=True)

    wb = openpyxl.Workbook()

    # ------------------------------------------------------------------
    # Sheet 1: Units  (main flat data)
    # ------------------------------------------------------------------
    ws_units = wb.active
    ws_units.title = "Units"

    # Separate terms_json / fee columns for a cleaner sheet
    TERMS_COL = "terms_json"
    FEE_COLS = {"move_in_fees_json", "monthly_fees_json", "optional_fees_json"}
    main_cols = [c for c in rows[0].keys() if c not in FEE_COLS and c != TERMS_COL]

    # Header style
    HEADER_FILL = PatternFill("solid", fgColor="1F4E79")  # dark blue
    HEADER_FONT = Font(color="FFFFFF", bold=True)
    CURRENCY_COLS = {"best_price"}
    DATE_FONT = Font(italic=True)

    for col_idx, col_name in enumerate(main_cols, start=1):
        cell = ws_units.cell(row=1, column=col_idx, value=col_name.replace("_", " ").title())
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", wrap_text=True)

    for row_idx, row in enumerate(rows, start=2):
        for col_idx, col_name in enumerate(main_cols, start=1):
            val = row.get(col_name, "")
            # Coerce numeric price to int for clean display
            if col_name in CURRENCY_COLS and val != "":
                try:
                    val = int(val)
                except (ValueError, TypeError):
                    pass
            cell = ws_units.cell(row=row_idx, column=col_idx, value=val)
            if col_name in CURRENCY_COLS and isinstance(val, int):
                cell.number_format = '$#,##0'

    # Auto-size columns
    for col_idx, col_name in enumerate(main_cols, start=1):
        col_letter = get_column_letter(col_idx)
        max_len = max(
            len(str(col_name)),
            *(len(str(rows[r].get(col_name, ""))) for r in range(len(rows)))
        )
        ws_units.column_dimensions[col_letter].width = min(max_len + 2, 45)

    ws_units.freeze_panes = "A2"  # freeze header row

    # ------------------------------------------------------------------
    # Sheet 2: Lease Terms  (only if terms_json was included)
    # ------------------------------------------------------------------
    if any(TERMS_COL in row for row in rows):
        ws_terms = wb.create_sheet(title="Lease Terms")
        term_headers = ["Property", "Unit", "Beds", "Baths", "SqFt",
                        "Available Date", "Lease Months", "Monthly Price"]
        for col_idx, h in enumerate(term_headers, start=1):
            cell = ws_terms.cell(row=1, column=col_idx, value=h)
            cell.fill = PatternFill("solid", fgColor="14375E")
            cell.font = Font(color="FFFFFF", bold=True)
            cell.alignment = Alignment(horizontal="center")

        term_row = 2
        for row in rows:
            terms_raw = row.get(TERMS_COL)
            if not terms_raw:
                continue
            try:
                terms = json.loads(terms_raw)
            except (json.JSONDecodeError, TypeError):
                continue
            for t in terms:
                ws_terms.cell(row=term_row, column=1, value=row.get("property_name", ""))
                ws_terms.cell(row=term_row, column=2, value=row.get("unit_id", ""))
                ws_terms.cell(row=term_row, column=3, value=row.get("beds", ""))
                ws_terms.cell(row=term_row, column=4, value=row.get("baths", ""))
                ws_terms.cell(row=term_row, column=5, value=row.get("sqft", ""))
                ws_terms.cell(row=term_row, column=6, value=row.get("available_date", ""))
                ws_terms.cell(row=term_row, column=7, value=t.get("months", ""))
                price_cell = ws_terms.cell(row=term_row, column=8, value=t.get("price", ""))
                if isinstance(t.get("price"), (int, float)):
                    price_cell.number_format = '$#,##0'
                term_row += 1

        for col_idx in range(1, len(term_headers) + 1):
            ws_terms.column_dimensions[get_column_letter(col_idx)].width = 18
        ws_terms.freeze_panes = "A2"

    # ------------------------------------------------------------------
    # Sheet 3: Fees  (only if fee columns were included)
    # ------------------------------------------------------------------
    fee_col_present = [c for c in FEE_COLS if any(c in row for row in rows)]
    if fee_col_present:
        ws_fees = wb.create_sheet(title="Fees")
        fee_headers = ["Property", "Unit", "Category", "Description", "Amount"]
        for col_idx, h in enumerate(fee_headers, start=1):
            cell = ws_fees.cell(row=1, column=col_idx, value=h)
            cell.fill = PatternFill("solid", fgColor="1F4E79")
            cell.font = Font(color="FFFFFF", bold=True)
            cell.alignment = Alignment(horizontal="center")

        fee_row = 2
        for row in rows:
            for fee_col in ["move_in_fees_json", "monthly_fees_json", "optional_fees_json"]:
                raw = row.get(fee_col)
                if not raw:
                    continue
                try:
                    fees = json.loads(raw)
                except (json.JSONDecodeError, TypeError):
                    continue
                for f in fees:
                    ws_fees.cell(row=fee_row, column=1, value=row.get("property_name", ""))
                    ws_fees.cell(row=fee_row, column=2, value=row.get("unit_id", ""))
                    ws_fees.cell(row=fee_row, column=3,
                                 value=f"{f.get('CATEGORY', '')} / {f.get('SUBCATEGORY', '')}")
                    ws_fees.cell(row=fee_row, column=4, value=f.get("CHGDESC", ""))
                    ws_fees.cell(row=fee_row, column=5, value=f.get("AMOUNT", ""))
                    fee_row += 1

        for col_idx in range(1, len(fee_headers) + 1):
            ws_fees.column_dimensions[get_column_letter(col_idx)].width = 30
        ws_fees.freeze_panes = "A2"

    wb.save(output_path)
    print(f"Saved Excel ({len(rows)} units) → {output_path}", file=sys.stderr)
    return output_path


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

PROPERTY_URLS = [
    "https://www.equityapartments.com/maryland/rockville/westchester-rockville-station-apartments",
    "https://www.equityapartments.com/alexandria/van-dorn-metro/the-reserve-at-eisenhower-apartments##unit-availability-tile",
]


def main():
    parser = argparse.ArgumentParser(
        description="Scrape unit availability from equityapartments.com"
    )
    parser.add_argument(
        "url",
        nargs="?",
        help="Single property page URL (overrides built-in list)",
    )
    parser.add_argument(
        "--format",
        choices=["json", "csv", "xlsx"],
        default="json",
        help="Output format: json, csv, or xlsx (default: json). xlsx saves to EquityApartments_CoPilot/ by default.",
    )
    parser.add_argument(
        "--output",
        metavar="PATH",
        help="Save output to file (default: print to stdout)",
    )
    parser.add_argument(
        "--all-terms",
        action="store_true",
        help="Include all lease term lengths and prices per unit",
    )
    parser.add_argument(
        "--fees",
        action="store_true",
        help="Include itemized move-in fees and monthly recurring fees",
    )
    parser.add_argument(
        "--wait",
        type=int,
        default=8,
        metavar="SECS",
        help="Seconds to wait for JS rendering (default: 8)",
    )
    parser.add_argument(
        "--port",
        type=int,
        default=9222,
        metavar="PORT",
        help="Chrome DevTools port (default: 9222)",
    )

    args = parser.parse_args()

    # Build URL list: single URL overrides built-in list
    if args.url:
        urls = [args.url]
    else:
        urls = list(PROPERTY_URLS)

    scraped_at = datetime.now().isoformat(timespec="seconds")
    all_rows: list[dict] = []

    for url in urls:
        try:
            rows = scrape_property(
                url,
                wait=args.wait,
                port=args.port,
                include_all_terms=args.all_terms,
                include_fees=args.fees,
                scraped_at=scraped_at,
            )
            all_rows.extend(rows)
        except Exception as exc:
            print(f"  ERROR scraping {url}: {exc}", file=sys.stderr)

    if args.format == "csv":
        output_csv(all_rows, args.output)
    elif args.format == "xlsx":
        output_xlsx(all_rows, args.output)
    else:
        output_json(all_rows, args.output)


if __name__ == "__main__":
    main()

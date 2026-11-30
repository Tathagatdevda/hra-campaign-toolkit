#!/usr/bin/env python3
"""
Add Latitude / Longitude to the HRA store Excel for the Campaign Toolkit.

Reads the Store Classification Report (CRM export) or the HRA template, looks up
each unique store address with the free U.S. Census batch geocoder, and saves a
COPY of the workbook with three extra columns on the store sheet:

    Latitude | Longitude | Geocode Source

Stores the Census can't match are left blank, marked "Not found", and listed on
a new "Not geocoded" sheet so you can fix the address and run the script again.
Rows that already have coordinates are kept as they are, so re-running only
looks up what's missing.

Usage:
    pip install openpyxl requests
    python geocode_stores.py "Store_Classification_Report.xlsx"
    python geocode_stores.py "report.xlsx" -o "report_with_coordinates.xlsx"

Only street addresses are sent to the Census geocoder (no names, emails or
vendor data). Census results are public domain, so they can be saved and reused.
"""
import argparse
import csv
import io
import re
import sys
import time
from pathlib import Path

try:
    import openpyxl
    import requests
except ImportError:
    sys.exit("Missing packages. Run:  pip install openpyxl requests")

CENSUS_URL = "https://geocoding.geo.census.gov/geocoder/locations/addressbatch"
BATCH_SIZE = 1000          # Census accepts up to 10,000; smaller batches fail less
RETRIES = 3
TIMEOUT = 300              # seconds per batch; large batches can take a few minutes
REQUIRED = ["Street", "City", "State", "Zip Code"]
NEW_COLS = ["Latitude", "Longitude", "Geocode Source"]
SHEET_PREFERENCE = ["store classification", "stores"]


def norm(h):
    return re.sub(r"\s+", " ", str(h or "")).strip().lower()


def clean_zip(v):
    """'30301', 30301, 30301.0, '30301-1234', 2108 -> '30301' / '02108'."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    digits = re.sub(r"\D", "", str(v).split("-")[0].split(".")[0])
    if 3 <= len(digits) <= 4:          # leading zeros lost by Excel
        digits = digits.zfill(5)
    return digits[:5] if len(digits) >= 5 else ""


def text(v):
    return re.sub(r"\s+", " ", str(v)).strip() if v is not None else ""


def valid_coord(lat, lng):
    try:
        lat, lng = float(lat), float(lng)
    except (TypeError, ValueError):
        return False
    return -90 <= lat <= 90 and -180 <= lng <= 180 and not (lat == 0 and lng == 0)


def find_sheet(wb):
    candidates = []
    for ws in wb.worksheets:
        header = [norm(c.value) for c in next(ws.iter_rows(min_row=1, max_row=1))] if ws.max_row else []
        if all(norm(r) in header for r in REQUIRED + ["Store"]):
            rank = next((i for i, p in enumerate(SHEET_PREFERENCE) if p in ws.title.lower()), 9)
            candidates.append((rank, -ws.max_row, ws))
    if not candidates:
        sys.exit("Couldn't find a sheet with Store, Street, City, State and Zip Code columns.")
    return sorted(candidates, key=lambda c: c[:2])[0][2]


def census_batch(batch):
    """batch: list of (id, street, city, state, zip). Returns {id: (lat, lng)} and {id: status}."""
    buf = io.StringIO()
    w = csv.writer(buf)
    for row in batch:
        w.writerow(row)
    files = {"addressFile": ("batch.csv", buf.getvalue(), "text/csv")}
    data = {"benchmark": "Public_AR_Current", "returntype": "locations"}
    last_err = ""
    for attempt in range(1, RETRIES + 1):
        try:
            r = requests.post(CENSUS_URL, files=files, data=data, timeout=TIMEOUT)
            if r.status_code == 200:
                found, status = {}, {}
                for rec in csv.reader(io.StringIO(r.text)):
                    if len(rec) < 3:
                        continue
                    rid = rec[0].strip()
                    status[rid] = rec[2].strip()
                    # Columns: id, input address, Match/No_Match/Tie, Exact/Non_Exact, matched address, "lon,lat", ...
                    if rec[2].strip() == "Match" and len(rec) >= 6 and "," in rec[5]:
                        lon, lat = (float(x) for x in rec[5].split(","))
                        found[rid] = (lat, lon)
                return found, status
            last_err = f"HTTP {r.status_code}"
        except requests.RequestException as e:
            last_err = str(e)
        print(f"    attempt {attempt} failed ({last_err}); retrying…")
        time.sleep(3 * attempt)
    print(f"    batch failed after {RETRIES} attempts ({last_err}); these addresses stay blank")
    return {}, {}


def main():
    ap = argparse.ArgumentParser(description="Add Latitude/Longitude to the HRA store Excel (US Census geocoder).")
    ap.add_argument("input", help="Store Classification Report or HRA template (.xlsx)")
    ap.add_argument("-o", "--output", help="Output file (default: '<input> - with coordinates.xlsx')")
    ap.add_argument("--refresh", action="store_true", help="Look up every store again, even ones that already have coordinates")
    args = ap.parse_args()

    src = Path(args.input)
    out = Path(args.output) if args.output else src.with_name(f"{src.stem} - with coordinates.xlsx")
    if out.resolve() == src.resolve():
        sys.exit("Output must be a different file. The original is never overwritten.")

    print(f"Reading {src.name}…")
    wb = openpyxl.load_workbook(src)
    ws = find_sheet(wb)
    header = [norm(c.value) for c in ws[1]]
    col = {h: i for i, h in enumerate(header)}           # 0-based

    for name in NEW_COLS:                                 # add missing columns at the end
        if norm(name) not in col:
            ws.cell(row=1, column=ws.max_column + 1, value=name)
            col[norm(name)] = ws.max_column - 1
    ci = {k: col[norm(k)] for k in REQUIRED + NEW_COLS + ["Store"]}
    ci_id = col.get(norm("HRA Member ID"))

    rows, todo = [], {}
    for r in range(2, ws.max_row + 1):
        vals = [c.value for c in ws[r]]
        get = lambda k: vals[ci[k]] if ci[k] < len(vals) else None
        if not text(get("Store")):
            continue
        rec = {"row": r, "store": text(get("Store")), "id": text(vals[ci_id]) if ci_id is not None and ci_id < len(vals) else "",
               "street": text(get("Street")), "city": text(get("City")), "state": text(get("State")).upper(), "zip": clean_zip(get("Zip Code"))}
        rows.append(rec)
        if not args.refresh and valid_coord(get("Latitude"), get("Longitude")):
            rec["kept"] = True
            continue
        if not rec["street"] or not (rec["zip"] or (rec["city"] and rec["state"])):
            rec["reason"] = "Missing street, ZIP or city/state"
            continue
        key = (rec["street"].upper(), rec["city"].upper(), rec["state"], rec["zip"])
        todo.setdefault(key, []).append(rec)

    kept = sum(1 for x in rows if x.get("kept"))
    print(f"Sheet '{ws.title}': {len(rows):,} stores · {kept:,} already have coordinates · {len(todo):,} unique addresses to look up")

    results, statuses = {}, {}
    keys = list(todo)
    for i in range(0, len(keys), BATCH_SIZE):
        chunk = keys[i:i + BATCH_SIZE]
        print(f"  Census batch {i // BATCH_SIZE + 1} of {(len(keys) - 1) // BATCH_SIZE + 1} ({len(chunk)} addresses)…")
        batch = [(str(i + j), k[0], k[1], k[2], k[3]) for j, k in enumerate(chunk)]
        found, status = census_batch(batch)
        for j, k in enumerate(chunk):
            rid = str(i + j)
            if rid in found:
                results[k] = found[rid]
            statuses[k] = status.get(rid, "No response")

    reasons = {"No_Match": "Census found no match", "Tie": "Several possible matches", "No response": "Census didn't respond"}
    matched = 0
    for key, recs in todo.items():
        for rec in recs:
            if key in results:
                lat, lng = results[key]
                ws.cell(row=rec["row"], column=ci["Latitude"] + 1, value=round(lat, 6))
                ws.cell(row=rec["row"], column=ci["Longitude"] + 1, value=round(lng, 6))
                ws.cell(row=rec["row"], column=ci["Geocode Source"] + 1, value="Census")
                matched += 1
            else:
                rec["reason"] = reasons.get(statuses.get(key), statuses.get(key) or "Not looked up")
    misses = [x for x in rows if x.get("reason")]
    for rec in misses:
        ws.cell(row=rec["row"], column=ci["Latitude"] + 1, value=None)
        ws.cell(row=rec["row"], column=ci["Longitude"] + 1, value=None)
        ws.cell(row=rec["row"], column=ci["Geocode Source"] + 1, value="Not found")

    if "Not geocoded" in wb.sheetnames:
        del wb["Not geocoded"]
    ng = wb.create_sheet("Not geocoded")
    ng.append(["Excel row", "HRA Member ID", "Store", "Street", "City", "State", "ZIP", "Why"])
    for rec in misses:
        ng.append([rec["row"], rec["id"], rec["store"], rec["street"], rec["city"], rec["state"], rec["zip"], rec["reason"]])

    wb.save(out)
    total = len(rows)
    have = kept + matched
    print("\n================ DONE ================")
    print(f"Stores:                 {total:,}")
    print(f"Have coordinates now:   {have:,} ({have / total * 100:.1f}%)" if total else "No stores found")
    print(f"  kept from before:     {kept:,}")
    print(f"  found by Census:      {matched:,}")
    print(f"Not found:              {len(misses):,}  (listed on the 'Not geocoded' sheet)")
    print(f"Saved: {out}")
    print("======================================")


if __name__ == "__main__":
    main()

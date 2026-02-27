"""
Toyota Parts Scraper — parts.toyota.com.sa API

Fetches part information and compatible vehicles from the ALJ Toyota
spare parts API for a list of part numbers.

Input:  part_numbers.txt   (one part number per line)
Output: toyota_parts.csv   (successful results, opens in Excel)
        errors.csv         (failed parts with error details + timestamps)
"""

from __future__ import annotations

import csv
import sys
import time
import threading
from datetime import datetime
from pathlib import Path

import orjson
from scrapling.fetchers import Fetcher

# ---------------------------------------------------------------------------
# API config
# ---------------------------------------------------------------------------
API_BASE = (
    "https://api.c0a7xy-abdullati1-p1-public.model-t.cc.commerce.ondemand.com"
    "/occ/v2/aljsparepartsToyota/products"
)

PART_URL = (
    "{base}/{part_number}"
    "?fields=DEFAULT,averageRating,numberOfReviews,categories(FULL)"
    "&lang=ar&curr=SAR"
)

COMPAT_URL = (
    "{base}/{part_number}/part-details"
    "?lang=ar&curr=SAR"
)

JSON_HEADERS = {"Accept": "application/json"}

PARTS_FILE = Path("part_numbers.txt")
OUTPUT_CSV = Path("toyota_parts.csv")
ERRORS_CSV = Path("errors.csv")

# ---------------------------------------------------------------------------
# Terminal UI helpers
# ---------------------------------------------------------------------------
SPINNER_FRAMES = ["⠋", "⠙", "⠹", "⠸", "⠼", "⠴", "⠦", "⠧", "⠇", "⠏"]
BAR_WIDTH = 30

RESET = "\033[0m"
BOLD = "\033[1m"
DIM = "\033[2m"
GREEN = "\033[32m"
RED = "\033[31m"
YELLOW = "\033[33m"
CYAN = "\033[36m"
WHITE = "\033[97m"
CLEAR_LINE = "\033[2K\r"


class StatusDisplay:
    """Live terminal status with spinner, progress bar, and stats."""

    def __init__(self, total: int):
        self.total = total
        self.current = 0
        self.success = 0
        self.failed = 0
        self.part_number = ""
        self.step = ""
        self._stop = threading.Event()
        self._thread: threading.Thread | None = None

    def start(self):
        self._thread = threading.Thread(target=self._animate, daemon=True)
        self._thread.start()

    def stop(self):
        self._stop.set()
        if self._thread:
            self._thread.join()
        sys.stdout.write(CLEAR_LINE)
        sys.stdout.flush()

    def update(self, *, part_number: str = "", step: str = "",
               current: int | None = None, success: bool | None = None):
        if part_number:
            self.part_number = part_number
        if step:
            self.step = step
        if current is not None:
            self.current = current
        if success is True:
            self.success += 1
        elif success is False:
            self.failed += 1

    def _progress_bar(self) -> str:
        filled = int(BAR_WIDTH * self.current / self.total) if self.total else 0
        bar = f"{GREEN}{'█' * filled}{DIM}{'░' * (BAR_WIDTH - filled)}{RESET}"
        pct = (self.current / self.total * 100) if self.total else 0
        return f"{bar} {WHITE}{pct:5.1f}%{RESET}"

    def _animate(self):
        idx = 0
        while not self._stop.is_set():
            spinner = f"{CYAN}{SPINNER_FRAMES[idx % len(SPINNER_FRAMES)]}{RESET}"
            bar = self._progress_bar()

            stats = (
                f"{GREEN}✓ {self.success}{RESET}  "
                f"{RED}✗ {self.failed}{RESET}  "
                f"{DIM}({self.current}/{self.total}){RESET}"
            )

            part_info = ""
            if self.part_number:
                part_info = f"  {BOLD}{self.part_number}{RESET}"
                if self.step:
                    part_info += f" {DIM}» {self.step}{RESET}"

            line = f"{spinner} {bar}  {stats}{part_info}"
            sys.stdout.write(f"{CLEAR_LINE}{line}")
            sys.stdout.flush()

            idx += 1
            self._stop.wait(0.1)


def print_header(total_in_file: int, skipped: int, to_scrape: int):
    print(f"\n{BOLD}{'═' * 60}{RESET}")
    print(f"{BOLD}  Toyota Parts Scraper{RESET}")
    print(f"{DIM}  Source: parts.toyota.com.sa API{RESET}")
    print(f"{DIM}  Parts in file: {total_in_file}{RESET}")
    if skipped:
        print(f"{DIM}  Already scraped: {skipped} (skipped){RESET}")
    print(f"{DIM}  New parts to scrape: {to_scrape}{RESET}")
    print(f"{BOLD}{'═' * 60}{RESET}\n")


def print_result_line(part_number: str, name: str, vehicles: int, ok: bool):
    icon = f"{GREEN}✓{RESET}" if ok else f"{RED}✗{RESET}"
    print(f"  {icon}  {WHITE}{part_number}{RESET}  {name:<22}  "
          f"{DIM}({vehicles} vehicles){RESET}")


def print_summary(success: int, failed: int, total: int,
                  new_rows: int, elapsed: float, existed_before: int):
    print(f"\n{BOLD}{'═' * 60}{RESET}")
    print(f"  {BOLD}Done!{RESET}  {elapsed:.1f}s elapsed")
    print(f"  {GREEN}✓ {success} succeeded{RESET}   "
          f"{RED}✗ {failed} failed{RESET}   "
          f"{DIM}/ {total} new{RESET}")
    if new_rows:
        print(f"  {CYAN}→{RESET} {new_rows} rows appended to {BOLD}{OUTPUT_CSV}{RESET}"
              f"  {DIM}({existed_before + new_rows} total rows){RESET}")
    if failed:
        print(f"  {YELLOW}→{RESET} errors appended to {BOLD}{ERRORS_CSV}{RESET}")
    print(f"{BOLD}{'═' * 60}{RESET}\n")


# ---------------------------------------------------------------------------
# Part number loading & deduplication
# ---------------------------------------------------------------------------
def load_part_numbers(path: Path) -> list[str]:
    if not path.exists():
        print(f"{RED}Error:{RESET} {path} not found. "
              f"Create it with one part number per line.")
        sys.exit(1)

    numbers = []
    for line in path.read_text().splitlines():
        pn = line.strip()
        if pn and not pn.startswith("#"):
            numbers.append(pn)

    if not numbers:
        print(f"{RED}Error:{RESET} {path} is empty.")
        sys.exit(1)

    return numbers


def load_already_scraped(csv_path: Path) -> set[str]:
    """Read part_number column from an existing CSV to know what's done."""
    done: set[str] = set()
    if not csv_path.exists():
        return done
    with open(csv_path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        for row in reader:
            pn = row.get("part_number", "").strip()
            if pn:
                done.add(pn)
    return done


def load_already_errored(csv_path: Path) -> set[str]:
    """Read part_number column from errors CSV."""
    done: set[str] = set()
    if not csv_path.exists():
        return done
    with open(csv_path, newline="", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        for row in reader:
            pn = row.get("part_number", "").strip()
            if pn:
                done.add(pn)
    return done


# ---------------------------------------------------------------------------
# Error logging
# ---------------------------------------------------------------------------
ERROR_COLUMNS = ["timestamp", "part_number", "error_type", "error_message"]


def classify_error(exc: Exception) -> tuple[str, str]:
    """Return (error_type, error_message) from an exception."""
    msg = str(exc)
    lower = msg.lower()

    if any(kw in lower for kw in ("connectionerror", "connection", "timeout",
                                   "dns", "unreachable", "network")):
        return "CONNECTION_ERROR", msg

    if any(kw in lower for kw in ("ssl", "certificate")):
        return "SSL_ERROR", msg

    return "PARSE_ERROR", msg


def classify_http_error(status: int, body: bytes) -> tuple[str, str]:
    """Return (error_type, error_message) from an HTTP error status."""
    try:
        data = orjson.loads(body)
        api_msg = data.get("errors", [{}])[0].get("message", "")
        if api_msg:
            return "API_ERROR", f"HTTP {status}: {api_msg}"
    except Exception:
        pass

    if status == 404:
        return "NOT_FOUND", f"HTTP 404: Part does not exist"
    if status == 429:
        return "RATE_LIMITED", f"HTTP 429: Too many requests"
    if status >= 500:
        return "SERVER_ERROR", f"HTTP {status}: Server error"
    return "HTTP_ERROR", f"HTTP {status}: Request failed"


class ErrorLog:
    def __init__(self):
        self.errors: list[dict] = []

    def add(self, part_number: str, error_type: str, error_message: str):
        self.errors.append({
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "part_number": part_number,
            "error_type": error_type,
            "error_message": error_message,
        })

    def save(self, path: Path):
        if not self.errors:
            return
        file_exists = path.exists() and path.stat().st_size > 0
        with open(path, "a", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=ERROR_COLUMNS)
            if not file_exists:
                writer.writeheader()
            writer.writerows(self.errors)


# ---------------------------------------------------------------------------
# Fetching
# ---------------------------------------------------------------------------
def fetch_json(url: str) -> tuple[dict | None, int]:
    """Fetch JSON from URL. Returns (data, http_status)."""
    resp = Fetcher.get(url, headers=JSON_HEADERS)
    if resp.status != 200:
        return None, resp.status
    return orjson.loads(resp.body), resp.status


def fetch_part_info(part_number: str, error_log: ErrorLog,
                    status: StatusDisplay) -> dict | None:
    url = PART_URL.format(base=API_BASE, part_number=part_number)
    status.update(step="fetching product info")
    try:
        data, http_status = fetch_json(url)
        if data is None:
            resp = Fetcher.get(url, headers=JSON_HEADERS)
            etype, emsg = classify_http_error(http_status, resp.body)
            error_log.add(part_number, etype, emsg)
        return data
    except Exception as exc:
        etype, emsg = classify_error(exc)
        error_log.add(part_number, etype, emsg)
        return None


def fetch_compatibility(part_number: str, error_log: ErrorLog,
                        status: StatusDisplay) -> list[dict]:
    url = COMPAT_URL.format(base=API_BASE, part_number=part_number)
    status.update(step="fetching compatibility")
    try:
        data, http_status = fetch_json(url)
        if data is None:
            error_log.add(part_number, "COMPAT_ERROR",
                          f"HTTP {http_status}: Could not fetch compatibility data")
            return []
        return data.get("compatibleVehicles", [])
    except Exception as exc:
        etype, emsg = classify_error(exc)
        error_log.add(part_number, etype, f"Compatibility: {emsg}")
        return []


# ---------------------------------------------------------------------------
# Data extraction
# ---------------------------------------------------------------------------
def extract_part_data(raw: dict, compatible_vehicles: list[dict]) -> dict:
    price_info = raw.get("price", {})
    stock_info = raw.get("stock", {})
    categories = [
        {"code": c.get("code"), "name": c.get("name")}
        for c in raw.get("categories", [])
    ]
    return {
        "partNumber": raw.get("code"),
        "name": raw.get("name"),
        "description": raw.get("description"),
        "manufacturer": raw.get("manufacturer"),
        "price": {
            "currency": price_info.get("currencyIso"),
            "originalPrice": price_info.get("value"),
            "discountedPrice": price_info.get("valueWithDiscount"),
            "discountPercent": price_info.get("percentageDiscount"),
            "netPrice": price_info.get("netPrice"),
        },
        "stock": {
            "status": stock_info.get("stockLevelStatus"),
            "level": stock_info.get("stockLevel"),
        },
        "dimensions": raw.get("sizeDimensions"),
        "netWeight": raw.get("netWeight"),
        "weightUnit": raw.get("grossWeightUnit"),
        "categories": categories,
        "averageRating": raw.get("averageRating"),
        "numberOfReviews": raw.get("numberOfReviews"),
        "compatibleVehicles": [
            {
                "model": v.get("modelName", "").strip(),
                "catalogueCode": v.get("catalogueCode"),
                "chassisCodes": v.get("modelNotes", "").strip().rstrip(","),
                "yearFrom": v.get("prodDateFrom"),
                "yearTo": v.get("prodDateTo") or None,
            }
            for v in compatible_vehicles
        ],
    }


# ---------------------------------------------------------------------------
# CSV output
# ---------------------------------------------------------------------------
CSV_COLUMNS = [
    "part_number", "name", "category", "manufacturer",
    "original_price_SAR", "discounted_price_SAR", "discount_percent",
    "net_price_SAR", "stock_status", "stock_level",
    "dimensions", "weight", "weight_unit",
    "vehicle_model", "catalogue_code", "chassis_codes",
    "year_from", "year_to",
]


def flatten_to_rows(parts: list[dict]) -> list[dict]:
    rows = []
    for p in parts:
        base = {
            "part_number": p["partNumber"],
            "name": p["name"],
            "category": ", ".join(c["name"].strip() for c in p["categories"]),
            "manufacturer": p["manufacturer"],
            "original_price_SAR": p["price"]["originalPrice"],
            "discounted_price_SAR": p["price"]["discountedPrice"],
            "discount_percent": p["price"]["discountPercent"],
            "net_price_SAR": p["price"]["netPrice"],
            "stock_status": p["stock"]["status"],
            "stock_level": p["stock"]["level"],
            "dimensions": p["dimensions"],
            "weight": p["netWeight"],
            "weight_unit": p["weightUnit"],
        }
        vehicles = p["compatibleVehicles"]
        if vehicles:
            for v in vehicles:
                rows.append({
                    **base,
                    "vehicle_model": v["model"],
                    "catalogue_code": v["catalogueCode"],
                    "chassis_codes": v["chassisCodes"],
                    "year_from": v["yearFrom"],
                    "year_to": v["yearTo"] or "",
                })
        else:
            rows.append({**base, "vehicle_model": "", "catalogue_code": "",
                         "chassis_codes": "", "year_from": "", "year_to": ""})
    return rows


def save_csv(rows: list[dict], path: Path):
    file_exists = path.exists() and path.stat().st_size > 0
    with open(path, "a", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_COLUMNS)
        if not file_exists:
            writer.writeheader()
        writer.writerows(rows)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def count_existing_rows(path: Path) -> int:
    """Count data rows in an existing CSV (excluding header)."""
    if not path.exists() or path.stat().st_size == 0:
        return 0
    with open(path, newline="", encoding="utf-8-sig") as f:
        return sum(1 for _ in csv.reader(f)) - 1  # minus header


def main():
    all_part_numbers = load_part_numbers(PARTS_FILE)
    total_in_file = len(all_part_numbers)

    already_done = load_already_scraped(OUTPUT_CSV)
    already_errored = load_already_errored(ERRORS_CSV)
    already_processed = already_done | already_errored

    new_parts = [pn for pn in all_part_numbers if pn not in already_processed]
    skipped = total_in_file - len(new_parts)

    print_header(total_in_file, skipped, len(new_parts))

    if not new_parts:
        print(f"  {GREEN}All parts already scraped. Nothing to do.{RESET}")
        print(f"  {DIM}Add new part numbers to {PARTS_FILE} and run again.{RESET}\n")
        return

    existed_before = count_existing_rows(OUTPUT_CSV)

    error_log = ErrorLog()
    total = len(new_parts)
    status = StatusDisplay(total)
    status.start()

    results = []
    start_time = time.time()

    for i, pn in enumerate(new_parts, 1):
        status.update(part_number=pn, current=i, step="starting")

        raw = fetch_part_info(pn, error_log, status)
        if raw is None:
            status.update(success=False)
            status.stop()
            print_result_line(pn, "—", 0, ok=False)
            status.start()
            if i < total:
                time.sleep(0.5)
            continue

        compat = fetch_compatibility(pn, error_log, status)
        part = extract_part_data(raw, compat)
        results.append(part)
        status.update(success=True)

        status.stop()
        print_result_line(pn, part["name"], len(compat), ok=True)
        status.start()

        if i < total:
            time.sleep(0.5)

    status.update(current=total)
    status.stop()

    elapsed = time.time() - start_time

    rows = flatten_to_rows(results)
    if rows:
        save_csv(rows, OUTPUT_CSV)

    error_log.save(ERRORS_CSV)

    print_summary(
        success=len(results),
        failed=total - len(results),
        total=total,
        new_rows=len(rows),
        elapsed=elapsed,
        existed_before=existed_before,
    )


if __name__ == "__main__":
    main()

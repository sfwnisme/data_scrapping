"""
Toyota Parts Scraper — parts.toyota.com.sa API

Auto-discovers part numbers from the search API, then fetches
detailed info + vehicle compatibility for each part.

No input files needed — part numbers come directly from the API.
Results are appended incrementally, so you can stop and resume anytime.

Configuration:
    Edit config.json to change limits, delays, file names, and API settings.
    CLI flags override config.json values.

Usage:
    python scraper.py                  # use config.json defaults
    python scraper.py --limit 500      # override limit for this run
    python scraper.py --limit 0        # scrape ALL remaining parts
    python scraper.py --test           # scrape 5 parts (quick test)

Output: toyota_parts.csv   (part info, opens in Excel)
        compatibility.csv  (vehicle compatibility per part)
        errors.csv         (failed parts with error details + timestamps)
"""

from __future__ import annotations

import csv
import json
import sys
import time
import threading
from datetime import datetime
from pathlib import Path

import orjson
from scrapling.fetchers import Fetcher

# ---------------------------------------------------------------------------
# Config
# ---------------------------------------------------------------------------
CONFIG_FILE = Path("config.json")

DEFAULTS = {
    "limit_per_run": 100,
    "delay_between_requests": 0.3,
    "flush_every": 25,
    "discovery_page_size": 100,
    "output_files": {
        "parts": "toyota_parts.csv",
        "compatibility": "compatibility.csv",
        "errors": "errors.csv",
    },
    "api": {
        "lang": "ar",
        "currency": "SAR",
    },
        "features": {
        "scrape_parts": True,
        "scrape_compatibility": True,
    },
}



def load_config() -> dict:
    config = DEFAULTS.copy()
    if CONFIG_FILE.exists():
        try:
            with open(CONFIG_FILE) as f:
                user = json.load(f)
            for key in ("limit_per_run", "delay_between_requests",
                        "flush_every", "discovery_page_size"):
                if key in user:
                    config[key] = user[key]
            if "output_files" in user:
                config["output_files"] = {**config["output_files"], **user["output_files"]}
            if "api" in user:
                config["api"] = {**config["api"], **user["api"]}
            if "features" in user:                                          # ← add this
                config["features"] = {**config["features"], **user["features"]}
        except (json.JSONDecodeError, OSError):
            pass
    return config


CFG = load_config()
SCRAPE_PARTS: bool = CFG["features"]["scrape_parts"]
SCRAPE_COMPATIBILITY: bool = CFG["features"]["scrape_compatibility"]

# ---------------------------------------------------------------------------
# API URLs (built from config)
# ---------------------------------------------------------------------------
API_BASE = (
    "https://api.c0a7xy-abdullati1-p1-public.model-t.cc.commerce.ondemand.com"
    "/occ/v2/aljsparepartsToyota/products"
)

_LANG = CFG["api"]["lang"]
_CURR = CFG["api"]["currency"]

SEARCH_URL = (
    "{base}/search?query=&pageSize={page_size}"
    f"&currentPage={{page}}&fields=BASIC&lang=en&curr={_CURR}"
)

PART_URL = (
    "{base}/{part_number}"
    "?fields=DEFAULT,averageRating,numberOfReviews,categories(FULL)"
    f"&lang={_LANG}&curr={_CURR}"
)

COMPAT_URL = (
    "{base}/{part_number}/part-details"
    f"?lang={_LANG}&curr={_CURR}"
)

JSON_HEADERS = {"Accept": "application/json"}
DISCOVERY_PAGE_SIZE: int = CFG["discovery_page_size"]
FLUSH_EVERY: int = CFG["flush_every"]
DELAY: float = CFG["delay_between_requests"]
DEFAULT_LIMIT: int = CFG["limit_per_run"]

OUTPUT_CSV = Path(CFG["output_files"]["parts"])
COMPAT_CSV = Path(CFG["output_files"]["compatibility"])
ERRORS_CSV = Path(CFG["output_files"]["errors"])

# ---------------------------------------------------------------------------
# Terminal UI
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
    def __init__(self, total: int):
        self.total = total
        self.current = 0
        self.success = 0
        self.failed = 0
        self.part_number = ""
        self.step = ""
        self._stop = threading.Event()
        self._thread: threading.Thread | None = None
        self._lock = threading.Lock()

    def start(self):
        self._stop.clear()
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
        with self._lock:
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
            with self._lock:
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


def print_header(total_catalog: int, already_done: int, to_scrape: int,
                 run_limit: int | None):
    print(f"\n{BOLD}{'═' * 60}{RESET}")
    print(f"{BOLD}  Toyota Parts Scraper{RESET}")
    print(f"{DIM}  Source: parts.toyota.com.sa API{RESET}")
    print(f"{DIM}  Total in catalog:  {total_catalog:,}{RESET}")
    if already_done:
        print(f"{DIM}  Already scraped:   {already_done:,} (skipped){RESET}")
    remaining = total_catalog - already_done
    print(f"{DIM}  Remaining:         {remaining:,}{RESET}")
    if run_limit and run_limit < remaining:
        print(f"{DIM}  This run limit:    {to_scrape:,}{RESET}")
    print(f"{BOLD}{'═' * 60}{RESET}\n")


def print_result_line(part_number: str, name: str, vehicles: int, ok: bool):
    icon = f"{GREEN}✓{RESET}" if ok else f"{RED}✗{RESET}"
    print(f"  {icon}  {WHITE}{part_number}{RESET}  {name:<22}  "
          f"{DIM}({vehicles} vehicles){RESET}")


def print_summary(success: int, failed: int, total_scraped: int,
                  new_part_rows: int, new_compat_rows: int,
                  elapsed: float, total_parts_now: int, total_compat_now: int):
    mins, secs = divmod(elapsed, 60)
    hrs, mins = divmod(int(mins), 60)
    if hrs:
        time_str = f"{hrs}h {mins}m {secs:.0f}s"
    elif mins:
        time_str = f"{int(mins)}m {secs:.0f}s"
    else:
        time_str = f"{secs:.1f}s"

    print(f"\n{BOLD}{'═' * 60}{RESET}")
    print(f"  {BOLD}Done!{RESET}  {time_str} elapsed")
    print(f"  {GREEN}✓ {success} succeeded{RESET}   "
          f"{RED}✗ {failed} failed{RESET}   "
          f"{DIM}/ {total_scraped} processed{RESET}")
    if new_part_rows:
        print(f"  {CYAN}→{RESET} {new_part_rows:,} parts appended to "
              f"{BOLD}{OUTPUT_CSV}{RESET}  {DIM}({total_parts_now:,} total){RESET}")
    if new_compat_rows:
        print(f"  {CYAN}→{RESET} {new_compat_rows:,} vehicles appended to "
              f"{BOLD}{COMPAT_CSV}{RESET}  {DIM}({total_compat_now:,} total){RESET}")
    if failed:
        print(f"  {YELLOW}→{RESET} errors appended to {BOLD}{ERRORS_CSV}{RESET}")
    if total_scraped == 0:
        print(f"  {GREEN}All parts already scraped. Nothing to do.{RESET}")
    print(f"{BOLD}{'═' * 60}{RESET}\n")


# ---------------------------------------------------------------------------
# Part number discovery
# ---------------------------------------------------------------------------
def discover_new_parts(
    already_done: set[str],
    need: int | None = None,
) -> tuple[list[str], int]:
    """
    Paginate the search API and collect part numbers not in `already_done`.
    Stops early once `need` new parts are found (None = get all).
    Returns (new_codes, total_in_catalog).
    """
    first_url = SEARCH_URL.format(base=API_BASE, page_size=DISCOVERY_PAGE_SIZE, page=0)
    resp = Fetcher.get(first_url, headers=JSON_HEADERS)
    data = orjson.loads(resp.body)

    pagination = data.get("pagination", {})
    total_results = pagination.get("totalResults", 0)
    total_pages = pagination.get("totalPages", 0)

    new_codes: list[str] = []
    for p in data.get("products", []):
        code = p["code"]
        if code not in already_done:
            new_codes.append(code)

    if need and len(new_codes) >= need:
        return new_codes[:need], total_results

    for page in range(1, total_pages):
        pct = (page + 1) / total_pages * 100
        sys.stdout.write(
            f"{CLEAR_LINE}{CYAN}⠹{RESET} {DIM}Discovering parts... "
            f"page {page + 1:,}/{total_pages:,} ({pct:.1f}%)  "
            f"[{len(new_codes):,} new]{RESET}"
        )
        sys.stdout.flush()

        url = SEARCH_URL.format(base=API_BASE, page_size=DISCOVERY_PAGE_SIZE, page=page)
        try:
            resp = Fetcher.get(url, headers=JSON_HEADERS)
            page_data = orjson.loads(resp.body)
            products = page_data.get("products", [])
            if not products:
                break
            for p in products:
                code = p["code"]
                if code not in already_done:
                    new_codes.append(code)
        except Exception:
            break

        if need and len(new_codes) >= need:
            new_codes = new_codes[:need]
            break

    sys.stdout.write(CLEAR_LINE)
    sys.stdout.flush()
    return new_codes, total_results


# ---------------------------------------------------------------------------
# Already-processed tracking
# ---------------------------------------------------------------------------
def load_already_processed(csv_path: Path, column: str = "part_number") -> set[str]:
    done: set[str] = set()
    if not csv_path.exists():
        return done
    try:
        with open(csv_path, newline="", encoding="utf-8-sig") as f:
            for row in csv.DictReader(f):
                pn = row.get(column, "").strip()
                if pn:
                    done.add(pn)
    except Exception:
        pass
    return done


def count_existing_rows(path: Path) -> int:
    if not path.exists() or path.stat().st_size == 0:
        return 0
    with open(path, newline="", encoding="utf-8-sig") as f:
        return sum(1 for _ in csv.reader(f)) - 1


# ---------------------------------------------------------------------------
# Error logging
# ---------------------------------------------------------------------------
ERROR_COLUMNS = ["timestamp", "part_number", "error_type", "error_message"]


def classify_error(exc: Exception) -> tuple[str, str]:
    msg = str(exc)
    lower = msg.lower()
    if any(kw in lower for kw in ("connectionerror", "connection", "timeout",
                                   "dns", "unreachable", "network")):
        return "CONNECTION_ERROR", msg
    if any(kw in lower for kw in ("ssl", "certificate")):
        return "SSL_ERROR", msg
    return "PARSE_ERROR", msg


def classify_http_error(status: int, body: bytes) -> tuple[str, str]:
    try:
        data = orjson.loads(body)
        api_msg = data.get("errors", [{}])[0].get("message", "")
        if api_msg:
            return "API_ERROR", f"HTTP {status}: {api_msg}"
    except Exception:
        pass
    if status == 404:
        return "NOT_FOUND", "HTTP 404: Part does not exist"
    if status == 429:
        return "RATE_LIMITED", "HTTP 429: Too many requests"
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

    def flush(self, path: Path):
        if not self.errors:
            return
        file_exists = path.exists() and path.stat().st_size > 0
        with open(path, "a", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=ERROR_COLUMNS)
            if not file_exists:
                writer.writeheader()
            writer.writerows(self.errors)
        self.errors.clear()


# ---------------------------------------------------------------------------
# Fetching
# ---------------------------------------------------------------------------
def fetch_json(url: str) -> tuple[dict | None, int]:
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
def extract_part_row(raw: dict) -> dict:
    """Extract a flat row for toyota_parts.csv from raw product API data."""
    price = raw.get("price", {})
    stock = raw.get("stock", {})
    cats = raw.get("categories", [])
    return {
        "part_number": raw.get("code"),
        "name": raw.get("name"),
        "description": raw.get("description"),
        "category": ", ".join(c.get("name", "").strip() for c in cats),
        "manufacturer": raw.get("manufacturer"),
        "original_price_SAR": price.get("value"),
        "discounted_price_SAR": price.get("valueWithDiscount"),
        "discount_percent": price.get("percentageDiscount"),
        "net_price_SAR": price.get("netPrice"),
        "stock_status": stock.get("stockLevelStatus"),
        "stock_level": stock.get("stockLevel"),
        "dimensions": raw.get("sizeDimensions"),
        "weight": raw.get("netWeight"),
        "weight_unit": raw.get("grossWeightUnit"),
        "average_rating": raw.get("averageRating"),
        "num_reviews": raw.get("numberOfReviews"),
    }


def extract_compat_rows(part_number: str, vehicles: list[dict]) -> list[dict]:
    """Extract flat rows for compatibility.csv from raw vehicle data."""
    return [
        {
            "part_number": part_number,
            "vehicle_model": v.get("modelName", "").strip(),
            "catalogue_code": v.get("catalogueCode"),
            "chassis_codes": v.get("modelNotes", "").strip().rstrip(","),
            "year_from": v.get("prodDateFrom"),
            "year_to": v.get("prodDateTo") or "",
        }
        for v in vehicles
    ]


# ---------------------------------------------------------------------------
# CSV schemas
# ---------------------------------------------------------------------------
PARTS_COLUMNS = [
    "part_number", "name", "description", "category", "manufacturer",
    "original_price_SAR", "discounted_price_SAR", "discount_percent",
    "net_price_SAR", "stock_status", "stock_level",
    "dimensions", "weight", "weight_unit",
    "average_rating", "num_reviews",
]

COMPAT_COLUMNS = [
    "part_number", "vehicle_model", "catalogue_code",
    "chassis_codes", "year_from", "year_to",
]


def append_csv(rows: list[dict], path: Path, columns: list[str]):
    if not rows:
        return
    file_exists = path.exists() and path.stat().st_size > 0
    with open(path, "a", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=columns)
        if not file_exists:
            writer.writeheader()
        writer.writerows(rows)


# ---------------------------------------------------------------------------
# CLI argument parsing
# ---------------------------------------------------------------------------
def parse_args() -> int | None:
    """
    Parse --limit N and --test from sys.argv.
    Returns the run limit (None means unlimited).
    """
    if "--test" in sys.argv:
        return 5

    for i, arg in enumerate(sys.argv):
        if arg == "--limit" and i + 1 < len(sys.argv):
            val = int(sys.argv[i + 1])
            return val if val > 0 else None

    return DEFAULT_LIMIT


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    run_limit = parse_args()

    # Phase 1: load already-processed part numbers
    already_done = load_already_processed(OUTPUT_CSV)
    already_errored = load_already_processed(ERRORS_CSV, column="part_number")
    already_all = already_done | already_errored

    # Phase 2: discover new part numbers (stops early when limit is reached)
    print(f"\n{CYAN}⠋{RESET} {DIM}Discovering new part numbers from API...{RESET}", flush=True)
    new_parts, total_in_catalog = discover_new_parts(already_all, need=run_limit)
    print(f"{GREEN}✓{RESET} {DIM}Found {len(new_parts):,} new parts to scrape{RESET}")

    print_header(
        total_catalog=total_in_catalog,
        already_done=len(already_all),
        to_scrape=len(new_parts),
        run_limit=run_limit,
    )

    if not new_parts:
        print(f"  {GREEN}All parts already scraped. Nothing to do.{RESET}\n")
        return

    # Phase 3: scrape
    parts_before = count_existing_rows(OUTPUT_CSV)
    compat_before = count_existing_rows(COMPAT_CSV)
    error_log = ErrorLog()
    total = len(new_parts)
    status = StatusDisplay(total)
    status.start()

    part_batch: list[dict] = []
    compat_batch: list[dict] = []
    total_new_parts = 0
    total_new_compat = 0
    success_count = 0
    start_time = time.time()

    try:
        for i, pn in enumerate(new_parts, 1):
            status.update(part_number=pn, current=i, step="starting")

            # ── Part info ──────────────────────────────────────────────────
            part_row: dict = {"name": ""}
            if SCRAPE_PARTS:
                raw = fetch_part_info(pn, error_log, status)
                if raw is None:
                    status.update(success=False)
                    status.stop()
                    print_result_line(pn, "—", 0, ok=False)
                    status.start()
                    if i < total:
                        time.sleep(DELAY)
                    continue
                part_row = extract_part_row(raw)
                part_batch.append(part_row)

            # ── Compatibility ──────────────────────────────────────────────
            compat_raw: list[dict] = []
            if SCRAPE_COMPATIBILITY:
                compat_raw = fetch_compatibility(pn, error_log, status)
                compat_rows = extract_compat_rows(pn, compat_raw)
                compat_batch.extend(compat_rows)

            success_count += 1
            status.update(success=True)

            status.stop()
            print_result_line(pn, part_row["name"] or "", len(compat_raw), ok=True)
            status.start()

            if len(part_batch) >= FLUSH_EVERY or len(compat_batch) >= FLUSH_EVERY:
                append_csv(part_batch, OUTPUT_CSV, PARTS_COLUMNS)
                append_csv(compat_batch, COMPAT_CSV, COMPAT_COLUMNS)
                error_log.flush(ERRORS_CSV)
                total_new_parts += len(part_batch)
                total_new_compat += len(compat_batch)
                part_batch.clear()
                compat_batch.clear()

            if i < total:
                time.sleep(DELAY)


    except KeyboardInterrupt:
        status.stop()
        print(f"\n\n  {YELLOW}Interrupted! Saving progress...{RESET}")

    # Flush remaining
    if part_batch:
        append_csv(part_batch, OUTPUT_CSV, PARTS_COLUMNS)
        total_new_parts += len(part_batch)
    if compat_batch:
        append_csv(compat_batch, COMPAT_CSV, COMPAT_COLUMNS)
        total_new_compat += len(compat_batch)
    error_log.flush(ERRORS_CSV)

    status.update(current=total)
    status.stop()

    elapsed = time.time() - start_time

    print_summary(
        success=success_count,
        failed=total - success_count,
        total_scraped=total,
        new_part_rows=total_new_parts,
        new_compat_rows=total_new_compat,
        elapsed=elapsed,
        total_parts_now=parts_before + total_new_parts,
        total_compat_now=compat_before + total_new_compat,
    )


if __name__ == "__main__":
    main()

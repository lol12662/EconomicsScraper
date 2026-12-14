#!/usr/bin/env python3
"""
Scrape WSJ Treasury data and export:
- Maturity
- Coupon
- Asked Yield
- Article Date
- Last Payment Date
- Days Since Last Payment
- Payments Until Maturity
- Coupon Payment
- PV

Install:
    python -m pip install pandas openpyxl requests playwright
    python -m playwright install chromium

Run:
    python wsj_treasury_scraper.py --output treasuries.xlsx
    python wsj_treasury_scraper.py --output treasuries.xlsx --reference-date 2026-05-18
"""

from __future__ import annotations

import argparse
import calendar
import json
import os
import re
import sys
from datetime import date
from pathlib import Path
from typing import Any, Iterable, List, Optional, Sequence

import pandas as pd
import requests

DEFAULT_URL = "https://www.wsj.com/market-data/bonds/treasuries#treasuryB"


def safe_output_path(path: "Path") -> "Path":
    """
    Return `path` if it can be written to.
    If the file exists and is locked (e.g. open in Excel), auto-increment
    the stem: report.xlsx → report_1.xlsx → report_2.xlsx … until a free
    name is found.
    """
    from pathlib import Path as _Path
    path = _Path(path)
    if not path.exists():
        return path
    # Try opening for exclusive write — if it fails, the file is locked
    for attempt in range(1, 100):
        try:
            with open(path, "r+b"):
                return path          # writable, use it
        except PermissionError:
            pass
        path = path.with_stem(f"{path.stem.rstrip('_0123456789')}_{attempt}")
    return path                      # give up and try anyway

TARGET_COLUMNS = ["Maturity", "Coupon", "Asked Yield"]

# ── Change this value to set the default Delta ────────────────────────────────
# Delta is the yield shift used for PV1, P1, PVUP, PVDN, and EF_DURATION.
# Expressed as a decimal fraction:  0.01 = 1%,  0.007 = 0.7%,  0.005 = 0.5%
DEFAULT_DELTA: float = 0.01
# ─────────────────────────────────────────────────────────────────────────────


# ============================================================
# PLAYWRIGHT BROWSER PATH RESOLUTION
# ============================================================

def _configure_playwright_browsers() -> None:
    """Point Playwright at a browser directory that works in frozen EXEs.

    Priority order:
    1) a bundled `ms-playwright` folder next to the EXE / inside _MEIPASS
    2) the standard user install location on Windows
    3) the standard cache locations on other platforms
    """
    if os.environ.get("PLAYWRIGHT_BROWSERS_PATH"):
        return

    candidates = []

    frozen_root = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    candidates.append(frozen_root / "ms-playwright")
    candidates.append(Path(__file__).resolve().parent / "ms-playwright")

    localappdata = os.environ.get("LOCALAPPDATA")
    if localappdata:
        candidates.append(Path(localappdata) / "ms-playwright")

    if os.name == "nt":
        appdata = os.environ.get("APPDATA")
        if appdata:
            candidates.append(Path(appdata) / "ms-playwright")

    candidates.append(Path.home() / ".cache" / "ms-playwright")
    candidates.append(Path.home() / ".cache" / "ms-playwright" / "chromium")

    for candidate in candidates:
        try:
            if candidate.exists():
                os.environ["PLAYWRIGHT_BROWSERS_PATH"] = str(candidate)
                return
        except Exception:
            continue


_configure_playwright_browsers()


# ============================================================
# DATE HELPERS
# ============================================================

def _safe_date(year: int, month: int, day: int) -> date:
    last_day = calendar.monthrange(year, month)[1]
    return date(year, month, min(day, last_day))


def parse_any_date(value) -> date:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        raise ValueError("Date value is empty")

    if isinstance(value, date):
        return value

    parsed = pd.to_datetime(value, errors="coerce")
    if pd.isna(parsed):
        raise ValueError(f"Could not parse date value: {value!r}")

    return parsed.date()


def closest_past_payment_date(maturity_value, reference_date: date) -> date:
    """
    Find the closest semiannual payment date on or before reference_date.
    """
    maturity_date = parse_any_date(maturity_value)
    maturity_month = maturity_date.month
    maturity_day = maturity_date.day
    previous_month = ((maturity_month - 7) % 12) + 1  # six months earlier

    candidates = []
    for year in (reference_date.year - 1, reference_date.year, reference_date.year + 1):
        candidates.append(_safe_date(year, maturity_month, maturity_day))
        candidates.append(_safe_date(year, previous_month, maturity_day))

    past_candidates = [d for d in candidates if d <= reference_date]
    if not past_candidates:
        raise ValueError(f"No valid past payment date found for maturity {maturity_value!r}")

    return max(past_candidates)


def days_since_last_payment(maturity_value, reference_date: date) -> int:
    last_payment = closest_past_payment_date(maturity_value, reference_date)
    return (reference_date - last_payment).days


def count_payments_until_maturity(maturity_value, reference_date: date) -> int:
    """
    Count semiannual payments from the reference date until maturity,
    INCLUDING the maturity payment itself.
    """
    maturity_date = parse_any_date(maturity_value)
    maturity_month = maturity_date.month
    maturity_day = maturity_date.day
    previous_month = ((maturity_month - 7) % 12) + 1

    payments = []
    for year in range(reference_date.year - 1, maturity_date.year + 2):
        payments.append(_safe_date(year, maturity_month, maturity_day))
        payments.append(_safe_date(year, previous_month, maturity_day))

    valid_payments = sorted(d for d in set(payments) if reference_date < d <= maturity_date)
    return len(valid_payments)


# ============================================================
# BOND PV
# ============================================================

def bond_present_value(
    ask_yield,
    payments_until_maturity,
    coupon_payment,
    face_value=1000,
):
    """
    Bond present value formula.

    Inputs:
        ask_yield               -> annual yield (percent or decimal)
        payments_until_maturity -> number of semiannual periods
        coupon_payment          -> coupon payment per period
        face_value              -> maturity value
    """
    y = float(ask_yield)

    # Convert percentage to decimal if needed
    if y > 1:
        y = y / 100.0

    r = y / 2
    n = int(payments_until_maturity)
    c = float(coupon_payment)
    fv = float(face_value)

    if n <= 0:
        return fv

    if abs(r) < 1e-12:
        return (c * n) + fv

    pv_coupons = c * (1 - (1 + r) ** (-n)) / r
    pv_face = fv / ((1 + r) ** n)
    return pv_coupons + pv_face

def bond_future_value(
    ask_yield,
    payments_until_maturity,
    coupon_payment,
    face_value=1000,
):
    """
    Bond present value formula.

    Inputs:
        ask_yield               -> annual yield (percent or decimal)
        payments_until_maturity -> number of semiannual periods
        coupon_payment          -> coupon payment per period
        face_value              -> maturity value
    """
    y = float(ask_yield)

    # Convert percentage to decimal if needed
    if y > 1:
        y = y / 100.0

    r = y / 2
    n = int(payments_until_maturity)
    c = float(coupon_payment)
    fv = float(face_value)

    if n <= 0:
        return fv
    if n <= 2:
        return fv   # 1- or 2-payment bonds: PV1 = face value by convention
    n -= 2
    if abs(r) < 1e-12:
        return (c * n) + fv

    pv_coupons = c * (1 - (1 + r) ** (-n)) / r
    pv_face = fv / ((1 + r) ** n)
    return pv_coupons + pv_face


# ============================================================
# REFERENCE DATE EXTRACTION
# ============================================================

def parse_date_string(value: str) -> Optional[date]:
    if not value:
        return None

    parsed = pd.to_datetime(value, errors="coerce", utc=True)
    if pd.isna(parsed):
        parsed = pd.to_datetime(value, errors="coerce")

    if pd.isna(parsed):
        return None

    return parsed.date()


def first_regex_match(patterns: Sequence[str], text: str) -> Optional[str]:
    for pattern in patterns:
        m = re.search(pattern, text, flags=re.IGNORECASE | re.DOTALL)
        if m:
            return m.group(1).strip()
    return None


def parse_reference_date_from_html(html: str) -> Optional[date]:
    patterns = [
        # WSJ treasury page: <span class="WSJBase--card__timestamp--...">Friday, July 31, 2026</span>
        r'<span[^>]*WSJBase--card__timestamp[^>]*>([^<]+)</span>',
        # Standard meta tags
        r'<meta[^>]+property=["\']article:published_time["\'][^>]+content=["\']([^"\']+)["\']',
        r'<meta[^>]+name=["\']article:published_time["\'][^>]+content=["\']([^"\']+)["\']',
        r'<meta[^>]+property=["\']article:modified_time["\'][^>]+content=["\']([^"\']+)["\']',
        r'<meta[^>]+name=["\']article:modified_time["\'][^>]+content=["\']([^"\']+)["\']',
        r'<meta[^>]+name=["\']parsely-pub-date["\'][^>]+content=["\']([^"\']+)["\']',
        r'<meta[^>]+property=["\']og:updated_time["\'][^>]+content=["\']([^"\']+)["\']',
        r'"datePublished"\s*:\s*"([^"]+)"',
        r'"dateModified"\s*:\s*"([^"]+)"',
        r'<time[^>]+datetime=["\']([^"\']+)["\']',
        r"\bPublished\s+([A-Za-z]+\s+\d{1,2},\s+\d{4})\b",
        r"\bUpdated\s+([A-Za-z]+\s+\d{1,2},\s+\d{4})\b",
        r"\bAs of\s+([A-Za-z]+\s+\d{1,2},\s+\d{4})\b",
        # Day-of-week + Month date fallback e.g. "Friday, July 31, 2026"
        r"\b(?:Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday),\s+([A-Za-z]+\s+\d{1,2},\s+\d{4})\b",
    ]

    raw = first_regex_match(patterns, html)
    if raw:
        # Strip leading day-of-week if present (e.g. "Friday, July 31, 2026" → "July 31, 2026")
        raw = re.sub(r'^(?:Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday),\s*', '', raw.strip())
        return parse_date_string(raw)
    return None


def get_reference_date(url: str, explicit_reference_date: Optional[str] = None) -> date:
    if explicit_reference_date:
        parsed = parse_date_string(explicit_reference_date)
        if parsed is None:
            raise ValueError(f"Could not parse --reference-date: {explicit_reference_date!r}")
        return parsed

    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/124.0.0.0 Safari/537.36"
        ),
        "Accept-Language": "en-US,en;q=0.9",
    }

    try:
        resp = requests.get(url, headers=headers, timeout=30)
        resp.raise_for_status()
        parsed = parse_reference_date_from_html(resp.text)
        if parsed is not None:
            return parsed
    except Exception:
        pass

    # Playwright fallback for date metadata
    try:
        from playwright.sync_api import sync_playwright

        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            page = browser.new_page(user_agent=headers["User-Agent"], viewport={"width": 1600, "height": 1400})
            page.goto(url, wait_until="domcontentloaded", timeout=120_000)
            page.wait_for_timeout(5000)

            for selector in [
                # WSJ treasury timestamp span (highest priority)
                "[class*='WSJBase--card__timestamp']",
                "[class*='card__timestamp']",
                # Standard meta tags
                "meta[property='article:published_time']",
                "meta[name='article:published_time']",
                "meta[property='article:modified_time']",
                "meta[name='article:modified_time']",
                "meta[name='parsely-pub-date']",
                "meta[property='og:updated_time']",
            ]:
                loc = page.locator(selector)
                if loc.count() > 0:
                    # Span elements: read inner text; meta elements: read content attribute
                    if selector.startswith("[class"):
                        raw_text = loc.first.inner_text().strip()
                        # Strip leading day-of-week e.g. "Friday, July 31, 2026"
                        raw_text = re.sub(
                            r'^(?:Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday),\s*',
                            '', raw_text
                        )
                        parsed = parse_date_string(raw_text) if raw_text else None
                    else:
                        content = loc.first.get_attribute("content")
                        parsed = parse_date_string(content) if content else None
                    if parsed is not None:
                        browser.close()
                        return parsed

            html = page.content()
            browser.close()
            parsed = parse_reference_date_from_html(html)
            if parsed is not None:
                return parsed
    except Exception:
        pass

    today = date.today()
    print(
        f"Warning: could not determine article date. Using today's date instead: {today.isoformat()}",
        file=sys.stderr,
    )
    return today


# ============================================================
# TABLE / JSON EXTRACTION HELPERS
# ============================================================

def normalize_col(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(name).strip().lower())


def normalize_target_headers(headers: Sequence[str]) -> List[str]:
    out = []
    for h in headers:
        n = normalize_col(h)
        if n in {"askedyield", "askyield", "askyld"}:
            out.append("Asked Yield")
        elif n == "maturity":
            out.append("Maturity")
        elif n == "coupon":
            out.append("Coupon")
        else:
            out.append(str(h).strip())
    return out


def filter_target_columns(df: pd.DataFrame) -> pd.DataFrame:
    rename_map = {}
    for col in df.columns:
        n = normalize_col(col)
        if n == normalize_col("Maturity"):
            rename_map[col] = "Maturity"
        elif n == normalize_col("Coupon"):
            rename_map[col] = "Coupon"
        elif n in {
            normalize_col("Asked Yield"),
            normalize_col("Ask Yield"),
            normalize_col("AskYld"),
        }:
            rename_map[col] = "Asked Yield"

    df = df.rename(columns=rename_map)
    keep = [c for c in TARGET_COLUMNS if c in df.columns]
    if len(keep) != 3:
        return pd.DataFrame(columns=TARGET_COLUMNS)

    out = df[keep].copy()
    out.columns = TARGET_COLUMNS
    return out


def table_from_rows(headers: Sequence[str], rows: Sequence[Sequence[str]]) -> pd.DataFrame:
    headers = normalize_target_headers(headers)
    data = []
    for row in rows:
        row = [str(c).strip() for c in row]
        if len(row) < len(headers):
            row = list(row) + [""] * (len(headers) - len(row))
        elif len(row) > len(headers):
            row = list(row[: len(headers)])
        data.append(row)
    return pd.DataFrame(data, columns=headers)


def extract_records_from_obj(obj: Any) -> List[dict]:
    found: List[dict] = []

    def walk(x: Any):
        if isinstance(x, dict):
            norm_keys = {normalize_col(k): k for k in x.keys()}
            has_maturity = normalize_col("Maturity") in norm_keys
            has_coupon = normalize_col("Coupon") in norm_keys
            has_asked = (
                normalize_col("Asked Yield") in norm_keys
                or normalize_col("Ask Yield") in norm_keys
            )

            if has_maturity and has_coupon and has_asked:
                found.append(x)

            for v in x.values():
                walk(v)

        elif isinstance(x, list):
            for item in x:
                walk(item)

    walk(obj)
    return found


def records_to_df(records: List[dict]) -> pd.DataFrame:
    rows = []
    for rec in records:
        row = {}
        for key, val in rec.items():
            nk = normalize_col(key)
            if nk == normalize_col("Maturity"):
                row["Maturity"] = val
            elif nk == normalize_col("Coupon"):
                row["Coupon"] = val
            elif nk in {
                normalize_col("Asked Yield"),
                normalize_col("Ask Yield"),
                normalize_col("AskYld"),
            }:
                row["Asked Yield"] = val
        if len(row) == 3:
            rows.append(row)

    if not rows:
        return pd.DataFrame(columns=TARGET_COLUMNS)

    df = pd.DataFrame(rows)
    return df[TARGET_COLUMNS]


def try_parse_json_text(text: str) -> Optional[pd.DataFrame]:
    text = text.strip()
    if not text:
        return None

    # Direct JSON
    try:
        obj = json.loads(text)
        records = extract_records_from_obj(obj)
        if records:
            return records_to_df(records)
    except Exception:
        pass

    # Regex-based JSON fragment search
    patterns = [
        r'(\{[^{}]{0,4000}?"Maturity"[^{}]{0,4000}?"Coupon"[^{}]{0,4000}?"Asked Yield"[^{}]{0,4000}?\})',
        r'(\{[^{}]{0,4000}?"Maturity"[^{}]{0,4000}?"Coupon"[^{}]{0,4000}?"Ask Yield"[^{}]{0,4000}?\})',
    ]
    for pat in patterns:
        for m in re.finditer(pat, text, re.IGNORECASE | re.DOTALL):
            frag = m.group(1)
            try:
                obj = json.loads(frag)
                records = extract_records_from_obj(obj)
                if records:
                    return records_to_df(records)
            except Exception:
                continue

    return None


def parse_html_tables(html: str) -> Optional[pd.DataFrame]:
    try:
        tables = pd.read_html(html)
    except Exception:
        return None

    for table in tables:
        out = filter_target_columns(table)
        if not out.empty:
            return out
    return None


def fetch_with_requests(url: str) -> Optional[pd.DataFrame]:
    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/124.0.0.0 Safari/537.36"
        ),
        "Accept-Language": "en-US,en;q=0.9",
    }

    resp = requests.get(url, headers=headers, timeout=30)
    resp.raise_for_status()
    html = resp.text

    df = parse_html_tables(html)
    if df is not None:
        return df

    # Try script tags
    script_matches = re.findall(
        r"<script[^>]*>(.*?)</script>",
        html,
        re.DOTALL | re.IGNORECASE,
    )
    for script_text in script_matches:
        df = try_parse_json_text(script_text)
        if df is not None and not df.empty:
            return df

    # Try whole HTML as a JSON container if the page ships embedded state
    df = try_parse_json_text(html)
    if df is not None and not df.empty:
        return df

    return None


def extract_with_playwright(url: str) -> Optional[pd.DataFrame]:
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        return None

    user_agent = (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    )

    collected_texts: List[str] = []

    def on_response(resp):
        try:
            ct = (resp.headers.get("content-type") or "").lower()
            if "json" in ct or "text" in ct or "javascript" in ct:
                txt = resp.text()
                if txt:
                    collected_texts.append(txt)
        except Exception:
            pass

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page(user_agent=user_agent, viewport={"width": 1600, "height": 1400})
        page.on("response", on_response)

        page.goto(url, wait_until="domcontentloaded", timeout=120_000)
        page.wait_for_timeout(7000)

        # 1) Standard tables/grids
        for selector in ["table", "[role='table']", "[role='grid']"]:
            count = page.locator(selector).count()
            for i in range(count):
                root = page.locator(selector).nth(i)
                headers = [
                    t.strip()
                    for t in root.locator("th, [role='columnheader']").all_inner_texts()
                    if t.strip()
                ]
                if not headers:
                    first_row = root.locator("tr, [role='row']").first
                    headers = [
                        t.strip()
                        for t in first_row.locator(
                            "th, td, [role='columnheader'], [role='gridcell']"
                        ).all_inner_texts()
                        if t.strip()
                    ]
                if not headers:
                    continue

                rows = []
                for row in root.locator("tr, [role='row']").all()[1:]:
                    cells = [
                        t.strip()
                        for t in row.locator("th, td, [role='gridcell']").all_inner_texts()
                    ]
                    cells = [c for c in cells if c != ""]
                    if cells:
                        rows.append(cells)

                if rows:
                    df = table_from_rows(headers, rows)
                    out = filter_target_columns(df)
                    if not out.empty:
                        browser.close()
                        return out

        # 2) Visible page text
        body_text = page.locator("body").inner_text(timeout=10_000)
        html = page.content()
        browser.close()

    # 3) Parse rendered HTML
    df = parse_html_tables(html)
    if df is not None:
        return df

    # 4) Parse embedded JSON/state in rendered HTML
    df = try_parse_json_text(html)
    if df is not None and not df.empty:
        return df

    # 5) Parse JSON captured from network responses
    for txt in collected_texts:
        df = try_parse_json_text(txt)
        if df is not None and not df.empty:
            return df

    # 6) Very last resort: reconstruct from visible lines
    lines = [re.sub(r"\s+", " ", ln).strip() for ln in body_text.splitlines()]
    lines = [ln for ln in lines if ln]

    header_idx = None
    for i, line in enumerate(lines):
        low = line.lower()
        if "maturity" in low and "coupon" in low and "asked yield" in low:
            header_idx = i
            break

    if header_idx is None:
        return None

    data_lines = lines[header_idx + 1:]
    rows = []
    for line in data_lines:
        parts = [p.strip() for p in re.split(r"\s{2,}", line) if p.strip()]
        if len(parts) >= 3:
            rows.append(parts[:3])

    if rows:
        return pd.DataFrame(rows, columns=TARGET_COLUMNS)

    return None


# ============================================================
def scrape_treasuries(url: str) -> pd.DataFrame:
    df = None

    try:
        df = fetch_with_requests(url)
    except Exception:
        df = None

    if df is None:
        df = extract_with_playwright(url)

    if df is None or df.empty:
        raise RuntimeError(
            "Could not extract Treasury table from page."
        )

    for col in df.columns:
        df[col] = df[col].astype(str).str.strip()

    missing = [c for c in TARGET_COLUMNS if c not in df.columns]
    if missing:
        raise RuntimeError(f"Missing expected columns after parsing: {missing}")

    return df[TARGET_COLUMNS].copy()

def macaulay_duration(
    settlement_date,
    maturity_date,
    coupon_rate,
    ask_yield,
    face_value=1000,
    frequency=2,):
    """
    Calculate Macaulay Duration for a bond.

    Inputs:
        settlement_date -> current/article date
        maturity_date   -> maturity date
        coupon_rate     -> annual coupon rate as decimal
        ask_yield       -> annual yield as decimal
        face_value      -> par value
        frequency       -> coupon frequency (2 for Treasuries)

    Returns:
        Macaulay Duration in years
    """

    settlement = parse_any_date(settlement_date)
    maturity = parse_any_date(maturity_date)

    # Total years to maturity
    years_to_maturity = (maturity - settlement).days / 365.25

    # Number of coupon periods
    n_periods = int(round(years_to_maturity * frequency))

    if n_periods <= 0:
        return 0.0

    # Periodic values
    y = ask_yield / frequency
    c = (coupon_rate * face_value) / frequency

    weighted_pv_sum = 0.0
    pv_total = 0.0

    for t in range(1, n_periods + 1):

        cash_flow = c

        # Final period includes principal repayment
        if t == n_periods:
            cash_flow += face_value

        pv = cash_flow / ((1 + y) ** t)

        weighted_pv_sum += t * pv
        pv_total += pv

    # Duration in periods
    duration_periods = weighted_pv_sum / pv_total

    # Convert periods -> years
    duration_years = duration_periods / frequency

    return duration_years

def modified_duration(
    settlement_date,
    maturity_date,
    coupon_rate,
    ask_yield,
    face_value=1000,
    frequency=2,
):
    """
    Calculate Modified Duration.

    Inputs:
        settlement_date -> current/article date
        maturity_date   -> maturity date
        coupon_rate     -> annual coupon rate as decimal
        ask_yield       -> annual yield as decimal
        face_value      -> bond par value
        frequency       -> coupon frequency (2 for Treasuries)

    Returns:
        Modified Duration in years
    """

    mac_dur = macaulay_duration(
        settlement_date=settlement_date,
        maturity_date=maturity_date,
        coupon_rate=coupon_rate,
        ask_yield=ask_yield,
        face_value=face_value,
        frequency=frequency,
    )

    y = ask_yield

    return mac_dur / (1 + y / frequency)
# ============================================================
# OUTPUT ENRICHMENT
# ============================================================

def add_payment_columns(
    df: pd.DataFrame,
    reference_date: date,
    delta: float = DEFAULT_DELTA,
) -> pd.DataFrame:
    """Compute bond analytics columns.

    Parameters
    ----------
    df             : DataFrame from scrape_treasuries()
    reference_date : settlement / article date
    delta          : yield shift used for PV1/P1/PVUP/PVDN/EF_DURATION.
                     Expressed as a decimal fraction, e.g. 0.01 = 1%, 0.007 = 0.7%.
                     Default is 0.01 (1%).
    """
    df = df.copy()

    # Convert delta to percentage-point units (same scale as Asked Yield column)
    # Asked Yield is stored as e.g. 4.31 (meaning 4.31%), so delta_pp = 0.007*100 = 0.7
    delta_pp = delta * 100.0

    df["Article Date"] = reference_date

    df["Previous Payment Date"] = df["Maturity"].apply(
        lambda x: closest_past_payment_date(x, reference_date)
    )

    df["Days Since Previous Payment"] = df["Maturity"].apply(
        lambda x: days_since_last_payment(x, reference_date)
    )

    df["Payments Until Maturity"] = df["Maturity"].apply(
        lambda x: count_payments_until_maturity(x, reference_date)
    )

    df["Coupon"] = pd.to_numeric(df["Coupon"], errors="coerce")
    df["Asked Yield"] = pd.to_numeric(df["Asked Yield"], errors="coerce")

    df["Coupon Payment"] = (df["Coupon"] / 2.0) * 10

    df["PV0"] = df.apply(
        lambda row: bond_present_value(
            ask_yield=row["Asked Yield"],
            payments_until_maturity=row["Payments Until Maturity"],
            coupon_payment=row["Coupon Payment"],
            face_value=1000,
        ),
        axis=1,
    )
    df["PV1"] = df.apply(
        lambda row: bond_future_value(
            ask_yield=row["Asked Yield"] + delta_pp,
            payments_until_maturity=row["Payments Until Maturity"],
            coupon_payment=row["Coupon Payment"],
            face_value=1000,
        ),
        axis=1,
    )
    df["P0"] = df["PV0"] * (1 + df["Asked Yield"] / 200) ** (df["Days Since Previous Payment"] / 182)
    df["P1"] = df["PV1"] * (1 + (df["Asked Yield"] + delta_pp) / 200) ** (df["Days Since Previous Payment"] / 182)
    df["Simulated Return"] = -(df["P1"] - df["P0"] + df["Coupon"] * 10) / df["P0"]
    df["MACAULAY DURATION"] = df.apply(
        lambda row: macaulay_duration(
            settlement_date=reference_date,
            maturity_date=row["Maturity"],
            coupon_rate=row["Coupon"] / 100,
            ask_yield=row["Asked Yield"] / 100,
            face_value=1000,
            frequency=2,
        ),
        axis=1,
    )
    df["MODIFIED DURATION"] = df.apply(
        lambda row: modified_duration(
            settlement_date=reference_date,
            maturity_date=row["Maturity"],
            coupon_rate=row["Coupon"] / 100,
            ask_yield=row["Asked Yield"] / 100,
            face_value=1000,
            frequency=2,
        ),
        axis=1,
    )
    df["PVUP"] = df.apply(
        lambda row: bond_present_value(
            ask_yield=row["Asked Yield"] + delta_pp,
            payments_until_maturity=row["Payments Until Maturity"],
            coupon_payment=row["Coupon Payment"],
            face_value=1000,
        ),
        axis=1,
    )
    df["PVDN"] = df.apply(
        lambda row: bond_present_value(
            ask_yield=row["Asked Yield"] - delta_pp,
            payments_until_maturity=row["Payments Until Maturity"],
            coupon_payment=row["Coupon Payment"],
            face_value=1000,
        ),
        axis=1,
    )
    df["PUP"] = df["PVUP"] * (1 + (df["Asked Yield"] + delta_pp) / 200) ** (df["Days Since Previous Payment"] / 182)
    df["PDN"] = df["PVDN"] * (1 + (df["Asked Yield"] - delta_pp) / 200) ** (df["Days Since Previous Payment"] / 182)
    df["EF_DURATION"] = (df["PDN"] - df["PUP"]) / (2 * delta * df["P0"])
    return df


# ============================================================
# WSJ BOND REGRESSIONS
# ============================================================

def run_wsj_regressions(df: pd.DataFrame) -> pd.DataFrame:
    """
    Run 4 OLS regressions on WSJ Treasury data.
    Dependent variable : Asked Yield
    Independent vars   : Macaulay Duration, Modified Duration,
                         EF_DURATION, Simulated Return (one each)

    Returns a tidy summary DataFrame with one block of rows per model,
    suitable for writing directly to an Excel sheet.
    """
    try:
        import statsmodels.formula.api as smf
    except ImportError as e:
        raise ImportError(
            "statsmodels is required for regressions. "
            "Run: pip install statsmodels"
        ) from e

    dep_var = "Asked_Yield"   # statsmodels formula-safe name (no spaces)
    models = [
        ("Macaulay Duration",  "MACAULAY_DURATION"),
        ("Modified Duration",  "MODIFIED_DURATION"),
        ("Effective Duration", "EF_DURATION"),
        ("Simulated Return",   "Simulated_Return"),
    ]

    # Rename columns to formula-safe names for statsmodels
    rename = {
        "Asked Yield":       dep_var,
        "MACAULAY DURATION": "MACAULAY_DURATION",
        "MODIFIED DURATION": "MODIFIED_DURATION",
        "EF_DURATION":       "EF_DURATION",
        "Simulated Return":  "Simulated_Return",
    }
    reg_df = df.rename(columns=rename)

    all_cols = [dep_var] + [v for _, v in models]
    missing  = [c for c in all_cols if c not in reg_df.columns]
    if missing:
        raise ValueError(
            f"Regression columns not found: {missing}. "
            "Run scrape_treasuries + add_payment_columns first."
        )

    reg_df = reg_df[all_cols].dropna()

    summary_rows: list[dict] = []

    for label, indep_var in models:
        formula = f"{dep_var} ~ {indep_var}"
        fit     = smf.ols(formula, data=reg_df).fit()

        # Header row for this model
        summary_rows.append({
            "Model":       f"Ask Yield ~ {label}",
            "Metric":      "",
            "Coefficient": "",
            "Std Error":   "",
            "t-stat":      "",
            "p-value":     "",
            "R-squared":   "",
            "Adj R-sq":    "",
            "Observations":"",
        })

        # Stats row
        summary_rows.append({
            "Model":        "",
            "Metric":       "Model Stats",
            "Coefficient":  "",
            "Std Error":    "",
            "t-stat":       "",
            "p-value":      "",
            "R-squared":    round(float(fit.rsquared),     6),
            "Adj R-sq":     round(float(fit.rsquared_adj), 6),
            "Observations": int(fit.nobs),
        })

        # One row per coefficient (Intercept + slope)
        for param in fit.params.index:
            display = "Intercept" if param == "Intercept" else label
            summary_rows.append({
                "Model":        "",
                "Metric":       display,
                "Coefficient":  round(float(fit.params[param]),   6),
                "Std Error":    round(float(fit.bse[param]),      6),
                "t-stat":       round(float(fit.tvalues[param]),  4),
                "p-value":      round(float(fit.pvalues[param]),  6),
                "R-squared":    "",
                "Adj R-sq":     "",
                "Observations": "",
            })

        # Blank separator row
        summary_rows.append({k: "" for k in summary_rows[0]})

    return pd.DataFrame(summary_rows)


def build_regression_chart_image(df: pd.DataFrame) -> Optional[bytes]:
    """
    Build a 2×2 grid of scatter + regression line plots.
    One subplot per model: Asked Yield vs each of
      Macaulay Duration, Modified Duration, EF_DURATION, Simulated Return.
    Returns the chart as PNG bytes, or None if matplotlib is unavailable.
    """
    try:
        import matplotlib
        matplotlib.use("Agg")   # non-interactive backend (no window)
        import matplotlib.pyplot as plt
        import matplotlib.gridspec as gridspec
        import numpy as np
        import io
    except ImportError:
        return None

    rename = {
        "Asked Yield":       "Asked Yield",
        "MACAULAY DURATION": "MACAULAY DURATION",
        "MODIFIED DURATION": "MODIFIED DURATION",
        "EF_DURATION":       "EF_DURATION",
        "Simulated Return":  "Simulated Return",
    }
    plot_df = df.rename(columns=rename)

    models = [
        ("Macaulay Duration",  "MACAULAY DURATION"),
        ("Modified Duration",  "MODIFIED DURATION"),
        ("Effective Duration", "EF_DURATION"),
        ("Simulated Return",   "Simulated Return"),
    ]

    fig = plt.figure(figsize=(14, 10))
    fig.suptitle("Ask Yield Regressions", fontsize=15, fontweight="bold", y=0.98)
    gs  = gridspec.GridSpec(2, 2, figure=fig, hspace=0.45, wspace=0.35)

    colors = ["#2196F3", "#4CAF50", "#FF9800", "#E91E63"]

    for idx, (label, col) in enumerate(models):
        ax = fig.add_subplot(gs[idx // 2, idx % 2])

        sub = plot_df[["Asked Yield", col]].dropna()
        if sub.empty or col not in sub.columns:
            ax.set_title(f"Ask Yield ~ {label}\n(no data)", fontsize=10)
            continue

        x = sub[col].values.astype(float)
        y = sub["Asked Yield"].values.astype(float)

        # Scatter
        ax.scatter(x, y, color=colors[idx], alpha=0.65, s=40, zorder=3,
                   edgecolors="white", linewidth=0.5)

        # Regression line
        if len(x) >= 2:
            m, b   = np.polyfit(x, y, 1)
            x_line = np.linspace(x.min(), x.max(), 200)
            ax.plot(x_line, m * x_line + b, color=colors[idx],
                    linewidth=2, zorder=4)

            # R²
            y_hat = m * x + b
            ss_res = np.sum((y - y_hat) ** 2)
            ss_tot = np.sum((y - y.mean()) ** 2)
            r2 = 1 - ss_res / ss_tot if ss_tot > 0 else float("nan")

            # Equation + R² annotation
            sign  = "+" if b >= 0 else "-"
            eq    = f"y = {m:.4f}x {sign} {abs(b):.4f}"
            r2txt = f"R² = {r2:.4f}"
            ax.text(0.05, 0.93, eq,    transform=ax.transAxes, fontsize=8,
                    color="black", verticalalignment="top")
            ax.text(0.05, 0.82, r2txt, transform=ax.transAxes, fontsize=9,
                    color=colors[idx], fontweight="bold", verticalalignment="top")

        ax.set_title(f"Ask Yield  ~  {label}", fontsize=10, fontweight="bold", pad=6)
        ax.set_xlabel(label, fontsize=8)
        ax.set_ylabel("Ask Yield (%)", fontsize=8)
        ax.tick_params(labelsize=7)
        ax.grid(True, linestyle="--", alpha=0.35, zorder=0)
        ax.set_axisbelow(True)

    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=150, bbox_inches="tight")
    plt.close(fig)
    buf.seek(0)
    return buf.read()


# ============================================================
# MAIN
# ============================================================

def main(argv: Optional[Iterable[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Scrape WSJ Treasury bond quotes to Excel")
    parser.add_argument("--url", default=None, help="Override the default WSJ URL")
    parser.add_argument("--output", default=None, help="Output Excel file path (default: wsj_treasuries.xlsx)")
    parser.add_argument(
        "--reference-date",
        default=None,
        help="Override the article date with YYYY-MM-DD",
    )
    parser.add_argument(
        "--delta",
        type=float,
        default=DEFAULT_DELTA,
        help=(
            f"Yield shift for PV1, P1, PVUP, PVDN, EF_DURATION. "
            f"Expressed as a decimal fraction: 0.01 = 1%%, 0.007 = 0.7%%. "
            f"Current default: {DEFAULT_DELTA} ({DEFAULT_DELTA*100:.4g}%%)."
        ),
    )
    args = parser.parse_args(list(argv) if argv is not None else None)

    # ── WSJ path ───────────────────────────────────────────────────────────────
    url = args.url or DEFAULT_URL
    output_path = safe_output_path(Path(args.output or "wsj_treasuries.xlsx"))
    output_path.parent.mkdir(parents=True, exist_ok=True)

    reference_date = get_reference_date(url, args.reference_date)
    df = scrape_treasuries(url)
    df = add_payment_columns(df, reference_date, delta=args.delta)

    delta_pct = args.delta * 100
    # Row layout:
    #   Row 1  → Date header (reference date or today)
    #   Row 2  → blank separator
    #   Rows 3–16 → formula legend (14 rows)
    #   Row 17+   → data header + rows
    DATE_ROW    = 1
    FORMULA_ROW = 3
    formula_rows = 17    # data starts after row 17 (0-indexed = startrow=17)
    sheet_name = "Treasuries"

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name, startrow=formula_rows)
        ws = writer.book[sheet_name]

        from openpyxl.styles import Font, PatternFill, Alignment
        from datetime import date as _date

        # ── Row 1: WSJ date header ────────────────────────────────────────────
        display_date = reference_date.strftime("%B %d, %Y")
        ws["A1"] = f"WSJ Reference Date: {display_date}"
        ws.merge_cells("A1:J1")
        ws["A1"].font      = Font(bold=True, size=16, color="FFFFFF")
        ws["A1"].fill      = PatternFill("solid", fgColor="1F4E79")
        ws["A1"].alignment = Alignment(horizontal="left", vertical="center",
                                       indent=1, wrap_text=False)
        ws.row_dimensions[1].height = 30

        # ── Row 2: Delta ──────────────────────────────────────────────────────
        ws["A2"] = f"Delta: {args.delta}  ({delta_pct:.4g}% yield shift)"
        ws.merge_cells("A2:J2")
        ws["A2"].font      = Font(bold=True, size=11, color="FFFFFF")
        ws["A2"].fill      = PatternFill("solid", fgColor="2E75B6")
        ws["A2"].alignment = Alignment(horizontal="left", vertical="center",
                                       indent=1, wrap_text=False)
        ws.row_dimensions[2].height = 20

        # ── Rows 4–17: Formula legend ─────────────────────────────────────────
        ws["A4"]  = "Treasury Formulas"
        ws["A4"].font = Font(bold=True)
        ws["A5"]  = "Coupon Payment";    ws["B5"]  = "Coupon/2*1000"
        ws["A6"]  = "PV0";               ws["B6"]  = "PV(Ask Yield/2, Number of Payments Until Maturity, Coupon Payment, 1000)"
        ws["A7"]  = "PV1";               ws["B7"]  = f"PV((Ask Yield+{delta_pct}%)/2, Number of Payments Until Maturity-2, Coupon Payment, 1000)"
        ws["A8"]  = "P0";                ws["B8"]  = "PV0 * (1+Asked Yield/2)^(Days Since Last Payment/182)"
        ws["A9"]  = "P1";                ws["B9"]  = f"PV1 * (1+(Asked Yield+{delta_pct}%)/2)^(Days Since Last Payment/182)"
        ws["A10"] = "Simulated Return";  ws["B10"] = "-(P1 - P0 + Coupon*10)/P0"
        ws["A11"] = "MACAULAY DURATION"; ws["B11"] = "DURATION(Current Date, Maturity Date, Coupon Rate, Ask Yield, 2)"
        ws["A12"] = "MODIFIED DURATION"; ws["B12"] = "MDURATION(Current Date, Maturity Date, Coupon Rate, Ask Yield, 2)"
        ws["A13"] = "PVUP";              ws["B13"] = f"PV(Ask Yield+{delta_pct}%, Number of Payments Until Maturity, Coupon Payment, 1000)"
        ws["A14"] = "PVDN";              ws["B14"] = f"PV(Ask Yield-{delta_pct}%, Number of Payments Until Maturity, Coupon Payment, 1000)"
        ws["A15"] = "PUP";               ws["B15"] = f"PVUP * (1+(Asked Yield+{delta_pct}%)/2)^(Days Since Last Payment/182)"
        ws["A16"] = "PDN";               ws["B16"] = f"PVDN * (1+(Asked Yield-{delta_pct}%)/2)^(Days Since Last Payment/182)"
        ws["A17"] = "EFDURATION";        ws["B17"] = f"(PDN- PUP)/(2*{args.delta}*P0)"

        # ── Sheet 2: Regressions ──────────────────────────────────────────────
        try:
            reg_summary = run_wsj_regressions(df)
            # Write data starting at row 3 to leave room for the header rows
            reg_summary.to_excel(writer, index=False, sheet_name="Regressions", startrow=2)
            reg_ws = writer.book["Regressions"]

            from openpyxl.styles import Font, PatternFill, Alignment
            # ── Rows 1-2: date + delta banner (same style as Treasuries sheet)
            reg_ws["A1"] = f"WSJ Reference Date: {display_date}"
            reg_ws.merge_cells("A1:J1")
            reg_ws["A1"].font      = Font(bold=True, size=16, color="FFFFFF")
            reg_ws["A1"].fill      = PatternFill("solid", fgColor="1F4E79")
            reg_ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
            reg_ws.row_dimensions[1].height = 30

            reg_ws["A2"] = f"Delta: {args.delta}  ({delta_pct:.4g}% yield shift)"
            reg_ws.merge_cells("A2:J2")
            reg_ws["A2"].font      = Font(bold=True, size=11, color="FFFFFF")
            reg_ws["A2"].fill      = PatternFill("solid", fgColor="2E75B6")
            reg_ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
            reg_ws.row_dimensions[2].height = 20

            # Bold the model header rows
            header_fill = PatternFill("solid", fgColor="D9E1F2")
            bold_font   = Font(bold=True)
            for row in reg_ws.iter_rows():
                if row[0].value and str(row[0].value).startswith("Ask Yield"):
                    for cell in row:
                        cell.font = bold_font
                        cell.fill = header_fill
            # Auto-fit column widths
            for col in reg_ws.columns:
                max_len = max((len(str(c.value or "")) for c in col), default=8)
                reg_ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 40)
            print("  Regression sheet written.")

            # ── Sheet 3: Regression Charts ────────────────────────────────────
            chart_png = build_regression_chart_image(df)
            if chart_png is not None:
                from openpyxl.drawing.image import Image as XLImage
                import io
                chart_ws = writer.book.create_sheet("Regression Charts")

                # ── Rows 1-2: date + delta banner
                chart_ws["A1"] = f"WSJ Reference Date: {display_date}"
                chart_ws.merge_cells("A1:J1")
                chart_ws["A1"].font      = Font(bold=True, size=16, color="FFFFFF")
                chart_ws["A1"].fill      = PatternFill("solid", fgColor="1F4E79")
                chart_ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
                chart_ws.row_dimensions[1].height = 30

                chart_ws["A2"] = f"Delta: {args.delta}  ({delta_pct:.4g}% yield shift)"
                chart_ws.merge_cells("A2:J2")
                chart_ws["A2"].font      = Font(bold=True, size=11, color="FFFFFF")
                chart_ws["A2"].fill      = PatternFill("solid", fgColor="2E75B6")
                chart_ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
                chart_ws.row_dimensions[2].height = 20

                chart_ws["A3"] = "Ask Yield Regression Plots"
                chart_ws["A3"].font = Font(bold=True, size=13)
                img = XLImage(io.BytesIO(chart_png))
                img.anchor = "A5"
                chart_ws.add_image(img)
                print("  Regression chart sheet written.")
        except Exception as reg_exc:
            print(f"  Warning: could not write regression sheet — {reg_exc}")

    print(f"Saved {len(df)} rows to {output_path.resolve()}")
    print(f"Reference date used: {reference_date.isoformat()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
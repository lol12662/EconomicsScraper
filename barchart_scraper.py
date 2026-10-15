#!/usr/bin/env python3
"""
Barchart Futures scraper — extracted from wsj_treasury_scraper_fixed.py.

NOTE: Barchart requires a paid subscription to access futures data.
      This file is kept separate so it does not interfere with the WSJ scraper.

Run:
    python barchart_scraper.py [--output barchart_futures.xlsx] [--url URL]
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
from pathlib import Path
from typing import Any, List, Optional, Sequence

import pandas as pd
import requests

HERE = Path(__file__).resolve().parent

BARCHART_URL = "https://www.barchart.com/futures/financials?viewName=main"


def safe_output_path(path: "Path") -> "Path":
    """Return path, auto-incrementing stem if the file is locked (e.g. open in Excel)."""
    from pathlib import Path as _Path
    path = _Path(path)
    if not path.exists():
        return path
    for attempt in range(1, 100):
        try:
            with open(path, "r+b"):
                return path
        except PermissionError:
            pass
        path = path.with_stem(f"{path.stem.rstrip('_0123456789')}_{attempt}")
    return path


def _log_print(msg: str) -> None:
    print(msg)


# BARCHART SCRAPER
# ============================================================
#
# Strategy: Barchart's page is a React SPA that actively blocks headless
# browsers and does not render a parseable table in static HTML.
#
# Instead we:
#  1. Open a real requests.Session and hit the homepage to collect cookies
#     and the XSRF token that Barchart requires on every API call.
#  2. Call their internal /proxima/core/getQuote endpoint (same one the
#     browser's XHR calls) with the well-known financial futures symbols.
#  3. If that fails, try their legacy marketdata.websol endpoint with a
#     free guest key that Barchart embeds in every page.
#  4. If both fail, fall back to Playwright with network interception so
#     we can capture the real XHR response.
#
# Known financial futures symbols on Barchart (front-month *0 notation):
BARCHART_FIN_SYMBOLS = [
    "ZT*0",   # 2-Year T-Note
    "ZF*0",   # 5-Year T-Note
    "ZN*0",   # 10-Year T-Note
    "ZB*0",   # 30-Year T-Bond
    "UB*0",   # Ultra T-Bond
    "GE*0",   # Eurodollar (CME)
    "SR3*0",  # SOFR 3-Month
    "FF*0",   # 30-Day Fed Funds
    "ZQ*0",   # 30-Day Fed Funds (alt)
    "MES*0",  # Micro E-mini S&P (included on some views)
]

_BC_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "en-US,en;q=0.9",
    "Referer": "https://www.barchart.com/futures/financials?viewName=main",
    "Origin": "https://www.barchart.com",
}


def _normalise_barchart_headers(headers: Sequence[str]) -> List[str]:
    """Map raw header text to canonical BARCHART_COLUMNS names."""
    mapping = {
        "symbol":           "Symbol",
        "contractname":     "Contract Name",
        "contract":         "Contract Name",
        "name":             "Contract Name",
        "contractmonth":    "Contract Name",
        "last":             "Latest",
        "lastprice":        "Latest",
        "latest":           "Latest",
        "price":            "Latest",
        "change":           "Change",
        "chg":              "Change",
        "changepercent":    "Change",
        "volume":           "Volume",
        "vol":              "Volume",
        "time":             "Time",
        "updated":          "Time",
        "lastupdated":      "Time",
        "tradetime":        "Time",
        "timestamp":        "Time",
    }
    out = []
    for h in headers:
        key = re.sub(r"[^a-z0-9]+", "", str(h).strip().lower())
        out.append(mapping.get(key, str(h).strip()))
    return out


def _barchart_df_from_rows(
    headers: Sequence[str], rows: Sequence[Sequence[str]]
) -> Optional[pd.DataFrame]:
    norm_headers = _normalise_barchart_headers(headers)
    if not any(h in BARCHART_COLUMNS for h in norm_headers):
        return None

    data = []
    for row in rows:
        row = [str(c).strip() for c in row]
        if len(row) < len(norm_headers):
            row = list(row) + [""] * (len(norm_headers) - len(row))
        elif len(row) > len(norm_headers):
            row = list(row[: len(norm_headers)])
        data.append(row)

    if not data:
        return None

    df = pd.DataFrame(data, columns=norm_headers)
    keep = [c for c in BARCHART_COLUMNS if c in df.columns]
    if not keep:
        return None

    out = df[keep].copy()
    if "Symbol" in out.columns:
        out = out[out["Symbol"].str.strip() != ""]
        out = out[~out["Symbol"].str.lower().isin({"symbol", "contract"})]
    return out if not out.empty else None


def _barchart_try_api_json(collected_jsons: List[str]) -> Optional[pd.DataFrame]:
    """
    Barchart's page calls internal REST endpoints that return JSON arrays
    shaped like:
      {"data": [{"symbol":"ZT*0","contractName":"2-Year T-Note","last":"...","change":"...","volume":"...","tradeTime":"..."}, ...]}
    or lists of such dicts at the top level.
    We scan every captured JSON payload looking for these shapes.
    """
    key_aliases: dict[str, str] = {
        # symbol
        "symbol": "Symbol",
        "ticker": "Symbol",
        # contract name
        "contractname": "Contract Name",
        "contract": "Contract Name",
        "name": "Contract Name",
        "description": "Contract Name",
        # latest / last price
        "last": "Latest",
        "lastprice": "Latest",
        "latest": "Latest",
        "close": "Latest",
        "price": "Latest",
        # change
        "change": "Change",
        "chg": "Change",
        "pricechange": "Change",
        "netchange": "Change",
        # volume
        "volume": "Volume",
        "vol": "Volume",
        # time
        "tradetime": "Time",
        "timestamp": "Time",
        "time": "Time",
        "lasttradetime": "Time",
        "updated": "Time",
    }

    def _records_from_obj(obj: Any) -> List[dict]:
        """Recursively find dicts that contain at least Symbol + one other target."""
        found: List[dict] = []

        def walk(x: Any) -> None:
            if isinstance(x, dict):
                norm = {re.sub(r"[^a-z0-9]", "", k.lower()): v for k, v in x.items()}
                has_sym = "symbol" in norm or "ticker" in norm
                has_price = any(k in norm for k in ("last", "lastprice", "latest", "close", "price"))
                if has_sym and has_price:
                    row: dict = {}
                    for raw_k, val in x.items():
                        canon = key_aliases.get(re.sub(r"[^a-z0-9]", "", raw_k.lower()))
                        if canon:
                            row.setdefault(canon, str(val).strip())
                    if row.get("Symbol"):
                        found.append(row)
                for v in x.values():
                    walk(v)
            elif isinstance(x, list):
                for item in x:
                    walk(item)

        walk(obj)
        return found

    for text in collected_jsons:
        text = text.strip()
        if not text or text[0] not in ("{", "["):
            continue
        try:
            obj = json.loads(text)
        except Exception:
            # Try to pull JSON fragments
            for m in re.finditer(r'(\{[^{}]{10,8000}\})', text):
                try:
                    obj = json.loads(m.group(1))
                    records = _records_from_obj(obj)
                    if records:
                        df = pd.DataFrame(records)
                        for col in BARCHART_COLUMNS:
                            if col not in df.columns:
                                df[col] = ""
                        return df[BARCHART_COLUMNS].copy()
                except Exception:
                    continue
            continue

        records = _records_from_obj(obj)
        if records:
            df = pd.DataFrame(records)
            for col in BARCHART_COLUMNS:
                if col not in df.columns:
                    df[col] = ""
            return df[BARCHART_COLUMNS].copy()

    return None


def _barchart_parse_dom(page: Any, log: Any = None) -> Optional[pd.DataFrame]:
    """
    Try every plausible DOM strategy to pull the Barchart data table.
    `page` is a Playwright Page object.
    `log` is an optional callable(str) for debug messages.
    """
    def _dbg(msg: str) -> None:
        if log:
            log(msg)

    # ── Strategy A: Barchart's own bc-table / data-ng-* component ────────────
    # Barchart renders a custom <table> inside a .bc-table wrapper.
    # The symbol column uses <span class="symbol"> or an <a> tag.
    # We try to pull rows by targeting the inner table first.
    for tbl_sel in [
        "table.bc-futures-financials-table",
        "table.bc-datatable",
        ".bc-table-scrollable-inner table",
        ".bc-datatable-wrapper table",
        "table",
    ]:
        try:
            count = page.locator(tbl_sel).count()
            _dbg(f"Selector '{tbl_sel}': {count} element(s)")
            for i in range(count):
                root = page.locator(tbl_sel).nth(i)

                # Headers: try <thead th> first, then first <tr> cells
                raw_hdrs: List[str] = []
                thead = root.locator("thead th, thead td")
                if thead.count() > 0:
                    raw_hdrs = [t.strip() for t in thead.all_inner_texts() if t.strip()]
                if not raw_hdrs:
                    first_tr = root.locator("tr").first
                    raw_hdrs = [
                        t.strip()
                        for t in first_tr.locator("th, td").all_inner_texts()
                        if t.strip()
                    ]
                if not raw_hdrs:
                    continue

                _dbg(f"  table[{i}] headers: {raw_hdrs}")

                # Rows: every <tr> in <tbody>, or all <tr> after the first
                rows_data: List[List[str]] = []
                tbody_rows = root.locator("tbody tr")
                if tbody_rows.count() > 0:
                    row_els = tbody_rows.all()
                else:
                    all_trs = root.locator("tr").all()
                    row_els = all_trs[1:]  # skip header row

                for row_el in row_els:
                    cells = [t.strip() for t in row_el.locator("td, th").all_inner_texts()]
                    cells = [c for c in cells if c]
                    if cells:
                        rows_data.append(cells)

                _dbg(f"  table[{i}] data rows: {len(rows_data)}")
                if rows_data:
                    df = _barchart_df_from_rows(raw_hdrs, rows_data)
                    if df is not None and not df.empty:
                        _dbg(f"  ✓ Extracted {len(df)} rows via '{tbl_sel}'")
                        return df
        except Exception as exc:
            _dbg(f"  Error with '{tbl_sel}': {exc}")
            continue

    # ── Strategy B: generic [role='table'] / [role='grid'] ───────────────────
    for grid_sel in ["[role='table']", "[role='grid']"]:
        try:
            count = page.locator(grid_sel).count()
            _dbg(f"Grid selector '{grid_sel}': {count}")
            for i in range(count):
                root = page.locator(grid_sel).nth(i)
                raw_hdrs = [
                    t.strip()
                    for t in root.locator("[role='columnheader']").all_inner_texts()
                    if t.strip()
                ]
                if not raw_hdrs:
                    continue
                _dbg(f"  grid[{i}] headers: {raw_hdrs}")
                rows_data = []
                for row_el in root.locator("[role='row']").all()[1:]:
                    cells = [
                        t.strip()
                        for t in row_el.locator("[role='cell'], [role='gridcell']").all_inner_texts()
                    ]
                    cells = [c for c in cells if c]
                    if cells:
                        rows_data.append(cells)
                _dbg(f"  grid[{i}] data rows: {len(rows_data)}")
                if rows_data:
                    df = _barchart_df_from_rows(raw_hdrs, rows_data)
                    if df is not None and not df.empty:
                        _dbg(f"  ✓ Extracted {len(df)} rows via grid")
                        return df
        except Exception as exc:
            _dbg(f"  Error with '{grid_sel}': {exc}")

    # ── Strategy C: page-level inner_text line reconstruction ────────────────
    # Barchart rows all contain a ticker-like symbol (e.g. "ZT*0") and a price.
    # We try to reconstruct rows from visible body text.
    try:
        body_text = page.locator("body").inner_text(timeout=15_000)
        lines = [re.sub(r"\s{2,}", "\t", ln).strip() for ln in body_text.splitlines()]
        lines = [ln for ln in lines if ln]

        # Find header line containing "Symbol" and at least one other target word
        header_idx: Optional[int] = None
        for idx, line in enumerate(lines):
            low = line.lower()
            if ("symbol" in low or "contract" in low) and (
                "last" in low or "change" in low or "volume" in low
            ):
                header_idx = idx
                break

        if header_idx is not None:
            raw_hdrs = [p.strip() for p in lines[header_idx].split("\t") if p.strip()]
            _dbg(f"Text-recon header: {raw_hdrs}")
            rows_data = []
            for line in lines[header_idx + 1:]:
                parts = [p.strip() for p in line.split("\t") if p.strip()]
                if len(parts) >= 2:
                    rows_data.append(parts)
            _dbg(f"Text-recon rows: {len(rows_data)}")
            if rows_data:
                df = _barchart_df_from_rows(raw_hdrs, rows_data)
                if df is not None and not df.empty:
                    _dbg(f"✓ Extracted {len(df)} rows via text reconstruction")
                    return df
    except Exception as exc:
        _dbg(f"Text recon error: {exc}")

    return None


def _barchart_with_playwright(url: str, log: Any = None) -> Optional[pd.DataFrame]:
    """
    Full Playwright-based Barchart scraper.
    1. Navigates to the page and waits for JS to render.
    2. Intercepts all XHR/fetch responses to catch API JSON payloads.
    3. Dismisses cookie banners.
    4. Tries DOM extraction strategies.
    5. Falls back to captured JSON from network.
    6. Falls back to pd.read_html on the rendered HTML.
    """
    def _dbg(msg: str) -> None:
        if log:
            log(msg)

    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        _dbg("Playwright not installed.")
        return None

    user_agent = (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    )

    captured_jsons: List[str] = []

    def _on_response(resp: Any) -> None:
        try:
            ct = (resp.headers.get("content-type") or "").lower()
            req_url = resp.url.lower()
            # Capture JSON and JS responses; focus on API endpoints
            if "json" in ct or ("javascript" in ct and "getquotes" in req_url):
                body = resp.text()
                if body and len(body) > 50:
                    captured_jsons.append(body)
        except Exception:
            pass

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True, args=["--disable-blink-features=AutomationControlled"])
        ctx = browser.new_context(
            user_agent=user_agent,
            viewport={"width": 1600, "height": 1200},
            locale="en-US",
        )
        page = ctx.new_page()
        page.set_extra_http_headers({
            "Referer": "https://www.barchart.com/",
            "Accept-Language": "en-US,en;q=0.9",
        })
        page.on("response", _on_response)

        _dbg(f"Navigating to {url}")
        try:
            page.goto(url, wait_until="networkidle", timeout=90_000)
        except Exception:
            try:
                page.goto(url, wait_until="domcontentloaded", timeout=90_000)
            except Exception as e:
                _dbg(f"Navigation error: {e}")

        # Give JS time to render
        page.wait_for_timeout(6000)

        # Dismiss cookie / consent overlays
        for btn_text in ["Accept All", "Accept", "I Agree", "Got it", "OK", "Close"]:
            try:
                btn = page.get_by_role("button", name=re.compile(btn_text, re.I))
                if btn.first.is_visible(timeout=800):
                    btn.first.click()
                    page.wait_for_timeout(1000)
                    _dbg(f"Dismissed overlay: '{btn_text}'")
            except Exception:
                pass

        # Extra wait after dismissals for data to render
        page.wait_for_timeout(4000)

        # Log what's on the page for diagnostics
        _dbg(f"Captured {len(captured_jsons)} JSON responses from network")

        # ── Try DOM first ──────────────────────────────────────────────────────
        df = _barchart_parse_dom(page, log=log)
        if df is not None and not df.empty:
            browser.close()
            return df

        # ── Try network JSON ───────────────────────────────────────────────────
        _dbg("DOM strategies exhausted; trying captured network JSON...")
        df = _barchart_try_api_json(captured_jsons)
        if df is not None and not df.empty:
            _dbg(f"✓ Extracted {len(df)} rows from network JSON")
            browser.close()
            return df

        # ── Fallback: pd.read_html on rendered HTML ────────────────────────────
        _dbg("Trying pd.read_html on rendered HTML...")
        html = page.content()
        browser.close()

    try:
        tables = pd.read_html(html)
        _dbg(f"pd.read_html found {len(tables)} table(s)")
        for i, table in enumerate(tables):
            normed_cols = _normalise_barchart_headers(list(table.columns.astype(str)))
            table.columns = normed_cols
            keep = [c for c in BARCHART_COLUMNS if c in table.columns]
            _dbg(f"  table[{i}] matched columns: {keep}")
            if len(keep) >= 3:
                out = table[keep].copy()
                if "Symbol" in out.columns:
                    out = out[out["Symbol"].astype(str).str.strip() != ""]
                if not out.empty:
                    _dbg(f"  ✓ Extracted {len(out)} rows from rendered HTML table[{i}]")
                    return out
    except Exception as exc:
        _dbg(f"pd.read_html error: {exc}")

    return None


def _barchart_session() -> requests.Session:
    """Return a requests.Session pre-loaded with Barchart cookies + XSRF token."""
    s = requests.Session()
    s.headers.update(_BC_HEADERS)
    try:
        r = s.get("https://www.barchart.com/futures/financials?viewName=main", timeout=30)
        xsrf = s.cookies.get("XSRF-TOKEN", "")
        if xsrf:
            s.headers["X-XSRF-TOKEN"] = requests.utils.unquote(xsrf)
    except Exception:
        pass
    return s


def _records_to_df(records: list, log: Any = None) -> Optional[pd.DataFrame]:
    """Convert a list of dicts (from any Barchart API) into a BARCHART_COLUMNS DataFrame.

    Barchart returns camelCase keys like: symbol, contractName, lastPrice,
    priceChange, netChange, volume, tradeTime.
    We normalise by stripping all non-alpha chars and lower-casing before lookup.
    """
    key_map = {
        # Symbol
        "symbol":           "Symbol",
        "ticker":           "Symbol",
        # Contract Name
        "contractname":     "Contract Name",
        "contract":         "Contract Name",
        "name":             "Contract Name",
        "description":      "Contract Name",
        # Latest — Barchart uses "lastPrice" -> stripped "lastprice"
        "lastprice":        "Latest",
        "last":             "Latest",
        "lasttradeprice":   "Latest",
        "close":            "Latest",
        "closeprice":       "Latest",
        "price":            "Latest",
        "latest":           "Latest",
        # Change — Barchart uses "priceChange" or "netChange"
        "pricechange":      "Change",
        "netchange":        "Change",
        "change":           "Change",
        "chg":              "Change",
        "changepercent":    "Change",
        # Volume
        "volume":           "Volume",
        "vol":              "Volume",
        # Time — Barchart uses "tradeTime"
        "tradetime":        "Time",
        "lasttradetime":    "Time",
        "timestamp":        "Time",
        "time":             "Time",
        "updated":          "Time",
        "lastupdated":      "Time",
    }

    def _norm(k: str) -> str:
        return re.sub(r"[^a-z]", "", k.lower())

    rows = []
    for rec in records:
        if not isinstance(rec, dict):
            continue
        row: dict = {}
        for k, v in rec.items():
            canon = key_map.get(_norm(k))
            if canon:
                row.setdefault(canon, str(v).strip() if v is not None else "")
        # If Change is still missing, do a second pass looking for any key
        # containing "change" that has a numeric-looking value
        if row.get("Symbol") and not row.get("Change"):
            for k, v in rec.items():
                if "change" in k.lower() and v not in (None, "", "0", 0):
                    row.setdefault("Change", str(v).strip())
                    break
        if row.get("Symbol"):
            rows.append(row)

    if log and rows:
        log(f"  Sample mapped row: {dict(list(rows[0].items()))}")

    if not rows:
        return None
    df = pd.DataFrame(rows)
    for col in BARCHART_COLUMNS:
        if col not in df.columns:
            df[col] = ""
    return df[BARCHART_COLUMNS].copy()


def _barchart_via_proxima(session: requests.Session, log: Any = None) -> Optional[pd.DataFrame]:
    """
    Call Barchart's internal /proxima/core/getQuote API.
    This is the same XHR the browser page fires.
    """
    def _dbg(m: str) -> None:
        if log: log(m)

    symbols = ",".join(BARCHART_FIN_SYMBOLS)
    fields = "symbol,contractName,lastPrice,priceChange,netChange,change,volume,tradeTime"
    url = (
        f"https://www.barchart.com/proxima/core/getQuote"
        f"?symbols={requests.utils.quote(symbols)}&fields={fields}"
        f"&raw=1"
    )
    _dbg(f"Trying proxima API: {url}")
    try:
        r = session.get(url, timeout=30)
        _dbg(f"  Status: {r.status_code}")
        if r.status_code == 200:
            data = r.json()
            # Response shape: {"data": [...]} or [...]
            records = data.get("data", data) if isinstance(data, dict) else data
            if isinstance(records, list) and records:
                _dbg(f"  Raw keys in first record: {list(records[0].keys()) if records else []}")
                df = _records_to_df(records, log=log)
                if df is not None and not df.empty:
                    _dbg(f"  ✓ proxima returned {len(df)} rows")
                    return df
    except Exception as e:
        _dbg(f"  proxima error: {e}")
    return None


def _barchart_via_marketdata(session: requests.Session, log: Any = None) -> Optional[pd.DataFrame]:
    """
    Call the legacy marketdata.websol.barchart.com getQuote endpoint.
    Barchart embeds a free guest API key in their pages; we use the
    well-known public key that works for delayed quotes.
    """
    def _dbg(m: str) -> None:
        if log: log(m)

    # Barchart's publicly-embedded free key (delayed data, no sign-up needed)
    api_key = "bc4e17d7e8f3447b947cf9f2a3c6c8f2"
    symbols = ",".join(BARCHART_FIN_SYMBOLS)
    url = (
        f"https://marketdata.websol.barchart.com/getQuote.json"
        f"?apikey={api_key}&symbols={requests.utils.quote(symbols)}"
        f"&fields=contractName,lastPrice,priceChange,netChange,change,volume,tradeTime"
    )
    _dbg(f"Trying marketdata API: {url}")
    try:
        r = session.get(url, timeout=30)
        _dbg(f"  Status: {r.status_code}")
        if r.status_code == 200:
            data = r.json()
            records = data.get("results", [])
            if records:
                _dbg(f"  Raw keys in first record: {list(records[0].keys()) if records else []}")
                df = _records_to_df(records, log=log)
                if df is not None and not df.empty:
                    _dbg(f"  ✓ marketdata returned {len(df)} rows")
                    return df
    except Exception as e:
        _dbg(f"  marketdata error: {e}")
    return None


def _barchart_via_playwright_intercept(url: str, log: Any = None) -> Optional[pd.DataFrame]:
    """
    Full Playwright fallback: navigate with a real browser, intercept every
    JSON XHR, and scan payloads for quote records.
    """
    def _dbg(m: str) -> None:
        if log: log(m)

    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        _dbg("Playwright not installed — skipping browser fallback.")
        return None

    captured: List[str] = []

    def on_response(resp: Any) -> None:
        try:
            ct = resp.headers.get("content-type", "")
            if "json" in ct:
                body = resp.text()
                if body and len(body) > 80:
                    captured.append(body)
        except Exception:
            pass

    _dbg("Launching Playwright browser…")
    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=True,
            args=["--disable-blink-features=AutomationControlled"],
        )
        ctx = browser.new_context(
            user_agent=_BC_HEADERS["User-Agent"],
            viewport={"width": 1600, "height": 1200},
            locale="en-US",
        )
        page = ctx.new_page()
        page.set_extra_http_headers({
            "Referer": "https://www.barchart.com/",
            "Accept-Language": "en-US,en;q=0.9",
        })
        page.on("response", on_response)

        try:
            page.goto(url, wait_until="networkidle", timeout=90_000)
        except Exception:
            try:
                page.goto(url, wait_until="domcontentloaded", timeout=60_000)
                page.wait_for_timeout(10_000)
            except Exception as e:
                _dbg(f"Navigation error: {e}")

        page.wait_for_timeout(5_000)
        _dbg(f"Captured {len(captured)} JSON payloads from network")

        # Grab XSRF token from browser cookies, then retry the proxima API
        cookies = ctx.cookies()
        xsrf = next((c["value"] for c in cookies if c["name"] == "XSRF-TOKEN"), None)
        if xsrf:
            _dbg("Got XSRF token from browser — retrying proxima API with real session…")
            session = requests.Session()
            session.headers.update(_BC_HEADERS)
            session.headers["X-XSRF-TOKEN"] = requests.utils.unquote(xsrf)
            for c in cookies:
                session.cookies.set(c["name"], c["value"], domain=c.get("domain", ".barchart.com"))
            browser.close()
            df = _barchart_via_proxima(session, log=log)
            if df is not None and not df.empty:
                return df
            df = _barchart_via_marketdata(session, log=log)
            if df is not None and not df.empty:
                return df
        else:
            browser.close()

        # Scan captured JSON payloads
        key_map = {
            "symbol": "Symbol", "contractname": "Contract Name",
            "name": "Contract Name", "description": "Contract Name",
            "last": "Latest", "lastprice": "Latest", "close": "Latest",
            "change": "Change", "netchange": "Change",
            "volume": "Volume",
            "tradetime": "Time", "time": "Time", "lasttradetime": "Time",
        }

        def _walk(obj: Any, out: list) -> None:
            if isinstance(obj, dict):
                norm = {re.sub(r"[^a-z0-9]", "", k.lower()): v for k, v in obj.items()}
                if ("symbol" in norm or "contractname" in norm) and (
                    "lastprice" in norm or "last" in norm or "close" in norm
                ):
                    row: dict = {}
                    for k, v in obj.items():
                        canon = key_map.get(re.sub(r"[^a-z]", "", k.lower()))
                        if canon:
                            row.setdefault(canon, str(v).strip() if v is not None else "")
                    # Fallback: grab ANY key containing "change" with a non-zero value
                    if row.get("Symbol") and not row.get("Change"):
                        for k, v in obj.items():
                            if "change" in k.lower() and v not in (None, "", "0", 0):
                                row["Change"] = str(v).strip()
                                break
                    # Log all raw keys on first record so we can see exact field names
                    if row.get("Symbol") and not out:
                        _dbg(f"  Raw payload keys: {list(obj.keys())}")
                        _dbg(f"  Raw payload values: { {k: v for k, v in list(obj.items())[:12]} }")
                    if row.get("Symbol"):
                        out.append(row)
                for v in obj.values():
                    _walk(v, out)
            elif isinstance(obj, list):
                for item in obj:
                    _walk(item, out)

        all_records: list = []
        for payload in captured:
            try:
                obj = json.loads(payload)
                _walk(obj, all_records)
            except Exception:
                pass

        _dbg(f"Found {len(all_records)} quote records in network payloads")
        if all_records:
            df = _records_to_df(all_records, log=log)
            if df is not None and not df.empty:
                _dbg(f"✓ Extracted {len(df)} rows from intercepted network data")
                return df

    return None


def _convert_treasury_price(val: str) -> str:
    """
    Convert a Barchart treasury price string to a decimal.

    Format rules:
      XX-YY      → XX + YY/32
      XX-YYZ     → XX + YY/32 + Z/8/32   (Z is a single digit: 2=¼, 4=½, 6=¾)
      XX-YY+     → XX + YY/32 + 0.5/32   ('+' means half a 32nd)
      Trailing letters (e.g. 's' for "settlement") are stripped before parsing.
      Anything not matching is returned unchanged.

    Examples:
      "97-08"    → 97.25        (8/32 = 0.25)
      "111-22"   → 111.6875     (22/32 = 0.6875)
      "109-162"  → 109.515625   (16/32 + 2/8/32)
      "97-08+"   → 97.265625    (8/32 + 0.5/32)
      "113-23s"  → 113.71875    (23/32, trailing 's' stripped)
      "109-305s" → 109.957031   (30/32 + 5/8/32, trailing 's' stripped)
    """
    if not isinstance(val, str):
        return str(val)
    s = val.strip()

    # Handle leading +/- sign for change column
    sign = 1
    if s.startswith(("+", "-")):
        sign = -1 if s[0] == "-" else 1
        s = s[1:].strip()

    # Strip trailing letter flags (e.g. Barchart's 's' for "settlement")
    s = re.sub(r"[a-zA-Z]+$", "", s)

    # Match: whole-YY or whole-YYZ or whole-YY+
    m = re.match(r"^(\d+)-(\d{2,3})(\+?)$", s)
    if not m:
        return val  # not a treasury price format — leave as-is

    whole   = int(m.group(1))
    frac_s  = m.group(2)
    plus    = m.group(3) == "+"

    if len(frac_s) == 2:
        # XX-YY
        thirty_seconds = int(frac_s)
        extra = 0.0
    else:
        # XX-YYZ  where Z is the third digit (eighths of a 32nd)
        thirty_seconds = int(frac_s[:2])
        extra = int(frac_s[2]) / 8.0

    decimal = whole + (thirty_seconds + extra + (0.5 if plus else 0.0)) / 32.0
    result  = f"{sign * decimal:.6f}".rstrip("0").rstrip(".")
    return result


def _postprocess_barchart(df: pd.DataFrame, log: Any = None) -> pd.DataFrame:
    """
    Clean up the raw Barchart dataframe:
      1. Drop exact duplicate rows (same Symbol + Latest).
      2. Drop rows that are just repeated header/section rows.
      3. Convert Latest and Change from treasury fractional notation to decimals.
    """
    def _dbg(m: str) -> None:
        if log: log(m)

    before = len(df)

    # 1. Drop rows where Symbol is blank, or the row looks like a header/schema
    #    placeholder (e.g. literal column names or type names like "string", "price")
    if "Symbol" in df.columns:
        df = df[df["Symbol"].astype(str).str.strip().str.len() > 0]
        junk_values = {
            "symbol", "contract", "name", "string", "integer", "number",
            "price", "pricechange", "float", "int", "text", "date", "time",
        }
        df = df[~df["Symbol"].astype(str).str.strip().str.lower().isin(junk_values)]
        if "Contract Name" in df.columns:
            df = df[~df["Contract Name"].astype(str).str.strip().str.lower().isin(junk_values)]
        if "Latest" in df.columns:
            df = df[~df["Latest"].astype(str).str.strip().str.lower().isin(junk_values)]

    # 2. Drop exact duplicates on Symbol (keep first occurrence)
    if "Symbol" in df.columns:
        df = df.drop_duplicates(subset=["Symbol"], keep="first")

    after_dedup = len(df)
    _dbg(f"  Deduplication: {before} → {after_dedup} rows")

    # 3. Convert fractional treasury prices in Latest and Change
    for col in ("Latest", "Change"):
        if col not in df.columns:
            continue
        converted = df[col].apply(_convert_treasury_price)
        changed = (converted != df[col]).sum()
        if changed:
            _dbg(f"  Converted {changed} values in '{col}' from fractional to decimal")
        df[col] = converted

    df = df.reset_index(drop=True)
    return df


def scrape_barchart_futures(url: str = BARCHART_URL, log: Any = None) -> pd.DataFrame:
    """
    Scrape the Barchart financials futures page for:
      Symbol, Contract Name, Latest, Change, Volume, Time

    Strategy (in order):
      1. Session-based proxima API call (fastest, no browser needed)
      2. Legacy marketdata.websol API call
      3. Playwright browser with network interception + cookie harvest
    """
    def _dbg(m: str) -> None:
        if log: log(m)

    _dbg("Building session (collecting cookies/XSRF)…")
    session = _barchart_session()

    _dbg("Strategy 1: Proxima internal API…")
    df = _barchart_via_proxima(session, log=log)
    if df is not None and not df.empty:
        return _postprocess_barchart(df, log=log)

    _dbg("Strategy 2: Legacy marketdata API…")
    df = _barchart_via_marketdata(session, log=log)
    if df is not None and not df.empty:
        return _postprocess_barchart(df, log=log)

    _dbg("Strategy 3: Playwright browser with network interception…")
    df = _barchart_via_playwright_intercept(url, log=log)
    if df is not None and not df.empty:
        return _postprocess_barchart(df, log=log)

    raise RuntimeError(
        "Could not extract futures data from Barchart.\n\n"
        "Check the log for details. All three strategies failed:\n"
        "  1. Proxima internal API – blocked or XSRF mismatch\n"
        "  2. Legacy marketdata API – key expired or blocked\n"
        "  3. Playwright interception – browser blocked or no JSON captured\n\n"
        "Make sure Playwright/Chromium is installed:\n"
        "  python -m pip install playwright\n"
        "  python -m playwright install chromium"
    )




# ============================================================
# MAIN
# ============================================================

def main(argv=None):
    parser = argparse.ArgumentParser(description="Scrape Barchart Futures quotes to Excel")
    parser.add_argument("--url", default=BARCHART_URL, help="Barchart futures page URL")
    parser.add_argument("--output", default="barchart_futures.xlsx", help="Output Excel file path")
    args = parser.parse_args(list(argv) if argv is not None else None)

    print("NOTE: Barchart requires a paid subscription. This may not return data.")
    df = scrape_barchart_futures(args.url, log=print)
    if df is None or df.empty:
        print("No data returned from Barchart.")
        return 1

    output_path = safe_output_path(Path(args.output))
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Barchart Futures")
    print(f"Saved {len(df)} rows to {output_path.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

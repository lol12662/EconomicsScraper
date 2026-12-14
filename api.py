#!/usr/bin/env python3
"""
Treasury & Market Data REST API
================================
Wraps wsj_treasury_scraper_fixed.py in a FastAPI server.

Install:
    pip install fastapi uvicorn

Run:
    python api.py
    # or
    uvicorn api:app --reload

Docs (auto-generated):
    http://localhost:8000/docs        ← Swagger UI
    http://localhost:8000/redoc       ← ReDoc UI
"""

from __future__ import annotations

import sys
import traceback
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

from fastapi import FastAPI, HTTPException, Query
from fastapi.responses import JSONResponse
from pydantic import BaseModel, Field

# ── Import the scraper ────────────────────────────────────────────────────────
HERE = Path(__file__).resolve().parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

try:
    import wsj_treasury_scraper_fixed as scraper
except ImportError as e:
    raise RuntimeError(
        f"Could not import wsj_treasury_scraper_fixed: {e}\n"
        "Make sure api.py is in the same folder as wsj_treasury_scraper_fixed.py"
    )

# ── App ───────────────────────────────────────────────────────────────────────
app = FastAPI(
    title="Treasury & Market Data API",
    description=(
        "REST API for scraping WSJ Treasury bonds, "
        "Yahoo Finance / FRED market data, and running bond return regressions."
    ),
    version="1.0.0",
)

# ── Response models ───────────────────────────────────────────────────────────

class HealthResponse(BaseModel):
    status: str = "ok"
    timestamp: str
    scraper_loaded: bool


class WSJRecord(BaseModel):
    Maturity: Optional[str] = None
    Coupon: Optional[Any] = None
    Asked_Yield: Optional[Any] = Field(None, alias="Asked Yield")
    Article_Date: Optional[str] = Field(None, alias="Article Date")
    Last_Payment_Date: Optional[str] = Field(None, alias="Last Payment Date")
    Days_Since_Last_Payment: Optional[Any] = Field(None, alias="Days Since Last Payment")
    Payments_Until_Maturity: Optional[Any] = Field(None, alias="Payments Until Maturity")

    class Config:
        populate_by_name = True


class WSJResponse(BaseModel):
    reference_date: str
    count: int
    data: List[Dict[str, Any]]
    regressions: Optional[List[Dict[str, Any]]] = Field(
        None,
        description="OLS regression summaries (Ask Yield ~ each duration/return metric)"
    )


class MarketDataResponse(BaseModel):
    start_date: str
    end_date: str
    tickers: List[str]
    fred_series: List[str]
    count: int
    columns: List[str]
    data: List[Dict[str, Any]]


class RegressionResult(BaseModel):
    model: str
    formula: str
    r_squared: float
    adj_r_squared: float
    coefficients: Dict[str, float]
    p_values: Dict[str, float]
    observations: int
    summary: str


class RegressionResponse(BaseModel):
    rows_used: int
    models: List[RegressionResult]


# ── Helper ────────────────────────────────────────────────────────────────────

def _df_to_records(df) -> List[Dict[str, Any]]:
    """Convert a DataFrame to a list of JSON-safe dicts."""
    import pandas as pd
    import math

    records = []
    for _, row in df.iterrows():
        rec = {}
        for col, val in row.items():
            if isinstance(val, float) and (math.isnan(val) or math.isinf(val)):
                rec[col] = None
            elif hasattr(val, "item"):          # numpy scalar
                rec[col] = val.item()
            elif isinstance(val, (date, datetime)):
                rec[col] = str(val)
            else:
                rec[col] = val
        records.append(rec)
    return records


# ── Endpoints ─────────────────────────────────────────────────────────────────

@app.get("/health", response_model=HealthResponse, tags=["Status"])
def health():
    """Check that the API and scraper are up and running."""
    return {
        "status": "ok",
        "timestamp": datetime.utcnow().isoformat() + "Z",
        "scraper_loaded": scraper is not None,
    }


@app.get("/wsj", response_model=WSJResponse, tags=["WSJ Treasuries"])
def get_wsj_treasuries(
    url: str = Query(
        default=scraper.DEFAULT_URL,
        description="WSJ Treasuries page URL",
    ),
    reference_date: Optional[str] = Query(
        default=None,
        description="Override the article date (YYYY-MM-DD). Defaults to the date on the page.",
        example="2026-06-01",
    ),
    delta: float = Query(
        default=0.01,
        description=(
            "Yield shift used for PV1, P1, PVUP, PVDN, and EF_DURATION. "
            "Expressed as a decimal fraction: 0.01 = 1% (default), 0.007 = 0.7%."
        ),
        example=0.01,
        gt=0,
        le=1,
    ),
):
    """
    Scrape the WSJ Treasury bond page and return all bonds with computed
    analytics: PV, Duration, Simulated Return, Effective Duration, etc.

    Use **delta** to control the yield shift for sensitivity calculations.
    For example, delta=0.007 applies a 0.7% shift instead of the default 1%.
    """
    try:
        ref_date = scraper.get_reference_date(url, reference_date)
        df = scraper.scrape_treasuries(url)
        df = scraper.add_payment_columns(df, ref_date, delta=delta)
        reg_summary = None
        try:
            reg_df  = scraper.run_wsj_regressions(df)
            reg_summary = _df_to_records(reg_df)
        except Exception:
            pass  # regressions optional — don't fail the whole request

        return WSJResponse(
            reference_date=ref_date.isoformat(),
            count=len(df),
            data=_df_to_records(df),
            regressions=reg_summary,
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"{type(exc).__name__}: {exc}")


@app.get("/market-data", response_model=MarketDataResponse, tags=["Market Data"])
def get_market_data(
    tickers: str = Query(
        default="HYG,SPY,^TNX",
        description="Comma-separated Yahoo Finance ticker symbols",
        example="HYG,SPY,^TNX",
    ),
    fred_series: str = Query(
        default="DGS1,DTB3,DGS10,DBAA",
        description="Comma-separated FRED series IDs",
        example="DGS1,DTB3,DGS10,DBAA",
    ),
    start_date: str = Query(
        default="2025-01-02",
        description="Start date (YYYY-MM-DD)",
        example="2025-01-02",
    ),
    end_date: str = Query(
        default="2025-06-30",
        description="End date (YYYY-MM-DD)",
        example="2025-06-30",
    ),
    fred_api_key: str = Query(
        ...,
        description="Your FRED API key — get one free at fred.stlouisfed.org",
    ),
):
    """
    Fetch Yahoo Finance prices and FRED economic series, merge on common
    trading dates (inner join), and return the combined dataset.
    """
    try:
        import pandas as pd
        import yfinance as yf
        from fredapi import Fred
    except ImportError as e:
        raise HTTPException(
            status_code=500,
            detail=f"Missing dependency: {e}. Run: pip install yfinance fredapi",
        )

    try:
        ticker_list = [t.strip() for t in tickers.split(",") if t.strip()]
        series_list = [s.strip() for s in fred_series.split(",") if s.strip()]

        # Yahoo Finance
        yahoo_data = yf.download(
            ticker_list, start=start_date, end=end_date,
            auto_adjust=False, progress=False,
        )
        if len(ticker_list) == 1:
            yahoo_data = yahoo_data[["Adj Close"]].rename(
                columns={"Adj Close": ticker_list[0]}
            )
        else:
            yahoo_data = yahoo_data["Adj Close"]
        yahoo_data = yahoo_data.dropna()

        # FRED
        fred = Fred(api_key=fred_api_key)
        fred_data = pd.DataFrame()
        for series_id in series_list:
            try:
                fred_data[series_id] = fred.get_series(series_id, start_date, end_date)
            except Exception as e:
                # Skip failed series, don't abort whole request
                pass

        # Merge
        combined = yahoo_data.join(fred_data, how="inner").dropna()
        combined = combined.reset_index()
        combined.rename(columns={combined.columns[0]: "Time"}, inplace=True)
        combined["Time"] = pd.to_datetime(combined["Time"]).dt.strftime("%Y%m%d")

        return MarketDataResponse(
            start_date=start_date,
            end_date=end_date,
            tickers=ticker_list,
            fred_series=series_list,
            count=len(combined),
            columns=list(combined.columns),
            data=_df_to_records(combined),
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"{type(exc).__name__}: {exc}")


@app.get("/regression", response_model=RegressionResponse, tags=["Regression"])
def run_regression(
    tickers: str = Query(default="HYG,SPY,^TNX"),
    fred_series: str = Query(default="DGS1,DTB3,DGS10,DBAA"),
    start_date: str = Query(default="2025-01-02"),
    end_date: str = Query(default="2025-06-30"),
    fred_api_key: str = Query(..., description="FRED API key"),
):
    """
    Fetch market data then run two OLS regressions on HYG bond returns:
    - **Model 1**: RHYG ~ RSP  (HYG return explained by S&P return)
    - **Model 2**: RHYG ~ RSP + CHI  (adds change in 10yr yield)

    Returns structured coefficient/p-value results plus the full summary text.
    """
    try:
        import pandas as pd
        import statsmodels.formula.api as smf
        import yfinance as yf
        from fredapi import Fred
    except ImportError as e:
        raise HTTPException(
            status_code=500,
            detail=f"Missing dependency: {e}. Run: pip install yfinance fredapi statsmodels",
        )

    try:
        # Fetch data (reuse market-data logic)
        ticker_list = [t.strip() for t in tickers.split(",") if t.strip()]
        series_list = [s.strip() for s in fred_series.split(",") if s.strip()]

        yahoo_data = yf.download(
            ticker_list, start=start_date, end=end_date,
            auto_adjust=False, progress=False,
        )
        if len(ticker_list) == 1:
            yahoo_data = yahoo_data[["Adj Close"]].rename(
                columns={"Adj Close": ticker_list[0]}
            )
        else:
            yahoo_data = yahoo_data["Adj Close"]
        yahoo_data = yahoo_data.dropna()

        fred = Fred(api_key=fred_api_key)
        fred_data = pd.DataFrame()
        for series_id in series_list:
            try:
                fred_data[series_id] = fred.get_series(series_id, start_date, end_date)
            except Exception:
                pass

        combined = yahoo_data.join(fred_data, how="inner").dropna()
        combined = combined.reset_index()
        combined.rename(columns={combined.columns[0]: "Time"}, inplace=True)

        # Rename ^TNX → TNX
        combined = combined.rename(columns={"^TNX": "TNX"})

        required = {"HYG", "SPY", "TNX"}
        missing = required - set(combined.columns)
        if missing:
            raise HTTPException(
                status_code=422,
                detail=(
                    f"Regression requires HYG, SPY, TNX columns. "
                    f"Missing: {sorted(missing)}. "
                    f"Make sure tickers includes HYG, SPY, ^TNX."
                ),
            )

        combined["Date"] = pd.to_datetime(combined["Time"], errors="coerce")
        combined = combined.sort_values("Date").reset_index(drop=True)
        combined["RHYG"] = combined["HYG"] / combined["HYG"].shift(1) - 1
        combined["RSP"]  = combined["SPY"] / combined["SPY"].shift(1) - 1
        combined["CHI"]  = combined["TNX"] - combined["TNX"].shift(1)
        df_ret = combined[["Date", "RHYG", "RSP", "CHI"]].dropna().reset_index(drop=True)

        def _model_result(name: str, formula: str, fit) -> RegressionResult:
            return RegressionResult(
                model=name,
                formula=formula,
                r_squared=round(float(fit.rsquared), 6),
                adj_r_squared=round(float(fit.rsquared_adj), 6),
                coefficients={k: round(float(v), 8) for k, v in fit.params.items()},
                p_values={k: round(float(v), 8) for k, v in fit.pvalues.items()},
                observations=int(fit.nobs),
                summary=str(fit.summary()),
            )

        m1 = smf.ols("RHYG ~ RSP", data=df_ret).fit()
        m2 = smf.ols("RHYG ~ RSP + CHI", data=df_ret).fit()

        return RegressionResponse(
            rows_used=len(df_ret),
            models=[
                _model_result("Model 1", "RHYG ~ RSP", m1),
                _model_result("Model 2", "RHYG ~ RSP + CHI", m2),
            ],
        )
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"{type(exc).__name__}: {exc}")


# ── Entry point ───────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import uvicorn
    print("Starting Treasury API on http://localhost:8000")
    print("Swagger docs: http://localhost:8000/docs")
    print("Press Ctrl+C to stop.")
    uvicorn.run("api:app", host="0.0.0.0", port=8000, reload=True)

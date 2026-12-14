# WSJ Treasury Scraper

A desktop application that scrapes live U.S. Treasury bond data from the Wall Street Journal, exports it to Excel, and visualizes the data in an interactive chart — all from a simple GUI.

---

## Features

- **WSJ Treasuries** — scrapes Maturity, Coupon, and Asked Yield from the WSJ bond page and computes a full set of bond analytics
- **Bond analytics** computed automatically for WSJ data: PV, Modified & Macaulay Duration, Simulated Return, Effective Duration, and more
- **Excel export** with a formula reference sheet prepended to WSJ data
- **Interactive chart** (WSJ source) — line graph with selectable series and configurable X axis
- **Real-time log panel** with save-to-file option
- **Resilient scraping** — direct fetch with a Playwright fallback for JavaScript-rendered pages

---

## Project Files

| File | Description |
|------|-------------|
| `wsj_treasury_scraper_fixed.py` | Core scraping and data processing logic |
| `wsj_treasury_gui_fixed.py` | Desktop GUI (Tkinter + matplotlib) |
| `barchart_scraper.py` | Standalone Barchart scraper (needs a paid Barchart subscription; not used by the GUI) |
| `api.py` | FastAPI REST API (WSJ, market data, regression) |
| `WSJ_Treasury_GUI.spec` | PyInstaller build spec for packaging |
| `build_mac.sh` | Build script for macOS |
| `build_windows_exe_fixed.bat` | Build script for Windows |
| `debug_mac.sh` | Diagnostic script for macOS troubleshooting |

---

## Requirements

- **Python 3.8+** — download from [python.org](https://www.python.org/downloads/)
- The build scripts install all Python libraries automatically

### Python Libraries

```
pandas
openpyxl
requests
playwright
matplotlib
pyinstaller
```

---

## Quick Start

### Running directly (no build needed)

Make sure all files are in the same folder, then install dependencies once:

```bash
pip install pandas openpyxl requests playwright matplotlib
python -m playwright install chromium
```

Then run the GUI:

```bash
python3 wsj_treasury_gui_fixed.py
```

Or run from the command line without the GUI:

```bash
# WSJ Treasuries
python3 wsj_treasury_scraper_fixed.py

# Custom output file and yield shift (0.01 = 1%)
python3 wsj_treasury_scraper_fixed.py --output ~/Desktop/wsj.xlsx --delta 0.0086

# Specific reference date
python3 wsj_treasury_scraper_fixed.py --reference-date 2026-06-01
```

---

## Building a Standalone App

### macOS

Place all files in the same folder, open Terminal, navigate to that folder, and run:

```bash
bash build_mac.sh
```

This installs all dependencies and builds `dist/WSJ_Treasury_GUI.app`. Double-click the `.app` to launch.

> **First time on macOS:** If you see a security warning, right-click the `.app` → **Open** → **Open**.

### Windows

Double-click `build_windows_exe_fixed.bat`. This installs all dependencies and builds `dist/WSJ_Treasury_GUI.exe`.

> **Requirement:** Python must be installed and on your system PATH before running the `.bat`.

---

## Using the GUI

1. **Select a data source** using the radio buttons at the top (WSJ Treasuries or Market Data)
2. **Set an output file** — defaults to the same folder as the scripts
3. Optionally enter a **reference date** (`YYYY-MM-DD`) and a **Delta** (yield shift, e.g. `0.01` = 1%)
4. Click **Run scrape** — progress appears in the log panel on the right
5. When complete, the **Preview tab** shows the data table and the **Chart tab** shows an interactive line graph

### Chart Tab

- Check/uncheck series on the left panel to show or hide individual metrics
- Change the **X axis** dropdown to plot against Maturity, Article Date, or Last Payment Date
- Use the matplotlib toolbar at the bottom to zoom, pan, or save the chart as an image

### Log Panel

- All scraping steps and diagnostic messages appear here in real time
- Click **Save log…** to save the full log to a `.txt` file
- Click **Clear log** to reset it

---

## WSJ Bond Analytics

The following columns are computed and written to Excel for each Treasury bond:

| Column | Formula |
|--------|---------|
| Coupon Payment | Coupon / 2 × 1000 |
| PV0 | PV(Ask Yield/2, Payments Remaining, Coupon Payment, 1000) |
| PV1 | PV((Ask Yield+Delta)/2, Payments Remaining−2, Coupon Payment, 1000); 1000 if ≤2 payments remain |
| P0 | PV0 × (1 + Ask Yield/2)^(Days Since Last Payment / 182) |
| P1 | PV1 × (1 + (Ask Yield+Delta)/2)^(Days Since Last Payment / 182) |
| Simulated Return | −(P1 − P0 + Coupon × 10) / P0 |
| Macaulay Duration | DURATION(Today, Maturity, Coupon, Ask Yield, 2) |
| Modified Duration | MDURATION(Today, Maturity, Coupon, Ask Yield, 2) |
| PVUP / PVDN | PV(Ask Yield ± Delta, Payments Remaining, Coupon Payment, 1000) |
| PUP / PDN | PVUP or PVDN × (1 ± …)^(Days Since Last Payment / 182) |
| Effective Duration | (PDN − PUP) / (2 × Delta × P0) |

---

## Scraping Architecture

The WSJ scraper first tries a direct `requests` fetch, then falls back to Playwright if the page requires JavaScript rendering.

---

## Troubleshooting

**App quits immediately on macOS**
Run `bash debug_mac.sh` — this launches the app directly in Terminal so any error prints on screen.

**WSJ page not loading**
The WSJ page occasionally requires a login. Try opening the URL in a browser first to confirm it's accessible, then re-run the scrape.

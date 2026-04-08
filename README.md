# OECDAR Runbook

Automated data extraction pipeline for **OECD Pensions at a Glance — Effective Labour Market Exit Age (Men)** from the [OECD Data Explorer](https://data-explorer.oecd.org/).

## What It Does

1. **Scrapes** the OECD Data Explorer website using a headless Chrome browser
2. **Checks** the "Last updated" release date — skips download if data hasn't changed (cached in `release_date_cache.json`)
3. **Downloads** the dataset as an Excel file (Table in Excel)
4. **Parses** the Excel using raw XML extraction (zipfile + ElementTree) to handle OECD-generated xlsx quirks
5. **Generates** standardised output files: DATA xlsx, META xlsx, and a ZIP archive
6. **Copies** outputs to a `latest/` folder for easy access

## Coverage

- **29 countries**: AUS, BEL, BRA, CAN, CHE, CHL, CHN, CZE, DEU, ESP, FIN, FRA, GBR, GRC, HUN, IRL, ITA, JPN, KOR, MEX, NLD, NOR, NZL, POL, PRT, RUS, SWE, TUR, USA
- **Years**: 1970–2024 (all enabled years on the OECD Data Explorer)
- **Frequency**: Annual

## Requirements

- Python 3.9+
- Google Chrome installed
- Windows or Linux

Install dependencies:

```
pip install -r requirements.txt
```

## Usage

```
python main.py
```

The pipeline runs three steps automatically:

| Step | Module | Description |
|------|--------|-------------|
| 1 | `scraper.py` | Navigate to OECD, check release date, download Excel |
| 2 | `parser.py` | Parse downloaded Excel, pivot to wide format |
| 3 | `file_generator.py` | Write DATA, META, and ZIP output files |

## Output

Each run creates a timestamped folder under `output/`:

```
output/
  20250408_143022/
    OECDAR_DATA_20250408.xlsx    # Codes row + descriptions row + year data
    OECDAR_META_20250408.xlsx    # One row per column code (19 metadata fields)
    OECDAR_20250408.zip          # Both xlsx files archived
  latest/
    OECDAR_DATA_20250408.xlsx    # Always points to most recent run
    OECDAR_META_20250408.xlsx
    OECDAR_20250408.zip
```

## Configuration

All settings are in `config.py`:

| Setting | Default | Description |
|---------|---------|-------------|
| `HEADLESS_MODE` | `True` | Run Chrome without visible window |
| `DEBUG_MODE` | `True` | Verbose logging |
| `USE_TIMESTAMPED_FOLDERS` | `True` | Create timestamped output directories |
| `BYPASS_RELEASE_DATE_CACHE` | `False` | Force download even if release date unchanged |
| `WAIT_TIMEOUT` | `30` | Selenium wait timeout (seconds) |
| `DOWNLOAD_WAIT_TIME` | `60` | Max time to wait for file download (seconds) |

## Project Structure

```
OECDAR_RUNBOOK/
  main.py              # Entry point
  orchestrator.py      # Pipeline coordinator (3-step flow)
  config.py            # All configuration constants
  scraper.py           # Selenium-based OECD Data Explorer scraper
  parser.py            # Raw XML Excel parser (bypasses openpyxl read bugs)
  file_generator.py    # DATA, META, ZIP output writer
  logger_setup.py      # Console + file logging setup
  requirements.txt     # Python dependencies
  release_date_cache.json  # Cached release date (auto-generated)
  downloads/           # Raw Excel files from OECD
  output/              # Generated output files
  logs/                # Run logs
  Project_Information/ # Reference data and documentation
```

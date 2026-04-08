# config.py
# OECDAR — Pensions at a Glance: Effective Labour Market Exit Age (Men)

import os
import sys
import subprocess
from datetime import datetime

# =============================================================================
# DATA SOURCE CONFIGURATION
# =============================================================================

BASE_URL = (
    'https://data-explorer.oecd.org/vis?tm=Effective%20labour%20market%20exit%20age'
    '&pg=0&snb=2&vw=tb'
    '&df%5bds%5d=dsDisseminateFinalDMZ'
    '&df%5bid%5d=DSD_PAG%40DF_PAG'
    '&df%5bag%5d=OECD.ELS.SPD'
    '&df%5bvs%5d=1.0'
    '&dq=RUS%2BTUR%2BUSA%2BSWE%2BPRT%2BPOL%2BNZL%2BNOR%2BNLD%2BMEX%2BKOR'
    '%2BJPN%2BITA%2BIRL%2BHUN%2BGRC%2BGBR%2BFRA%2BFIN%2BESP%2BDEU%2BCHN'
    '%2BCZE%2BCHE%2BCAN%2BCHL%2BBRA%2BBEL%2BAUS'
    '.A.ELMEA..M..'
    '&pd=1970%2C2024'
    '&to%5bTIME_PERIOD%5d=true'
)

PROVIDER_NAME = 'OECD'
DATASET_NAME = 'OECDAR'

# =============================================================================
# TIMESTAMPED FOLDERS CONFIGURATION
# =============================================================================

RUN_TIMESTAMP = datetime.now().strftime('%Y%m%d_%H%M%S')
USE_TIMESTAMPED_FOLDERS = True

# =============================================================================
# BROWSER CONFIGURATION
# =============================================================================

HEADLESS_MODE = True
DEBUG_MODE = True
WAIT_TIMEOUT = 30
PAGE_LOAD_DELAY = 6
DOWNLOAD_WAIT_TIME = 60
DOWNLOAD_STALL_TIMEOUT = 45

USER_AGENT = (
    'Mozilla/5.0 (Windows NT 10.0; Win64; x64) '
    'AppleWebKit/537.36 (KHTML, like Gecko) '
    'Chrome/120.0.0.0 Safari/537.36'
)

# =============================================================================
# RELEASE DATE CACHE
# =============================================================================

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RELEASE_DATE_CACHE_FILE = os.path.join(BASE_DIR, 'release_date_cache.json')
BYPASS_RELEASE_DATE_CACHE = False

# =============================================================================
# WEB SCRAPING SELECTORS
# =============================================================================

SELECTORS = {
    'last_updated_label': 'span.jss371',
    'overview_button': '[data-testid="overview-button"]',
    'download_button': '[data-testid="downloads-button"]',
    'excel_selection_button': '[data-testid="excel.selection-button"]',
    'time_period_tab': '[data-testid="PANEL_PERIOD-tab"]',
    'filter_panel': '[data-testid="filter_panel"]',
    'start_year_picker': '[data-testid="year-Start-test-id"]',
    'end_year_picker': '[data-testid="year-End-test-id"]',
    'apply_button': '#apply_button',
}

# =============================================================================
# EXCEL TABLE PARSING — DYNAMIC IDENTIFICATION
# =============================================================================

# The downloaded Excel has a "Table" tab. Structure (discovered from image4.png):
#   Row 1: "Pensions at a glance"
#   Row 2: "Combined measure: Effective labour market exit age, Male"
#   Row 3: "Unit of measure: Years"
#   Row 4: "Time period" header + year columns (descending)
#   Row 5: blank
#   Row 6: "Reference area" label
#   Row 7+: Country name + data values
#
# The parser locates these dynamically — no hardcoded row/col positions.
TABLE_SHEET_KEYWORDS = ['table']
TIME_PERIOD_LABEL = 'Time period'
REFERENCE_AREA_LABEL = 'Reference area'

# =============================================================================
# COLUMN MAPPINGS — ABSOLUTE (from manual data CSV)
# =============================================================================

# Column codes in EXACT order matching the manual output file.
# Format: OECDAR.EFFECTIVELABOUREXITAGE.<COUNTRY_CODE>.A
COLUMN_ORDER = [
    'OECDAR.EFFECTIVELABOUREXITAGE.AUS.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.BEL.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.BRA.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.CAN.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.CHE.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.CHL.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.CHN.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.CZE.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.DEU.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.ESP.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.FIN.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.FRA.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.GBR.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.GRC.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.HUN.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.IRL.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.ITA.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.JPN.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.KOR.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.MEX.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.NLD.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.NOR.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.NZL.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.POL.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.PRT.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.RUS.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.SWE.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.TUR.A',
    'OECDAR.EFFECTIVELABOUREXITAGE.USA.A',
]

# Column descriptions in EXACT order matching COLUMN_ORDER.
COLUMN_DESCRIPTIONS = [
    'Pensions at a Glance, Effective labour market exit age, men, Australia',
    'Pensions at a Glance, Effective labour market exit age, men, Belgium',
    'Pensions at a Glance, Effective labour market exit age, men, Brazil',
    'Pensions at a Glance, Effective labour market exit age, men, Canada',
    'Pensions at a Glance, Effective labour market exit age, men, Switzerland',
    'Pensions at a Glance, Effective labour market exit age, men, Chile',
    'Pensions at a Glance, Effective labour market exit age, men, China',
    'Pensions at a Glance, Effective labour market exit age, men, Czech Republic',
    'Pensions at a Glance, Effective labour market exit age, men, Germany',
    'Pensions at a Glance, Effective labour market exit age, men, Spain',
    'Pensions at a Glance, Effective labour market exit age, men, Finland',
    'Pensions at a Glance, Effective labour market exit age, men, France',
    'Pensions at a Glance, Effective labour market exit age, men, United Kingdom',
    'Pensions at a Glance, Effective labour market exit age, men, Greece',
    'Pensions at a Glance, Effective labour market exit age, men, Hungary',
    'Pensions at a Glance, Effective labour market exit age, men, Ireland',
    'Pensions at a Glance, Effective labour market exit age, men, Italy',
    'Pensions at a Glance, Effective labour market exit age, men, Japan',
    'Pensions at a Glance, Effective labour market exit age, men, Korea',
    'Pensions at a Glance, Effective labour market exit age, men, Mexico',
    'Pensions at a Glance, Effective labour market exit age, men, Netherlands',
    'Pensions at a Glance, Effective labour market exit age, men, Norway',
    'Pensions at a Glance, Effective labour market exit age, men, New Zealand',
    'Pensions at a Glance, Effective labour market exit age, men, Poland',
    'Pensions at a Glance, Effective labour market exit age, men, Portugal',
    'Pensions at a Glance, Effective labour market exit age, men, Russia',
    'Pensions at a Glance, Effective labour market exit age, men, Sweden',
    'Pensions at a Glance, Effective labour market exit age, men, Turkey',
    'Pensions at a Glance, Effective labour market exit age, men, United States',
]

# Country code → country name mapping (derived from COLUMN_ORDER ↔ COLUMN_DESCRIPTIONS)
COUNTRY_CODE_MAP = {
    'AUS': 'Australia',
    'BEL': 'Belgium',
    'BRA': 'Brazil',
    'CAN': 'Canada',
    'CHE': 'Switzerland',
    'CHL': 'Chile',
    'CHN': 'China',
    'CZE': 'Czech Republic',
    'DEU': 'Germany',
    'ESP': 'Spain',
    'FIN': 'Finland',
    'FRA': 'France',
    'GBR': 'United Kingdom',
    'GRC': 'Greece',
    'HUN': 'Hungary',
    'IRL': 'Ireland',
    'ITA': 'Italy',
    'JPN': 'Japan',
    'KOR': 'Korea',
    'MEX': 'Mexico',
    'NLD': 'Netherlands',
    'NOR': 'Norway',
    'NZL': 'New Zealand',
    'POL': 'Poland',
    'PRT': 'Portugal',
    'RUS': 'Russia',
    'SWE': 'Sweden',
    'TUR': 'Turkey',
    'USA': 'United States',
}

# Reverse lookup: country name → code (for matching Excel "Reference area" labels)
COUNTRY_NAME_TO_CODE = {v: k for k, v in COUNTRY_CODE_MAP.items()}
# Add common alternate names the OECD might use
COUNTRY_NAME_TO_CODE.update({
    'Czechia': 'CZE',
    'Czech Republic': 'CZE',
    'Türkiye': 'TUR',
    'Turkiye': 'TUR',
    'T\u00fcrkiye': 'TUR',
    'Republic of Korea': 'KOR',
    'People\'s Republic of China': 'CHN',
    'China (People\u2019s Republic of)': 'CHN',
    'China (People\'s Republic of)': 'CHN',
    'Russian Federation': 'RUS',
})

# Column code format
COLUMN_CODE_FORMAT = 'OECDAR.EFFECTIVELABOUREXITAGE.{country_code}.A'

# Column mnemonic format (CODE_MNEMONIC = code without trailing .A)
COLUMN_MNEMONIC_FORMAT = 'OECDAR.EFFECTIVELABOUREXITAGE.{country_code}'

# Column description format
COLUMN_DESC_FORMAT = 'Pensions at a Glance, Effective labour market exit age, men, {country_name}'

# =============================================================================
# METADATA STANDARD FIELDS
# =============================================================================

METADATA_DEFAULTS = {
    'FREQUENCY': 'A',
    'AGGREGATION_TYPE': 'AVERAGE',
    'UNIT_TYPE': 'FLOW',
    'DATA_TYPE': 'UNITS',
    'DATA_UNIT': 'years',
    'SEASONALLY_ADJUSTED': 'NSA',
    'ANNUALIZED': 'FALSE',
    'STATE': 'ACTIVE',
    'PROVIDER': 'OECD',
    'SOURCE': 'OECD',
    'SOURCE_DESCRIPTION': 'Organisation for Economic Co-operation and Development',
    'DATASET': 'OECDAR',
    'PROVIDER_MEASURE_URL': (
        'https://data-explorer.oecd.org/?tm=Pensions%20at%20a%20Glance&pg=0&snb=11'
    ),
}

METADATA_MULTIPLIER = '0'

METADATA_COLUMNS = [
    'CODE',
    'CODE_MNEMONIC',
    'DESCRIPTION',
    'FREQUENCY',
    'MULTIPLIER',
    'AGGREGATION_TYPE',
    'UNIT_TYPE',
    'DATA_TYPE',
    'DATA_UNIT',
    'SEASONALLY_ADJUSTED',
    'ANNUALIZED',
    'STATE',
    'PROVIDER_MEASURE_URL',
    'PROVIDER',
    'SOURCE',
    'SOURCE_DESCRIPTION',
    'COUNTRY',
    'DATASET',
    'LAST_RELEASE_DATE',
]

# =============================================================================
# DATE FORMATS
# =============================================================================

DATE_FORMAT_OUTPUT = '%Y-%m-%d'
DATETIME_FORMAT_META = '%Y-%m-%dT%H:%M:%S'
FILENAME_DATE_FORMAT = '%Y%m%d'

# =============================================================================
# OUTPUT CONFIGURATION
# =============================================================================

BASE_DOWNLOAD_DIR = os.path.join(BASE_DIR, 'downloads')
BASE_OUTPUT_DIR = os.path.join(BASE_DIR, 'output')
BASE_LOG_DIR = os.path.join(BASE_DIR, 'logs')

if USE_TIMESTAMPED_FOLDERS:
    DOWNLOAD_DIR = os.path.join(BASE_DOWNLOAD_DIR, RUN_TIMESTAMP)
    OUTPUT_DIR = os.path.join(BASE_OUTPUT_DIR, RUN_TIMESTAMP)
    LOG_DIR = os.path.join(BASE_LOG_DIR, RUN_TIMESTAMP)
else:
    DOWNLOAD_DIR = BASE_DOWNLOAD_DIR
    OUTPUT_DIR = BASE_OUTPUT_DIR
    LOG_DIR = BASE_LOG_DIR

LATEST_OUTPUT_DIR = os.path.join(BASE_OUTPUT_DIR, 'latest')

DATA_FILE_PATTERN = 'OECDAR_DATA_{timestamp}.xlsx'
META_FILE_PATTERN = 'OECDAR_META_{timestamp}.xlsx'
ZIP_FILE_PATTERN = 'OECDAR_{timestamp}.zip'

LOG_FILE_PATTERN = 'oecdar_{timestamp}.log'

# =============================================================================
# LOGGING CONFIGURATION
# =============================================================================

LOG_LEVEL = 'DEBUG' if DEBUG_MODE else 'INFO'
LOG_FORMAT = '%(asctime)s - %(name)s - %(levelname)s - %(message)s'
LOG_DATE_FORMAT = '%Y-%m-%d %H:%M:%S'
LOG_TO_CONSOLE = True
LOG_TO_FILE = True

# =============================================================================
# ERROR HANDLING
# =============================================================================

CONTINUE_ON_ERROR = True
MAX_DOWNLOAD_RETRIES = 3
RETRY_DELAY = 2.0

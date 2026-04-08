# scraper.py
# Downloads OECD Pensions at a Glance Excel data from OECD Data Explorer

import os
import sys
import json
import time
import glob
import shutil
import random
import logging
import platform
import subprocess
from datetime import datetime

import config

logger = logging.getLogger(__name__)


class OECDScraper:
    """Downloads OECD Pensions at a Glance 'Table in Excel' from OECD Data Explorer."""

    def __init__(self):
        self.driver = None
        self.download_dir = None

    # =========================================================================
    # CHROME / DRIVER SETUP
    # =========================================================================

    def get_chrome_version(self):
        """
        Get installed Chrome major version.
        Windows: read from registry.  Linux: shell command.
        Returns major version int or None.
        """
        if platform.system() == 'Windows':
            try:
                import winreg
            except ImportError:
                logger.info("winreg not available — skipping registry check")
                return None

            registry_paths = [
                (winreg.HKEY_CURRENT_USER, r"Software\Google\Chrome\BLBeacon"),
                (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\Google\Update\Clients\{8A69D345-D564-463c-AFF1-A69D9E530F96}"),
                (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Google\Chrome\BLBeacon"),
            ]
            for hkey, path in registry_paths:
                try:
                    key = winreg.OpenKey(hkey, path)
                    version, _ = winreg.QueryValueEx(key, "version")
                    winreg.CloseKey(key)
                    major = int(version.split('.')[0])
                    logger.info(f"Chrome version from registry: {version} (major: {major})")
                    return major
                except (FileNotFoundError, OSError):
                    continue
        else:
            for cmd in ['google-chrome', 'google-chrome-stable', 'chromium', 'chromium-browser']:
                try:
                    out = subprocess.check_output(
                        [cmd, '--version'], stderr=subprocess.DEVNULL
                    ).decode()
                    major = int(out.strip().split()[-1].split('.')[0])
                    logger.info(f"Chrome version from CLI: {major}")
                    return major
                except Exception:
                    continue

        logger.warning("Chrome version not detected")
        return None

    def setup_driver(self):
        """Initialize undetected ChromeDriver with timestamped download directory."""
        import undetected_chromedriver as uc

        self.download_dir = os.path.abspath(config.DOWNLOAD_DIR)
        os.makedirs(self.download_dir, exist_ok=True)

        options = uc.ChromeOptions()

        if config.HEADLESS_MODE:
            options.add_argument('--headless=new')

        options.add_argument('--no-sandbox')
        options.add_argument('--disable-dev-shm-usage')
        options.add_argument('--disable-gpu')
        options.add_argument('--window-size=1920,1080')
        options.add_argument('--disable-blink-features=AutomationControlled')
        options.add_argument(f'--user-agent={config.USER_AGENT}')

        # Set download directory
        dl_path = self.download_dir.replace('/', '\\') if platform.system() == 'Windows' else self.download_dir
        prefs = {
            'download.default_directory': dl_path,
            'download.prompt_for_download': False,
            'download.directory_upgrade': True,
            'safebrowsing.enabled': True,
        }
        options.add_experimental_option('prefs', prefs)

        chrome_version = self.get_chrome_version()

        try:
            if chrome_version:
                self.driver = uc.Chrome(options=options, version_main=chrome_version)
            else:
                self.driver = uc.Chrome(options=options)

            self.driver.set_page_load_timeout(config.WAIT_TIMEOUT * 2)

            # Enable downloads in headless mode via CDP
            self.driver.execute_cdp_cmd('Page.setDownloadBehavior', {
                'behavior': 'allow',
                'downloadPath': self.download_dir,
            })

            logger.info("Chrome driver initialized")
            logger.info(f"Download directory: {self.download_dir}")
        except Exception as e:
            logger.error(f"Failed to initialize Chrome driver: {e}")
            raise

    # =========================================================================
    # HUMAN-LIKE INTERACTION
    # =========================================================================

    def human_delay(self, min_s=0.5, max_s=1.5):
        time.sleep(random.uniform(min_s, max_s))

    def human_click(self, element):
        from selenium.webdriver.common.action_chains import ActionChains
        actions = ActionChains(self.driver)
        actions.move_to_element(element)
        self.human_delay(0.3, 0.7)
        actions.click(element)
        actions.perform()
        self.human_delay(0.5, 1.2)

    def safe_click(self, element):
        try:
            self.human_click(element)
        except Exception:
            logger.debug("Human click failed, using JS click fallback")
            self.driver.execute_script("arguments[0].click();", element)
            self.human_delay(0.5, 1.0)

    # =========================================================================
    # RELEASE DATE CACHE
    # =========================================================================

    def load_release_date_cache(self):
        if not os.path.exists(config.RELEASE_DATE_CACHE_FILE):
            logger.info("No release date cache found")
            return None
        try:
            with open(config.RELEASE_DATE_CACHE_FILE, 'r') as f:
                data = json.load(f)
            cached_date = data.get('last_updated')
            logger.info(f"Cached release date: {cached_date}")
            return cached_date
        except (json.JSONDecodeError, IOError) as e:
            logger.warning(f"Could not read release date cache: {e}")
            return None

    def save_release_date_cache(self, date_str):
        data = {
            'last_updated': date_str,
            'cached_at': datetime.now().strftime(config.DATETIME_FORMAT_META)
        }
        try:
            with open(config.RELEASE_DATE_CACHE_FILE, 'w') as f:
                json.dump(data, f, indent=2)
            logger.info(f"Release date saved to cache: {date_str}")
        except IOError as e:
            logger.error(f"Could not save release date cache: {e}")

    def is_new_data_available(self, current_date):
        if config.BYPASS_RELEASE_DATE_CACHE:
            logger.info("BYPASS_RELEASE_DATE_CACHE=True — forcing download.")
            return True

        cached_date = self.load_release_date_cache()
        if cached_date is None:
            logger.info("First run — no cached date. Will download.")
            return True

        if current_date != cached_date:
            logger.info(f"New data available! Cached: {cached_date} | Current: {current_date}")
            return True
        else:
            logger.info(f"No new data — date unchanged: {current_date}")
            return False

    # =========================================================================
    # PAGE INTERACTIONS
    # =========================================================================

    def click_overview_tab(self):
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC

        wait = WebDriverWait(self.driver, config.WAIT_TIMEOUT)
        logger.info("Clicking Overview tab to reveal release date...")

        try:
            overview_btn = wait.until(EC.element_to_be_clickable(
                (By.CSS_SELECTOR, config.SELECTORS['overview_button'])
            ))
            self.safe_click(overview_btn)
            self.human_delay(1.5, 2.5)
            logger.info("Overview tab clicked")
            return True
        except Exception as e:
            logger.warning(f"Could not click Overview tab: {e}")
            return False

    def get_last_updated_date(self):
        """
        Extract the 'Last updated' date from the OECD Data Explorer Overview section.
        Returns date string (e.g. "December 16, 2025 at 5:14:54 PM") or None.
        """
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC

        logger.info("Looking for 'Last updated' date on page...")
        wait = WebDriverWait(self.driver, config.WAIT_TIMEOUT)

        try:
            wait.until(EC.presence_of_element_located(
                (By.XPATH, '//*[contains(text(),"Last updated")]')
            ))
        except Exception:
            logger.warning("Timed out waiting for 'Last updated' text on page")

        # Method 1: Find span with 'Last updated' class, walk up to parent
        try:
            label_spans = self.driver.find_elements(
                By.CSS_SELECTOR, config.SELECTORS['last_updated_label']
            )
            for span in label_spans:
                if 'Last updated' in (span.text or ''):
                    try:
                        container = span.find_element(
                            By.XPATH,
                            './ancestor::span[contains(@class,"MuiTypography-body2")]'
                        )
                        full_text = container.text.strip()
                    except Exception:
                        full_text = self.driver.execute_script(
                            "return arguments[0].parentElement.parentElement.innerText;",
                            span
                        ).strip()

                    if full_text and 'Last updated' in full_text:
                        date_part = full_text.replace('Last updated', '').strip().lstrip(':').strip()
                        if date_part:
                            logger.info(f"'Last updated' date found: {date_part}")
                            return date_part
        except Exception as e:
            logger.warning(f"Method 1 (jss span) failed: {e}")

        # Method 2: MuiTypography-body2 elements containing 'Last updated'
        try:
            elements = self.driver.find_elements(
                By.XPATH,
                '//*[contains(@class,"MuiTypography-body2") and contains(.,"Last updated")]'
            )
            for elem in elements:
                full_text = elem.text.strip()
                if 'Last updated' in full_text:
                    date_part = full_text.split('Last updated')[-1].strip().lstrip(':').strip()
                    if date_part:
                        logger.info(f"'Last updated' date found (method 2): {date_part}")
                        return date_part
        except Exception as e:
            logger.warning(f"Method 2 failed: {e}")

        # Method 3: Broad search
        try:
            elements = self.driver.find_elements(
                By.XPATH, '//*[contains(text(),"Last updated")]'
            )
            for elem in elements:
                full_text = elem.text.strip()
                if 'Last updated' in full_text and len(full_text) > 15:
                    date_part = full_text.split('Last updated')[-1].strip().lstrip(':').strip()
                    if date_part:
                        logger.info(f"'Last updated' date found (method 3): {date_part}")
                        return date_part
        except Exception as e:
            logger.warning(f"Method 3 failed: {e}")

        logger.error("Could not find 'Last updated' date on page")
        return None

    def _dismiss_open_dropdown(self):
        """Press Escape to close any open MUI dropdown/popover."""
        from selenium.webdriver.common.keys import Keys
        try:
            self.driver.find_element(
                __import__('selenium.webdriver.common.by', fromlist=['By']).By.TAG_NAME,
                'body'
            ).send_keys(Keys.ESCAPE)
            self.human_delay(0.3, 0.6)
        except Exception:
            pass

    def _open_year_dropdown_and_get_options(self, container_selector, label):
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC

        wait = WebDriverWait(self.driver, 15)

        container = wait.until(EC.presence_of_element_located(
            (By.CSS_SELECTOR, container_selector)
        ))
        combobox = container.find_element(By.CSS_SELECTOR, '[role="combobox"]')
        current_val = container.get_attribute('title') or combobox.text or '?'
        logger.info(f"  {label} year — current value: '{current_val}'")

        # Try clicking the combobox, with JS fallback
        self.safe_click(combobox)
        self.human_delay(0.8, 1.2)

        # Look for listbox options — try twice (re-click if first attempt fails)
        for attempt in range(2):
            try:
                option_els = WebDriverWait(self.driver, 8).until(
                    EC.presence_of_all_elements_located(
                        (By.CSS_SELECTOR, '[role="listbox"] [role="option"]')
                    )
                )
                break
            except Exception:
                if attempt == 0:
                    logger.debug(f"  {label} dropdown didn't open — retrying with JS click")
                    self.driver.execute_script("arguments[0].click();", combobox)
                    self.human_delay(1.0, 1.5)
                else:
                    logger.warning(f"  {label} dropdown failed to open after retry")
                    return combobox, []

        year_options = []
        for opt in option_els:
            val = opt.get_attribute('data-value') or ''
            if not (val.isdigit() and len(val) == 4):
                continue
            # Skip disabled (greyed-out) years
            is_disabled = opt.get_attribute('aria-disabled') == 'true'
            classes = opt.get_attribute('class') or ''
            if is_disabled or 'Mui-disabled' in classes:
                continue
            year_options.append((int(val), opt))

        year_options.sort(key=lambda x: x[0])
        if year_options:
            logger.info(
                f"  {label} year — enabled range: {year_options[0][0]} – "
                f"{year_options[-1][0]} ({len(year_options)} years)"
            )
        return combobox, year_options

    def _select_year_option_and_verify(self, container_selector, target_year, label):
        from selenium.webdriver.common.by import By

        combobox, year_options = self._open_year_dropdown_and_get_options(
            container_selector, label
        )
        if not year_options:
            logger.warning(f"  {label} year — no options in dropdown, skipping")
            return False

        match = next((el for yr, el in year_options if yr == target_year), None)
        if match is None:
            logger.warning(
                f"  {label} year {target_year} not found — "
                f"available: {[yr for yr, _ in year_options]}"
            )
            return False

        self.driver.execute_script(
            "arguments[0].scrollIntoView({block:'nearest'});", match
        )
        self.human_delay(0.3, 0.6)
        self.safe_click(match)
        self.human_delay(0.5, 1.0)

        container = self.driver.find_element(By.CSS_SELECTOR, container_selector)
        confirmed = container.get_attribute('title') or ''
        if str(target_year) in confirmed:
            logger.info(f"  {label} year confirmed: {confirmed}")
        else:
            logger.warning(
                f"  {label} year selection may not have applied "
                f"(title='{confirmed}', expected '{target_year}')"
            )
        return True

    def _read_year_picker_value(self, container_selector):
        """Read the current year value from a picker without opening the dropdown."""
        from selenium.webdriver.common.by import By
        try:
            container = self.driver.find_element(By.CSS_SELECTOR, container_selector)
            title = container.get_attribute('title') or ''
            if title.strip().isdigit():
                return int(title.strip())
            # Try reading combobox text
            combobox = container.find_element(By.CSS_SELECTOR, '[role="combobox"]')
            text = combobox.text or ''
            if text.strip().isdigit():
                return int(text.strip())
        except Exception:
            pass
        return None

    def select_full_time_period(self):
        """
        Expand the Time period filter to include ALL available years.
        Reads current values first — only opens dropdowns if changes are needed.
        """
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC

        wait = WebDriverWait(self.driver, config.WAIT_TIMEOUT)
        logger.info("Expanding Time period to full available range...")

        try:
            time_tab = wait.until(EC.element_to_be_clickable(
                (By.CSS_SELECTOR, config.SELECTORS['time_period_tab'])
            ))
            self.safe_click(time_tab)
            logger.info("Time period tab clicked")

            wait.until(EC.visibility_of_element_located(
                (By.CSS_SELECTOR, config.SELECTORS['filter_panel'])
            ))
            self.human_delay(1.0, 1.5)

            # Read current values WITHOUT opening dropdowns
            current_start = self._read_year_picker_value(
                config.SELECTORS['start_year_picker']
            )
            current_end = self._read_year_picker_value(
                config.SELECTORS['end_year_picker']
            )
            logger.info(f"  Current period: {current_start} – {current_end}")

            # Open start year dropdown to discover available range
            _, start_options = self._open_year_dropdown_and_get_options(
                config.SELECTORS['start_year_picker'], 'Start'
            )

            if not start_options:
                logger.warning("No enabled year options found — using defaults")
                self._dismiss_open_dropdown()
                return self._close_filter_panel(wait)

            earliest_year = start_options[0][0]
            latest_year = start_options[-1][0]

            # Check if start year needs changing
            need_start_change = (current_start != earliest_year)
            need_end_change = (current_end != latest_year)

            if need_start_change:
                # Click earliest enabled year (dropdown is already open)
                earliest_el = start_options[0][1]
                self.driver.execute_script(
                    "arguments[0].scrollIntoView({block:'nearest'});", earliest_el
                )
                self.human_delay(0.3, 0.6)
                self.safe_click(earliest_el)
                logger.info(f"  Start year changed to {earliest_year}")
                self.human_delay(0.8, 1.2)
            else:
                logger.info(f"  Start year already {earliest_year} — no change needed")
                # Close the open dropdown by pressing Escape
                self._dismiss_open_dropdown()
                self.human_delay(0.5, 0.8)

            if need_end_change:
                # Open end year dropdown and select latest
                self._select_year_option_and_verify(
                    config.SELECTORS['end_year_picker'], latest_year, 'End'
                )
            else:
                logger.info(f"  End year already {latest_year} — no change needed")

            # Click Apply if we made changes, otherwise just close
            if need_start_change or need_end_change:
                self.human_delay(0.5, 1.0)
                try:
                    apply_btn = wait.until(EC.element_to_be_clickable(
                        (By.CSS_SELECTOR, config.SELECTORS['apply_button'])
                    ))
                    self.safe_click(apply_btn)
                    logger.info(
                        f"Apply clicked — time period: {earliest_year}–{latest_year}"
                    )
                except Exception as e:
                    logger.warning(f"Could not click Apply: {e}")
            else:
                logger.info("  No changes needed — closing filter panel")

            return self._close_filter_panel(wait)

        except Exception as e:
            logger.error(f"Error selecting full time period: {e}", exc_info=True)
            self._dismiss_open_dropdown()
            return False

    def _close_filter_panel(self, wait=None):
        """Close the filter panel cleanly."""
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC

        if wait is None:
            wait = WebDriverWait(self.driver, 10)

        # Try clicking Cancel to close filter panel without changes
        try:
            cancel_btn = self.driver.find_element(
                By.CSS_SELECTOR, '[aria-label="Cancel"]'
            )
            self.safe_click(cancel_btn)
        except Exception:
            # Try Escape
            self._dismiss_open_dropdown()

        try:
            wait.until(EC.invisibility_of_element_located(
                (By.CSS_SELECTOR, config.SELECTORS['filter_panel'])
            ))
        except Exception:
            pass

        self.human_delay(2.0, 3.0)
        return True

    def click_table_view(self):
        """Switch back to Table view (needed after Overview)."""
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC

        wait = WebDriverWait(self.driver, config.WAIT_TIMEOUT)
        logger.info("Switching to Table view...")

        try:
            # data-testid="table-button" or button with text containing "Table"
            try:
                table_btn = wait.until(EC.element_to_be_clickable(
                    (By.CSS_SELECTOR, '[data-testid="table-button"]')
                ))
            except Exception:
                # Fallback: find by aria-pressed pattern near the toolbar
                table_btn = self.driver.find_element(
                    By.XPATH,
                    '//button[contains(@data-testid,"tb") or '
                    '(contains(@class,"MuiButton") and .//text()="Table")]'
                )

            self.safe_click(table_btn)
            self.human_delay(2.0, 3.0)
            logger.info("Switched to Table view")
            return True
        except Exception as e:
            logger.warning(f"Could not switch to Table view: {e}")
            return False

    def click_download_excel(self):
        """Click Download button then select 'Table in Excel'."""
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC

        wait = WebDriverWait(self.driver, config.WAIT_TIMEOUT)

        # Dismiss any open dropdowns/popups before starting
        self._dismiss_open_dropdown()
        self.human_delay(0.5, 1.0)

        # Click Download button
        logger.info("Clicking Download button...")
        try:
            btn = wait.until(EC.element_to_be_clickable(
                (By.CSS_SELECTOR, config.SELECTORS['download_button'])
            ))
            self.driver.execute_script(
                "arguments[0].scrollIntoView({block:'center'});", btn
            )
            self.human_delay(0.5, 1.0)
            self.safe_click(btn)
            logger.info("Download button clicked")
        except Exception as e:
            logger.error(f"Could not click Download button: {e}")
            return False

        self.human_delay(1.5, 2.5)

        # Click 'Table in Excel' option
        logger.info("Clicking 'Table in Excel' option...")

        # Method 1: data-testid selector
        try:
            excel_btn = wait.until(EC.element_to_be_clickable(
                (By.CSS_SELECTOR, config.SELECTORS['excel_selection_button'])
            ))
            self.safe_click(excel_btn)
            logger.info("Clicked 'Table in Excel' (data-testid)")
            return True
        except Exception as e:
            logger.warning(f"Method 1 (data-testid) failed: {e}")

        # Method 2: Find by menu item text
        try:
            excel_btn = self.driver.find_element(
                By.XPATH,
                '//li[@role="menuitem"]//span[contains(text(),"Table in Excel")]/ancestor::li'
            )
            self.safe_click(excel_btn)
            logger.info("Clicked 'Table in Excel' (XPath text match)")
            return True
        except Exception as e:
            logger.warning(f"Method 2 (XPath) failed: {e}")

        # Method 3: Re-click download button and try JS click
        try:
            logger.info("Retrying: re-clicking Download button...")
            btn = self.driver.find_element(
                By.CSS_SELECTOR, config.SELECTORS['download_button']
            )
            self.driver.execute_script("arguments[0].click();", btn)
            self.human_delay(2.0, 3.0)

            excel_btn = self.driver.find_element(
                By.CSS_SELECTOR, config.SELECTORS['excel_selection_button']
            )
            self.driver.execute_script("arguments[0].click();", excel_btn)
            logger.info("Clicked 'Table in Excel' (JS retry)")
            return True
        except Exception as e:
            logger.error(f"All download click methods failed: {e}")
            return False

    # =========================================================================
    # DOWNLOAD WATCHER
    # =========================================================================

    def wait_for_download(self):
        """
        Two-phase file watcher for Excel download.
        Phase 1: Wait for file activity (.xlsx or .crdownload).
        Phase 2: Wait for download completion.
        Returns file path or None.
        """
        logger.info(f"Watching download directory: {self.download_dir}")

        start_time = time.time()
        download_started = False
        last_known_size = 0
        last_size_change_at = start_time

        while True:
            xlsx_files = glob.glob(os.path.join(self.download_dir, '*.xlsx'))
            partial_files = glob.glob(os.path.join(self.download_dir, '*.crdownload'))

            if not download_started:
                if xlsx_files or partial_files:
                    download_started = True
                    logger.info(
                        f"Download started "
                        f"({'partial' if partial_files else 'direct'}) — monitoring..."
                    )
                else:
                    elapsed = time.time() - start_time
                    if elapsed > config.DOWNLOAD_WAIT_TIME:
                        logger.error(
                            f"Download did not start within {config.DOWNLOAD_WAIT_TIME}s"
                        )
                        return None
                    if int(elapsed) % 15 == 0 and int(elapsed) > 0:
                        logger.debug(f"Waiting for download to start... ({int(elapsed)}s)")

            if download_started:
                if xlsx_files and not partial_files:
                    found = max(xlsx_files, key=os.path.getmtime)
                    size = os.path.getsize(found)
                    if size > 0:
                        logger.info(
                            f"Download complete: {os.path.basename(found)} ({size:,} bytes)"
                        )
                        return found

                active_files = partial_files + xlsx_files
                current_size = sum(
                    os.path.getsize(f) for f in active_files if os.path.exists(f)
                )
                if current_size != last_known_size:
                    last_known_size = current_size
                    last_size_change_at = time.time()
                else:
                    stalled_for = time.time() - last_size_change_at
                    if stalled_for > config.DOWNLOAD_STALL_TIMEOUT:
                        logger.error(
                            f"Download stalled — no size change for "
                            f"{config.DOWNLOAD_STALL_TIMEOUT}s"
                        )
                        return None

            time.sleep(1)

    # =========================================================================
    # MAIN ENTRY POINT
    # =========================================================================

    def download_data(self):
        """
        Main method: navigate to OECD Data Explorer, check for new data,
        download Excel if the release date has changed.

        Returns dict:
          {
            'downloaded': bool,
            'file_path': str or None,
            'release_date': str or None,
            'reason': str or None
          }
        """
        result = {
            'downloaded': False,
            'file_path': None,
            'release_date': None,
            'reason': None
        }

        try:
            self.setup_driver()

            logger.info(f"Navigating to: {config.BASE_URL}")
            self.driver.get(config.BASE_URL)
            logger.info(f"Page load delay: {config.PAGE_LOAD_DELAY}s")
            time.sleep(config.PAGE_LOAD_DELAY)

            # STEP 1: Click Overview tab to reveal release date
            print(f"\n[1/5] Clicking Overview tab...")
            self.click_overview_tab()
            self.human_delay(1.0, 2.0)

            # STEP 2: Get release date
            print(f"[2/5] Checking release date on page...")
            release_date = self.get_last_updated_date()

            if not release_date:
                logger.error("Could not determine release date from page")
                result['reason'] = 'Could not determine release date'
                return result

            result['release_date'] = release_date
            print(f"  Release date: {release_date}")

            # STEP 3: Compare with cached date
            if not self.is_new_data_available(release_date):
                print(f"  [SKIP] No new data — release date matches cached value")
                result['reason'] = 'No new data available (same release date)'
                return result

            print(f"  [NEW] New data detected — proceeding with download")

            # STEP 4: Switch back to Table view (Overview may have changed view)
            self.click_table_view()
            self.human_delay(1.0, 2.0)

            # STEP 5: Expand Time period to all available years
            print(f"\n[3/5] Setting time period to all available years...")
            tp_ok = self.select_full_time_period()
            if tp_ok:
                print(f"  [OK] Time period expanded")
            else:
                print(f"  [WARN] Could not expand time period — using page defaults")

            # STEP 5: Click Download → Table in Excel
            print(f"\n[4/5] Initiating Excel download...")
            if not self.click_download_excel():
                result['reason'] = 'Could not click download Excel option'
                return result

            # STEP 6: Wait for file
            print(f"\n[5/5] Waiting for file download...")
            file_path = self.wait_for_download()

            if self.driver:
                try:
                    self.driver.quit()
                    self.driver = None
                    logger.info("Browser closed after download")
                except Exception:
                    pass

            if not file_path:
                result['reason'] = 'Download timed out or file not found'
                return result

            self.save_release_date_cache(release_date)

            result['downloaded'] = True
            result['file_path'] = file_path
            print(f"  [OK] File saved: {os.path.basename(file_path)}")
            return result

        except Exception as e:
            logger.error(f"Unexpected error during download: {e}", exc_info=True)
            result['reason'] = str(e)
            return result

        finally:
            if self.driver:
                try:
                    self.driver.quit()
                    logger.info("Browser closed")
                except Exception:
                    pass


def main():
    """Test the scraper independently."""
    logging.basicConfig(
        level=logging.DEBUG,
        format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
    )

    scraper = OECDScraper()
    result = scraper.download_data()

    print(f"\n{'='*60}")
    print("SCRAPER RESULT")
    print(f"{'='*60}")
    print(f"  Downloaded   : {result['downloaded']}")
    print(f"  File         : {result.get('file_path')}")
    print(f"  Release date : {result.get('release_date')}")
    if not result['downloaded']:
        print(f"  Reason       : {result.get('reason')}")
    print(f"{'='*60}")


if __name__ == '__main__':
    main()

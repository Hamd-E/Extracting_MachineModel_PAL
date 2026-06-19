"""
PAL_Scraper.py
==============
Full production scraper for https://na.parts.komatsu/Home/MainPage (PAL section).

Reads machine models from:
    H:\\PowerBI Reports\\Parts by Machine\\PAL\\machine_input_list.xlsx
        - Column: Machine_Model  (307 rows)
        - Column: Status         (blank = not yet processed, "Done", "Error")
        - Column: Notes          (error messages written here on failure)

For each model:
  1. Search the site for the model.
  2. If a model dropdown appears, select the matching entry.
  3. If a serial dropdown appears, iterate every serial and download once per serial.
     If no serial dropdown, download once (labelled NoSerial).
  4. Each download is renamed {Model}_{Serial}.xlsx and moved to the output directory.
  5. Status is written back to the input file after every model (crash-safe).

Run environment:
  - Python 3.14
  - Selenium 4.x, Microsoft Edge, msedgedriver.exe
  - pandas + openpyxl for I/O
"""

import glob
import logging
import os
import shutil
import time

import pandas as pd
from selenium import webdriver
from selenium.common.exceptions import NoSuchElementException, TimeoutException
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.edge.options import Options
from selenium.webdriver.edge.service import Service
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

# ---------------------------------------------------------------------------
# CONFIGURATION
# ---------------------------------------------------------------------------

EDGE_DRIVER_PATH = r"H:\PycharmProjects\Extracting_MachineModel_PAL\msedgedriver.exe"
BASE_URL         = "https://na.parts.komatsu/Home/MainPage"
INPUT_FILE       = r"H:\PowerBI Reports\Parts by Machine\PAL\machine_input_list.xlsx"
OUTPUT_DIR       = r"H:\PowerBI Reports\Parts by Machine\PAL"
DOWNLOAD_DIR     = r"H:\PycharmProjects\Extracting_MachineModel_PAL\downloads"

# How long (seconds) to wait for elements before raising TimeoutException
DEFAULT_TIMEOUT  = 30
# How long (seconds) to wait for a download to finish
DOWNLOAD_TIMEOUT = 120

# DRY-RUN GUARD — set to None to process all models, or a positive int to cap
MAX_MODELS = 5

# ---------------------------------------------------------------------------
# LOGGING SETUP
# ---------------------------------------------------------------------------

log_path = os.path.join(
    r"H:\PycharmProjects\Extracting_MachineModel_PAL",
    "PAL_Scraper.log"
)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
    handlers=[
        logging.FileHandler(log_path, encoding="utf-8"),
        logging.StreamHandler(),          # also print to console
    ],
)
log = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# BROWSER SETUP
# ---------------------------------------------------------------------------

def open_browser() -> webdriver.Edge:
    """Launch Edge with silent-download prefs pointed at DOWNLOAD_DIR."""
    os.makedirs(DOWNLOAD_DIR, exist_ok=True)
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    options = Options()
    options.use_chromium = True
    options.add_experimental_option("prefs", {
        "download.default_directory":   DOWNLOAD_DIR,
        "download.prompt_for_download": False,
        "download.directory_upgrade":   True,
        "safebrowsing.enabled":         True,
    })

    service = Service(executable_path=EDGE_DRIVER_PATH)
    driver  = webdriver.Edge(service=service, options=options)
    driver.maximize_window()
    log.info("Browser opened.")
    return driver


# ---------------------------------------------------------------------------
# OVERLAY WAIT HELPER  /  IFRAME HELPERS
# ---------------------------------------------------------------------------

def wait_for_overlay(driver: webdriver.Edge, timeout: int = DEFAULT_TIMEOUT) -> None:
    """
    Wait until the loading overlay (div.loadingoverlay) is no longer visible.
    The site shows a full-screen spinner with z-index 2147483647 during page
    transitions; any click attempted while it is visible will be intercepted.

    IMPORTANT: The overlay lives in the MAIN document, not inside any iframe.
    This function always switches to default_content to check the overlay, then
    switches back into the ContainerObject iframe if that was the active frame.
    This prevents a false "overlay cleared" result when the driver is inside
    an iframe (where the overlay element does not exist and therefore
    invisibility_of_element_located returns True immediately).
    """
    # Detect whether we are currently inside the ContainerObject iframe by
    # checking if txtSearchText is reachable (only present inside the iframe).
    # We use a try/except so this detection is fast and non-destructive.
    was_in_iframe = False
    try:
        driver.find_element(By.ID, "txtSearchText")
        was_in_iframe = True
    except NoSuchElementException:
        pass

    # Switch to main document to check the overlay
    if was_in_iframe:
        driver.switch_to.default_content()

    try:
        WebDriverWait(driver, timeout).until(
            EC.invisibility_of_element_located(
                (By.CSS_SELECTOR, "div.loadingoverlay")
            )
        )
        log.info("Overlay cleared.")
    except TimeoutException:
        log.warning("Overlay did not clear within %ds — proceeding anyway.", timeout)

    # Restore iframe context if we were inside it
    if was_in_iframe:
        WebDriverWait(driver, DEFAULT_TIMEOUT).until(
            EC.frame_to_be_available_and_switch_to_it((By.NAME, "ContainerObject"))
        )


def enter_pal_iframe(driver: webdriver.Edge) -> None:
    """
    Switch back to default content then into the ContainerObject iframe,
    and wait until txtSearchText is visible to confirm the frame content
    has fully rendered.  Must be called before any interaction with the
    PAL search form.

    Also calls dismiss_stale_modal() first as a safety net: if a previous
    download popup was not properly dismissed, its Bootstrap backdrop would
    block all clicks in the page.  Clearing it here prevents cascade failures
    across models.
    """
    # Clear any stale Bootstrap modal backdrop before entering the iframe.
    dismiss_stale_modal(driver)
    driver.switch_to.default_content()
    WebDriverWait(driver, DEFAULT_TIMEOUT).until(
        EC.frame_to_be_available_and_switch_to_it((By.NAME, "ContainerObject"))
    )
    # The frame loads its content asynchronously — wait up to 45s for the
    # search box to appear, which confirms the PAL form is fully rendered.
    WebDriverWait(driver, 45).until(
        EC.visibility_of_element_located((By.ID, "txtSearchText"))
    )
    log.info("Inside ContainerObject iframe — search box visible.")


# ---------------------------------------------------------------------------
# SITE NAVIGATION — performed once at startup
# ---------------------------------------------------------------------------

def login_and_navigate_to_pal(driver: webdriver.Edge) -> None:
    """
    1. Open the site.
    2. Handle optional SSO ContinueLogin link.
    3. Handle optional GDPR banner.
    4. Open the PAL parent menu, then click the PAL submenu item.
    After this call the PAL search page is active and ready.
    """
    wait = WebDriverWait(driver, DEFAULT_TIMEOUT)

    log.info("Navigating to %s", BASE_URL)
    driver.get(BASE_URL)

    # -- Wait for any initial loading overlay to clear -----------------------
    wait_for_overlay(driver)

    # -- SSO ContinueLogin (optional — may already be authenticated) ---------
    try:
        link = WebDriverWait(driver, 5).until(
            EC.element_to_be_clickable(
                (By.XPATH, '//*[@href="/MVCUserSession/ContinueLogin"]')
            )
        )
        link.click()
        log.info("SSO ContinueLogin clicked.")
        wait_for_overlay(driver)
    except TimeoutException:
        log.info("SSO ContinueLogin not found — already authenticated, continuing.")

    # -- GDPR banner (optional) ----------------------------------------------
    # Wait for overlay to fully clear before looking for GDPR button —
    # that was the root cause of the ElementClickInterceptedException.
    try:
        gdpr = WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable(
                (By.XPATH, '//*[@class="btn btn-primary gdprBtn"]')
            )
        )
        gdpr.click()
        log.info("GDPR banner accepted.")
        wait_for_overlay(driver)
    except TimeoutException:
        log.info("GDPR banner not found — skipping.")

    # -- PAL parent menu item ------------------------------------------------
    # The element exists in the DOM but may be display:none initially.
    # We wait for it to be present, scroll into view, then click normally.
    # A normal .click() is required (not execute_script) so that the JS
    # accordion expand fires correctly.
    log.info("Opening PAL parent menu.")
    pal_parent = WebDriverWait(driver, 60).until(
        EC.presence_of_element_located(
            (By.XPATH, '//*[@id="id_side_li_menu_AP-008_1"]')
        )
    )
    driver.execute_script("arguments[0].scrollIntoView(true);", pal_parent)
    pal_parent.click()
    log.info("PAL parent menu clicked.")
    wait_for_overlay(driver)

    # -- PAL submenu item -------------------------------------------------------
    # After the parent click, the submenu becomes visible.
    # Wait for visibility then click normally.
    log.info("Clicking PAL submenu.")
    WebDriverWait(driver, 45).until(
        EC.visibility_of_element_located(
            (By.XPATH, '//*[@id="id_side_li_menu_AP-008_1_1"]')
        )
    ).click()
    log.info("PAL submenu clicked.")
    wait_for_overlay(driver)

    # -- Switch into the PAL content iframe and wait for search box ----------
    log.info("Entering ContainerObject iframe...")
    enter_pal_iframe(driver)
    log.info("PAL search page is now active (inside iframe).")


# ---------------------------------------------------------------------------
# SEARCH HELPERS
# ---------------------------------------------------------------------------

def search_for_model(driver: webdriver.Edge, model: str) -> None:
    """Clear the search box, type the model, and click Search."""
    wait = WebDriverWait(driver, DEFAULT_TIMEOUT)

    # Wait for any overlay from a previous action to clear before touching the form.
    wait_for_overlay(driver)

    log.info("Searching for model: %s", model)
    search_box = wait.until(EC.visibility_of_element_located((By.ID, "txtSearchText")))
    search_box.click()
    search_box.clear()
    search_box.send_keys(model)

    wait.until(EC.element_to_be_clickable((By.ID, "btnSearch"))).click()
    log.info("Search submitted.")

    # Wait for the overlay that appears while search results load.
    wait_for_overlay(driver)


def select_model_from_dropdown(driver: webdriver.Edge, model: str) -> bool:
    """
    If a model dropdown appears after searching, click the entry that contains
    the model string.  Returns True if a dropdown was found and clicked,
    False if no dropdown appeared (model was unique).
    """
    wait = WebDriverWait(driver, DEFAULT_TIMEOUT)
    try:
        option = wait.until(
            EC.element_to_be_clickable(
                (By.XPATH, f'//ul[@id="modelDropdown"]//li[contains(text(), "{model}")]')
            )
        )
        option.click()
        log.info("Model dropdown: selected '%s'.", model)
        return True
    except TimeoutException:
        log.info("No model dropdown appeared — model '%s' was unique.", model)
        return False


def get_serial_options(driver: webdriver.Edge) -> list[str]:
    """
    Return a list of serial-number text values from the serial dropdown,
    or an empty list if no serial dropdown is present.
    We read the text of every <li> inside #serialDropdown.
    """
    wait = WebDriverWait(driver, DEFAULT_TIMEOUT)
    try:
        # Wait until at least one <li> is present inside the dropdown
        wait.until(
            EC.presence_of_element_located(
                (By.XPATH, '//ul[@id="serialDropdown"]//li')
            )
        )
        items = driver.find_elements(By.XPATH, '//ul[@id="serialDropdown"]//li')
        serials = [item.text.strip() for item in items if item.text.strip()]
        log.info("Serial dropdown found with %d option(s): %s", len(serials), serials)
        return serials
    except TimeoutException:
        log.info("No serial dropdown appeared.")
        return []


def click_serial_option(driver: webdriver.Edge, serial: str) -> None:
    """Click a specific serial number in the serial dropdown by its visible text."""
    wait = WebDriverWait(driver, DEFAULT_TIMEOUT)
    option = wait.until(
        EC.element_to_be_clickable(
            (By.XPATH, f'//ul[@id="serialDropdown"]//li[normalize-space()="{serial}"]')
        )
    )
    option.click()
    log.info("Serial dropdown: selected '%s'.", serial)


# ---------------------------------------------------------------------------
# DOWNLOAD HELPERS
# ---------------------------------------------------------------------------

def dismiss_stale_modal(driver: webdriver.Edge) -> None:
    """
    If a Bootstrap modal backdrop (div.modal-backdrop) is present in the main
    document, it means a previous popup was not properly closed and will block
    all subsequent clicks.  This helper switches to default_content, presses
    Escape to dismiss the modal, waits for the backdrop to disappear, then
    returns without restoring any iframe context (callers must do that).

    Called at the top of enter_pal_iframe() as a safety net so that a failure
    in click_download_and_dismiss_popup() does not cascade into every following
    model.
    """
    # We need to be in default_content to inspect the backdrop.
    driver.switch_to.default_content()
    backdrops = driver.find_elements(By.CSS_SELECTOR, "div.modal-backdrop")
    if not backdrops:
        return   # nothing to do

    log.warning("Stale modal backdrop detected — attempting to dismiss.")

    # Try clicking any visible close/dismiss button inside the modal first.
    # Fall back to sending Escape to the body.
    dismissed = False
    for xpath in (
        '//button[@onclick="ExcelExport()"]',
        '//button[normalize-space()="No"]',
        '//button[@data-dismiss="modal"]',
    ):
        try:
            btn = driver.find_element(By.XPATH, xpath)
            driver.execute_script("arguments[0].click();", btn)
            log.info("Stale modal dismissed via JS click on: %s", xpath)
            dismissed = True
            break
        except NoSuchElementException:
            pass

    if not dismissed:
        driver.find_element(By.TAG_NAME, "body").send_keys(Keys.ESCAPE)
        log.info("Stale modal dismissed via Escape key.")

    # Wait for the backdrop to vanish (up to 10s)
    try:
        WebDriverWait(driver, 10).until(
            EC.invisibility_of_element_located(
                (By.CSS_SELECTOR, "div.modal-backdrop")
            )
        )
        log.info("Modal backdrop cleared.")
    except TimeoutException:
        log.warning("Modal backdrop did not clear within 10s — proceeding anyway.")


def click_download_and_dismiss_popup(driver: webdriver.Edge) -> None:
    """
    Click the Download P&A button (inside the ContainerObject iframe), then
    dismiss the custom modal with the No button.

    Root-cause note: The confirmation popup (Yes/No modal) is rendered in the
    MAIN document, not inside the iframe.  After clicking btnGetDownloadParts
    we must switch back to default content to reach the No button, then
    re-enter the iframe afterward so the caller's iframe context is restored.

    The No button has onclick="ExcelExport()" — clicking it IS the download
    trigger.  We log the button's outerHTML so we can diagnose XPath mismatches
    in future runs.
    """
    wait = WebDriverWait(driver, DEFAULT_TIMEOUT)

    # Ensure overlay is clear before clicking download.
    wait_for_overlay(driver)

    log.info("Clicking Download Pricing & Availability button.")
    wait.until(EC.element_to_be_clickable((By.ID, "btnGetDownloadParts"))).click()

    # *** Switch OUT of the iframe — the popup lives in the main document ***
    driver.switch_to.default_content()
    log.info("Switched to default content to reach popup.")

    log.info("Waiting for download confirmation popup (30s).")

    # Try the most specific XPath first; fall back to text match if attributes differ.
    no_btn = None
    for xpath in (
        '//button[@onclick="ExcelExport()"]',
        '//button[normalize-space()="No" and @data-dismiss="modal"]',
        '//button[normalize-space()="No"]',
    ):
        try:
            no_btn = WebDriverWait(driver, DEFAULT_TIMEOUT).until(
                EC.element_to_be_clickable((By.XPATH, xpath))
            )
            outer_html = driver.execute_script(
                "return arguments[0].outerHTML;", no_btn
            )
            log.info("Popup No-button found via XPath '%s'. outerHTML: %s", xpath, outer_html)
            break
        except TimeoutException:
            log.warning("XPath '%s' did not match within timeout — trying next.", xpath)

    if no_btn is None:
        raise TimeoutException("Could not locate the popup No/ExcelExport button with any known XPath.")

    no_btn.click()
    log.info("Popup dismissed — clicked No (ExcelExport triggered).")

    # *** Switch back into the iframe so the caller's context is intact ***
    WebDriverWait(driver, DEFAULT_TIMEOUT).until(
        EC.frame_to_be_available_and_switch_to_it((By.NAME, "ContainerObject"))
    )
    log.info("Re-entered ContainerObject iframe after popup dismiss.")


def wait_for_download_complete(timeout: int = DOWNLOAD_TIMEOUT) -> str | None:
    """
    Poll DOWNLOAD_DIR until no .crdownload temp files remain.
    Returns the path of the most recently modified file in DOWNLOAD_DIR,
    or None if the download timed out.
    """
    log.info("Waiting for download to complete (timeout=%ds)...", timeout)
    deadline = time.time() + timeout
    while time.time() < deadline:
        time.sleep(1)
        if not glob.glob(os.path.join(DOWNLOAD_DIR, "*.crdownload")):
            # No in-progress downloads — find the newest file
            all_files = [
                f for f in glob.glob(os.path.join(DOWNLOAD_DIR, "*"))
                if os.path.isfile(f)
            ]
            if all_files:
                newest = max(all_files, key=os.path.getmtime)
                log.info("Download finished: %s", newest)
                return newest
    log.error("Download did not complete within %d seconds.", timeout)
    return None


def move_and_rename_download(src_path: str, model: str, serial: str) -> str:
    """
    Rename the downloaded file to {model}_{serial}.xlsx and move it to OUTPUT_DIR.
    Returns the final destination path.
    Characters that are illegal in Windows filenames are replaced with '_'.
    """
    illegal = r'\/:*?"<>|'
    safe_model  = "".join("_" if c in illegal else c for c in model)
    safe_serial = "".join("_" if c in illegal else c for c in serial)

    dest_name = f"{safe_model}_{safe_serial}.xlsx"
    dest_path = os.path.join(OUTPUT_DIR, dest_name)

    shutil.move(src_path, dest_path)
    log.info("File moved to: %s", dest_path)
    return dest_path


def clear_download_dir() -> None:
    """Remove any leftover files in DOWNLOAD_DIR before a new download starts."""
    for f in glob.glob(os.path.join(DOWNLOAD_DIR, "*")):
        try:
            os.remove(f)
        except OSError as exc:
            log.warning("Could not remove leftover file %s: %s", f, exc)


# ---------------------------------------------------------------------------
# PER-MODEL SCRAPING LOGIC
# ---------------------------------------------------------------------------

def scrape_model(driver: webdriver.Edge, model: str) -> dict:
    """
    Execute the full search-download cycle for one model.

    Returns a dict:
        {
          "status":   "Done" | "Error" | "Empty",
          "notes":    "<detail string>",
          "files":    ["<path>", ...]   # files successfully saved
        }
    """
    result = {"status": "Error", "notes": "", "files": []}

    try:
        # ------------------------------------------------------------------ #
        # 0. Ensure we are inside the ContainerObject iframe.
        #    The first model arrives here already inside the iframe from
        #    login_and_navigate_to_pal.  Subsequent models need a fresh
        #    entry because the download or page-state reset may have
        #    navigated away from the iframe context.
        # ------------------------------------------------------------------ #
        enter_pal_iframe(driver)

        # ------------------------------------------------------------------ #
        # 1. Search
        # ------------------------------------------------------------------ #
        search_for_model(driver, model)

        # ------------------------------------------------------------------ #
        # 2. Model dropdown (optional)
        # ------------------------------------------------------------------ #
        select_model_from_dropdown(driver, model)

        # ------------------------------------------------------------------ #
        # 3. Serial dropdown — collect all options now
        # ------------------------------------------------------------------ #
        serials = get_serial_options(driver)

        if not serials:
            # ---- No serial dropdown: single download ---- #
            log.info("No serials for '%s' — downloading once as NoSerial.", model)
            clear_download_dir()
            click_download_and_dismiss_popup(driver)
            downloaded = wait_for_download_complete()
            if downloaded is None:
                result["notes"] = "Download timed out (NoSerial)."
                return result
            dest = move_and_rename_download(downloaded, model, "NoSerial")
            result["files"].append(dest)
            result["status"] = "Done"
            return result

        # ---- Serial dropdown present: iterate each serial ---- #
        errors = []
        for serial in serials:
            log.info("--- Processing %s / %s ---", model, serial)
            try:
                # After each download the page resets, so we must re-search
                # for every serial EXCEPT the first (first search was done above
                # and model dropdown already handled).  We re-search from serial 2
                # onward so the dropdown is available again to click.
                # NOTE: For the first serial the page should still show the
                # serial dropdown from the initial search — click directly.
                # For subsequent serials we re-search from scratch.
                pass  # (handled below in the loop body)

            except Exception:
                pass  # (handled below)

        # Re-run properly: search once per serial (the page resets after download)
        for idx, serial in enumerate(serials):
            log.info("--- Serial %d/%d: %s / %s ---", idx + 1, len(serials), model, serial)
            try:
                if idx == 0:
                    # First serial: page is still at the search-result state
                    # from the initial search above — serial dropdown is visible.
                    click_serial_option(driver, serial)
                else:
                    # Subsequent serials: page reset after previous download.
                    # Re-enter search from scratch.
                    search_for_model(driver, model)
                    select_model_from_dropdown(driver, model)

                    # Wait for the serial dropdown to appear again
                    refreshed_serials = get_serial_options(driver)
                    if serial not in refreshed_serials:
                        msg = f"Serial '{serial}' not found in dropdown after re-search."
                        log.warning(msg)
                        errors.append(f"{serial}: {msg}")
                        continue
                    click_serial_option(driver, serial)

                # Download
                clear_download_dir()
                click_download_and_dismiss_popup(driver)
                downloaded = wait_for_download_complete()

                if downloaded is None:
                    msg = f"Download timed out for serial '{serial}'."
                    log.error(msg)
                    errors.append(f"{serial}: {msg}")
                    continue

                dest = move_and_rename_download(downloaded, model, serial)
                result["files"].append(dest)
                log.info("Saved: %s", dest)

                # Re-enter the iframe before the next serial's re-search.
                enter_pal_iframe(driver)

            except TimeoutException as te:
                msg = f"Timeout on serial '{serial}': {te}"
                log.error(msg)
                errors.append(f"{serial}: timeout")
            except Exception as exc:
                msg = f"Unexpected error on serial '{serial}': {exc}"
                log.error(msg)
                errors.append(f"{serial}: {exc}")

        if errors:
            result["status"] = "Error"
            result["notes"]  = "; ".join(errors)
            # Partial success: if at least one file was saved, log both
            if result["files"]:
                result["notes"] = f"Partial ({len(result['files'])}/{len(serials)} ok). " + result["notes"]
        else:
            result["status"] = "Done"

    except TimeoutException as te:
        result["notes"] = f"Timeout during search/navigation: {te}"
        log.error(result["notes"])
    except Exception as exc:
        result["notes"] = f"Unexpected error: {exc}"
        log.error(result["notes"])

    return result


# ---------------------------------------------------------------------------
# INPUT FILE MANAGEMENT
# ---------------------------------------------------------------------------

def load_input_file(path: str) -> pd.DataFrame:
    """
    Load the machine input list.
    Ensures 'Status' and 'Notes' columns exist.
    """
    df = pd.read_excel(path, engine="openpyxl", dtype=str)
    df = df.where(pd.notna(df), "")          # replace NaN with empty string

    if "Status" not in df.columns:
        df["Status"] = ""
    if "Notes" not in df.columns:
        df["Notes"] = ""

    log.info("Loaded input file: %s (%d rows)", path, len(df))
    return df


def save_input_file(df: pd.DataFrame, path: str) -> None:
    """Save the dataframe back to the input Excel file."""
    df.to_excel(path, index=False, engine="openpyxl")
    log.info("Input file saved: %s", path)


# ---------------------------------------------------------------------------
# MAIN ORCHESTRATOR
# ---------------------------------------------------------------------------

def main() -> None:
    log.info("=" * 70)
    log.info("PAL_Scraper.py  —  started")
    log.info("=" * 70)

    # Load input list
    df = load_input_file(INPUT_FILE)

    # Summary counters
    count_done  = 0
    count_error = 0
    count_skip  = 0

    # Pre-count already-done rows
    count_skip = int((df["Status"] == "Done").sum())
    pending    = df[df["Status"] != "Done"]
    log.info(
        "Total rows: %d  |  Already done: %d  |  Pending: %d",
        len(df), count_skip, len(pending)
    )

    if pending.empty:
        log.info("All models already processed. Nothing to do.")
        return

    # Open browser and navigate to PAL once
    driver = open_browser()
    try:
        login_and_navigate_to_pal(driver)

        models_processed = 0
        for row_idx, row in df.iterrows():
            # DRY-RUN GUARD
            if MAX_MODELS is not None and models_processed >= MAX_MODELS:
                log.info("MAX_MODELS=%d reached — stopping early (dry-run guard).", MAX_MODELS)
                break

            model  = str(row["Machine_Model"]).strip()
            status = str(row["Status"]).strip()

            # Skip already-completed rows
            if status == "Done":
                continue

            log.info("")
            log.info(">>> [%d/%d] Model: %s", row_idx + 1, len(df), model)

            if not model:
                log.warning("Row %d has an empty Machine_Model — skipping.", row_idx)
                df.at[row_idx, "Status"] = "Error"
                df.at[row_idx, "Notes"]  = "Empty model name."
                count_error += 1
                save_input_file(df, INPUT_FILE)
                continue

            result = scrape_model(driver, model)

            df.at[row_idx, "Status"] = result["status"]
            df.at[row_idx, "Notes"]  = result["notes"]

            if result["status"] == "Done":
                count_done += 1
                log.info("Model '%s' => Done (%d file(s) saved).", model, len(result["files"]))
            else:
                count_error += 1
                log.error("Model '%s' => Error: %s", model, result["notes"])

            # Save after EVERY model for crash safety
            save_input_file(df, INPUT_FILE)
            models_processed += 1

    finally:
        driver.quit()
        log.info("Browser closed.")

    # -------------------------------------------------------------------------
    # Summary
    # -------------------------------------------------------------------------
    log.info("")
    log.info("=" * 70)
    log.info("SCRAPE COMPLETE")
    log.info("  Done  : %d", count_done)
    log.info("  Error : %d", count_error)
    log.info("  Skipped (already done): %d", count_skip)
    log.info("Output directory : %s", OUTPUT_DIR)
    log.info("Log file         : %s", log_path)
    log.info("=" * 70)


if __name__ == "__main__":
    main()

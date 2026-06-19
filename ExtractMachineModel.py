import csv
import ctypes
import glob
import logging
import os
import time

import openpyxl
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.edge.options import Options
from selenium.webdriver.edge.service import Service
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait
from selenium.common.exceptions import TimeoutException, NoSuchElementException

# ─────────────────────────────────────────────────────────────────────────────
# CONFIGURATION
# ─────────────────────────────────────────────────────────────────────────────
EDGE_DRIVER_PATH = r"H:\PycharmProjects\Extracting_MachineModel_PAL\msedgedriver.exe"
BASE_URL         = "https://na.parts.komatsu/Home/MainPage"
DOWNLOAD_DIR     = r"H:\PycharmProjects\Extracting_MachineModel_PAL\downloads"
TIMEOUT          = 15            # seconds for WebDriverWait

# Excel file containing machine models in Column H ("Model-Type", e.g. "730E-7")
EXCEL_PATH = r"H:\PowerBI Reports\Parts by Machine\Model Type.xlsx"

# Log file written alongside the script
LOG_PATH = r"H:\PycharmProjects\Extracting_MachineModel_PAL\ExtractMachineModel.log"

# CSV that tracks per-model completion across sessions (for resume on restart)
PROGRESS_PATH = r"H:\PycharmProjects\Extracting_MachineModel_PAL\progress.csv"


# ─────────────────────────────────────────────────────────────────────────────
# LOGGING SETUP
# ─────────────────────────────────────────────────────────────────────────────

_file_handler    = logging.FileHandler(LOG_PATH, encoding="utf-8", mode="a")
_console_handler = logging.StreamHandler()
_file_handler.setLevel(logging.INFO)       # keep file clean
_console_handler.setLevel(logging.DEBUG)   # show everything in terminal

_fmt = logging.Formatter("%(asctime)s | %(levelname)-7s | %(message)s", datefmt="%Y-%m-%d %H:%M:%S")
_file_handler.setFormatter(_fmt)
_console_handler.setFormatter(_fmt)

logging.basicConfig(level=logging.DEBUG, handlers=[_file_handler, _console_handler])
log = logging.getLogger(__name__)


# Suppress Selenium's internal HTTP traffic and urllib3 retry noise —
# they flood the log at DEBUG level with every WebDriver request.
logging.getLogger("selenium").setLevel(logging.WARNING)
logging.getLogger("urllib3").setLevel(logging.WARNING)


# ─────────────────────────────────────────────────────────────────────────────
# LOAD MACHINE MODELS FROM EXCEL
# ─────────────────────────────────────────────────────────────────────────────
def load_machine_models(path: str) -> list[str]:
    """
    Read unique, non-null values from Column H ("Model-Type") of the Excel file.
    Column H contains combined model+type strings (e.g. "730E-7") that match
    the ddlModel dropdown options on the PAL site exactly.

    Returns a deduplicated list preserving first-seen order.
    """
    log.info("Loading machine models from: %s", path)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    seen = set()
    models = []
    for row in ws.iter_rows(min_row=2, values_only=True):  # skip header row
        val = row[7]  # Column H (0-indexed: 7)
        if val and isinstance(val, str) and val not in seen:
            seen.add(val)
            models.append(val)
    wb.close()
    log.info("Loaded %d unique machine models from Excel.", len(models))
    log.debug("Model list: %s", models)
    return models


# ─────────────────────────────────────────────────────────────────────────────
# NEW GLOBAL LOADING OVERLAY HANDLER  ✅ FIXED
# ─────────────────────────────────────────────────────────────────────────────
# This function correctly handles the PAL overlay which appears OUTSIDE the iframe.
# It waits for overlay to appear (if it does) and then disappear fully.

def wait_for_global_loading(driver, timeout=120):
    """
    Waits for Komatsu PAL global loading overlay to finish.

    Overlay is <div class="loadingoverlay"> and ALWAYS lives in default_content.
    This must run after ANY action that triggers AJAX.

    timeout: max seconds to wait for overlay to disappear (default 120).
    Some PAL AJAX calls are slow — 30s was too short, causing cascading failures.
    """

    overlay_sel = (By.CSS_SELECTOR, "div.loadingoverlay")

    # Step 1 — switch out of iframe to detect overlay
    driver.switch_to.default_content()

    # Step 2 — wait briefly for overlay to APPEAR (may be very fast)
    # Overlay is triggered by the site's own JS and appears within ~100ms if at all.
    # 0.5s is ample; the old 2s was wasted on every "no overlay" call (~4x per serial).
    try:
        WebDriverWait(driver, 0.5).until(
            EC.visibility_of_element_located(overlay_sel)
        )
        log.debug("[OVERLAY] Detected overlay (appeared).")
    except TimeoutException:
        # Overlay never appeared — this is normal
        return

    # Step 3 — overlay appeared; now wait for it to DISAPPEAR
    log.info("[OVERLAY] Page loading — waiting for overlay to clear…")
    try:
        WebDriverWait(driver, timeout).until(
            EC.invisibility_of_element_located(overlay_sel)
        )
        log.info("[OVERLAY] Overlay cleared — page ready.")
    except TimeoutException:
        # Raise so the model loop's except block can trigger refresh/recovery.
        # Continuing with the overlay still visible causes ElementClickInterceptedException
        # on every subsequent action — raising here fails fast and cleanly.
        log.warning(f"[OVERLAY] Overlay still visible after {timeout}s — page is stuck. Triggering recovery.")
        raise TimeoutException(f"Loading overlay did not clear after {timeout}s")



# ─────────────────────────────────────────────────────────────────────────────
# RE-ENTER IFRAME AFTER OVERLAY  ✅ REQUIRED FOR PAL
# ─────────────────────────────────────────────────────────────────────────────

def wait_loading_and_return(driver, timeout=120):
    """
    After an overlay-triggering action, we must:
      1. Wait for overlay to finish (in default_content)
      2. Switch back into iframe
    """
    wait_for_global_loading(driver, timeout)

    try:
        WebDriverWait(driver, timeout).until(
            EC.frame_to_be_available_and_switch_to_it((By.NAME, "ContainerObject"))
        )
        log.debug("[IFRAME] Re-entered ContainerObject iframe.")
    except TimeoutException:
        log.error("[IFRAME] Could not re-enter ContainerObject iframe.")

# ─────────────────────────────────────────────────────────────────────────────
# DISMISS ANY STALE MODAL BEFORE ENTERING IFRAME
# ─────────────────────────────────────────────────────────────────────────────

def dismiss_stale_modal(driver):
    """
    PAL sometimes leaves a Bootstrap modal backdrop visible after downloads.
    This blocks clicks INSIDE the iframe.

    This function always:
      - Switches to default_content()
      - Clears any modal-backdrop via JS click or ESC
      - Ensures page is safe before switching back into iframe
    """

    driver.switch_to.default_content()
    backdrops = driver.find_elements(By.CSS_SELECTOR, "div.modal-backdrop")

    if not backdrops:
        return  # nothing to clear

    log.warning("[MODAL] Stale modal-backdrop detected — dismissing…")

    dismissed = False
    fallback_xpaths = [
        '//button[@onclick="ExcelExport()"]',
        '//button[normalize-space()="No"]',
        '//button[@data-dismiss="modal"]'
    ]

    for xp in fallback_xpaths:
        try:
            btn = driver.find_element(By.XPATH, xp)
            driver.execute_script("arguments[0].click();", btn)
            dismissed = True
            break
        except NoSuchElementException:
            continue

    if not dismissed:
        # ESC fallback
        try:
            body = driver.find_element(By.TAG_NAME, "body")
            body.send_keys(Keys.ESCAPE)
            dismissed = True
        except Exception:
            pass

    if dismissed:
        log.info("[MODAL] Backdrop dismissed.")
    else:
        log.warning("[MODAL] Could not dismiss modal backdrop.")

    # Ensure backdrop has vanished
    try:
        WebDriverWait(driver, 5).until(
            EC.invisibility_of_element_located(
                (By.CSS_SELECTOR, "div.modal-backdrop")
            )
        )
    except TimeoutException:
        log.warning("[MODAL] Backdrop still visible after timeout.")

    # Overlay may appear after closing a modal → wait globally
    wait_for_global_loading(driver)




# ─────────────────────────────────────────────────────────────────────────────
# ENTER PAL IFRAME — NOW USING NEW GLOBAL OVERLAY LOGIC  ✅ FIXED
# ─────────────────────────────────────────────────────────────────────────────

def enter_pal_iframe(driver):
    """
    Safe + reliable way to enter the PAL content iframe.

    Steps:
      1. Dismiss any stale modal
      2. ALWAYS check for overlay (global)
      3. Switch into iframe
      4. Ensure search field is visible
    """

    log.debug("[IFRAME] Preparing to enter iframe…")

    # Ensure no leftover modal is blocking the view
    dismiss_stale_modal(driver)

    # Ensure overlay is gone BEFORE entering iframe
    wait_for_global_loading(driver)

    # Switch into iframe
    try:
        WebDriverWait(driver, TIMEOUT).until(
            EC.frame_to_be_available_and_switch_to_it(
                (By.NAME, "ContainerObject")
            )
        )
    except TimeoutException:
        log.error("[IFRAME] Could not enter ContainerObject iframe.")
        raise

    # Ensure search input is ready
    try:
        WebDriverWait(driver, 90).until(
            EC.visibility_of_element_located((By.ID, "txtSearchText"))
        )
        log.debug("[IFRAME] Inside iframe — search box is ready.")
    except TimeoutException:
        log.error("[IFRAME] txtSearchText not visible — iframe not ready.")
        raise



# ─────────────────────────────────────────────────────────────────────────────
# IMPROVED KENDO-DROPDOWN SELECTOR (GENERIC)
# ─────────────────────────────────────────────────────────────────────────────

def kendo_select(driver, wait, select_id: str, value: str) -> bool:
    """
    Select a value from a Kendo dropdown.

    Tries three methods in order, logging what each attempt does:

    Method 1 — Kendo JS API (no UI interaction):
        $('#select_id').data('kendoDropDownList').value(x).trigger('change')
        Bypasses all click/event issues entirely.

    Method 2 — JS mousedown events on wrapper (inside iframe):
        Dispatches mousedown/mouseup/click manually. Kendo listens for mousedown.

    Method 3 — ActionChains click on wrapper (inside iframe):
        Real browser mouse events via WebDriver protocol.
    """
    listbox_id = f"{select_id}_listbox"
    # Use span.k-dropdown to avoid matching the filter <input aria-owns="...">
    # that lives inside the popup itself (same aria-owns, different element type).
    wrapper_css = f'span.k-dropdown[aria-owns="{listbox_id}"]'

    log.debug(f"[KENDO] Selecting '{value}' from '{select_id}'…")

    # ── METHOD 1: Kendo JS API ──────────────────────────────────────────────
    log.debug(f"[KENDO] Trying Method 1: Kendo JS API for '{select_id}'.")
    try:
        result = driver.execute_script(f"""
            var jq = (typeof $ !== 'undefined') ? $ : null;
            if (!jq) return 'no_jquery';
            var ddl = jq('#{select_id}').data('kendoDropDownList');
            if (!ddl) return 'no_kendo_widget';
            ddl.value(arguments[0]);
            ddl.trigger('change');
            return 'ok:' + ddl.value();
        """, value)
        log.debug(f"[KENDO] Method 1 result: {result}")

        if result and result.startswith('ok:'):
            actual = result[3:]
            if actual == value:
                log.info(f"[KENDO] Method 1 success: '{value}' set via Kendo API.")
                return True
            log.warning(f"[KENDO] Method 1: API accepted call but value is '{actual}' (wanted '{value}').")
        else:
            log.debug(f"[KENDO] Method 1 unavailable ({result}) — trying Method 2.")
    except Exception as e:
        log.debug(f"[KENDO] Method 1 exception: {e}")

    # ── FIND WRAPPER (needed for Methods 2 + 3) ────────────────────────────
    try:
        wrapper = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, wrapper_css)))
    except TimeoutException:
        log.error(f"[KENDO] Wrapper not found for '{select_id}'.")
        return False

    driver.execute_script("arguments[0].scrollIntoView(true);", wrapper)

    # Kendo sets aria-disabled="true" while the page/AJAX is still loading.
    # Clicking a disabled Kendo widget does nothing — must wait for "false".
    aria_disabled = wrapper.get_attribute("aria-disabled")
    log.debug(f"[KENDO] Wrapper '{select_id}' aria-disabled='{aria_disabled}'")
    if aria_disabled == "true":
        log.info(f"[KENDO] '{select_id}' is disabled — waiting for it to become enabled…")
        try:
            WebDriverWait(driver, TIMEOUT).until(
                lambda d: d.find_element(By.CSS_SELECTOR, wrapper_css)
                           .get_attribute("aria-disabled") != "true"
            )
            log.info(f"[KENDO] '{select_id}' is now enabled.")
        except TimeoutException:
            log.error(f"[KENDO] '{select_id}' remained aria-disabled='true' — cannot select.")
            return False

    rect = driver.execute_script(
        "var r=arguments[0].getBoundingClientRect();"
        "return {x:Math.round(r.x),y:Math.round(r.y),w:Math.round(r.width),h:Math.round(r.height)};",
        wrapper
    )
    log.debug(f"[KENDO] Wrapper '{select_id}' rect after enabled: {rect}")

    def _find_and_click_item():
        """Wait for listbox visibility, find value, JS-click it. Returns True/False."""
        try:
            listbox = WebDriverWait(driver, TIMEOUT).until(
                EC.visibility_of_element_located((By.ID, listbox_id))
            )
        except TimeoutException:
            log.debug(f"[KENDO] Listbox '{listbox_id}' did not appear.")
            return False
        items = listbox.find_elements(By.TAG_NAME, "li")
        visible = [i.text.strip() for i in items]
        log.debug(f"[KENDO] Listbox items: {visible}")
        for li in items:
            if li.text.strip() == value.strip():
                driver.execute_script("arguments[0].click();", li)
                log.info(f"[KENDO] Selected '{value}' from '{select_id}'.")
                return True
        log.warning(f"[KENDO] '{value}' not in listbox. Available: {visible}")
        return False

    # ── METHOD 2: JS mousedown/mouseup/click events ────────────────────────
    log.debug(f"[KENDO] Trying Method 2: JS mouse events on wrapper '{select_id}'.")
    driver.execute_script("""
        var el = arguments[0];
        ['mousedown','mouseup','click'].forEach(function(t) {
            el.dispatchEvent(new MouseEvent(t, {bubbles:true, cancelable:true}));
        });
    """, wrapper)
    time.sleep(0.3)
    if _find_and_click_item():
        return True
    log.debug(f"[KENDO] Method 2 failed — trying Method 3.")

    # ── METHOD 3: ActionChains click ───────────────────────────────────────
    log.debug(f"[KENDO] Trying Method 3: ActionChains click on wrapper '{select_id}'.")
    ActionChains(driver).move_to_element(wrapper).click().perform()
    time.sleep(0.3)
    if _find_and_click_item():
        return True

    log.error(f"[KENDO] All 3 methods failed to select '{value}' from '{select_id}'.")
    return False



def get_kendo_options(driver, wait, select_id: str) -> list[str]:
    """
    Open a Kendo dropdown, read all <li> texts, close without selecting.
    Used to enumerate all serial numbers before the download loop.
    """
    listbox_id = f"{select_id}_listbox"
    log.debug("get_kendo_options: opening '%s' to read all options.", select_id)

    wrapper = wait.until(
        EC.element_to_be_clickable(
            (By.CSS_SELECTOR, f'[aria-owns="{listbox_id}"]')
        )
    )
    wrapper.click()

    listbox = wait.until(
        EC.visibility_of_element_located((By.ID, listbox_id))
    )
    items = listbox.find_elements(By.TAG_NAME, "li")
    options = [i.text.strip() for i in items if i.text.strip()]

    log.info("get_kendo_options: '%s' has %d option(s): %s", select_id, len(options), options)

    # Close dropdown without selecting — click somewhere neutral
    driver.find_element(By.TAG_NAME, "body").click()
    log.debug("get_kendo_options: dropdown closed without selection.")
    return options

def wait_serial_dropdown_enabled(driver, timeout=15):
    """
    Wait until the serial dropdown <select> has more than 1 option loaded.

    IMPORTANT: Must be called from INSIDE the iframe context.
    Uses JS on the hidden <select id="ddlModelSerial"> — the only reliable
    way to detect load completion since the Kendo wrapper span is always
    present in the DOM (visibility checks never fire correctly).
    """
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            count = driver.execute_script(
                "var s = document.getElementById('ddlModelSerial');"
                "return s ? s.options.length : 0;"
            )
            if count > 1:
                log.info("[SERIAL] Dropdown has %d serial options.", count)
                return True
        except Exception:
            pass
        time.sleep(0.5)
    log.warning("[SERIAL] Serial dropdown had 0-1 options after %ss — model has no serials.", timeout)
    return False




# ─────────────────────────────────────────────────────────────────────────────
# DOWNLOAD + RENAME HELPER
# ─────────────────────────────────────────────────────────────────────────────


def wait_and_rename(model: str, serial: str | None, download_dir: str,
                    before: set | None = None, timeout_secs: int = 1200):
    """
    Waits for a NEW completed file to appear in download_dir, then renames it.

    `before` must be a snapshot of os.listdir(download_dir) taken BEFORE
    the download was triggered. Files in that set are ignored so we only
    act on the file that belongs to this specific download.
    Waits up to timeout_secs (default 20 min).
    """
    if before is None:
        before = set()
    log.info(f"[DOWNLOAD] Waiting for new file… (up to {timeout_secs}s)")

    new_file = None
    for elapsed in range(timeout_secs):
        time.sleep(1)
        current = set(os.listdir(download_dir))
        new_files = [
            f for f in (current - before)
            if not f.endswith(".crdownload") and os.path.isfile(os.path.join(download_dir, f))
        ]
        if new_files:
            new_file = os.path.join(download_dir, new_files[0])
            log.info(f"[DOWNLOAD] New file detected after {elapsed+1}s: {new_files[0]}")
            break
        if elapsed > 0 and elapsed % 30 == 0:
            log.info(f"[DOWNLOAD] Still waiting… ({elapsed}s) — server generating file")
    else:
        log.error(f"[DOWNLOAD] Timeout after {timeout_secs}s — no new file appeared.")
        return

    latest = new_file
    ext = os.path.splitext(latest)[1]

    safe_model = model.replace(" ", "_").replace("/", "-")
    if serial:
        safe_serial = serial.replace(" ", "_").replace("/", "-")
        new_name = f"{safe_model}_{safe_serial}{ext}"
    else:
        new_name = f"{safe_model}{ext}"

    new_path = os.path.join(download_dir, new_name)

    if os.path.exists(new_path):
        os.remove(new_path)

    os.rename(latest, new_path)
    log.info(f"[DOWNLOAD] Saved → {new_path}")


# ─────────────────────────────────────────────────────────────────────────────
# MAIN DOWNLOAD EXECUTION FOR SINGLE MODEL/SERIAL
# ─────────────────────────────────────────────────────────────────────────────

def run_download(driver, wait, model: str, serial: str | None, do_search=True):
    """
    Executes one download cycle:
      - Search for model (if do_search=True)
      - Select model dropdown (if needed)
      - Wait for serial dropdown enabled
      - Select serial (if provided)
      - Click download
      - Dismiss confirmation popup
      - Wait overlay + rename file
    """

    log.info(f"[DOWNLOAD] Starting download — Model={model}, Serial={serial or 'None'}")

    # ─────────── STEP 1 — SEARCH MODEL ───────────
    if do_search:
        enter_pal_iframe(driver)

        log.info(f"[STEP 1/6] Entering search term '{model}'…")
        try:
            search_box = wait.until(EC.visibility_of_element_located((By.ID, "txtSearchText")))
            search_box.click()
            search_box.clear()
            search_box.send_keys(model)
            log.debug(f"[SEARCH] Entered model: {model}")
        except TimeoutException:
            log.error("[SEARCH] Search box not visible.")
            raise

        try:
            wait.until(EC.element_to_be_clickable((By.ID, "btnSearch"))).click()
            log.info(f"[SEARCH] Search clicked — waiting for results…")
        except TimeoutException:
            log.error("[SEARCH] btnSearch not clickable.")
            raise

        # Wait for AJAX/model dropdown load
        wait_loading_and_return(driver)

        # ─────────── STEP 2 — MODEL DROPDOWN ───────────
        log.info("[STEP 2/6] Checking model dropdown…")
        try:
            model_dropdown_present = WebDriverWait(driver, 5).until(
                EC.visibility_of_element_located((By.CSS_SELECTOR, '[aria-owns="ddlModel_listbox"]'))
            )
        except TimeoutException:
            log.info("[MODEL] No model dropdown → unique model result.")
            model_dropdown_present = None

        if model_dropdown_present:
            log.info(f"[MODEL] Selecting '{model}' from model dropdown…")
            kendo_select(driver, wait, "ddlModel", model)
            wait_loading_and_return(driver)

    # ─────────── STEP 3 — SERIAL SELECTION ───────────
    if serial:
        log.info(f"[STEP 3/6] Selecting serial '{serial}'…")
        success = kendo_select(driver, wait, "ddlModelSerial", serial)

        if not success:
            log.warning(f"[SERIAL] Serial '{serial}' not found — skipping.")
            return

        # Serial selection triggers AJAX — wait for overlay + re-enter iframe.
        wait_loading_and_return(driver)

        # ── Check for SweetAlert "no data" popup (lives in default_content) ──
        # When a serial has no PAL data the site shows a swal-overlay modal
        # instead of enabling the download button. Detect and dismiss it so it
        # does not block the iframe and cause a spurious timeout / restart loop.
        driver.switch_to.default_content()
        try:
            swal = driver.find_element(By.CSS_SELECTOR, "div.swal-overlay--show-modal")
            if swal.is_displayed():
                log.warning(f"[SERIAL] SweetAlert popup for serial '{serial}' — no data, skipping.")
                try:
                    confirm_btn = swal.find_element(By.CSS_SELECTOR, "button.swal-button")
                    driver.execute_script("arguments[0].click();", confirm_btn)
                    log.debug("[SERIAL] SweetAlert dismissed via button.")
                except NoSuchElementException:
                    driver.execute_script(
                        "var el=document.querySelector('div.swal-overlay--show-modal');"
                        "if(el) el.style.display='none';"
                    )
                    log.debug("[SERIAL] SweetAlert hidden via JS.")
                wait_for_global_loading(driver)
                raise NoDataForSerial(f"No PAL data for serial '{serial}' (swal popup)")
        except NoSuchElementException:
            pass  # no swal popup — normal path

        # Re-enter iframe after the default_content swal check
        try:
            WebDriverWait(driver, TIMEOUT).until(
                EC.frame_to_be_available_and_switch_to_it((By.NAME, "ContainerObject"))
            )
        except TimeoutException:
            log.error("[IFRAME] Could not re-enter iframe after swal check.")
            raise

    # ─────────── STEP 4 — CLICK DOWNLOAD BUTTON ───────────
    log.info("[STEP 4/6] Waiting for download button…")
    # Snapshot BEFORE clicking so wait_and_rename knows what's new
    folder_before = set(os.listdir(DOWNLOAD_DIR))
    try:
        download_btn = WebDriverWait(driver, 90).until(
            EC.element_to_be_clickable((By.ID, "btnGetDownloadParts"))
        )
        driver.execute_script("arguments[0].click();", download_btn)
        log.info("[STEP 4/6] Clicked 'Download Pricing & Availability'")
    except TimeoutException:
        log.warning(f"[DOWNLOAD] btnGetDownloadParts not found after 90s for serial '{serial}' — no data, skipping.")
        raise NoDataForSerial(f"No PAL data for serial '{serial}' (download button missing)")

    # Download button click shows a confirmation popup inside the iframe.
    # Do NOT switch context — popup is inside ContainerObject, not default_content.
    # (wait_for_global_loading switches to default_content for overlay check,
    #  so we re-enter the iframe after it returns.)

    # ─────────── STEP 5 — DISMISS CONFIRMATION POPUP ───────────
    log.info("[STEP 5/6] Waiting for confirmation popup…")
    wait_for_global_loading(driver)

    # Re-enter iframe — popup is inside ContainerObject
    try:
        WebDriverWait(driver, TIMEOUT).until(
            EC.frame_to_be_available_and_switch_to_it((By.NAME, "ContainerObject"))
        )
    except TimeoutException:
        log.error("[POPUP] Could not re-enter iframe to find confirmation button.")
        raise

    # Try every known button variant. Log which xpath matched.
    popup_xpaths = [
        ('//*[@id="ModelDownload"]//button[@onclick="ExcelExport()"]',      "modal#ModelDownload No"),
        ('//button[@onclick="ExcelExport()" and normalize-space()="No"]',   "No+ExcelExport"),
        ('//button[@onclick="ExcelExport()"]',                              "ExcelExport only"),
        ('//button[normalize-space()="No"]',                                "No text"),
        ('//button[contains(@class,"btn-secondary")]',                      "btn-secondary"),
    ]

    btn_popup = None
    matched_label = None
    for xp, label in popup_xpaths:
        log.debug(f"[POPUP] Trying xpath '{label}': {xp}")
        try:
            btn_popup = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((By.XPATH, xp))
            )
            matched_label = label
            break
        except TimeoutException:
            log.debug(f"[POPUP] '{label}' not found.")

    if not btn_popup:
        # Last resort: dump all visible buttons for diagnosis
        try:
            btns = driver.find_elements(By.TAG_NAME, "button")
            visible = [(b.text.strip(), b.get_attribute("onclick"), b.get_attribute("class"))
                       for b in btns if b.is_displayed()]
            log.error(f"[POPUP] No popup button found. Visible buttons: {visible}")
        except Exception:
            pass
        raise TimeoutException("[POPUP] Could not find confirmation button.")

    log.info(f"[STEP 5/6] Clicking confirmation '{matched_label}' — download starting…")
    driver.execute_script("arguments[0].click();", btn_popup)

    # ─────────── STEP 6 — WAIT & RENAME ───────────
    # Do this BEFORE waiting for the overlay — the server keeps the overlay
    # visible while generating the file, so waiting for it first would block
    # the rename for the entire server-side generation time (up to 10+ min).
    # The file downloads in the background regardless of overlay state.
    log.info("[STEP 6/6] Waiting for file to finish downloading…")
    wait_and_rename(model, serial, DOWNLOAD_DIR, before=folder_before)

    # Overlay wait is only needed to prepare the page for the next model.
    log.info("[STEP 6/6] File saved — waiting for page to reset for next model…")
    wait_loading_and_return(driver)


# ─────────────────────────────────────────────────────────────────────────────
# PART 4 — MAIN SCRAPER LOOP + COMPLETE PATCH INTEGRATION
# ─────────────────────────────────────────────────────────────────────────────

def is_already_downloaded(model: str, serial: str | None) -> bool:
    """Return True if the output file for this model/serial already exists."""
    safe_model = model.replace(" ", "_").replace("/", "-")
    if serial:
        safe_serial = serial.replace(" ", "_").replace("/", "-")
        filename = f"{safe_model}_{safe_serial}.xlsx"
    else:
        filename = f"{safe_model}.xlsx"
    path = os.path.join(DOWNLOAD_DIR, filename)
    if os.path.isfile(path):
        log.debug(f"[SKIP] Already exists — skipping: {filename}")
        return True
    return False


def prevent_sleep():
    """Tell Windows not to sleep or turn off the display while the scraper runs."""
    ES_CONTINUOUS      = 0x80000000
    ES_SYSTEM_REQUIRED = 0x00000001
    ES_DISPLAY_REQUIRED = 0x00000002
    ctypes.windll.kernel32.SetThreadExecutionState(
        ES_CONTINUOUS | ES_SYSTEM_REQUIRED | ES_DISPLAY_REQUIRED
    )
    log.info("[SYSTEM] Sleep prevention active — system will not sleep during scrape.")


def allow_sleep():
    """Restore normal Windows sleep behaviour after the scraper finishes."""
    ctypes.windll.kernel32.SetThreadExecutionState(0x80000000)  # ES_CONTINUOUS only
    log.info("[SYSTEM] Sleep prevention released.")


def navigate_to_pal(driver):
    """
    Full navigation to the PAL search page from anywhere.

    Called once at startup and again as a recovery step whenever the page
    loses its search filters (session expiry, page state corruption, etc.).
    Does NOT handle SSO/GDPR — those only appear on a fresh browser session.
    """
    log.info("[NAV] Navigating to PAL page…")
    driver.switch_to.default_content()
    driver.get(BASE_URL)
    wait_for_global_loading(driver)

    try:
        pal_parent = WebDriverWait(driver, 60).until(
            EC.presence_of_element_located((By.ID, "id_side_li_menu_AP-008_1"))
        )
        driver.execute_script("arguments[0].scrollIntoView(true);", pal_parent)
        pal_parent.click()
        log.info("[NAV] PAL main menu opened.")
        wait_for_global_loading(driver)
    except TimeoutException:
        log.error("[NAV] PAL main menu not found.")
        raise

    try:
        pal_submenu = WebDriverWait(driver, 45).until(
            EC.visibility_of_element_located((By.ID, "id_side_li_menu_AP-008_1_1"))
        )
        pal_submenu.click()
        log.info("[NAV] PAL submenu clicked.")
        wait_for_global_loading(driver)
    except TimeoutException:
        log.error("[NAV] PAL submenu not available.")
        raise

    enter_pal_iframe(driver)
    log.info("[NAV] PAL page ready.")


def load_progress() -> set[str]:
    """
    Read progress.csv and return the set of model names that finished
    successfully ('done'). Error models are excluded so they get retried.
    """
    if not os.path.isfile(PROGRESS_PATH):
        return set()
    done = set()
    with open(PROGRESS_PATH, newline="", encoding="utf-8") as f:
        for row in csv.reader(f):
            if len(row) >= 2 and row[1].strip().lower() == "done":
                done.add(row[0].strip())
    log.info(f"[PROGRESS] {len(done)} model(s) already completed — will skip them.")
    return done


def save_progress(model: str, status: str):
    """
    Append one row to progress.csv: model, status, timestamp.
    status: 'done' (all serials OK) or 'error' (at least one failure).
    """
    with open(PROGRESS_PATH, "a", newline="", encoding="utf-8") as f:
        csv.writer(f).writerow([model, status, time.strftime("%Y-%m-%d %H:%M:%S")])
    log.debug(f"[PROGRESS] Recorded: {model} → {status}")


class BrowserRestartNeeded(Exception):
    """Raised when consecutive serial failures indicate the browser/site is unrecoverable."""


class NoDataForSerial(Exception):
    """Raised when the site has no PAL data for a specific serial (swal popup or missing download button)."""


def create_driver() -> webdriver.Edge:
    """Launch a fresh Edge browser pointed at BASE_URL."""
    options = Options()
    options.use_chromium = True
    options.add_experimental_option("prefs", {
        "download.default_directory": DOWNLOAD_DIR,
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": True,
    })
    log.info("[BROWSER] Launching Edge…")
    driver = webdriver.Edge(service=Service(executable_path=EDGE_DRIVER_PATH), options=options)
    driver.maximize_window()
    driver.get(BASE_URL)
    log.info(f"[NAV] Opened URL: {BASE_URL}")
    return driver


def login_and_navigate(driver):
    """SSO login + GDPR accept + PAL navigation. Called once per browser session."""
    log.info("[AUTH] Checking for SSO login…")
    try:
        WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.XPATH, '//*[@href="/MVCUserSession/ContinueLogin"]'))
        ).click()
        log.info("[AUTH] SSO ContinueLogin clicked.")
        wait_for_global_loading(driver)
    except TimeoutException:
        log.info("[AUTH] Already authenticated or no SSO prompt.")

    log.info("[GDPR] Checking for GDPR banner…")
    try:
        WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.XPATH, '//*[contains(@class,"gdprBtn")]'))
        ).click()
        log.info("[GDPR] GDPR accepted.")
        wait_for_global_loading(driver)
    except TimeoutException:
        log.info("[GDPR] No banner present.")

    navigate_to_pal(driver)


def main():
    log.info("=" * 75)
    log.info("PAL Machine Model Extractor — STARTED")
    log.info(f"Output directory: {DOWNLOAD_DIR}")
    log.info(f"Excel Model List: {EXCEL_PATH}")
    log.info("=" * 75)

    os.makedirs(DOWNLOAD_DIR, exist_ok=True)
    prevent_sleep()

    machine_models = load_machine_models(EXCEL_PATH)
    total = len(machine_models)

    count_done = 0
    count_error = 0
    driver = create_driver()

    try:
        login_and_navigate(driver)

        # ── RESTART LOOP ──────────────────────────────────────────────────────
        # On BrowserRestartNeeded the browser is replaced and the model loop
        # re-runs from the top, skipping models already in progress.csv.
        while True:
            completed_models = load_progress()
            wait = WebDriverWait(driver, TIMEOUT)

            # Jump directly to the first model not in completed_models.
            # Avoids iterating through every completed model just to skip it.
            start_idx = next(
                (i for i, m in enumerate(machine_models) if m not in completed_models),
                len(machine_models)
            )
            count_done += start_idx  # credit the already-finished models

            if start_idx >= total:
                log.info("[LOOP] All models already completed — nothing to do.")
                break

            log.info(
                f"[LOOP] Resuming at [{start_idx + 1}/{total}] — {machine_models[start_idx]} "
                f"({start_idx} models already done)"
            )

            try:
                # ─────────────────────────────────────────────────────────────
                # MODEL LOOP — starts at first pending model
                # ─────────────────────────────────────────────────────────────
                for idx, model in enumerate(machine_models[start_idx:], start=start_idx + 1):
                    log.info("")
                    log.info(f"=== MODEL [{idx}/{total}] — {model} ===")

                    # Check still needed: a model later in the list may have been
                    # completed on a prior restart (e.g. retried and succeeded).
                    if model in completed_models:
                        log.debug(f"[SKIP] '{model}' already completed — skipping.")
                        count_done += 1
                        continue

                    try:
                        # Always ensure we're inside iframe before each model iteration
                        enter_pal_iframe(driver)

                        # ───────────── DETECTION SEARCH FOR SERIALS ─────────────
                        log.info(f"[DETECT] Searching model '{model}' for serial options…")

                        search_box = wait.until(EC.visibility_of_element_located((By.ID, "txtSearchText")))
                        search_box.click()
                        search_box.clear()
                        search_box.send_keys(model)

                        wait.until(EC.element_to_be_clickable((By.ID, "btnSearch"))).click()
                        log.info("[DETECT] Search clicked.")

                        wait_loading_and_return(driver)

                        # ── Check for "No model available" error alert (inside iframe) ──
                        try:
                            alert_el = driver.find_element(By.ID, "erroralert")
                            if alert_el.is_displayed():
                                try:
                                    alert_text = driver.find_element(By.ID, "spnerroralert").text.strip()
                                except NoSuchElementException:
                                    alert_text = "(unknown)"
                                log.warning(f"[DETECT] No results for '{model}': {alert_text} — skipping.")
                                count_error += 1
                                save_progress(model, "error")
                                continue
                        except NoSuchElementException:
                            pass

                        # Check if model dropdown appears
                        model_dd_present = False
                        try:
                            WebDriverWait(driver, 5).until(
                                EC.visibility_of_element_located((By.CSS_SELECTOR, '[aria-owns="ddlModel_listbox"]'))
                            )
                            model_dd_present = True
                            log.info("[DETECT] Model dropdown detected — selecting model.")
                            selected = kendo_select(driver, wait, "ddlModel", model)
                            if not selected:
                                # Dropdown appeared but value not selectable → no data, skip
                                log.warning(f"[DETECT] '{model}' not selectable in model dropdown (shows 'Select Model') — skipping.")
                                count_error += 1
                                save_progress(model, "error")
                                continue
                            wait_loading_and_return(driver)
                        except TimeoutException:
                            log.info("[DETECT] No model dropdown — checking further.")

                        # ───────────── DETECT SERIAL OPTIONS ─────────────
                        # Wait for the serial dropdown to CLEAR first (the site resets it
                        # after each new search). Without this, stale options from the
                        # previous model remain and get read as valid serials.
                        clear_deadline = time.time() + 5
                        while time.time() < clear_deadline:
                            stale_count = driver.execute_script(
                                "var s=document.getElementById('ddlModelSerial');"
                                "return s ? s.options.length : 0;"
                            )
                            if stale_count <= 1:
                                log.debug("[SERIAL] Dropdown cleared after search (options=%d).", stale_count)
                                break
                            time.sleep(0.2)
                        else:
                            log.debug("[SERIAL] Dropdown did not clear within 5s — reading as-is.")

                        serials = []
                        has_serials = wait_serial_dropdown_enabled(driver)

                        # ── Neither filter appeared — check if page loaded correctly ──
                        # Legitimate single models have no dropdowns but DO have the
                        # download button. If ALL THREE are absent the page is in a
                        # broken state (AJAX silently failed) → restart the browser.
                        if not model_dd_present and not has_serials:
                            try:
                                WebDriverWait(driver, 5).until(
                                    EC.presence_of_element_located((By.ID, "btnGetDownloadParts"))
                                )
                                log.info("[DETECT] No filters but download button present — unique single model.")
                            except TimeoutException:
                                raise BrowserRestartNeeded(
                                    f"No model dropdown, no serial dropdown, and no download button after search for '{model}' — page did not load correctly."
                                )

                        if has_serials:
                            try:
                                serials = driver.execute_script(
                                    "var s = document.getElementById('ddlModelSerial');"
                                    "if (!s || s.options.length <= 1) return [];"
                                    "return Array.from(s.options).slice(1)"
                                    "       .map(o => o.value.trim()).filter(v => v);"
                                )
                                if serials:
                                    log.info(f"[DETECT] Found {len(serials)} serials: {serials}")
                                else:
                                    log.info("[DETECT] No serials returned — single download.")
                            except Exception as e:
                                log.warning(f"[DETECT] Could not read serial dropdown options: {e}")
                        else:
                            log.info("[DETECT] No serials — single download.")

                        # ─────────────────────────────────────────────────────────────
                        # DOWNLOADS FOR MODEL
                        # ─────────────────────────────────────────────────────────────
                        if serials:
                            err_serials = []
                            first_pending = True
                            consecutive_failures = 0

                            # Pre-build set of existing filenames — one os.listdir instead of
                            # one os.path.isfile per serial (avoids hundreds of disk reads on restart).
                            safe_model_prefix = model.replace(" ", "_").replace("/", "-")
                            try:
                                existing_files = set(os.listdir(DOWNLOAD_DIR))
                            except OSError:
                                existing_files = set()

                            pending_serials = [
                                s for s in serials
                                if f"{safe_model_prefix}_{s.replace(' ', '_').replace('/', '-')}.xlsx"
                                   not in existing_files
                            ]
                            skipped = len(serials) - len(pending_serials)
                            if skipped:
                                log.info(f"[SKIP] {skipped}/{len(serials)} serials already downloaded — {len(pending_serials)} remaining.")

                            for i, serial in enumerate(pending_serials, start=1):

                                log.info(f"[DL] Serial {i}/{len(pending_serials)} — {serial}")
                                try:
                                    run_download(driver, wait, model, serial, do_search=not first_pending)
                                    first_pending = False
                                    consecutive_failures = 0
                                except NoDataForSerial as exc:
                                    # Site has no PAL data for this serial — not a browser/scraper
                                    # failure, just skip it silently without touching consecutive_failures.
                                    log.warning(f"[DL] No data for serial '{serial}' — skipping. ({exc})")
                                    enter_pal_iframe(driver)
                                except Exception as exc:
                                    err_serials.append(serial)
                                    log.error(f"[DL] Failed for serial {serial}: {exc}")
                                    consecutive_failures += 1
                                    first_pending = True

                                    if consecutive_failures >= 2:
                                        raise BrowserRestartNeeded(
                                            f"{consecutive_failures} consecutive serial failures on '{model}' — restarting browser."
                                        )
                                    else:
                                        # First failure — lightweight recovery before next serial
                                        try:
                                            enter_pal_iframe(driver)
                                        except Exception:
                                            log.warning("[RECOVER] iframe re-entry failed — refreshing…")
                                            try:
                                                driver.switch_to.default_content()
                                                driver.refresh()
                                                wait_for_global_loading(driver)
                                                enter_pal_iframe(driver)
                                                log.info("[RECOVER] Recovered via refresh.")
                                            except Exception:
                                                raise BrowserRestartNeeded(
                                                    f"Refresh failed for '{model}' serial '{serial}' — restarting browser."
                                                )

                            if not pending_serials:
                                # Every serial was already on disk — no browser work done.
                                log.info(f"[MODEL] {model}: all {len(serials)} serials already on disk.")
                                count_done += 1
                                save_progress(model, "done")
                            elif err_serials:
                                log.warning(f"[MODEL] {model}: FAILED serials: {err_serials}")
                                count_error += 1
                                save_progress(model, "error")
                            else:
                                log.info(f"[MODEL] {model}: ALL serials downloaded.")
                                count_done += 1
                                save_progress(model, "done")

                        else:
                            # Single-file model
                            if is_already_downloaded(model, None):
                                count_done += 1
                                save_progress(model, "done")
                            else:
                                log.info(f"[DL] Model '{model}' — downloading WITHOUT serial.")
                                try:
                                    run_download(driver, wait, model, None, do_search=False)
                                    count_done += 1
                                    save_progress(model, "done")
                                except Exception as exc:
                                    log.error(f"[DL] Failed for model '{model}': {exc}")
                                    count_error += 1
                                    save_progress(model, "error")
                                    enter_pal_iframe(driver)

                    except BrowserRestartNeeded:
                        raise  # pass through to the restart handler below

                    except Exception as exc:
                        log.error(f"[ERROR] Model '{model}' failed unexpectedly: {exc}")
                        count_error += 1
                        save_progress(model, "error")
                        try:
                            enter_pal_iframe(driver)
                            log.info("[RECOVER] iframe re-entry succeeded.")
                        except Exception:
                            log.warning("[RECOVER] iframe re-entry failed — trying browser refresh…")
                            try:
                                driver.switch_to.default_content()
                                driver.refresh()
                                wait_for_global_loading(driver)
                                enter_pal_iframe(driver)
                                log.info("[RECOVER] Recovered via refresh.")
                            except Exception:
                                log.warning("[RECOVER] Refresh insufficient — doing full re-navigation…")
                                try:
                                    navigate_to_pal(driver)
                                    log.info("[RECOVER] Recovered via re-navigation.")
                                except Exception as nav_exc:
                                    log.error(f"[RECOVER] All recovery steps failed: {nav_exc}")

                # ──────────────── SUMMARY ────────────────
                log.info("")
                log.info("=" * 70)
                log.info("SCRAPING COMPLETE")
                log.info(f"Total Models : {total}")
                log.info(f"Completed    : {count_done}")
                log.info(f"Errors       : {count_error}")
                log.info(f"Download Dir : {DOWNLOAD_DIR}")
                log.info(f"Log File     : {LOG_PATH}")
                log.info("=" * 70)
                break  # normal exit from restart loop

            except BrowserRestartNeeded as e:
                log.warning(f"[RESTART] {e}")
                log.warning("[RESTART] Closing browser and launching a fresh session…")
                try:
                    driver.quit()
                except Exception:
                    pass
                driver = create_driver()
                login_and_navigate(driver)
                log.info("[RESTART] New browser session ready — resuming from progress.csv.")
                # while True continues

    except Exception as exc:
        log.critical(f"[FATAL] Unhandled exception: {exc}")
        raise

    finally:
        try:
            driver.quit()
        except Exception:
            pass
        log.info("[BROWSER] Closed.")
        allow_sleep()


# ─────────────────────────────────────────────────────────────────────────────
# ENTRYPOINT
# ─────────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    main()
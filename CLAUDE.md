# Komatsu PAL Web Scraper — Claude Agent Context

## What This Project Does
Automates downloading Parts Availability Lists (PAL) from the Komatsu North America
parts portal (na.parts.komatsu) using Selenium + Microsoft Edge.

Given a list of machine models read from an Excel file, it:
- Logs in and navigates to the PAL menu
- For each model: searches, handles Kendo UI dropdowns, triggers an Excel export
- Dismisses a modal popup to start the download
- Waits for the `.xlsx` file to finish downloading
- Renames it to `MODEL_SERIAL.xlsx` (or `MODEL.xlsx` if no serial)

---

## Tech Stack
- Python 3.11+
- `selenium` — browser automation (Edge via msedgedriver.exe)
- `openpyxl` — reading the model list from Excel
- `logging` — structured file + console logging
- `glob`, `os`, `time` — stdlib only, no extra parsing libs

---

## Project Layout
```
Extracting_MachineModel_PAL/
├── CLAUDE.md                    ← you are here
├── ExtractMachineModel.py       ← primary scraper (main entry point)
├── PAL_Scraper.py               ← earlier production version (reference only)
├── msedgedriver.exe             ← Edge WebDriver binary (do not move or delete)
├── ExtractMachineModel.log      ← appended on every run
└── downloads/                   ← all PAL .xlsx files land here
```

---

## Configuration Constants (top of ExtractMachineModel.py)
| Variable          | Purpose                                                        |
|-------------------|----------------------------------------------------------------|
| `EDGE_DRIVER_PATH`| Absolute path to msedgedriver.exe                              |
| `BASE_URL`        | `https://na.parts.komatsu/Home/MainPage`                       |
| `DOWNLOAD_DIR`    | Folder where renamed files are saved                           |
| `TIMEOUT`         | Global WebDriverWait timeout in seconds (default 15)           |
| `EXCEL_PATH`      | `H:\PowerBI Reports\Parts by Machine\Model Type.xlsx`          |
| `LOG_PATH`        | Path to the `.log` file (same folder as the script)            |

---

## Model Input — Excel Source
- **File**: `H:\PowerBI Reports\Parts by Machine\Model Type.xlsx`
- **Column**: H (`Model-Type`), e.g. `"730E-7"`, `"830E-5"`
- **Function**: `load_machine_models(path)` reads unique non-null values from row 2 onward
- Column H values match the PAL site's `ddlModel` dropdown options **exactly**
- Do NOT use Column F (`Model`) alone — the site distinguishes `730E` from `730E-7`

---

## Critical: The PAL Search Form Is Inside an iframe

⚠️ **ALL form elements (`txtSearchText`, `btnSearch`, `ddlModel`, `ddlModelSerial`,
`btnGetDownloadParts`) live inside an iframe named `"ContainerObject"`.**

Selenium starts in default_content and cannot find these elements until you switch in.

**ALWAYS call `enter_pal_iframe(driver)` before interacting with the search form.**

The site also renders a full-screen loading overlay (`div.loadingoverlay`) during
page transitions that intercepts all clicks.
**ALWAYS call `wait_for_overlay(driver)` after clicking Search or navigating.**

The confirmation popup ("No" / ExcelExport button) renders **inside the iframe**,
NOT in the main document. After clicking `btnGetDownloadParts` (inside iframe), the
No button is found inside the same iframe — do NOT switch to default_content first.

---

## Login Flow
| Step | Element | Strategy |
|------|---------|----------|
| 1 | SSO ContinueLogin link | `By.XPATH` → `href="/MVCUserSession/ContinueLogin"` — **optional**, wrap in `try/except TimeoutException` |
| 2 | GDPR accept button | `By.XPATH` → `contains(@class, "gdprBtn")` — **optional**, same pattern |
| 3 | PAL parent menu | `By.ID` → `id_side_li_menu_AP-008_1` — use `presence_of_element_located` + `scrollIntoView` before click |
| 4 | PAL submenu item | `By.ID` → `id_side_li_menu_AP-008_1_1` — use `visibility_of_element_located` |
| 5 | Enter iframe | `enter_pal_iframe(driver)` — switches into ContainerObject and waits for `txtSearchText` |

Call `wait_for_overlay(driver)` after steps 1–4.

---

## Scraping Flow — Exact Elements

### Detection Search (main loop, once per model)
```
<input id="txtSearchText" class="form-control input-sm" placeholder="Please enter Model #">
<button id="btnSearch" class="btn searchbtn py-2">Search</button>
```
- Find `#txtSearchText` with `visibility_of_element_located` (inside iframe)
- `.clear()` then `.send_keys(machine_model)`
- Click `#btnSearch`
- Call `wait_for_overlay(driver)` immediately after
- Purpose: populate dropdowns and read available serials via `get_kendo_options()`

### Model Dropdown (Kendo UI — NOT a standard select)
```html
<span aria-owns="ddlModel_listbox" class="k-widget k-dropdown k-header">
  <select id="ddlModel" style="display: none;">  ← HIDDEN — never use Select()
    <option value="730E-7">730E-7</option>
    ...
  </select>
</span>
```
- Only appears when the search matches more than one model
- Use `WebDriverWait(driver, 5)` — if it times out, result was unique, skip silently
- Interact via `kendo_select(driver, wait, "ddlModel", model)`

### Serial Dropdown (Kendo UI — same pattern)
```html
<span aria-owns="ddlModelSerial_listbox" class="k-widget k-dropdown k-header">
  <select id="ddlModelSerial" style="display: none;">  ← HIDDEN
    <option value="A40018">A40018</option>
    ...
  </select>
</span>
```
- May not appear if the model has no serial variants
- Use `get_kendo_options(driver, wait, "ddlModelSerial")` to read all serials before looping
- Use `kendo_select(driver, wait, "ddlModelSerial", serial)` to select one

### Download Button (inside iframe)
```html
<input type="button" id="btnGetDownloadParts" value="Download Pricing & Availability">
```
- Call `wait_for_overlay(driver)` before attempting to click
- `EC.element_to_be_clickable((By.ID, "btnGetDownloadParts"))`
- If not found: search likely returned no results for this model

### Dismiss Modal Popup — click "No" (inside iframe)
```html
<button type="button" class="btn btn-secondary" onclick="ExcelExport()">No</button>
```
⚠️ **Bootstrap modal, NOT a native browser alert — do NOT use `driver.switch_to.alert`.**
⚠️ **`onclick="ExcelExport()"` is what triggers the actual file download.**
⚠️ **This button is inside the ContainerObject iframe, not the main document.**

XPath fallback chain used in `run_download()`:
1. `//button[@onclick="ExcelExport()" and normalize-space()="No"]`
2. `//button[@onclick="ExcelExport()"]`
3. `//button[normalize-space()="No"]`
4. `//button[contains(@class,"btn-secondary")]`

After clicking No, call `driver.switch_to.default_content()` then re-enter the iframe
so the next model's search is possible.

### Wait for Download and Rename
- Poll `DOWNLOAD_DIR` for `*.crdownload` files (Edge temp files while downloading)
- When `.crdownload` disappears → download is complete (timeout: 60s)
- Find the newest file by `os.path.getmtime`
- Rename to:
  - With serial:    `MODEL_SERIAL.xlsx`  (e.g. `730E_A40018.xlsx`)
  - Without serial: `MODEL.xlsx`         (e.g. `730E.xlsx`)
- Spaces → `_`, slashes → `-` in filenames

---

## Double-Search Pattern (important architecture detail)

The main loop performs a **detection search** once per model to discover serials.
`run_download()` has a `do_search` parameter to avoid a redundant second search:

| Scenario | `do_search` value | Why |
|---|---|---|
| No serial dropdown — single download | `False` | Page already shows download button from detection search |
| First serial in a multi-serial model | `False` | Detection search left serial dropdown visible |
| 2nd+ serial in a multi-serial model | `True` | Page was reset by the previous download |

**NEVER call `run_download(..., do_search=True)` for the first/only download of a model** —
it re-searches unnecessarily and can cause `btnGetDownloadParts` to be missing if the
page state changes between the two searches.

---

## Key Helper Functions

### `load_machine_models(path) → list[str]`
Reads unique non-null values from Column H of the Excel file.
Returns deduplicated list preserving first-seen order.

### `wait_for_overlay(driver)`
Waits for `div.loadingoverlay` to disappear (main document).
If called from inside the iframe, switches out, waits, then switches back.
**Always call after Search clicks and menu navigation.**

### `dismiss_stale_modal(driver)`
Clears any leftover Bootstrap modal backdrop that would intercept clicks.
Called automatically by `enter_pal_iframe()` — rarely needs direct calls.

### `enter_pal_iframe(driver)`
Dismisses stale modal → switches to default_content → switches into ContainerObject
iframe → waits up to 45s for `txtSearchText`.
**Call at the top of every model iteration and after any operation that may lose iframe context.**

### `kendo_select(driver, wait, select_id, value) → bool`
Opens a Kendo dropdown and clicks the matching `<li>`.
Returns `True` if selected, `False` if value not found or dropdown empty.
**Always use this — never Selenium's `Select()` — for Kendo widgets.**

### `get_kendo_options(driver, wait, select_id) → list[str]`
Opens a Kendo dropdown, reads all `<li>` texts, closes without selecting.
Used to enumerate all serials before the download loop.

### `run_download(driver, wait, model, serial, do_search=True)`
One full download cycle: search (optional) → select dropdowns → click download
→ dismiss popup → wait for file → rename.
See Double-Search Pattern above for when to set `do_search=False`.

### `wait_and_rename(model, serial, download_dir, timeout_secs=60)`
Polls for `.crdownload` completion (60s timeout), then renames newest file.

---

## Logging System

All output goes to both console and `ExtractMachineModel.log` (appended each run).

| Level | Used for |
|-------|----------|
| `DEBUG` | Every sub-step: xpath attempted, context switch, file found |
| `INFO` | Step completions, dropdown selections, file saved, per-model progress |
| `WARNING` | Non-fatal: stale modal, value not in dropdown, overwriting existing file |
| `ERROR` | Step failed but loop continues — includes full traceback |
| `CRITICAL` | Fatal error that aborts the entire scraper |

The log captures:
- Config values at startup
- Which XPath matched for the No-button and in which context (main doc vs iframe)
- All serial options found for each model
- Per-model outcome (Done / Error) with `[N/total]` progress counter
- Full exception tracebacks on failures
- Final summary (total / done / error counts)

**When debugging a failure, check the log for the `ERROR` entries above the crash
and look at which xpaths were tried and what context was active.**

---

## Rules for Claude

- **NEVER** use Selenium's `Select()` class on `ddlModel` or `ddlModelSerial` — they are hidden Kendo elements
- **ALWAYS** use `kendo_select()` or `get_kendo_options()` for those dropdowns
- **NEVER** use `driver.switch_to.alert` — all popups are Bootstrap modals
- **ALWAYS** call `enter_pal_iframe(driver)` before interacting with the search form
- **ALWAYS** call `wait_for_overlay(driver)` after clicking Search or navigating menus
- **ALWAYS** use `WebDriverWait` — never `time.sleep()` for element waits
- **ALWAYS** wrap the driver in `try/finally` so `driver.quit()` is guaranteed
- **ALWAYS** use `log.info/warning/error` — never `print()` — for any new output
- Keep `TIMEOUT` as the single source of truth — never hardcode wait durations
- Use `WebDriverWait(driver, 5)` for optional dropdowns (model/serial may not appear)
- Set `do_search=False` for the first/only `run_download()` call per model
- Add a `log.debug()` comment for every XPath or CSS selector attempted

---

## Common Failure Points

| Symptom | Likely Cause | Fix |
|---------|-------------|-----|
| `TimeoutException` on `txtSearchText` | Not inside the iframe | Call `enter_pal_iframe(driver)` first |
| `ElementClickInterceptedException` on Kendo wrapper | Loading overlay still visible | Call `wait_for_overlay(driver)` before clicking |
| `btnGetDownloadParts` not found | Model not in PAL / double-search reset page | Check log for search result; use `do_search=False` if page was already ready |
| "No" button not found | Check `ERROR` log — it dumps which xpaths were tried and all visible buttons | Look at log output; the button is inside the iframe, not main document |
| Serial dropdown times out | Model has no serial variants | Expected — caught by `TimeoutException`, returns empty list |
| `.crdownload` never disappears | Edge prefs not applied / network slow | Check `options.add_experimental_option("prefs", ...)` |
| `WebDriverException: msedgedriver` | Path wrong or version mismatch | Confirm `EDGE_DRIVER_PATH`, match Edge browser version |
| File renamed with wrong name | Stale file in `DOWNLOAD_DIR` from previous run | Clear the folder before running |
| Model value not in Kendo dropdown | Column H value doesn't exactly match site option | Log shows available options — compare carefully |
| Stale modal backdrop on 2nd+ model | Previous popup not fully cleared | `enter_pal_iframe()` calls `dismiss_stale_modal()` automatically |

---

## How to Run

```bash
pip install selenium openpyxl
python ExtractMachineModel.py
```

Log output: `ExtractMachineModel.log` (in the project folder)

## How to Run Headlessly
Uncomment `options.add_argument("--headless")` in `main()`.

---

## Future Improvements (ask Claude to implement)
- [ ] Skip already-downloaded files (check if `MODEL_SERIAL.xlsx` exists before scraping)
- [ ] Retry logic: if download times out, try again up to N times
- [ ] Screenshot on failure (`driver.save_screenshot(f"{model}_{serial}_error.png")`)
- [ ] Accept `--model` and `--serial` as CLI args via `argparse` for one-off runs
- [ ] Config file (`.env` or `config.ini`) instead of hardcoded constants
- [ ] Write a per-model status CSV (`model, serial, status, file_path, timestamp`)

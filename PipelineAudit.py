"""
PipelineAudit.py
────────────────
Audits the full PAL data pipeline and prints a gap report at every stage.
Also writes PAL_Pipeline_Audit.xlsx with structured sheets for Power BI.

Pipeline stages:
  1. SOURCE   — Model-Type.xlsx  (ground truth)
  2. SCRAPER  — progress.csv     (what was attempted and whether it succeeded)
  3. DOWNLOADS— downloads/       (xlsx files on disk)
  4. PARQUET  — PAL.parquet      (final Power BI dataset)

Excel output sheets:
  • Model_Status   — one row per model, all stage flags (primary Power BI table)
  • Stage_Summary  — counts and % at each pipeline stage
  • Gaps           — every gap item with its gap type (filterable in Power BI)
  • Stale_Progress — models in progress.csv no longer in Excel source
"""

import csv
import datetime
import logging
import os

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import pandas as pd

# ─────────────────────────────────────────────────────────────────────────────
# CONFIGURATION
# ─────────────────────────────────────────────────────────────────────────────
EXCEL_PATH    = r"H:\PowerBI Reports\Parts by Machine\Model Type.xlsx"
PROGRESS_PATH = r"H:\PycharmProjects\Extracting_MachineModel_PAL\progress.csv"
DOWNLOAD_DIR  = r"H:\PycharmProjects\Extracting_MachineModel_PAL\downloads"
PARQUET_PATH  = r"H:\PowerBI Reports\Parts by Machine\PAL\PAL.parquet"
LOG_PATH      = r"H:\PycharmProjects\Extracting_MachineModel_PAL\PipelineAudit.log"
AUDIT_XLSX    = r"H:\PowerBI Reports\Parts by Machine\PAL_Pipeline_Audit.xlsx"

# ─────────────────────────────────────────────────────────────────────────────
# LOGGING
# ─────────────────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-7s | %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
    handlers=[
        logging.FileHandler(LOG_PATH, encoding="utf-8", mode="a"),
        logging.StreamHandler(),
    ],
)
log = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────────────────────
def safe_prefix(model: str) -> str:
    """Convert model name to the filename prefix used in downloads."""
    return model.replace(" ", "_").replace("/", "-")


def model_key(model: str) -> str:
    """Return ModelTypeKey: last hyphen replaced with pipe. 730E-10 → 730E|10"""
    idx = model.rfind("-")
    if idx == -1:
        return model
    return model[:idx] + "|" + model[idx + 1:]


def section(title: str):
    log.info("")
    log.info("─" * 70)
    log.info(f"  {title}")
    log.info("─" * 70)


# ─────────────────────────────────────────────────────────────────────────────
# STAGE 1 — SOURCE EXCEL
# ─────────────────────────────────────────────────────────────────────────────
def load_excel_models() -> list[str]:
    wb = openpyxl.load_workbook(EXCEL_PATH, read_only=True, data_only=True)
    ws = wb.active
    seen, models = set(), []
    for row in ws.iter_rows(min_row=2, values_only=True):
        val = row[7]
        if val and isinstance(val, str) and val not in seen:
            seen.add(val)
            models.append(val)
    wb.close()
    return models


# ─────────────────────────────────────────────────────────────────────────────
# STAGE 2 — PROGRESS CSV
# ─────────────────────────────────────────────────────────────────────────────
def load_progress() -> dict[str, str]:
    """Return {model: last_status} — last row wins if model appears multiple times."""
    result = {}
    if not os.path.isfile(PROGRESS_PATH):
        return result
    with open(PROGRESS_PATH, newline="", encoding="utf-8") as f:
        for row in csv.reader(f):
            if len(row) >= 2:
                result[row[0].strip()] = row[1].strip().lower()
    return result


# ─────────────────────────────────────────────────────────────────────────────
# STAGE 3 — DOWNLOADS FOLDER
# ─────────────────────────────────────────────────────────────────────────────
def models_with_downloads(excel_models: list[str]) -> set[str]:
    """Return the set of excel models that have at least one file in DOWNLOAD_DIR."""
    try:
        filenames = set(os.listdir(DOWNLOAD_DIR))
    except OSError:
        return set()

    found = set()
    for model in excel_models:
        prefix = safe_prefix(model)
        # Match MODEL_SERIAL.xlsx  or  MODEL.xlsx
        for fn in filenames:
            if fn.startswith(prefix + "_") or fn == prefix + ".xlsx":
                found.add(model)
                break
    return found


def download_file_count(excel_models: list[str]) -> dict[str, int]:
    """Return {model: file_count} for each model in excel_models."""
    try:
        filenames = list(os.listdir(DOWNLOAD_DIR))
    except OSError:
        return {}

    counts = {}
    for model in excel_models:
        prefix = safe_prefix(model)
        counts[model] = sum(
            1 for fn in filenames
            if (fn.startswith(prefix + "_") or fn == prefix + ".xlsx")
            and fn.endswith(".xlsx")
        )
    return counts


# ─────────────────────────────────────────────────────────────────────────────
# STAGE 4 — PARQUET
# ─────────────────────────────────────────────────────────────────────────────
def models_in_parquet(excel_models: list[str]) -> set[str]:
    """Return the set of excel models present in PAL.parquet."""
    if not os.path.isfile(PARQUET_PATH):
        return set()

    df = pd.read_parquet(PARQUET_PATH, columns=["source_file"])
    parquet_prefixes = set(df["source_file"].str.split("_").str[0])  # fast dedupe

    found = set()
    for model in excel_models:
        prefix = safe_prefix(model)
        # source_file is the full stem e.g. "730E-8_A40018" — prefix is "730E-8"
        if prefix in parquet_prefixes or any(
            sf == prefix or sf.startswith(prefix + "_")
            for sf in df["source_file"].unique()
        ):
            found.add(model)
    return found


def parquet_row_counts(excel_models: list[str]) -> dict[str, int]:
    """Return {model: row_count} for each model present in the parquet."""
    if not os.path.isfile(PARQUET_PATH):
        return {}

    df = pd.read_parquet(PARQUET_PATH, columns=["source_file"])
    counts = {}
    for model in excel_models:
        prefix = safe_prefix(model)
        mask = df["source_file"].str.startswith(prefix + "_") | (df["source_file"] == prefix)
        n = mask.sum()
        if n > 0:
            counts[model] = int(n)
    return counts


# ─────────────────────────────────────────────────────────────────────────────
# EXCEL WRITER HELPERS
# ─────────────────────────────────────────────────────────────────────────────
HDR_FILL   = PatternFill("solid", fgColor="1F4E79")   # dark blue
HDR_FONT   = Font(bold=True, color="FFFFFF")
DONE_FILL  = PatternFill("solid", fgColor="C6EFCE")   # green
ERR_FILL   = PatternFill("solid", fgColor="FFC7CE")   # red
WARN_FILL  = PatternFill("solid", fgColor="FFEB9C")   # yellow
GRAY_FILL  = PatternFill("solid", fgColor="D9D9D9")   # gray


def _header_row(ws, headers: list[str]):
    ws.append(headers)
    for cell in ws[1]:
        cell.font      = HDR_FONT
        cell.fill      = HDR_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 30


def _autofit(ws, min_w=10, max_w=40):
    for col in ws.columns:
        length = max(
            len(str(cell.value)) if cell.value is not None else 0
            for cell in col
        )
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(length + 2, min_w), max_w)


def _freeze(ws):
    ws.freeze_panes = "A2"


def _table(ws, name: str):
    from openpyxl.worksheet.table import Table, TableStyleInfo
    ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    tbl = Table(displayName=name, ref=ref)
    tbl.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2", showFirstColumn=False,
        showLastColumn=False, showRowStripes=True, showColumnStripes=False
    )
    ws.add_table(tbl)


# ─────────────────────────────────────────────────────────────────────────────
# MAIN AUDIT
# ─────────────────────────────────────────────────────────────────────────────
def audit():
    log.info("=" * 70)
    log.info("PAL PIPELINE AUDIT")
    log.info("=" * 70)

    run_ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # ── Load all stages ──────────────────────────────────────────────────────
    log.info("Loading data from all pipeline stages…")
    excel_models   = load_excel_models()
    progress       = load_progress()
    has_downloads  = models_with_downloads(excel_models)
    dl_counts      = download_file_count(excel_models)

    log.info("Loading parquet (may take a moment)…")
    has_parquet    = models_in_parquet(excel_models)
    pq_rows        = parquet_row_counts(excel_models)

    total = len(excel_models)

    # ── Categorise each model ────────────────────────────────────────────────
    last_status       = {m: progress.get(m, "Never") for m in excel_models}
    done_models       = {m for m in excel_models if last_status[m].lower() == "done"}
    error_models      = {m for m in excel_models if last_status[m].lower() == "error"}
    never_models      = {m for m in excel_models if last_status[m].lower() == "never"}
    extra_in_progress = set(progress) - set(excel_models)

    done_no_files  = done_models - has_downloads
    dl_not_parquet = has_downloads - has_parquet
    fully_complete = done_models & has_downloads & has_parquet
    needs_rescrape = error_models | never_models

    # ── Console log ─────────────────────────────────────────────────────────
    section("STAGE COUNTS")
    log.info(f"  {'Stage':<35} {'Count':>6}  {'':>8}")
    log.info(f"  {'1. Excel source models':<35} {total:>6}")
    log.info(f"  {'2a. Scraper — done':<35} {len(done_models):>6}  ({len(done_models)/total*100:.1f}%)")
    log.info(f"  {'2b. Scraper — error':<35} {len(error_models):>6}  ({len(error_models)/total*100:.1f}%)")
    log.info(f"  {'2c. Scraper — never attempted':<35} {len(never_models):>6}  ({len(never_models)/total*100:.1f}%)")
    log.info(f"  {'3.  Downloads — models with files':<35} {len(has_downloads):>6}  ({len(has_downloads)/total*100:.1f}%)")
    log.info(f"  {'3.  Downloads — total xlsx files':<35} {sum(dl_counts.values()):>6}")
    log.info(f"  {'4.  Parquet — models present':<35} {len(has_parquet):>6}  ({len(has_parquet)/total*100:.1f}%)")
    log.info(f"  {'4.  Parquet — total rows':<35} {sum(pq_rows.values()):>6,}")

    section("GAP: Never attempted")
    for m in sorted(never_models): log.info(f"  NEVER    {m}")
    if not never_models: log.info("  None.")

    section("GAP: Scraper errors")
    for m in sorted(error_models):
        log.info(f"  ERROR  {m:<35}  {'has files' if m in has_downloads else 'NO FILES'}  |  {'in parquet' if m in has_parquet else 'NOT in parquet'}")
    if not error_models: log.info("  None.")

    section("GAP: Marked done but no files on disk")
    for m in sorted(done_no_files): log.info(f"  MISSING  {m}")
    if not done_no_files: log.info("  None.")

    section("GAP: Files on disk but not in parquet")
    for m in sorted(dl_not_parquet): log.info(f"  NOT CONVERTED  {m}  ({dl_counts.get(m,0)} files)")
    if not dl_not_parquet: log.info("  None.")

    section("SUMMARY")
    log.info(f"  Fully complete (done + files + parquet) : {len(fully_complete)}/{total}")
    log.info(f"  Needs re-scraping (error or never)      : {len(needs_rescrape)}/{total}")
    log.info(f"  Files on disk, parquet out of date      : {len(dl_not_parquet)}/{total}")
    log.info("")
    log.info("=" * 70)

    # ─────────────────────────────────────────────────────────────────────────
    # EXCEL OUTPUT
    # ─────────────────────────────────────────────────────────────────────────
    log.info(f"Writing Excel audit file → {AUDIT_XLSX}")
    wb = openpyxl.Workbook()
    wb.remove(wb.active)   # remove default blank sheet

    # ── Sheet 1: Model_Status ─────────────────────────────────────────────────
    # One row per model — primary table for Power BI
    ws1 = wb.create_sheet("Model_Status")
    _header_row(ws1, [
        "ModelTypeKey",
        "Model_Type",
        "Scraper_Status",
        "Download_File_Count",
        "Has_Downloads",
        "In_Parquet",
        "Parquet_Row_Count",
        "Fully_Complete",
        "Needs_Rescrape",
        "Gap_Done_No_Files",
        "Gap_Files_Not_In_Parquet",
        "Audit_Run_Timestamp",
    ])

    status_fill = {"done": DONE_FILL, "error": ERR_FILL, "never": WARN_FILL}

    for model in excel_models:
        st        = last_status[model].lower()
        n_files   = dl_counts.get(model, 0)
        has_dl    = "Yes" if model in has_downloads else "No"
        in_pq     = "Yes" if model in has_parquet else "No"
        pq_count  = pq_rows.get(model, 0)
        complete  = "Yes" if model in fully_complete else "No"
        rescrape  = "Yes" if model in needs_rescrape else "No"
        no_files  = "Yes" if model in done_no_files else "No"
        not_pq    = "Yes" if model in dl_not_parquet else "No"

        row = [model_key(model), model, st.capitalize(), n_files, has_dl, in_pq,
               pq_count, complete, rescrape, no_files, not_pq, run_ts]
        ws1.append(row)

        # colour the Scraper_Status cell (now col 3)
        fill = status_fill.get(st, PatternFill())
        ws1.cell(ws1.max_row, 3).fill = fill

        # colour Yes/No flag cells: red for problem Yeses (shifted by 1)
        for col_idx, val in [(9, rescrape), (10, no_files), (11, not_pq)]:
            cell = ws1.cell(ws1.max_row, col_idx)
            if val == "Yes":
                cell.fill = ERR_FILL

    _autofit(ws1)
    _freeze(ws1)
    _table(ws1, "Model_Status")

    # ── Sheet 2: Stage_Summary ────────────────────────────────────────────────
    ws2 = wb.create_sheet("Stage_Summary")
    _header_row(ws2, ["Stage", "Description", "Count", "Pct_of_Total"])

    summary_rows = [
        ("1",  "Excel source models (ground truth)",        total,                  100.0),
        ("2a", "Scraper — done",                            len(done_models),        len(done_models)/total*100),
        ("2b", "Scraper — error",                           len(error_models),       len(error_models)/total*100),
        ("2c", "Scraper — never attempted",                 len(never_models),       len(never_models)/total*100),
        ("3a", "Downloads — models with at least 1 file",   len(has_downloads),      len(has_downloads)/total*100),
        ("3b", "Downloads — total xlsx files on disk",      sum(dl_counts.values()), None),
        ("4a", "Parquet — models present",                  len(has_parquet),        len(has_parquet)/total*100),
        ("4b", "Parquet — total rows",                      sum(pq_rows.values()),   None),
        ("G1", "GAP: Never attempted",                      len(never_models),       len(never_models)/total*100),
        ("G2", "GAP: Scraper errors — no output",           len(error_models),       len(error_models)/total*100),
        ("G3", "GAP: Done but no files on disk",            len(done_no_files),      len(done_no_files)/total*100),
        ("G4", "GAP: Files on disk, not in parquet",        len(dl_not_parquet),     len(dl_not_parquet)/total*100),
        ("OK", "Fully complete (all 4 stages)",             len(fully_complete),     len(fully_complete)/total*100),
    ]

    for stage, desc, count, pct in summary_rows:
        ws2.append([stage, desc, count, round(pct, 1) if pct is not None else None])
        row_cells = list(ws2.iter_rows(min_row=ws2.max_row, max_row=ws2.max_row))[0]
        if stage.startswith("G"):
            for cell in row_cells:
                cell.fill = WARN_FILL if count == 0 else ERR_FILL
        elif stage == "OK":
            for cell in row_cells:
                cell.fill = DONE_FILL

    _autofit(ws2)
    _freeze(ws2)
    _table(ws2, "Stage_Summary")

    # ── Sheet 3: Gaps ─────────────────────────────────────────────────────────
    # Flat list of every gap — easy to filter in Power BI
    ws3 = wb.create_sheet("Gaps")
    _header_row(ws3, ["ModelTypeKey", "Model_Type", "Gap_Type", "Gap_Description",
                       "Download_File_Count", "In_Parquet", "Scraper_Status"])

    gap_fill = {
        "Never Attempted":           WARN_FILL,
        "Scraper Error":             ERR_FILL,
        "Done — No Files on Disk":   ERR_FILL,
        "Files Not in Parquet":      WARN_FILL,
    }

    def _gap_row(model, gap_type, desc):
        row = [model_key(model), model, gap_type, desc,
               dl_counts.get(model, 0),
               "Yes" if model in has_parquet else "No",
               last_status.get(model, "—").capitalize()]
        ws3.append(row)
        fill = gap_fill.get(gap_type, PatternFill())
        for cell in ws3[ws3.max_row]:
            cell.fill = fill

    for m in sorted(never_models):
        _gap_row(m, "Never Attempted", "Model in Excel source but scraper never ran for it")
    for m in sorted(error_models):
        _gap_row(m, "Scraper Error", "Scraper recorded an error — no output produced")
    for m in sorted(done_no_files):
        _gap_row(m, "Done — No Files on Disk", "Scraper marked done but xlsx files are missing from disk")
    for m in sorted(dl_not_parquet):
        _gap_row(m, "Files Not in Parquet", "xlsx files on disk but not included in PAL.parquet")

    _autofit(ws3)
    _freeze(ws3)
    _table(ws3, "Gaps")

    # ── Sheet 4: Stale_Progress ───────────────────────────────────────────────
    ws4 = wb.create_sheet("Stale_Progress")
    _header_row(ws4, ["ModelTypeKey", "Model_Type", "Last_Status", "Note"])
    for m in sorted(extra_in_progress):
        note = "In progress.csv but removed/renamed in Excel source"
        ws4.append([model_key(m), m, progress[m].capitalize(), note])
        for cell in ws4[ws4.max_row]:
            cell.fill = GRAY_FILL

    _autofit(ws4)
    _freeze(ws4)
    if ws4.max_row > 1:
        _table(ws4, "Stale_Progress")

    wb.save(AUDIT_XLSX)
    log.info(f"Excel audit saved → {AUDIT_XLSX}")
    log.info("=" * 70)


if __name__ == "__main__":
    audit()

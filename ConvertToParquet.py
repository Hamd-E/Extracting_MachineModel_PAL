import glob
import logging
import os

import pandas as pd

# ─────────────────────────────────────────────────────────────────────────────
# CONFIGURATION
# ─────────────────────────────────────────────────────────────────────────────
SOURCE_DIR   = r"H:\PycharmProjects\Extracting_MachineModel_PAL\downloads"
OUTPUT_FILE  = r"H:\PowerBI Reports\Parts by Machine\PAL\PAL.parquet"
LOG_PATH     = r"H:\PycharmProjects\Extracting_MachineModel_PAL\ConvertToParquet.log"

# ─────────────────────────────────────────────────────────────────────────────
# LOGGING SETUP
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
# CONVERT
# ─────────────────────────────────────────────────────────────────────────────
def convert_all():
    os.makedirs(os.path.dirname(OUTPUT_FILE), exist_ok=True)

    xlsx_files = sorted(glob.glob(os.path.join(SOURCE_DIR, "*.xlsx")))

    log.info("=" * 70)
    log.info("PAL → Parquet Converter — STARTED")
    log.info(f"Source : {SOURCE_DIR}")
    log.info(f"Output : {OUTPUT_FILE}")
    log.info(f"Files  : {len(xlsx_files)} xlsx found")
    log.info("=" * 70)

    if not xlsx_files:
        log.warning("No .xlsx files found in source directory — nothing to do.")
        return

    frames = []
    errors = 0

    for i, xlsx_path in enumerate(xlsx_files, start=1):
        filename = os.path.basename(xlsx_path)
        stem     = os.path.splitext(filename)[0]   # e.g. 730E-8_A40018

        log.info(f"[{i}/{len(xlsx_files)}] {filename}")

        try:
            df = pd.read_excel(xlsx_path, dtype=str)
            df.insert(0, "source_file", stem)
            frames.append(df)
            log.info(f"  OK    — {len(df):,} rows")
        except Exception as exc:
            log.error(f"  ERROR — {filename}: {exc}")
            errors += 1

    if not frames:
        log.warning("No data loaded — output file not written.")
        return

    log.info("")
    log.info("Combining and writing parquet…")
    combined = pd.concat(frames, ignore_index=True)
    combined.to_parquet(OUTPUT_FILE, index=False, engine="pyarrow")

    log.info("")
    log.info("=" * 70)
    log.info(f"DONE  — {len(combined):,} total rows across {len(frames)} files")
    log.info(f"Output: {OUTPUT_FILE}  ({os.path.getsize(OUTPUT_FILE) / 1_048_576:.1f} MB)")
    log.info(f"Errors: {errors}")
    log.info("=" * 70)


if __name__ == "__main__":
    convert_all()

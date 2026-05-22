"""
run_daily.py
------------
ตัวรันรายวัน — เรียกครั้งเดียวต่อวันด้วย cron / Task Scheduler

Usage:
    python run_daily.py
    python run_daily.py --input data/cards_input.csv --output output/snkrdunk_prices.xlsx
"""

from __future__ import annotations

import argparse
import datetime as dt
import logging
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT / "scripts"))

from snkrdunk_scraper import scrape_all
from excel_writer import write_results


def setup_logger(log_dir: Path) -> logging.Logger:
    log_dir.mkdir(parents=True, exist_ok=True)
    today = dt.date.today().isoformat()
    log_file = log_dir / f"scrape_{today}.log"

    logger = logging.getLogger("snkrdunk")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s",
                            datefmt="%H:%M:%S")
    fh = logging.FileHandler(log_file, encoding="utf-8")
    fh.setFormatter(fmt)
    ch = logging.StreamHandler()
    ch.setFormatter(fmt)
    logger.addHandler(fh)
    logger.addHandler(ch)
    return logger


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default=str(ROOT / "data" / "cards_input.csv"))
    ap.add_argument("--output", default=str(ROOT / "output" / "snkrdunk_prices.xlsx"))
    ap.add_argument("--cache", default=str(ROOT / "data" / "id_cache.json"))
    ap.add_argument("--log-dir", default=str(ROOT / "logs"))
    args = ap.parse_args()

    logger = setup_logger(Path(args.log_dir))
    logger.info("=== SNKRDUNK Daily Scrape ===")
    logger.info("input=%s", args.input)
    logger.info("output=%s", args.output)

    results, timing_info = scrape_all(Path(args.input), Path(args.cache), logger)

    ok = sum(1 for r in results if r.status == "ok")
    not_found = sum(1 for r in results if r.status == "not_found")
    err = sum(1 for r in results if r.status == "error")
    logger.info("done: ok=%d not_found=%d error=%d total=%d",
                ok, not_found, err, len(results))

    Path(args.output).parent.mkdir(parents=True, exist_ok=True)
    write_results(Path(args.output), results, timing_info=timing_info)
    logger.info("wrote %s", args.output)


if __name__ == "__main__":
    main()

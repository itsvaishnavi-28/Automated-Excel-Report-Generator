"""
main.py
Entry point for the Automated Excel Report Generator.

Usage:
    python main.py                     # Generate one report immediately
    python main.py --schedule          # Run on schedule (from config.json)
    python main.py --config my.json    # Use a custom config file
"""

import argparse
import logging
import sys
import os

sys.path.insert(0, os.path.dirname(__file__))

from src.config        import load_config
from src.data_generator import build_report_data
from src.report_generator import ExcelReportGenerator
from src.scheduler     import schedule_daily, schedule_weekly, schedule_monthly, start_scheduler
from src.notifier      import EmailNotifier


logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(name)s — %(message)s",
    handlers=[
        logging.StreamHandler(sys.stdout),
        logging.FileHandler("report_generator.log"),
    ]
)
logger = logging.getLogger("main")


def generate_report(cfg: dict) -> str:
    data_cfg = cfg.get("data", {})
    logger.info("Generating report data (%d records)...", data_cfg.get("n_records", 120))
    data = build_report_data(
        n_sales=data_cfg.get("n_records", 120),
        seed=data_cfg.get("seed", 42),
    )

    gen = ExcelReportGenerator(output_dir=cfg.get("output_dir", "reports"))
    path = gen.generate(data)
    logger.info("✅  Report ready: %s", path)

    # Optional email notification
    email_cfg = cfg.get("email", {})
    if email_cfg.get("enabled") and email_cfg.get("recipients"):
        notifier = EmailNotifier(
            smtp_host=email_cfg["smtp_host"],
            smtp_port=email_cfg["smtp_port"],
            username=email_cfg["username"],
            password=email_cfg["password"],
        )
        notifier.send_report(email_cfg["recipients"], path, data.get("period", ""))

    return path


def main():
    parser = argparse.ArgumentParser(description="Automated Excel Report Generator")
    parser.add_argument("--config",   default="config.json", help="Path to config file")
    parser.add_argument("--schedule", action="store_true",   help="Run on schedule")
    args = parser.parse_args()

    cfg = load_config(args.config)

    if args.schedule:
        freq = cfg.get("schedule", {}).get("frequency", "daily")
        at   = cfg.get("schedule", {}).get("time", "08:00")
        day  = cfg.get("schedule", {}).get("day", "monday")
        md   = cfg.get("schedule", {}).get("month_day", 1)

        fn = lambda: generate_report(cfg)

        if freq == "daily":
            schedule_daily(fn, at_time=at)
        elif freq == "weekly":
            schedule_weekly(fn, day=day, at_time=at)
        elif freq == "monthly":
            schedule_monthly(fn, day_of_month=md, at_time=at)
        else:
            logger.warning("Unknown frequency '%s', defaulting to daily.", freq)
            schedule_daily(fn, at_time=at)

        start_scheduler(block=True)
    else:
        generate_report(cfg)


if __name__ == "__main__":
    main()

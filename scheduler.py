"""
scheduler.py
Provides scheduling utilities for automated report generation.
"""

import schedule
import time
import logging
from datetime import datetime

logger = logging.getLogger(__name__)


def run_report_job(generator_fn):
    """Wraps a report-generation callable in error-safe logging."""
    def job():
        logger.info("[%s] Scheduled report job started.", datetime.now().isoformat())
        try:
            path = generator_fn()
            logger.info("Report generated successfully: %s", path)
        except Exception as exc:
            logger.error("Report generation failed: %s", exc, exc_info=True)
    return job


def schedule_daily(generator_fn, at_time="08:00"):
    """Run report every day at a given time (HH:MM)."""
    job = run_report_job(generator_fn)
    schedule.every().day.at(at_time).do(job)
    logger.info("Scheduled DAILY report at %s", at_time)
    return job


def schedule_weekly(generator_fn, day="monday", at_time="08:00"):
    """Run report once a week."""
    job = run_report_job(generator_fn)
    getattr(schedule.every(), day).at(at_time).do(job)
    logger.info("Scheduled WEEKLY report on %s at %s", day, at_time)
    return job


def schedule_monthly(generator_fn, day_of_month=1, at_time="08:00"):
    """Approximate monthly scheduling (runs daily, executes on matching day)."""
    def monthly_guard():
        if datetime.now().day == day_of_month:
            run_report_job(generator_fn)()

    schedule.every().day.at(at_time).do(monthly_guard)
    logger.info("Scheduled MONTHLY report on day %s at %s", day_of_month, at_time)


def start_scheduler(block=True):
    """Start the schedule loop. Pass block=False to run in a thread."""
    if block:
        logger.info("Scheduler running. Press Ctrl+C to stop.")
        while True:
            schedule.run_pending()
            time.sleep(30)
    else:
        import threading
        def _loop():
            while True:
                schedule.run_pending()
                time.sleep(30)
        t = threading.Thread(target=_loop, daemon=True)
        t.start()
        logger.info("Scheduler started in background thread.")
        return t

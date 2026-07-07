"""
config.py
Loads and validates configuration from config.json or environment variables.
"""

import os
import json
import logging

logger = logging.getLogger(__name__)

DEFAULTS = {
    "output_dir":    "reports",
    "report_prefix": "Excel_Report",
    "schedule": {
        "frequency": "daily",
        "time":       "08:00",
        "day":        "monday",
        "month_day":  1
    },
    "email": {
        "enabled":   False,
        "smtp_host": "smtp.gmail.com",
        "smtp_port": 587,
        "username":  "",
        "password":  "",
        "recipients":[]
    },
    "data": {
        "source":    "generated",
        "n_records": 120,
        "seed":      42
    }
}


def load_config(path: str = "config.json") -> dict:
    cfg = dict(DEFAULTS)
    if os.path.exists(path):
        with open(path) as f:
            user_cfg = json.load(f)
        _deep_merge(cfg, user_cfg)
        logger.info("Config loaded from %s", path)
    else:
        logger.info("No config.json found — using defaults.")

    # Environment variable overrides
    if os.getenv("REPORT_OUTPUT_DIR"):
        cfg["output_dir"] = os.getenv("REPORT_OUTPUT_DIR")
    if os.getenv("SMTP_USER"):
        cfg["email"]["username"] = os.getenv("SMTP_USER")
    if os.getenv("SMTP_PASS"):
        cfg["email"]["password"] = os.getenv("SMTP_PASS")
    return cfg


def _deep_merge(base: dict, override: dict):
    for k, v in override.items():
        if isinstance(v, dict) and isinstance(base.get(k), dict):
            _deep_merge(base[k], v)
        else:
            base[k] = v

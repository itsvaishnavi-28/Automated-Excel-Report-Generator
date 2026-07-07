"""
tests/test_report.py
Unit tests for the Automated Excel Report Generator.
"""

import sys, os
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

import pytest
from src.data_generator  import generate_sales, generate_monthly_summary, build_report_data
from src.report_generator import ExcelReportGenerator
from src.config           import load_config


# ── Data Generator Tests ────────────────────────────────────────────────────

def test_generate_sales_count():
    sales = generate_sales(50, seed=1)
    assert len(sales) == 50


def test_generate_sales_fields():
    sales = generate_sales(5, seed=2)
    required = {"order_id","date","salesperson","region","product",
                "qty","unit_price","discount","revenue","status"}
    for s in sales:
        assert required.issubset(s.keys()), f"Missing fields: {required - s.keys()}"


def test_revenue_is_positive():
    sales = generate_sales(30, seed=3)
    for s in sales:
        assert s["revenue"] >= 0, "Revenue must be non-negative"


def test_monthly_summary_months():
    sales   = generate_sales(200, seed=10)
    monthly = generate_monthly_summary(sales)
    assert len(monthly) > 0
    for m in monthly:
        assert "month" in m and "revenue" in m and "units" in m


def test_build_report_data_keys():
    data = build_report_data(50, 99)
    for key in ("kpis","monthly_summary","sales","products","regions","targets"):
        assert key in data, f"Missing key: {key}"


# ── Report Generator Tests ───────────────────────────────────────────────────

def test_report_file_created(tmp_path):
    data = build_report_data(30, seed=7)
    gen  = ExcelReportGenerator(output_dir=str(tmp_path))
    path = gen.generate(data, filename="test_report.xlsx")
    assert os.path.exists(path), "Report file was not created"
    assert path.endswith(".xlsx")


def test_report_file_nonzero(tmp_path):
    data = build_report_data(20, seed=8)
    gen  = ExcelReportGenerator(output_dir=str(tmp_path))
    path = gen.generate(data)
    assert os.path.getsize(path) > 10_000, "Report file seems too small"


# ── Config Tests ─────────────────────────────────────────────────────────────

def test_default_config():
    cfg = load_config("nonexistent_path.json")
    assert cfg["output_dir"] == "reports"
    assert cfg["schedule"]["frequency"] == "daily"
    assert cfg["email"]["enabled"] is False


if __name__ == "__main__":
    pytest.main([__file__, "-v"])

# 📊 Automated Excel Report Generator

A Python automation project that generates professional, multi-sheet Excel reports
with charts, KPI dashboards, and conditional formatting — on demand or on a schedule.

Repository: https://github.com/itsvaishnavi-28/Automated-Excel-Report-Generator
Profile: https://github.com/itsvaishnavi-28

---

## 1. Brief Introduction

The **Automated Excel Report Generator** is a Python-based automation tool that
eliminates the manual effort of creating business Excel reports. It pulls or simulates
business data, processes it, and produces a fully-formatted, multi-sheet `.xlsx` file
complete with charts, KPI cards, conditional formatting, and Excel formulas — then
optionally emails it to stakeholders on a schedule.

---

## 2. Problem Statement & Overview

### Problem Statement
Business analysts and managers spend hours each week manually compiling Excel reports
from raw data. This process is:
- **Error-prone** — manual copy-paste mistakes are common.
- **Time-consuming** — repetitive formatting and formula writing.
- **Inconsistent** — report layouts differ across team members.
- **Delayed** — reports are often published late.

### Overview
This project automates the entire pipeline:

```
Raw Data  →  Data Processing  →  Excel Generation  →  Email Delivery
   ↑               ↑                    ↑                   ↑
(CSV/DB/  (Aggregation,       (openpyxl: sheets,    (SMTP: attach
 simulated) KPIs, summaries)   charts, styles)       & send)
```

**Key outcomes:**
- Zero manual formatting effort.
- Consistent, professional output every run.
- Scheduled delivery to stakeholders automatically.

---

## 3. Tools & Technologies

| Category          | Tool / Library         | Purpose                                 |
|-------------------|------------------------|-----------------------------------------|
| Language          | Python 3.10+           | Core automation language                |
| Excel Engine      | openpyxl 3.1+          | Create / style / chart Excel files      |
| Data Processing   | Python stdlib          | Aggregation, KPI calculation            |
| Scheduling        | schedule 1.2+          | Daily / weekly / monthly job scheduling |
| Email             | smtplib (stdlib)       | SMTP email with attachments             |
| Configuration     | json / os.environ      | Config file + env-var overrides         |
| Testing           | pytest 8+              | Unit & integration tests                |
| Logging           | logging (stdlib)       | Structured log output + log file        |

---

## 4. Sub-Module Descriptions

### 4.1 `src/data_generator.py` — Data Layer
Generates or ingests business data. In this project it simulates 120 realistic sales
records with products, regions, salespersons, discounts, and statuses, then computes:
- Monthly revenue summaries with growth rates.
- Product-level aggregations with profit margins.
- Regional breakdowns with targets and achievement ratios.
- Top-level KPIs (Total Revenue, Units Sold, AOV, Net Profit, Customer Count, Return Rate).

### 4.2 `src/report_generator.py` — Excel Engine
The core module. `ExcelReportGenerator` builds six sheets:

| Sheet               | Contents                                                       |
|---------------------|----------------------------------------------------------------|
| Executive Summary   | KPI cards, monthly table with Excel SUM/AVERAGE formulas       |
| Sales Data          | 120-row transaction table, auto-filter, colour-coded status    |
| Product Analysis    | Ranked product table by revenue                               |
| Regional Breakdown  | Region vs target with Excel formula for achieved %             |
| Charts              | Line chart (trend), Bar chart (products), Pie chart (share)   |
| KPI Dashboard       | Achieved vs Target cards with formula-driven % achieved        |

All numeric columns use **Excel formulas** (not Python-computed hardcodes) so the
workbook remains dynamic.

### 4.3 `src/scheduler.py` — Job Scheduler
Wraps the `schedule` library to support:
- `schedule_daily(fn, at_time)` — runs at a fixed time every day.
- `schedule_weekly(fn, day, at_time)` — runs on a chosen weekday.
- `schedule_monthly(fn, day_of_month, at_time)` — runs on a day each month.
- `start_scheduler(block)` — starts the polling loop (blocking or in a background thread).

### 4.4 `src/notifier.py` — Email Delivery
`EmailNotifier` uses `smtplib` to:
- Compose an HTML email with a branded body.
- Attach the generated `.xlsx` file.
- Send it to one or more recipients via SMTP (TLS supported).

### 4.5 `src/config.py` — Configuration Management
- Loads `config.json` with `_deep_merge` to override only specified keys.
- Falls back to safe defaults for every missing key.
- Supports environment variable overrides (`REPORT_OUTPUT_DIR`, `SMTP_USER`, `SMTP_PASS`).

### 4.6 `main.py` — Orchestrator
CLI entry point:
- `python main.py` → generates one report immediately.
- `python main.py --schedule` → reads schedule config and starts the scheduler loop.
- `python main.py --config custom.json` → uses a custom config path.

---

## 5. Project Flow

```
main.py
  │
  ├── load_config()           ← config.py
  │
  ├── build_report_data()     ← data_generator.py
  │     ├── generate_sales()
  │     ├── generate_monthly_summary()
  │     ├── generate_product_summary()
  │     └── generate_regional_summary()
  │
  ├── ExcelReportGenerator.generate()   ← report_generator.py
  │     ├── _build_summary_sheet()
  │     ├── _build_sales_sheet()
  │     ├── _build_product_sheet()
  │     ├── _build_regional_sheet()
  │     ├── _build_charts_sheet()
  │     └── _build_kpi_dashboard()
  │
  ├── (optional) EmailNotifier.send_report()   ← notifier.py
  │
  └── (optional) start_scheduler()            ← scheduler.py
```

---

## 6. Conclusion & Expected Output

### Expected Output
Running `python main.py` produces an Excel file in the `reports/` folder:

```
reports/
└── Excel_Report_20241215_080000.xlsx
    ├── Sheet 1 – Executive Summary  (KPI cards + monthly table)
    ├── Sheet 2 – Sales Data         (120 rows, auto-filter, conditional colour)
    ├── Sheet 3 – Product Analysis   (ranked, margin %)
    ├── Sheet 4 – Regional Breakdown (targets vs actuals)
    ├── Sheet 5 – Charts             (Line, Bar, Pie)
    └── Sheet 6 – KPI Dashboard      (achieved vs target cards)
```

### Conclusion
This project demonstrates how Python automation can replace hours of manual Excel work
with a single command. The modular architecture makes it easy to swap the data source
(e.g. connect to a real database or CSV), adjust the schedule, and extend with new
report sheets — all without changing the core logic.

---

## Quick Start

```bash
# Clone from the GitHub repository
git clone https://github.com/itsvaishnavi-28/Automated-Excel-Report-Generator.git

# 1. Install dependencies
pip install -r requirements.txt

# 2. Generate a report immediately
python main.py

# 3. Run on schedule (daily at 08:00 by default)
python main.py --schedule

# 4. Run tests
pytest tests/ -v
```

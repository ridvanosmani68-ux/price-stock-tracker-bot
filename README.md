# Price & Stock Tracker Bot

A Python automation script that monitors product prices and stock availability across e-commerce websites, records price history in SQLite and CSV, generates a multi-sheet Excel report with charts, and supports optional alerts via Telegram or Email.

## Features
- **Automated Price & Stock Monitoring:** Tracks product prices, currencies, and stock availability at configurable intervals.
- **Historical Data Storage:** Stores historical snapshots in SQLite and CSV, and keeps the latest product state in JSON.
- **Excel Reporting with Charts:** Generates a structured Excel workbook with **Summary**, **History**, and **Charts** sheets.
- **Optional Alerts:** Supports notifications via Telegram Bot and SMTP Email when configured.

## Project Structure
- `app.py` — Main tracker script, scraper, storage handler, and Excel/alert generator.
- `price_report.xlsx` — Generated Excel report (`Summary`, `History`, `Charts`).
- `price_history.csv` — Historical price log in CSV format.
- `price_history.db` — SQLite database storing historical checks.
- `state.json` — Latest state per tracked product.
- `requirements.txt` — Python package dependencies.
- `README.md` — Project overview and setup guide.

## Installation
1. Open a terminal inside the project folder:
   ```bash
   cd pric-stock-tracker-telegram
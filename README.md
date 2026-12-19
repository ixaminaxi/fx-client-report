# FX Client Report

A Python script that pulls live GBP exchange rates, measures how volatile each currency is, and ranks a sample set of clients by FX risk, so a bank's FX desk can see which clients to contact first. It outputs a formatted Excel report.

## What it does
1. Pulls the last 30 days of GBP exchange rates (USD, EUR, JPY, CHF, AUD) from the Frankfurter REST API (free, no key needed)
2. Calculates the daily % change and volatility (standard deviation of daily changes) for each currency
3. Ranks a sample list of clients by priority score (exposure multiplied by volatility)
4. Writes a formatted Excel report with two sheets and auto-fitted columns

## How to run
```bash
pip install -r requirements.txt
python fx_report.py
```

## Output
`fx_client_report.xlsx` with two sheets: **Client priority** (clients ranked highest risk first) and **Currency volatility** (daily volatility % per currency).

## Built with
Python, pandas, requests, openpyxl. The exploratory notebook is in `notebooks/`.

## Notes and limitations
- The client data is made up sample data, not real clients
- The priority score is simplified: exposure (GBP millions) x volatility
- It uses about 21 to 22 trading days of data, which is a small sample, so the volatility figures are indicative only

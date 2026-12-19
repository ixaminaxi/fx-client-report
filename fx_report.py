from datetime import date, timedelta
import requests
import pandas as pd

# Fetch the last month of GBP rates from the Frankfurter API
end = date.today()
start = end - timedelta(days=30)
url = f"https://api.frankfurter.dev/v1/{start}..{end}"
params = {"base": "GBP", "symbols": "USD,EUR,JPY,CHF,AUD"}

response = requests.get(url, params=params, timeout=30)
response.raise_for_status()
data = response.json()

rates = pd.DataFrame.from_dict(data["rates"], orient="index")
rates.index = pd.to_datetime(rates.index)
rates.index.name = "date"

# Daily % change per currency, then volatility (std dev) as the risk measure
daily_change = rates.pct_change() * 100
daily_change = daily_change.dropna()

volatility = daily_change.std()
volatility = volatility.sort_values(ascending=False)

# Made up client data: each client has 0ne currency and an exposure in GBP millions
clients = pd.DataFrame({
    "client": ["Client A", "Client B", "Client C", 
               "Client D", "Client E", "Client F", 
               "Client G", "Client H", "Client I",
               "Client J"],
    "currency": ["USD", "JPY", "EUR", "AUD", "CHF", 
                 "USD", "JPY", "EUR", "CHF", "JPY"],
    "exposure_gbp_m": [12.5, 4.0, 10.5, 5.0, 7.5,
                       90.0, 100.0, 30.0, 1.0, 20.0],
})

# Rank clients by priority score = exposure * volatility
clients["volatility"] = clients["currency"].map(volatility)
clients["priority_score"] = clients["exposure_gbp_m"] * clients["volatility"]
clients = clients.sort_values("priority_score", ascending=False)

# Write both tables to Excel, the auto-fit the columns widths
volatility.name = "daily_volatility_pct"
volatility.index.name = "currency"

with pd.ExcelWriter ("fx_client_report.xlsx") as writer:
    clients.round(3).to_excel(writer, sheet_name="Client priority", index=False)
    volatility.round(3).to_excel(writer, sheet_name="Currency volatility")

from openpyxl import load_workbook

# Widen each column to fits its longest value
wb = load_workbook("fx_client_report.xlsx")

for ws in wb.worksheets:
    for col in ws.columns:
        longest = max(len(str(cell.value)) for cell in col)
        ws.column_dimensions[col[0].column_letter].width= longest + 2


wb.save("fx_client_report.xlsx")


# In[ ]:





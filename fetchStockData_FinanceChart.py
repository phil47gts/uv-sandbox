import requests
import pandas as pd
from bs4 import BeautifulSoup


def get_10y_cagr_financecharts(ticker):
    """
    Fetch 10-year Revenue CAGR from FinanceCharts.com
    Returns CAGR as a float (e.g., 0.0543 for 5.43%)
    """
    url = f"https://www.financecharts.com/stocks/{ticker}/income-statement/revenue-cagr-trend-10"
    headers = {"User-Agent": "Mozilla/5.0"}

    r = requests.get(url, headers=headers)
    if r.status_code != 200:
        return None

    soup = BeautifulSoup(r.text, "html.parser")
    try:
        # FinanceCharts shows CAGR like: "Revenue 10 Year CAGR: 5.43%"
        text = soup.find("div", string=lambda s: s and "CAGR" in s).get_text()
        cagr_str = text.split(":")[-1].strip().replace("%", "")
        return float(cagr_str) / 100
    except Exception:
        return None


def fetch_cagrs(tickers):
    data = []
    for ticker in tickers:
        cagr = get_10y_cagr_financecharts(ticker)
        data.append(
            {"Ticker": ticker, "10Y Revenue CAGR": f"{cagr:.2%}" if cagr else "N/A"})
    return pd.DataFrame(data)


# ✅ Example usage
tickers = ["AAPL", "MSFT", "GOOGL", "AMZN", "NVDA"]
df = fetch_cagrs(tickers)
print(df.to_string(index=False))

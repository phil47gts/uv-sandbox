import ast
import json
import requests
import time


# 🛠️ Replace with your actual values
API_KEY = "4f45bea4-4994-41cc-815d-bcfc7c2698b0"
BASE_URL = "https://api.fiscal.ai/v1"  # or use https://api.tfe.ai if applicable

# Prepare headers
headers = {
    "X-API-KEY": API_KEY,
    "Accept": "application/json"
}


def fiscal_to_json_file(response_data, filename="fiscal_data.json"):
    """
    Cleans and converts Fiscal.ai API responses to proper JSON (Python dict),
    then saves it to a pretty-printed JSON file.

    Args:
        response_data: JSON string, Python dict, or dict-like string (with single quotes).
        filename: Output file name (default: fiscal_data.json)

    Returns:
        Python dict of the cleaned data.
    """
    # 1. Convert to proper Python dict
    if isinstance(response_data, dict):
        data = response_data
    else:
        if isinstance(response_data, bytes):
            response_data = response_data.decode("utf-8")

        try:
            data = json.loads(response_data)  # try direct JSON
        except json.JSONDecodeError:
            # fallback to Python dict-like string
            data = ast.literal_eval(response_data)

    # 2. Save as pretty-printed JSON
    with open(filename, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=4, ensure_ascii=False)

    print(f"✅ Saved cleaned data to '{filename}'")
    return data


tickersTest = ['GOOG', 'MSFT']
tickersExchangeUS = {"GOOG": "NASDAQ", "MSFT": "NASDAQ",
                     "V": "NYSE", "NVDA": "NASDAQ", "EQIX": "NASDAQGS", "KBC": "ENXTBR"}
tickersExchangeTest = {"GOOG": "NASDAQ", "ASML.AS": "ENXTAMS", "BRK-B": "NYSE", "MSFT": "NASDAQ", "EQIX": "NASDAQGS", "FIS": "NYSE", "LOW": "NYSE",
                       "SMSN.IL": "IOB", "EOAN.DE": "XETRA", "V": "NYSE", "TSM": "NYSE", "MRK": "NYSE"}
tickersExchange = {"BABA": "NASDAQ", "GOOG": "NASDAQ", "ASML.AS": "NASDAQ", "BRK-B": "NASDAQ", "EQIX": "NASDAQGS", "FIS": "NYSE", "LOW": "NYSE",
                   "LVMUY": "NASDAQ", "MRK": "NASDAQ", "MSFT": "NASDAQ", "MDLZ": "NASDAQ", "NVDA": "NASDAQ", "RTX": "NYSE", "SMSN.IL": "NASDAQ", "BA": "NYSE", "KO": "NYSE", "V": "NYSE", "TSM": "NASDAQ"}
tickers = ['AIR.PA', 'BABA', 'GOOG', 'ABI.BR', 'ASML.AS', 'BRK-B', 'DIE.BR', 'DTG.DE', 'EOAN.DE', 'EQIX', 'FIS', 'GBLB.BR', 'KBC.BR',
           'LDO.MI', 'LOW', 'LVMUY', 'MRK', 'MSFT', 'MDLZ', 'NVDA', 'RHM.DE', 'RTX', 'SMSN.IL', 'SIE.DE', 'BA', 'KO', 'V', 'SOF.BR', 'NOVO-B.CO', 'TSM']

TICKER_EXCHANGE_MAP = {
    "AAPL": "NASDAQ",
    "GOOG": "NASDAQ",
    "BMW.DE": "XETRA"
}


def get_exchange(ticker):
    return tickersExchangeUS.get(ticker, "NYSE")


period = "annual"

for stock_ticker in tickersExchangeUS:

    # Correct endpoint path
    exchange = get_exchange(stock_ticker)
    print(f"Handling {stock_ticker} on {exchange}")
    url = (
        f"{BASE_URL}/company/financials/income-statement/standardized"
        f"?apiKey={API_KEY}"
        f"&ticker={stock_ticker}"
        f"&exchange={exchange}"
        f"&periodType={period}"
    )
    response = requests.get(url, headers=headers)
    fiscal_to_json_file(response.text, f"data/{stock_ticker}.json")

    # Extract year and revenue
    # for entry in data.get("income-statements", []):
    #    year = entry.get("report_period", entry.get(
    #        "fiscal_year", "").split("-")[0])
    #    revenue = entry.get("revenue")
    #    print(f"{year}: ${revenue:,.0f}")

    time.sleep(3)

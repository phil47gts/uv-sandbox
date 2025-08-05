import requests
from datetime import datetime, timedelta
import pandas as pd

HEADERS = {
    # Use your real email or org domain
    "User-Agent": "MyApp/1.0 (me@example.com)"
}


def get_cik_from_ticker(ticker):
    url = "https://www.sec.gov/files/company_tickers.json"
    resp = requests.get(url, headers=HEADERS)
    resp.raise_for_status()
    data = resp.json()

    for item in data.values():
        if item['ticker'].lower() == ticker.lower():
            cik_str = str(item['cik_str']).zfill(10)
            return cik_str
    raise ValueError(f"CIK not found for ticker: {ticker}")


def fetch_revenue_facts(cik):
    print("CIK:", cik)
    url = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json"
    resp = requests.get(url, headers=HEADERS)
    resp.raise_for_status()
    facts = resp.json().get("facts", {}).get("us-gaap", {})
    # print(facts)
    return facts.get("Revenues") or facts.get("SalesRevenueNet")


def parse_annual_revenues(rev_facts):
    revenues = {}
    for item in rev_facts.get("units", {}).get("USD", []):
        period = item.get("period", {})
        start = period.get("startDate")
        end = period.get("endDate")
        if start and end:
            duration = datetime.fromisoformat(
                end) - datetime.fromisoformat(start)
            if duration.days > 300:  # Approx. annual
                year = datetime.fromisoformat(end).year
                revenues[year] = float(item["value"])
    print(revenues)
    return revenues


def calculate_cagr(revenues):
    sorted_years = sorted(revenues)
    if len(sorted_years) < 2:
        raise ValueError("Not enough revenue data to calculate CAGR.")
    start, end = sorted_years[0], sorted_years[-1]
    initial, final = revenues[start], revenues[end]
    n = end - start
    return ((final / initial) ** (1 / n) - 1) * 100


def fetch_revenue(cik, min_years=2, last_n_years=10):
    headers = {"User-Agent": "youremail@domain.com"}
    url = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik:010d}.json"
    resp = requests.get(url, headers=headers)
    resp.raise_for_status()
    facts = resp.json().get("facts", {}).get("us-gaap", {})

    # ✅ Combineer beide tags
    all_entries = []
    for tag in ("Revenues", "SalesRevenueNet"):
        if tag in facts and "USD" in facts[tag]["units"]:
            all_entries.extend(facts[tag]["units"]["USD"])

    if not all_entries:
        raise ValueError("Geen revenue-data gevonden in SEC API.")

    df = pd.DataFrame(all_entries)
    df = df[df["form"].isin(["10-K", "20-F"])].copy()
    df["end"] = pd.to_datetime(df["end"], errors="coerce")

    # ✅ Bepaal het boekjaar: gebruik eerst 'frame' als beschikbaar
    def fiscal_year(row):
        if isinstance(row.get("frame"), str) and row["frame"][-4:].isdigit():
            return int(row["frame"][-4:])
        return row["end"].year

    df["year"] = df.apply(fiscal_year, axis=1)

    # ✅ Per jaar de hoogste totale revenue nemen
    df = df.sort_values(["year", "val"], ascending=[True, False])
    df = df.drop_duplicates(subset="year", keep="first")

    # ✅ Filter laatste N jaar
    if last_n_years:
        cutoff_year = datetime.today().year - last_n_years
        df = df[df["year"] >= cutoff_year]

    if len(df) < min_years:
        raise ValueError(
            f"Not enough revenue data to calculate CAGR ({len(df)} years found).")

    return df[["year", "val"]].sort_values("year").reset_index(drop=True)


def calc_cagr(df):
    start, end = df["val"].iloc[0], df["val"].iloc[-1]
    n = df["year"].iloc[-1] - df["year"].iloc[0]
    return (end / start) ** (1 / n) - 1


def revenue_cagr_10y(cik):
    df = fetch_revenue(cik, last_n_years=10)
    print("\n📊 Jaarcijfers (FY Revenue):")
    print(df.to_string(index=False))
    return calc_cagr(df)


# ✅ Voorbeeld: Apple (AAPL = CIK 0000320193)
try:
    cagr = revenue_cagr_10y(320193)
    print(f"AAPL 10-jaars revenue CAGR: {cagr:.2%}")
except ValueError as e:
    print(e)

# === Example usage ===
# ticker = "AAPL"
# cik = get_cik_from_ticker(ticker)
# facts = fetch_revenue_facts(cik)
# revenues = parse_annual_revenues(facts)
#
# print("Years of data:", sorted(revenues))
# print("10-Year Revenue CAGR:", f"{calculate_cagr(revenues):.2f}%")

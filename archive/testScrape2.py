
import yfinance as yf
import pandas as pd

# Configurable list of stock tickers
stock_tickers = ['AAPL', 'MSFT', 'GOOGL', 'TSLA', 'AMZN']  

def get_mean_price_target(ticker):
    try:
        stock = yf.Ticker(ticker)
        info = stock.info
        mean_target = info.get('targetMeanPrice')
        return mean_target
    except Exception as e:
        print(f"Error retrieving data for {ticker}: {e}")
        return None

def main():
    data = []

    for ticker in stock_tickers:
        target = get_mean_price_target(ticker)
        data.append({'Ticker': ticker, 'Mean Analyst Price Target': target})

    df = pd.DataFrame(data)
    
    # Export to Excel
    df.to_excel('price_targets.xlsx', index=False)
    print("Results exported to price_targets.xlsx")

if __name__ == "__main__":
    main()
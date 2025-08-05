
import yfinance as yf
import pandas as pd
from datetime import datetime
import time
from openpyxl import Workbook, load_workbook
import os

# Configurable list of stock tickers
#stock_tickers = ['AAPL', 'MSFT', 'GOOGL', 'TSLA', 'AMZN']  
stock_tickers = ['V', 'MSFT']  
# Export to Excel
filename = 'stock_price_targets.xlsx'
sheet_name = 'Data '+ datetime.today().strftime('%Y-%m-%d')

def get_mean_price_target(ticker):
    try:
        stock = yf.Ticker(ticker)
        info = stock.info
        mean_target = info.get('targetMeanPrice')
        return mean_target
    except Exception as e:
        print(f"Error retrieving data for {ticker}: {e}")
        return None

def exportToExcel(data):

    # Write data to Excel
    if os.path.exists(filename):
        wb = load_workbook(filename)
    else:
        wb = Workbook()

    # Remove existing sheet with same name (if any)
    if sheet_name in wb.sheetnames:
        std = wb[sheet_name]
        wb.remove(std)

    ws = wb.create_sheet(title=sheet_name)

    # Write headers
    sheet.append([
        'Ticker', 'Name', 'Current Price',
        'Mean Analyst Price Target',
        '# Analysts',
        'Recommendation'        
        ])

    # Write stock data
    for record in data:
        sheet.append(record)

    wb.save(filename)
    print(f"Data written to {filename}, sheet: '{sheet_name}'")


def fetchTickerData(ticker):
    
    tickerData = []
    stock = yf.Ticker(ticker)
    info = stock.info
    shortName = info.get('shortName', 'N/A')
    print("Handling "+shortName)
    current = info.get('currentPrice', 'N/A')
    mean_target = info.get('targetMeanPrice', 'N/A')
    num_analysts = info.get('numberOfAnalystOpinions', 'N/A')
    rec_key = info.get('recommendationKey', 'N/A')
    tickerData.append((ticker, shortName, current, mean_target, num_analysts, rec_key))
    time.sleep(5)
    return tickerData


def main():
    
    # Fetch data
    data = []
    tickerData = []
    for ticker in stock_tickers:
        tickerData = fetchTickerData(ticker)
        #stock = yf.Ticker(ticker)
        #info = stock.info
        #shortName = info.get('shortName', 'N/A')
        #print("Handling "+shortName)
        #current = info.get('currentPrice', 'N/A')
        #mean_target = info.get('targetMeanPrice', 'N/A')
        #num_analysts = info.get('numberOfAnalystOpinions', 'N/A')
        #rec_key = info.get('recommendationKey', 'N/A')
        #data.append((ticker, shortName, current, mean_target, num_analysts, rec_key))
        data.append(tickerData)
        #time.sleep(5)
    
    exportToExcel( data )
    print("Results exported to "+filename)

if __name__ == "__main__":
    main()
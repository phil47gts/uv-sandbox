import requests
from datetime import datetime
import time
import pandas as pd
import matplotlib.pyplot as plt
from openpyxl import load_workbook
from openpyxl.drawing.image import Image


def fetch_fmp_stock_data(ptickers):
    """Function to fetch the current price and mean analyst price target"""
    data = []
    API_KEY = 'ligpp67G5jYhlYdfDjStHF6Ep5hXBNUN'
    for ticker in ptickers:
        # url = f'https://financialmodelingprep.com/api/v3/quote/{ticker}?apikey={API_KEY}'
        url = f'https://financialmodelingprep.com/api/v3/income-statement/{ticker}?period=quarter&limit=40&apikey={API_KEY}'
        response = requests.get(url)
        fmp_data = response.json()
        for q in fmp_data:
            print(f"Quarter: - Revenue: {q['revenue']}")
            # print(f"Year: {year_data['calendarYear']} - Revenue: {year_data['revenue']}")

        # if fmp_data:
        #    current_price = fmp_data[0]['price']
        #    print(f"Current price of {ticker}: ${current_price}")
        # else:
        #    print(f"No data returned for symbol: {ticker}")

        try:
            data.append({
                'Ticker': ticker,
                #    'Name': short_name,
                # 'Current Price': current_price
                #    'Mean Analyst Price Target': target_mean,
                #    'Nbr Analysts': total_analysts,
                #    'Recommendation': rec_key,
                #    'ROIC': roic
            })
            time.sleep(3)

        except Exception as e:
            print(f"Could not retrieve data for {ticker}: {e}")
            data.append({
                'Ticker': ticker,
                'Current Price': 'N/A',
                'Mean Analyst Price Target': 'N/A'
            })
    return data


def get_fmp_roic(financials):
    report = financials['data'][0]['report']['bs']  # Balance Sheet
    income = financials['data'][0]['report']['ic']  # Income Statement
    # Get values (make sure to handle possible None/missing values)
    ebit = float(next(item['value']
                      for item in income if item['concept'] == 'OperatingIncomeLoss'))
    pretax_income = float(next(item['value'] for item in income if item['concept'] ==
                               'IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest'))
    net_income = float(
        next(item['value'] for item in income if item['concept'] == 'NetIncomeLoss'))
    tax_rate = 1 - (net_income / pretax_income)

    short_term_debt = float(
        next(item['value'] for item in report if item['concept'] == 'ShortTermDebt'))
    long_term_debt = float(
        next(item['value'] for item in report if item['concept'] == 'LongTermDebt'))
    total_equity = float(next(
        item['value'] for item in report if item['concept'] == 'StockholdersEquity'))
    cash = float(next(item['value'] for item in report if item['concept']
                      == 'CashAndCashEquivalentsAtCarryingValue'))

    # Calculate NOPAT and Invested Capital
    nopat = ebit * (1 - tax_rate)
    invested_capital = short_term_debt + long_term_debt + total_equity - cash

    roic = nopat / invested_capital
    print(f"ROIC: {roic:.2%}")
    return roic


# Function to save data and insert chart into Excel file


def save_to_excel(data, p_chart_images, filename):
    # Get current date and time to include in sheet name
    current_datetime = datetime.now().strftime('%y-%m-%d')
    sheet_name = f"{current_datetime}"

    # Create a DataFrame from the fetched data
    df = pd.DataFrame(data)

    # Save stock data to Excel
    with pd.ExcelWriter(filename, engine='openpyxl', mode='a') as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)

    # Load the workbook to insert the images
    workbook = load_workbook(filename)
    sheet = workbook[sheet_name]

    # Add the chart images for each stock to the Excel sheet
    for i, (l_ticker, chart_image) in enumerate(p_chart_images.items()):
        img = Image(chart_image)
        # Adjust placement based on index
        sheet.add_image(img, f'J{i * 25 + 15}')

    # Save the workbook with the images
    workbook.save(filename)


# Function to retrieve all past data from Excel
def retrieve_past_data(filename):
    workbook = load_workbook(filename)
    sheet_names = workbook.sheetnames
    l_past_data = []

    # Extract the data from each sheet
    for sheet_name in sheet_names:
        if sheet_name != "Sheet1":  # Ignore default sheet
            df = pd.read_excel(filename, sheet_name=sheet_name)
            sheet_data = df.to_dict(orient='records')
            # Add a date to each entry to represent the sheet
            for entry in sheet_data:
                entry['Date'] = sheet_name
            l_past_data.append(sheet_data)

    return l_past_data


# Function to generate line plot for each stock
def generate_stock_line_plot(p_current_data, p_past_data, p_stock_ticker, filename):
    # Collect the prices for the current stock
    current_prices = []
    target_prices = []
    dates = []  # Will represent the x-axis (sheet names)

    # Loop through all data to collect current prices and target prices for the stock
    for data in p_past_data:
        for entry in data:
            if entry['Ticker'] == p_stock_ticker:
                current_prices.append(entry['Current Price'])
                target_prices.append(entry['Mean Analyst Price Target'])
                dates.append(entry['Date'])
    for entry in p_current_data:
        if entry['Ticker'] == p_stock_ticker:
            current_prices.append(entry['Current Price'])
            target_prices.append(entry['Mean Analyst Price Target'])
            dates.append(datetime.now().strftime('%y-%m-%d'))

    # Generate a line plot for the stock
    fig, ax = plt.subplots()
    ax.plot(dates, current_prices, label='Current Price',
            marker='o', linestyle='-', color='blue')
    ax.plot(dates, target_prices, label='Analyst Price Target',
            marker='o', linestyle='--', color='orange')

    # Adding labels and title
    # ax.set_xlabel('Time (Sheets)')
    ax.set_ylabel('Price ($)')
    ax.set_title(f'{p_stock_ticker}')
    ax.legend()

    # Save the plot as a PNG file
    plt.tight_layout()
    plt.savefig(filename)
    plt.close()


# List of stocks to fetch data for
tickers = ['GOOG']
# tickers = ['AIR.PA', 'BABA', 'GOOG', 'ABI.BR', 'ASML.AS', 'BRK-B', 'DIE.BR', 'DTG.DE', 'EOAN.DE', 'EQIX', 'FIS', 'GBLB.BR', 'KBC.BR',
# 'LDO.MI', 'LOW', 'LVMUY', 'MRK', 'MSFT', 'MDLZ', 'NVDA', 'RHM.DE', 'RTX', 'SMSN.IL', 'SIE.DE', 'BA', 'KO', 'V', 'SOF.BR', 'NOV.DE', 'TSM']

# Setup client
current_data = fetch_fmp_stock_data(tickers)

# Retrieve past data from the existing Excel file (if any)
# excelFileName = 'price_targets.xlsx'
# past_data = retrieve_past_data(excelFileName)

# Generate line plots for each stock
# chart_images = {}
# for stock_ticker in tickers:
# chart_filename = f'images\\{stock_ticker}_price_target_trends.png'
# generate_stock_line_plot(current_data, past_data,
#                         stock_ticker, chart_filename)
# chart_images[stock_ticker] = chart_filename

# Save data and insert charts into Excel
# save_to_excel(current_data, chart_images, excelFileName)

print("End")

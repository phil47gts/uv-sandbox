import yfinance as yf
import pandas as pd
import numpy as np
from datetime import datetime
import time
import matplotlib.pyplot as plt
from openpyxl import load_workbook
from openpyxl.drawing.image import Image


# Function to fetch the current price and mean analyst price target
def fetch_stock_data(tickers):
    data = []
    for ticker in tickers:
        stock = yf.Ticker(ticker)
        try:
            info = stock.info
            #current_price = stock.history(period="1d")['Close'][0]
            # Fetch mean analyst target price
            shortName = info.get('shortName', 'N/A')
            print("Handling "+shortName)
            current = info.get('currentPrice', 'N/A')
            mean_target = info.get('targetMeanPrice', 'N/A')
            num_analysts = info.get('numberOfAnalystOpinions', 'N/A')
            rec_key = info.get('recommendationKey', 'N/A')
            roic = get_roic(ticker)

            data.append({
                'Ticker': ticker,
                'Name': shortName,
                'Current Price': current,
                'Mean Analyst Price Target': mean_target,
                'Nbr Analysts': num_analysts,
                'Recommendation': rec_key,
                'ROIC': roic
            })
            # get intrinsic value using DCF
            #fcf = get_fcf(ticker)
            #dcf_value = calculate_dcf(fcf)
            #shares_outstanding = stock.info['sharesOutstanding']
            #intrinsic_value_per_share = intrinsic_value / shares_outstanding            
            #print(f"\nEstimated intrinsic value per share of {ticker} : ${intrinsic_value_per_share:.2f} ")
            #value, current_price = intrinsic_value(ticker)
            #print(f"Intrinsic value per share: ${value}")
            #print(f"Current price: ${current_price}")

            time.sleep(3)
    
        except Exception as e:
            print(f"Could not retrieve data for {ticker}: {e}")
            data.append({
                'Ticker': ticker,
                'Current Price': 'N/A',
                'Mean Analyst Price Target': 'N/A'
            })
    return data

def get_roic(ticker_symbol):
    ticker = yf.Ticker(ticker_symbol)
    income_stmt = ticker.financials
    balance_sheet = ticker.balance_sheet

    def get_value(df, key):
        try:
            return df.loc[key].iloc[0]
        except (KeyError, IndexError, AttributeError):
            return None

    ebit = get_value(income_stmt, 'EBIT')
    ebt = get_value(income_stmt, 'Earnings Before Tax')  # EBT
    net_income = get_value(income_stmt, 'Net Income')
    tax_expense = get_value(income_stmt, 'Income Tax Expense')

    if ebit is None or ebt is None or ebt == 0:
        print(f"Missing key EBIT or EBT data for {ticker_symbol}.")
        return None

    # Estimate tax rate
    if tax_expense is not None:
        tax_rate = tax_expense / ebt
    elif net_income is not None:
        tax_rate = 1 - (net_income / ebt)
    else:
        print(f"Missing both tax expense and net income for {ticker_symbol}. Cannot estimate tax rate.")
        return None

    # NOPAT = EBIT * (1 - tax rate)
    nopat = ebit * (1 - tax_rate)

    # Invested Capital = Debt + Equity - Cash
    short_term_debt = get_value(balance_sheet, 'Short Long Term Debt') or 0
    long_term_debt = get_value(balance_sheet, 'Long Term Debt') or 0
    total_equity = get_value(balance_sheet, 'Total Stockholder Equity') or 0
    cash = get_value(balance_sheet, 'Cash') or 0

    total_debt = short_term_debt + long_term_debt
    invested_capital = total_debt + total_equity - cash

    if invested_capital == 0:
        print(f"Invested capital is zero for {ticker_symbol}. Cannot compute ROIC.")
        return None

    roic = nopat / invested_capital
    print(f"{ticker_symbol} ROIC: {roic:.2%}")
    return roic

def get_fcf(ticker, years=5):
    stock = yf.Ticker(ticker)
    cashflow = stock.cashflow
    if cashflow.empty:
        raise ValueError("No cash flow data available for this stock.")

    # Convert to millions and reverse columns (to get in chronological order)
    fcf = (cashflow.loc['Total Cash From Operating Activities'] -
           cashflow.loc['Capital Expenditures']).iloc[::-1][:years]
    fcf = fcf.dropna() / 1e6
    return fcf

def calculate_dcf(fcf_values, growth_rate=0.05, discount_rate=0.10, terminal_growth=0.02):
    fcf_last = fcf_values[-1]
    future_fcfs = []

    # Project FCFs for the next 5 years
    for i in range(1, 6):
        projected_fcf = fcf_last * ((1 + growth_rate) ** i)
        discounted_fcf = projected_fcf / ((1 + discount_rate) ** i)
        future_fcfs.append(discounted_fcf)

    # Calculate terminal value
    terminal_value = (future_fcfs[-1] * (1 + terminal_growth)) / (discount_rate - terminal_growth)
    discounted_terminal = terminal_value / ((1 + discount_rate) ** 5)

    total_value = sum(future_fcfs) + discounted_terminal
    return total_value

def get_stock_data(ticker):
    stock = yf.Ticker(ticker)
    info = stock.info
    return {
        'current_price': info.get('currentPrice', 0),
        'free_cash_flow': info.get('freeCashflow', 0),
        'growth_rate': 0.10,  # Schatting jaarlijkse FCF-groei (10%)
        'discount_rate': 0.08,  # Kortingvoet (8%)
        'years': 5  # Tijdshorizon voor DCF
    }

def calculate_dcf(fcf, growth_rate, discount_rate, years):
    dcf = 0
    for i in range(1, years + 1):
        projected_fcf = fcf * ((1 + growth_rate) ** i)
        discounted_fcf = projected_fcf / ((1 + discount_rate) ** i)
        dcf += discounted_fcf
    return dcf

def intrinsic_value(ticker):
    data = get_stock_data(ticker)
    dcf_value = calculate_dcf(data['free_cash_flow'], data['growth_rate'], data['discount_rate'], data['years'])
    return round(dcf_value, 2), data['current_price']

# Function to save data and insert chart into Excel file
def save_to_excel(data, chart_images, filename):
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
    for i, (stock_ticker, chart_image) in enumerate(chart_images.items()):
        img = Image(chart_image)
        sheet.add_image(img, f'J{i * 25 + 15}')  # Adjust placement based on index

    # Save the workbook with the images
    workbook.save(filename)


# Function to retrieve all past data from Excel
def retrieve_past_data(filename):
    workbook = load_workbook(filename)
    sheet_names = workbook.sheetnames
    past_data = []

    # Extract the data from each sheet
    for sheet_name in sheet_names:
        if sheet_name != "Sheet1":  # Ignore default sheet
            df = pd.read_excel(filename, sheet_name=sheet_name)
            sheet_data = df.to_dict(orient='records')
            # Add a date to each entry to represent the sheet
            for entry in sheet_data:
                entry['Date'] = sheet_name
            past_data.append(sheet_data)

    return past_data


# Function to generate line plot for each stock
def generate_stock_line_plot(current_data, past_data, stock_ticker, filename):
    # Collect the prices for the current stock
    current_prices = []
    target_prices = []
    dates = []  # Will represent the x-axis (sheet names)

    # Loop through all data to collect current prices and target prices for the stock
    for data in past_data:
        for entry in data:
            if entry['Ticker'] == stock_ticker:
                current_prices.append(entry['Current Price'])
                target_prices.append(entry['Mean Analyst Price Target'])
                dates.append(entry['Date'])
    for entry in current_data:
        if entry['Ticker'] == stock_ticker:
            current_prices.append(entry['Current Price'])
            target_prices.append(entry['Mean Analyst Price Target'])
            dates.append(datetime.now().strftime('%y-%m-%d'))

    # Generate a line plot for the stock
    fig, ax = plt.subplots()
    ax.plot(dates, current_prices, label='Current Price', marker='o', linestyle='-', color='blue')
    ax.plot(dates, target_prices, label='Analyst Price Target', marker='o', linestyle='--', color='orange')

    # Adding labels and title
    #ax.set_xlabel('Time (Sheets)')
    ax.set_ylabel('Price ($)')
    ax.set_title(f'{stock_ticker}')
    ax.legend()

    # Save the plot as a PNG file
    plt.tight_layout()
    plt.savefig(filename)
    plt.close()



# List of stocks to fetch data for
#tickers = ['AIR.PA','BABA','GOOG','ABI.BR' ]
tickers = ['AIR.PA','BABA','GOOG','ABI.BR','ASML.AS','BRK-B','DIE.BR','DTG.DE','EOAN.DE','EQIX','FIS','GBLB.BR','KBC.BR','LDO.MI','LOW','LVMUY','MRK','MSFT','MDLZ','NVDA','RHM.DE','RTX','SMSN.IL','SIE.DE','BA','KO','V','SOF.BR','NOV.DE', 'TSM' ]

# Fetch current stock data
current_data = fetch_stock_data(tickers)

# Retrieve past data from the existing Excel file (if any)
excelFileName='price_targets.xlsx'
past_data = retrieve_past_data(excelFileName)

# Generate line plots for each stock
chart_images = {}
for stock_ticker in tickers:
    chart_filename = f'images\\{stock_ticker}_price_target_trends.png'
    generate_stock_line_plot(current_data, past_data, stock_ticker, chart_filename)
    chart_images[stock_ticker] = chart_filename

# Save data and insert charts into Excel
save_to_excel(current_data, chart_images,excelFileName)


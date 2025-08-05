from datetime import datetime
import time
import yfinance as yf
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from openpyxl import load_workbook
from openpyxl.drawing.image import Image
from openpyxl.styles import PatternFill
from openpyxl.styles.colors import Color


def fetch_yf_stock_data(ptickers):
    """Function to fetch the current price and mean analyst price target"""
    data = []
    for ticker in ptickers:
        stock = yf.Ticker(ticker)
        try:
            info = stock.info
            financials = stock.financials
            # print(financials.transpose().to_excel("aapl_financials_sheet.xlsx"))
            income_stmt = stock.income_stmt
            # print(income_stmt.transpose().to_excel("aapl_income_stmt_sheet.xlsx"))
            balance_sheet = stock.balance_sheet
            # print(balance_sheet.transpose().to_excel("aapl_balance_sheet.xlsx"))
            cash_flow = stock.cash_flow
            # print(cash_flow.transpose().to_excel("aapl_cashflow_sheet.xlsx"))

            short_name = info.get('shortName', 'N/A')
            print("Handling "+short_name)
            current = info.get('currentPrice', 'N/A')
            mean_target = info.get('targetMeanPrice', 'N/A')
            num_analysts = info.get('numberOfAnalystOpinions', 'N/A')
            rec_key = info.get('recommendationKey', 'N/A')
            roic = get_yf_roic(ticker, income_stmt, balance_sheet)
            gross_margin = get_yf_gross_margin(ticker, financials)
            rev_cagr = get_yf_3yr_cagr(ticker, income_stmt)
            profit_margin = get_yf_profit_margin(ticker, financials)
            debt_to_fcf = get_yf_debt_to_fcf(ticker, balance_sheet, cash_flow)
            profit_quality = get_yf_profit_quality(
                ticker, income_stmt, cash_flow)

            data.append({
                'Ticker': ticker,
                'Name               ': short_name,
                'Curr Price': round(current, 2),
                '1yr Price Trgt': round(mean_target, 2),
                'Nbr Anlsts': num_analysts,
                'Recomm': rec_key,
                'ROIC %': roic,
                'Grss Mrgn %': gross_margin,
                'Prft Mrgn %': profit_margin,
                'Prft Qual %': profit_quality,
                '3yr Rev CAGR %': rev_cagr,
                # '3yr Profit CAGR %': profit_cagr,
                'Debt/FCF': debt_to_fcf
            })
            # get intrinsic value using DCF
            # fcf = get_fcf(ticker)
            # dcf_value = calculate_dcf(fcf)
            # shares_outstanding = stock.info['sharesOutstanding']
            # intrinsic_value_per_share = intrinsic_value / shares_outstanding
            # print(f"\nEstimated intrinsic value per share of {ticker} : ${intrinsic_value_per_share:.2f} ")
            # value, current_price = intrinsic_value(ticker)
            # print(f"Intrinsic value per share: ${value}")
            # print(f"Current price: ${current_price}")

            time.sleep(3)

        except Exception as e:
            print(f"Could not retrieve data for {ticker}: {e}")
            data.append({
                'Ticker': ticker,
                'Curr Price': round(current, 2),
                '1yr Price Trgt': round(mean_target, 2)
            })
    return data


def get_value(df, key):
    try:
        value = df.loc[key].iloc[0]
        # print(f"{key} = {format_large_number(value)}")
        return value
    except (KeyError, IndexError, AttributeError):
        print(f"Error obtaining {key} !!!!!!")
        return None


def get_yf_roic(p_ticker_symbol, income_stmt, balance_sheet):
    try:
        # NOPAT = EBIT * (1 - tax rate)
        ebit = get_value(income_stmt, 'EBIT')
        tax_provision = get_value(income_stmt, 'Tax Provision')
        pretax_income = get_value(income_stmt, 'Pretax Income')
        tax_rate = tax_provision / pretax_income
        # print(f"Tax rate = {tax_rate:.2%}")
        nopat = ebit * (1 - tax_rate)
        # print(f"NOPAT = {format_large_number(nopat)}")

        # Invested Capital = Debt + Equity - Cash
        total_debt = get_value(balance_sheet, 'Total Debt') or 0
        total_equity = get_value(balance_sheet, 'Stockholders Equity') or 0
        cash = get_value(balance_sheet, 'Cash And Cash Equivalents') or 0
        invested_capital = total_debt + total_equity - cash
        # print(f"Invested capital = {format_large_number(invested_capital)}")

        roic = nopat / invested_capital
        print(f"{p_ticker_symbol} ROIC: {roic:.2%}")
        return round(roic * 100, 2)
    except Exception as e:
        print(f"Could not retrieve ROIC for {p_ticker_symbol}: {e}")
        return None


def get_yf_debt_to_fcf(p_ticker_symbol, balance_sheet, cash_flow):
    """debt_to_fcf = total_debt / fcf"""
    try:
        total_debt = get_value(balance_sheet, 'Total Debt') or 0
        fcf = get_value(cash_flow, 'Free Cash Flow') or 0
        debt_to_fcf = total_debt / fcf
        print(f"{p_ticker_symbol} debt/FCF: {debt_to_fcf:.2}")
        return round(debt_to_fcf, 2)
    except Exception as e:
        print(f"Could not retrieve Debt/FCF for {p_ticker_symbol}: {e}")
        return None


def get_yf_profit_quality(p_ticker_symbol, income_stmt, cash_flow):
    """profit_quality = fcf / net_profit"""
    try:
        net_profit = get_value(income_stmt, 'Net Income') or 0
        fcf = get_value(cash_flow, 'Free Cash Flow') or 0
        profit_quality = fcf / net_profit
        print(f"{p_ticker_symbol} profit quality: {profit_quality:.2%}")
        return round(profit_quality * 100, 2)
    except Exception as e:
        print(f"Could not retrieve Profit quality for {p_ticker_symbol}: {e}")
        return None


def get_yf_gross_margin(p_ticker_symbol, financials):
    """gross margin = gross profit / revenue"""
    try:
        gross_profit = get_value(financials, 'Gross Profit')
        revenue = get_value(financials, 'Total Revenue')
        gross_margin = gross_profit / revenue
        print(f"{p_ticker_symbol} Gross Margin: {gross_margin:.2%}")
        return round(gross_margin * 100, 2)
    except Exception as e:
        print(f"Could not retrieve Gross margin for {p_ticker_symbol}: {e}")
        return None


def get_yf_profit_margin(p_ticker_symbol, financials):
    """profit margin = Net Income ÷ Revenue"""
    try:
        net_income = get_value(financials, 'Net Income')
        revenue = get_value(financials, 'Total Revenue')
        profit_margin = net_income / revenue
        print(f"{p_ticker_symbol} Profit Margin: {profit_margin:.2%}")
        return round(profit_margin * 100, 2)
    except Exception as e:
        print(f"Could not retrieve Debt/FCF for {p_ticker_symbol}: {e}")
        return None


def get_yf_3yr_cagr(p_ticker_symbol, income_stmt):
    """rev_cagr = (rev_end / rev_start) ** (1 / years) - 1"""
    try:
        revenue = income_stmt.loc["Total Revenue"]
        # Drop NaNs and keep at least 4 years (3-year growth needs 4 data points)
        revenue = revenue.dropna()
        # print("Revenue")
        # print(revenue.transpose())
        if len(revenue) < 4:
            raise ValueError(
                "Not enough years of revenue data to calculate 3-year CAGR")

        # Get most recent and 3-years-ago revenue
        rev_start = np.atleast_1d(revenue.iloc[-1])[0]
        rev_end = np.atleast_1d(revenue.iloc[-4])[0]
        # print(f"Revenue start:{format_large_number(rev_start)}")
        # print(f"Revenue end:{format_large_number(rev_end)}")

        if rev_start > 0 and rev_end > 0:
            # Calculate CAGR
            years = 3
            rev_cagr = (rev_end / rev_start) ** (1 / years) - 1
            print(f"{p_ticker_symbol} 3-Year Revenue CAGR: {rev_cagr:.2%}")
            return round(rev_cagr * 100, 2)
        else:
            print("Could not calculate 3-Year Revenue CAGR")
            return None
    except Exception as e:
        print(
            f"Could not calculate 3-Year Revenue CAGR for {p_ticker_symbol}: {e}")
        return None


def format_large_number(n):
    if n >= 1_000_000_000_000:
        return f"{n / 1_000_000_000_000:.2f}T"
    elif n >= 1_000_000_000:
        return f"{n / 1_000_000_000:.2f}B"
    elif n >= 1_000_000:
        return f"{n / 1_000_000:.2f}M"
    elif n >= 1_000:
        return f"{n / 1_000:.2f}K"
    else:
        return str(n)


def get_fcf(ticker, years=5):
    """function calulating the FCF"""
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
    terminal_value = (
        future_fcfs[-1] * (1 + terminal_growth)) / (discount_rate - terminal_growth)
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


def calculate_dcf2(fcf, growth_rate, discount_rate, years):
    dcf = 0
    for i in range(1, years + 1):
        projected_fcf = fcf * ((1 + growth_rate) ** i)
        discounted_fcf = projected_fcf / ((1 + discount_rate) ** i)
        dcf += discounted_fcf
    return dcf


def intrinsic_value(ticker):
    data = get_stock_data(ticker)
    dcf_value = calculate_dcf(
        data['free_cash_flow'], data['growth_rate'], data['discount_rate'], data['years'])
    return round(dcf_value, 2), data['current_price']


def save_to_excel(data, p_chart_images, filename):
    """Function to save data and insert chart into Excel file"""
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

    # Set column widths based on the length of the header text
    header_row = sheet[1]
    for cell in header_row:
        # Calculate column width based on the length of the header text (add some padding)
        col_length = len(str(cell.value)) + 2  # Adding 2 for padding space
        sheet.column_dimensions[cell.column_letter].width = col_length

    # Define limits per column
    upper_limits = {
        'G': 15,  # ROIC
        'H': 50,  # gross margin
        'I': 10,  # profit margin
        'J': 80,  # profit quality
        'K': 8,  # 3yr cagr
        'L': 9  # debt/FCF
    }
    lower_limits = {
        'G': 8,  # ROIC
        'H': 30,  # gross margin
        'I': 5,  # profit margin
        'J': 60,  # profit quality
        'K': 4,  # 3yr cagr
        'L': 5  # debt/FCF
    }
    direction = {
        'G': 'moreIsBetter',  # ROIC
        'H': 'moreIsBetter',  # gross margin
        'I': 'moreIsBetter',  # profit margin
        'J': 'moreIsBetter',  # profit quality
        'K': 'moreIsBetter',  # 3yr cagr
        'L': 'lessIsBetter'  # debt/FCF
    }

    # Define fill colors (you can adjust the color codes as needed)
    green_fill = PatternFill(patternType='solid', fgColor=Color(rgb='90EE90'))
    red_fill = PatternFill(patternType='solid', fgColor=Color(rgb='FF7F7F'))
    yellow_fill = PatternFill(patternType='solid', fgColor=Color(rgb='FFFFE0'))

    # Iterate through cells and apply color depending on value
    for row in sheet.iter_rows(min_row=2, max_row=sheet.max_row, min_col=7, max_col=12):
        for cell in row:
            if cell.value is not None:
                if cell.value > upper_limits[cell.column_letter]:
                    if direction[cell.column_letter] == 'moreIsBetter':
                        cell.fill = green_fill
                    else:
                        cell.fill = red_fill
                elif cell.value < lower_limits[cell.column_letter]:
                    if direction[cell.column_letter] == 'moreIsBetter':
                        cell.fill = red_fill
                    else:
                        cell.fill = green_fill
                else:
                    cell.fill = yellow_fill

    # Add the chart images for each stock to the Excel sheet
    for i, (l_ticker, chart_image) in enumerate(p_chart_images.items()):
        img = Image(chart_image)
        # Adjust placement based on index
        sheet.add_image(img, f'O{i * 25 + 15}')

    # Save the workbook with the images
    workbook.save(filename)


# Function to retrieve all past data from Excel
def retrieve_past_data(filename):
    workbook = load_workbook(filename)
    sheet_names = workbook.sheetnames
    l_past_data = []

    # Extract the data from each sheet
    for sheet_name in sheet_names:
        if sheet_name != "base data":  # Ignore base data sheet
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
                current_prices.append(entry['Curr Price'])
                target_prices.append(entry['1yr Price Trgt'])
                dates.append(entry['Date'])
    for entry in p_current_data:
        if entry['Ticker'] == p_stock_ticker:
            current_prices.append(entry['Curr Price'])
            target_prices.append(entry['1yr Price Trgt'])
            dates.append(datetime.now().strftime('%y-%m-%d'))

    # Generate a line plot for the stock
    fig, ax = plt.subplots()
    ax.plot(dates, current_prices, label='Curr Price',
            marker='o', linestyle='-', color='blue')
    ax.plot(dates, target_prices, label='1yr Price Trgt',
            marker='o', linestyle='--', color='orange')

    # Adding labels and title
    # ax.set_xlabel('Time (Sheets)')
    ax.set_ylabel('Price ($)')
    ax.set_title(f'{stock_ticker}')
    ax.legend()

    # Save the plot as a PNG file
    plt.tight_layout()
    plt.savefig(filename)
    plt.close()


# List of stocks to fetch data for
tickersTest = ['AIR.PA', 'GOOG']
tickersTest2 = ['GOOG', 'EOAN.DE', 'BRK-B', 'KBC.BR', 'SOF.BR']
tickers = ['AIR.PA', 'BABA', 'GOOG', 'ABI.BR', 'ASML.AS', 'BRK-B', 'DIE.BR', 'DTG.DE', 'EOAN.DE', 'EQIX', 'FIS', 'GBLB.BR', 'KBC.BR',
           'LDO.MI', 'LOW', 'LVMUY', 'MRK', 'MSFT', 'MDLZ', 'NVDA', 'RHM.DE', 'RTX', 'SMSN.IL', 'SIE.DE', 'BA', 'KO', 'V', 'SOF.BR', 'NOVO-B.CO', 'TSM']


# Set display options
pd.set_option("display.max_rows", None)
pd.set_option("display.max_columns", None)
pd.set_option("display.width", None)
pd.set_option("display.max_colwidth", None)

# Fetch current stock data
current_data = fetch_yf_stock_data(tickersTest2)

# Retrieve past data from the existing Excel file (if any)
excelFileName = 'price_targets.xlsx'
past_data = retrieve_past_data(excelFileName)

# Generate line plots for each stock
chart_images = {}
for stock_ticker in tickers:
    chart_filename = f'images\\{stock_ticker}_price_target_trends.png'
    generate_stock_line_plot(current_data, past_data,
                             stock_ticker, chart_filename)
    chart_images[stock_ticker] = chart_filename

# Save data and insert charts into Excel
save_to_excel(current_data, chart_images, excelFileName)

print("End")

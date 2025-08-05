from datetime import datetime
import time
import yfinance as yf
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from openpyxl import load_workbook
from openpyxl.drawing.image import Image
from openpyxl.styles import PatternFill, Alignment
from openpyxl.styles.colors import Color

BASE_DATA = "base data"
FIRST_COLOURED_COLUMN = 7
LAST_COLOURED_COLUMN = 22
DEFAULT_COLUMN_SIZE = 8
TESTMODE = False

# Define all specs (size, limits, ...) per column
colSpecs = [
    {'Col': 'A', 'Sz': 10 },                                            # Ticker 
    {'Col': 'B', 'Sz': 35 },                                            # Name 
    # Valuation
    {'Col': 'C', 'Sz': 8 },                                             # Curr Price			
    {'Col': 'D', 'Sz': 10 },                                            # 1yr Price Trgt
    {'Col': 'E', 'Sz': 8 },                                             # Nbr Anlsts 
    {'Col': 'F', 'Sz': 10 },                                            # Recomm 
    {'Col': 'G', 'Sz': 8, 'Up': 30, 'Low': 10, 'Dir': 'moreIsBetter'},  # delta 
    {'Col': 'H', 'Sz': 8, 'Up': 15, 'Low': 8, 'Dir': 'lessIsBetter'},   # P/E ratio
    {'Col': 'I', 'Sz': 8, 'Up': 1.2, 'Low': 0.9, 'Dir': 'lessIsBetter'},# PEG ratio
    {'Col': 'J', 'Sz': 8, 'Up': 15, 'Low': 8, 'Dir': 'moreIsBetter'},   # 3 yr avg ROIC 
    # Profitability
    {'Col': 'K', 'Sz': 8, 'Up': 50, 'Low': 30, 'Dir': 'moreIsBetter'},  # gross margin
    {'Col': 'L', 'Sz': 8, 'Up': 10, 'Low': 5, 'Dir': 'moreIsBetter'},   # profit margin
    {'Col': 'M', 'Sz': 8, 'Up': 80, 'Low': 60, 'Dir': 'moreIsBetter'},  # profit quality
    # Balance sheet health
    {'Col': 'N', 'Sz': 10, 'Up': 9, 'Low': 5, 'Dir': 'lessIsBetter'},   # debt/FCF
    {'Col': 'O', 'Sz': 10, 'Up': 5, 'Low': 2, 'Dir': 'moreIsBetter'},   # interest coverage
    # Capital intensity
    {'Col': 'P', 'Sz': 12, 'Up': 25, 'Low': 5, 'Dir': 'lessIsBetter'},  # maintCapEx / sales
    {'Col': 'Q', 'Sz': 12, 'Up': 50, 'Low': 25, 'Dir': 'lessIsBetter'}, # maintCapEx / operating CF
    # Historical growth
    {'Col': 'R', 'Sz': 8, 'Up': 8, 'Low': 4, 'Dir': 'moreIsBetter'},    # 3yr cagr
    {'Col': 'S', 'Sz': 8, 'Up': 7, 'Low': 4, 'Dir': 'moreIsBetter'},    # 10yr rev cagr
    {'Col': 'T', 'Sz': 8, 'Up': 9, 'Low': 5, 'Dir': 'moreIsBetter'},    # 10yr EPS cagr
    # Capital allocation
    {'Col': 'U', 'Sz': 8, 'Up': 15, 'Low': 8, 'Dir': 'moreIsBetter'},   # 5yr avg ROIC
    {'Col': 'V', 'Sz': 8, 'Up': 20, 'Low': 10, 'Dir': 'moreIsBetter'}   # 5yr avg ROCE
]


def fetch_yf_stock_data(ptickers):
    """Function to fetch the current price and mean analyst price target"""
    data = []
    # append the 2nd header line + an extra blank line
    data.append({ 'Ticker': '', 'Name': '', 
        'Curr Price': 'Valuation', '1yr Price Trgt': '', 'Nbr Anlsts': '', 'Recomm': '', 'Delta': '', 'P/E': '', 'PEG': '', 'ROIC %': '',
        'Grss Mrgn %': 'Profitability', 'Prft Mrgn %': '', 'Prft Qual %': '', 
        'Debt/FCF': 'Balance Sheet Health', 'Interest Coverage': '',
        'MaintCapEx / Sales' : 'Capital Intensity','MaintCapEx / Oper CF' : '',
        '3yr Rev CAGR %': 'Historical growth', '10y Rev CAGR':'', '10y EPS CAGR':'', 
        '5y avg ROIC':'Capital allocation', '5y avg ROCE':''        
        })
    data.append({ 'Ticker': '', 'Name': '', 
        'Curr Price': '', '1yr Price Trgt': '', 'Nbr Anlsts': '', 'Recomm': '', 'Delta': '', 'P/E': '', 'PEG': '', 'ROIC %': '',
        'Grss Mrgn %': '', 'Prft Mrgn %': '', 'Prft Qual %': '', 
        'Debt/FCF': '', 'Interest Coverage': '',
        'MaintCapEx / Sales' : '', 'MaintCapEx / Oper CF' : '',
        '3yr Rev CAGR %': '', '10y Rev CAGR':'', '10y EPS CAGR':'', 
        '5y avg ROIC':'', '5y avg ROCE':''        
        })
    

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
            pe_ratio = info.get("trailingPE", None)
            peg_ratio = info.get("pegRatio", None)
            roic = get_yf_roic(ticker, income_stmt, balance_sheet)
            gross_margin = get_yf_gross_margin(ticker, financials)
            rev_cagr = get_yf_3yr_cagr(ticker, income_stmt)
            profit_margin = get_yf_profit_margin(ticker, financials)
            debt_to_fcf = get_yf_debt_to_fcf(ticker, balance_sheet, cash_flow)
            profit_quality = get_yf_profit_quality(
                ticker, income_stmt, cash_flow)
            interest_coverage = get_interest_coverage(ticker, income_stmt)
            maintCapex_to_operCF = get_maintCapex_to_operCF(ticker, cash_flow)
            maintCapex_to_sales = get_maintCapex_to_sales(ticker, income_stmt, cash_flow)

            data.append({
                'Ticker': ticker,
                'Name': short_name,
                'Curr Price': round(current, 2),
                '1yr Price Trgt': round(mean_target, 2),
                'Nbr Anlsts': num_analysts,
                'Recomm': rec_key,
                'Delta': round(((mean_target-current)/current)*100, 2),
                'P/E': pe_ratio,
                'PEG': peg_ratio,
                'ROIC %': roic,
                'Grss Mrgn %': gross_margin,
                'Prft Mrgn %': profit_margin,
                'Prft Qual %': profit_quality,
                'Debt/FCF': debt_to_fcf,
                'Interest Coverage': interest_coverage,
                'MaintCapEx / Sales': maintCapex_to_sales,
                'MaintCapEx / Oper CF': maintCapex_to_operCF,
                '3yr Rev CAGR %': rev_cagr
            })

            time.sleep(2)

        except Exception as e:
            print(f"Could not retrieve data for {ticker}: {e}")
            return None
    return data


def add_basedata_metrics(pData, pExcelFileName):
    df = pd.read_excel(pExcelFileName, BASE_DATA)
    base_data = df.to_dict(orient='records')
    for brow in base_data:
        for row in pData:
            if (row["Ticker"] == brow["Ticker"]):
                row["10y Rev CAGR"] = round(brow["10y Rev CAGR"] * 100, 2)
                row["10y EPS CAGR"] = round(brow["10y EPS CAGR"] * 100, 2)
                row["5y avg ROIC"] = round(brow["5y avg ROIC"] * 100, 2)
                row["5y avg ROCE"] = round(brow["5y avg ROCE"] * 100, 2)
    return pData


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

def get_interest_coverage(p_ticker_symbol, income_stmt):
    try:
        # interest coverage = (EBIT + interest income) / interest expense
        ebit = get_value(income_stmt, 'EBIT')
        int_income = get_value(income_stmt, 'Interest Income')
        int_expense = get_value(income_stmt, 'Interest Expense')
        int_cov = (ebit+int_income) / int_expense
        print(f"{p_ticker_symbol} Interest coverage: {int_cov:.2}")
        return round(int_cov,2)
    except Exception as e:
        print(f"Could not retrieve Interest coverage for {p_ticker_symbol}: {e}")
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

def get_maintCapex_to_operCF(p_ticker_symbol, cash_flow):
    """maintCapex_to_operCF = maint_capex / oper_cf"""
    try:
        # Maintenance CapEx is not directly reported in YahooFinance, but D&A can be used as a guesstimate for it
        maint_capex = get_value(cash_flow, 'Depreciation Amortization Depletion') or 0
        if maint_capex == 0:
            print(f"{p_ticker_symbol} Maintenance CapEx is zero, cannot calculate maintCapex/operCF.")
            return None
        oper_cf = get_value(cash_flow, 'Operating Cash Flow') or 0
        maintCapex_to_operCF = maint_capex / oper_cf  
        print(f"{p_ticker_symbol} maintCapex/operCF: {maintCapex_to_operCF:.2%}")
        return round(maintCapex_to_operCF*100, 2)
    except Exception as e:
        print(f"Could not retrieve maintCapex/operCF for {p_ticker_symbol}: {e}")
        return None

def get_maintCapex_to_sales(p_ticker_symbol, income_stmt, cash_flow):
    """maintCapex_to_sales = maint_capex / sales"""
    try:
        # Maintenance CapEx is not directly reported in YahooFinance, but D&A can be used as a guesstimate for it
        maint_capex = get_value(cash_flow, 'Depreciation Amortization Depletion') or 0
        if maint_capex == 0:
            print(f"{p_ticker_symbol} Maintenance CapEx is zero, cannot calculate maintCapex/sales.")
            return None
        sales = get_value(income_stmt, 'Total Revenue')
        maintCapex_to_sales = maint_capex / sales
        print(f"{p_ticker_symbol} maintCapex/sales: {maintCapex_to_sales:.2%}")
        return round(maintCapex_to_sales*100, 2)
    except Exception as e:
        print(f"Could not retrieve maintCapex/sales for {p_ticker_symbol}: {e}")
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


def save_to_excel(data, p_chart_images, filename):
    """Function to save data and insert chart into Excel file"""
    # Get current date and time to include in sheet name
    if TESTMODE:
        current_datetime = datetime.now().strftime('%y-%m-%d %H.%M.%S')
    else:
        current_datetime = datetime.now().strftime('%y-%m-%d')
    sheet_name = f"{current_datetime}"

    # Create a DataFrame from the fetched data
    df = pd.DataFrame(data)

    # First (extra) header row
    extra_header = pd.DataFrame([{
    'Ticker': 'General',
    'Name': '',
    'Current Price': 'Valuation',
    '1yr Price Target': 'Valuation',
    'Num Analysts': 'Valuation',
    'Recommendation': 'Valuation',
    'ROIC %': 'Profitability',
    'Gross Margin %': 'Profitability',
    'Profit Margin %': 'Profitability',
    'Profit Quality %': 'Profitability',
    '3yr Rev CAGR %': 'Growth',
    'Debt/FCF': 'Leverage'
    }])

    # Concatenate extra header row before main data
    #df_with_header = pd.concat([extra_header, df], ignore_index=True)

    # Save stock data to Excel
    with pd.ExcelWriter(filename, engine='openpyxl', mode='a') as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)

    # Load the workbook to insert the images
    workbook = load_workbook(filename)
    sheet = workbook[sheet_name]
    
    sheet.row_dimensions[1].height = 40
    header_row = sheet[1]
    for spec in colSpecs:
        sheet.column_dimensions[spec['Col']].width = (spec['Sz'])
    for cell in header_row:
        cell.alignment = Alignment(wrap_text=True)
    
    # Define fill colors (you can adjust the color codes as needed)
    green_fill = PatternFill(patternType='solid', fgColor=Color(rgb='90EE90'))
    red_fill = PatternFill(patternType='solid', fgColor=Color(rgb='FF7F7F'))
    yellow_fill = PatternFill(patternType='solid', fgColor=Color(rgb='FFFFE0'))

    # Iterate through cells and apply color depending on value
    for row in sheet.iter_rows(min_row=3, max_row=sheet.max_row, min_col=FIRST_COLOURED_COLUMN, max_col=LAST_COLOURED_COLUMN):
        for cell in row:
            if cell.value is not None:
                limit = next(
                    (lrow for lrow in colSpecs if lrow["Col"] == cell.column_letter), None)
                if cell.value > limit['Up']:
                    if limit['Dir'] == 'lessIsBetter':
                        cell.fill = red_fill
                    else:
                        cell.fill = green_fill
                elif cell.value < limit['Low']:
                    if limit['Dir'] == 'lessIsBetter':
                        cell.fill = green_fill
                    else:
                        cell.fill = red_fill
                else:
                    cell.fill = yellow_fill

    # Add the chart images for each stock to the Excel sheet
    img_sheet = workbook["charts"]
    for i, (l_ticker, chart_image) in enumerate(p_chart_images.items()):
        img = Image(chart_image)
        # Adjust placement based on index
        img_sheet.add_image(img, f'B{i * 25 + 15}')

    # Save the workbook with the images
    workbook.save(filename)


# Function to retrieve all past data from Excel
def retrieve_past_data(filename):
    workbook = load_workbook(filename)
    sheet_names = workbook.sheetnames
    l_past_data = []

    # Extract the data from each sheet
    for sheet_name in sheet_names:
        if sheet_name != BASE_DATA:  # Ignore base data sheet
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

    plt.xticks(rotation=45)  # Rotate x-axis labels for readability
    # Adding labels and title
    ax.set_ylabel('Price ($)')
    ax.set_title(f'{stock_ticker}')
    ax.legend()
    fig.tight_layout()  # Adjust layout to avoid label overlap
    
    # Save the plot as a PNG file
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
if TESTMODE:
    pTickers = tickersTest
else:
    pTickers = tickers
current_data = fetch_yf_stock_data(pTickers)

# Add base data metrics
excelFileName = 'price_targets.xlsx'
current_data = add_basedata_metrics(current_data, excelFileName)

# Retrieve past data from the existing Excel file (if any)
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

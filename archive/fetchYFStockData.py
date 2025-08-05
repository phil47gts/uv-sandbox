import yfinance as yf
import pandas as pd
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

            data.append({
                'Ticker': ticker,
                'Name': shortName,
                'Current Price': current,
                'Mean Analyst Price Target': mean_target,
                'Nbr Analysts': num_analysts,
                'Recommendation': rec_key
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
def generate_stock_line_plot(stock_data, all_data, stock_ticker, filename):
    # Collect the prices for the current stock
    current_prices = []
    target_prices = []
    dates = []  # Will represent the x-axis (sheet names)

    # Loop through all data to collect current prices and target prices for the stock
    for data in all_data:
        for entry in data:
            if entry['Ticker'] == stock_ticker:
                current_prices.append(entry['Current Price'])
                target_prices.append(entry['Mean Analyst Price Target'])
                dates.append(entry['Date'])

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
tickers = ['AIR.PA','BABA','GOOG','ABI.BR','ASML.AS','BRK-B','DIE.BR','DTG.DE','EOAN.DE','EQIX','FIS','GBLB.BR','KBC.BR','LDO.MI','LOW','LVMUY','MRK','MSFT','MDLZ','NVDA','RHM.DE','RTX','SMSN.IL','SIE.DE','BA','KO','V' ]

# Fetch stock data
stock_data = fetch_stock_data(tickers)

# Retrieve past data from the existing Excel file (if any)
excelFileName='price_targets.xlsx'
past_data = retrieve_past_data(excelFileName)

# Generate line plots for each stock
chart_images = {}
for stock_ticker in tickers:
    chart_filename = f'images\\{stock_ticker}_price_target_trends.png'
    generate_stock_line_plot(stock_data, past_data, stock_ticker, chart_filename)
    chart_images[stock_ticker] = chart_filename

# Save data and insert charts into Excel
save_to_excel(stock_data, chart_images,excelFileName)


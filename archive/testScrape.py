
import requests
#from bs4 import BeautifulSoup
import yfinance as yf
import pandas as pd
import time

headers = {'user-agent':'Mozilla/5.0 \
            (Windows NT 10.0; Win64; x64) \
            AppleWebKit/537.36 (KHTML, like Gecko) \
            Chrome/84.0.4147.105 Safari/537.36'}
            
urls = [
    'https://finance.yahoo.com/quote/ASML.AS/'
    ]         

all=[]
for url in urls:
    print("Now scraping")
    print(url)
    page = requests.get(url,headers=headers)
    try:
        #soup = BeautifulSoup(page.content, 'html.parser')
        msft = yf.Ticker('MSFT')
        print( msft.analyst_price_targets.values)
        #company = soup.find('h1', {'class': 'usph14Head displaySmall'}).text
        #target = soup.find('section', {'data-testid': 'analyst-pricedata-card'}).text
        #price = soup.find('span', {'class': 'price yf-1i34qte'}).text
        #change = soup.find('div', {'class': 'uht141Day bodyBaseHeavy contentNegative'}).text
        #volume=soup.find('table', {'class': 'tb10Table col l5'}).find_all('td')[1].text
        #x=[company,price,change,volume]
        
        #x=[price]
        #all.append(x)
        
        #nimbus-app > section > section > section > article > div:nth-child(2) > section > div > section:nth-child(4) > div > div > div.priceContainer.average.yf-1i34qte > div.label.average.yf-1i34qte.avgNearHigh > span.price.yf-1i34qte
        
    except AttributeError:
      print("Change the Element id")
    # Wait for a short time to avoid rate limiting
    print('A little pause...')
    time.sleep(10)
    
# This code is modified by Susobhan Akhuli    
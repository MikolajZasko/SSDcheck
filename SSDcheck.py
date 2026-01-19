from bs4 import BeautifulSoup
import requests
from datetime import date
import openpyxl
import time

prices = {}

# Time measurment
# timeStarted = time.monotonic()

# Get website from  morele.net
#
# Get the HTML file with "get" function, and pass it to BeautifulSoup to read it
moreleUrl = ("https://www.morele.net/dysk-zewnetrzny-ssd-samsung-t7-portable-1tb-czerwony-mu-pc1t0r-ww-6745841/")
moreleRequest = requests.get(moreleUrl)
moreleHtml = BeautifulSoup(moreleRequest.text, "html.parser")

# Find the price for morele.net
moreleprice = moreleHtml.find(["div"], class_ = "product-price").text

# Add price from morele
prices.update({'Morele.net': moreleprice})


# Ceneo link list
redSSDUrl = 'https://www.ceneo.pl/93735380'
blueSSDUrl = 'https://www.ceneo.pl/93735378#tab=spec'
greySSDUrl = 'https://www.ceneo.pl/93735379'
ceneoLinks = [redSSDUrl, blueSSDUrl, greySSDUrl]

# Get all 3 ceneo prices
ceneoPrices = []
for link in ceneoLinks:
    request = requests.get(link)
    website = BeautifulSoup(request.text, 'html.parser')
    # Find the price
    price = website.find(["div"], class_ = "product-offer-summary").text
    ceneoPrices.append(price)


# Keys for dictionary
ceneoKeys = ['Ceneo-red', 'Ceneo-blue', 'Ceneo-grey']
# Number for iteration
i = 0
for key in ceneoKeys:
    # Updating price + key into dictionary
    prices.update({key:ceneoPrices[i]})
    i+=1

# Pull out just the numbers
#
# Create enpty list for final int only prices eg. 5050
finalPriceList = []

# Get just the numbers from prices
for price in prices.values():
    # Look for any comas in which we aren't interested in and delete them, this way we also delete any pennies
    if ',' in price:
        indexOfComa = price.find(',')
        price = price[0:indexOfComa]
    # Check every single symbol in price and delete it if it's not a number
    for symbol in price:
        if symbol.isnumeric() != True:
            price = price.replace(symbol, '')
    finalPriceList.append(price)

# Time measurment and result check
# timeFinished = time.monotonic()
# print(timeFinished-timeStarted)
# print(finalPriceList)


# Put all of our info into and excel file
#
# Open the excel file
workbook = openpyxl.load_workbook('C:\\Users\\Szejker12\\Desktop\\mini projects\\my projects\\SSD-price\\SSD-price.xlsx')

# Select the default sheet
worksheet = workbook.active 

# Get today's date
today = date.today()

# Add the values
a = 0
for name in prices:
    worksheet.append([name, finalPriceList[a], today])
    a+=1

# Save and close the excel file
workbook.save('C:\\Users\\Szejker12\\Desktop\\mini projects\\my projects\\SSD-price\\SSD-price.xlsx')
workbook.close()



from bs4 import BeautifulSoup
import requests,openpyxl
excel=openpyxl.Workbook()
sheet=excel.active
sheet.title="books"
sheet.append(["Title","Author","Price","Offer"])

try:
    response=requests.get("https://www.bookchor.com/store/37/used-books")
    soup=BeautifulSoup(response.text,'html.parser')
    #print(soup)
    books = soup.find("div", class_="product-listing-row").find_all("div", class_="product-item")

    for book in books:
        print(book)
        Title = book.find("div", class_="product-item-info").h3.a.get_text(strip=True)
        Author = book.find("div", class_="product-item-info").p.get_text(strip=True)
        Price = book.find("div", class_="product-price").span.get_text(strip=True)
        Offer = book.find("div", class_="product-price").code.get_text(strip=True)

        #print( Title,Author,Price,Offer)
        sheet.append([Title,Author,Price,Offer])

except Exception as e:
    print(e)
excel.save("books.xlsz")





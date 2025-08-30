from selenium import webdriver
from selenium_stealth import stealth
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
import time
import xlsxwriter as excel
import requests
from bs4 import BeautifulSoup
import fake_useragent

user = fake_useragent.UserAgent().random
headers = {"user-agent": user}


workbook = excel.Workbook(r"C:\Users\ИЛЬЯ-ПК1\Desktop\oxlift_1.xlsx")
page2 = workbook.add_worksheet("kfork")
page2.set_column("A:A", 5)    # номер(row_id)
page2.set_column("B:B", 70)   # название
page2.set_column("C:C", 20)   # ссылка
# page2.set_column("D:D", 20)   # изображение
page2.set_column("D:D", 10)   # грузоподъемность
page2.set_column("E:E", 10)   # высота подъема
page2.set_column("F:F", 10)   # цена
page2.set_column("G:G", 20)   # собственный вес
page2.set_column("H:H", 10)   #
row = 0

page_ = 1

number = 0

links = [f"https://kfork.ru/vilochnye-pogruzchiki/chl-heli/?page={page_}",]
         #"https://kfork.ru/skladskaya-tekhnika/shtabelery/chl-heli/",
         #"https://kfork.ru/skladskaya-tekhnika/elektrotelezhki/chl-heli/",
         #"https://kfork.ru/skladskaya-tekhnika/reach-trucks/chl-heli/"]

def parcer2(link):
    page_ = 1
    global number
    while page_ < 3:
        response = requests.get(link, headers=headers).text
        soup = BeautifulSoup(response, "lxml")
        cards = soup.find("div", class_="product-thumbs product-list row thumb").find_all("div", class_="product-thumb-wrapper col-xl-3 col-lg-3 col-md-6 col-sm-12 col-12")
        for card in cards:
            number += 1
            print(str(number) + ")")

            href = "https://kfork.ru" + card.find("a", class_="product-thumb-name").get("href")
            print(href)

            try:
                price = card.find("span", class_="compare-price nowrap").text.replace("₽", "").strip()
                print(price)
            except:
                print("нет данных 'price")

            load_capacity = card.find_all("div", class_="product-thumb-feature-value")[1].text[0:-3]
            print(load_capacity)

            lifting_height = card.find_all("div", class_="product-thumb-feature-value")[2].text
            print(lifting_height)

            print("\n")
        page_ += 1

for link in links:
    parcer2(link)
    page_ += 1

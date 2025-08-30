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
page1 = workbook.add_worksheet("oxlift")
page1.set_column("A:A", 5)    # номер(row_id)
page1.set_column("B:B", 70)   # название
page1.set_column("C:C", 20)   # ссылка
page1.set_column("D:D", 10)   # грузоподъемность
page1.set_column("E:E", 10)   # высота подъема
page1.set_column("F:F", 10)   # цена

number = 0

links = ["https://oxlift.ru/catalog/ruchnye-gidravlicheskie-telezhki/?PAGEN_1=",
         "https://oxlift.ru/catalog/shtabelery/?PAGEN_1=",
         "https://oxlift.ru/catalog/samokhodnye-elektricheskie-telezhki/",
         "https://oxlift.ru/catalog/kliningovoe-oborudovanie/"]

def parcer(url):
    global number
    row = 0
    column = 0
    page_ = 1
    if url == "https://oxlift.ru/catalog/ruchnye-gidravlicheskie-telezhki/?PAGEN_1=":
        page_range = 2
    elif url == "https://oxlift.ru/catalog/shtabelery/?PAGEN_1=":
        page_range = 3
    else:
        page_range = 1

    while page_ <= page_range:
        time.sleep(2)
        if url == "https://oxlift.ru/catalog/ruchnye-gidravlicheskie-telezhki/?PAGEN_1=":
            url += str(page_)
        elif url == "https://oxlift.ru/catalog/shtabelery/?PAGEN_1=":
            url += str(page_)

        response = requests.get(url, headers=headers).text
        soup = BeautifulSoup(response, "lxml")
        cards = soup.find("div", class_="catalog-items__cols").find_all("div", class_="catalog-items__col")
        for card in cards:
            number += 1
            print(str(number) + ")")
            page1.write(row, column, number)

            name = card.find("a", class_="catalog-plate__name").text.strip()
            print(name)
            page1.write(row, column+1, name)

            href = "https://oxlift.ru" + card.find("a", class_="catalog-plate__name").get("href")
            print(href)
            page1.write(row, column+2, href)
            try:
                load_capacity = card.find_all("div", class_="catalog-plate__param")[0].find("span", class_="catalog-plate__param-value").text.replace("кг", "")
                print(load_capacity)
                page1.write(row, column+3, load_capacity)
            except:
                print("нет данных load_capacity")
                page1.write(row, column+3, "~")
            try:
                lifting_height = card.find_all("div", class_="catalog-plate__param")[1].find("span", class_="catalog-plate__param-value").text.replace("мм", "")
                print(lifting_height)
                page1.write(row, column+4, lifting_height)
            except:
                print("нет данных 'lifting_height'")
                page1.write(row, column+4, "~")
            try:
                price = card.find("span", class_="catalog-plate__current-price js-price").text.strip()
                print(price)
                page1.write(row, column+5, price)
            except:
                print("нет данных 'price'")
                page1.write(row, column+5, "~")
            row += 1
            print("\n")
        page_ += 1
        url = url[0:-1]


for link in links:
    parcer(link)


page2 = workbook.add_worksheet("kfork")
page2.set_column("A:A", 5)    # номер(row_id)
page2.set_column("B:B", 70)   # название
page2.set_column("C:C", 20)   # ссылка
page2.set_column("D:D", 10)   # грузоподъемность
page2.set_column("E:E", 10)   # высота подъема
page2.set_column("F:F", 10)   # цена

links2 = ["https://kfork.ru/vilochnye-pogruzchiki/chl-heli/?page=",
          "https://kfork.ru/skladskaya-tekhnika/shtabelery/chl-heli/",
          "https://kfork.ru/skladskaya-tekhnika/elektrotelezhki/chl-heli/",
          "https://kfork.ru/skladskaya-tekhnika/reach-trucks/chl-heli/"]

def parcer2(url):
    global number
    row = 0
    column = 0
    page_ = 1
    page_range = 0
    if url == "https://kfork.ru/vilochnye-pogruzchiki/chl-heli/?page=":
        page_range = 2
    elif url == "https://kfork.ru/skladskaya-tekhnika/shtabelery/chl-heli/":
        page_range = 1
    elif url == "https://kfork.ru/skladskaya-tekhnika/elektrotelezhki/chl-heli/":
        page_range = 1
    elif url == "https://kfork.ru/skladskaya-tekhnika/reach-trucks/chl-heli/":
        page_range = 1

    while page_ <= page_range:
        time.sleep(2)
        if url == "https://kfork.ru/vilochnye-pogruzchiki/chl-heli/?page=":
            url += str(page_)
        response = requests.get(url, headers=headers).text
        soup = BeautifulSoup(response, "lxml")
        cards = soup.find("div", class_="product-thumbs product-list row thumb").find_all("div", class_="product-thumb-wrapper col-xl-3 col-lg-3 col-md-6 col-sm-12 col-12")
        for card in cards:
            number += 1
            print(str(number) + ")")
            page2.write(row, column, number)

            name = card.find("div", class_="h4").find("span").text
            print(name)
            page2.write(row, column+1, name)

            href = "https://kfork.ru" + card.find("a", class_="product-thumb-name").get("href")
            print(href)
            page2.write(row, column+2, href)

            try:
                price = card.find("span", class_="compare-price nowrap").text.replace("₽", "").strip()
                print(price)
                page2.write(row, column+5, price)
            except:
                print("нет данных 'price'")
                page2.write(row, column+5, "~")

            load_capacity = card.find_all("div", class_="product-thumb-feature-value")[1].text[0:-3]
            print(load_capacity)
            page2.write(row, column+3, load_capacity)

            lifting_height = card.find_all("div", class_="product-thumb-feature-value")[2].text
            print(lifting_height)
            page2.write(row, column+4, lifting_height)

            print("\n")
            row += 1
        url = url[0:-1]
        page_ += 1


for link in links2:
    parcer2(link)

page3 = workbook.add_worksheet("stravitel")
page3.set_column("A:A", 5)    # номер(row_id)
page3.set_column("B:B", 70)   # название
page3.set_column("C:C", 20)   # ссылка
page3.set_column("D:D", 10)   # грузоподъемность
page3.set_column("E:E", 10)   # высота подъема
page3.set_column("F:F", 10)   # цена

def parcer3():
    column = 0
    dict = {}
    row = 0
    global number
    response = requests.get("https://stravitel.ru/catalog/", headers=headers).text
    soup = BeautifulSoup(response, "lxml")
    catalogs = soup.find_all("div", class_="item_block col-md-6 col-sm-6")

    for catalog in catalogs:
        # 15 категорий
        href = "https://stravitel.ru" + catalog.find("a").get("href")
        response = requests.get(href, headers=headers).text
        soup = BeautifulSoup(response, "lxml")
        time.sleep(2)
        pages = soup.find("div", class_="nums").find_all("a")[-1].text
        dict.update({href: pages})

    # dict = {'https://stravitel.ru/catalog/gruzopodemnoe_oborudovanie/': '104',
    #         'https://stravitel.ru/catalog/stropy_i_takelazh/': '175',
    #         'https://stravitel.ru/catalog/skladskaya_tekhnika/': '38',
    #         'https://stravitel.ru/catalog/gidravlicheskiy_instrument/': '6',
    #         'https://stravitel.ru/catalog/vesovoe_oborudovanie/': '4',
    #         'https://stravitel.ru/catalog/zapchasti_i_krepleniya_konteynerov/': '2',
    #         'https://stravitel.ru/catalog/platformennye_telezhki/': '17',
    #         'https://stravitel.ru/catalog/tsepi_privodnye/': '15',
    #         'https://stravitel.ru/catalog/stellazhi/': '7',
    #         'https://stravitel.ru/catalog/silovaya_tekhnika/': '11',
    #         'https://stravitel.ru/catalog/stroitelnoe_oborudovanie/': '5',
    #         'https://stravitel.ru/catalog/teplovoe_oborudovanie/': '12',
    #         'https://stravitel.ru/catalog/lovushki_dlya_nasekomykh/': '2',
    #         'https://stravitel.ru/catalog/stanki/': '10',
    #         'https://stravitel.ru/catalog/plastikovye_sistemy_khraneniya/': '9'}

    for k in dict:
        page_ = 1
        v = dict.get(k)
        while page_ <= int(v):
            time.sleep(2)
            k += f"?PAGEN_1={page_}"
            print(k)
            response = requests.get(k, headers=headers).text
            soup = BeautifulSoup(response, "lxml")
            cards = soup.find_all("div", class_="item_block js-notice-block grid-list__item grid-list-border-outer")
            for card in cards:
                number += 1
                print(str(number) + ")")
                page3.write(row, column, number)

                name = card.find("a", class_="dark_link js-notice-block__title").text
                print(name)
                page3.write(row, column+1, name)

                href = "https://stravitel.ru" + card.find("a", class_="dark_link js-notice-block__title").get("href")
                print(href)
                page3.write(row, column+2, href)

                try:
                    price = card.find("div", class_="price").get("data-value")
                    print(price)
                    page3.write(row, column+3, price)
                except:
                    print("нет данных 'price'")
                    page3.write(row, column+3, "~")
                print("\n")
                row += 1
            k = k[0:-9-(len(str(page_)))]
            page_ += 1


parcer3()


page4 = workbook.add_worksheet("gortorgsnab")
page4.set_column("A:A", 5)    # номер(row_id)
page4.set_column("B:B", 70)   # название
page4.set_column("C:C", 20)   # ссылка
page4.set_column("D:D", 20)   # цена
page4.set_column("E:E", 10)   #
page4.set_column("F:F", 10)   #


links = ["https://gortorgsnab.ru/catalog/gidravlicheskie_telezhki/?PAGEN_1=",
         "https://gortorgsnab.ru/catalog/samokhodnye_telezhki/?PAGEN_1=4",
         "https://gortorgsnab.ru/catalog/shtabelyery/?PAGEN_1=10",
         "https://gortorgsnab.ru/catalog/podemnye_stoly/?PAGEN_1=1"]


def parcer4(url):
    global number
    page_ = 0
    row = 0
    column = 0
    page_range = 1
    if url == "https://gortorgsnab.ru/catalog/gidravlicheskie_telezhki/?PAGEN_1=":
        page_range = 3
    elif url == "https://gortorgsnab.ru/catalog/samokhodnye_telezhki/?PAGEN_1=":
        page_range = 4
    elif url == "https://gortorgsnab.ru/catalog/shtabelyery/?PAGEN_1=":
        page_range = 10
    elif url == "https://gortorgsnab.ru/catalog/podemnye_stoly/?PAGEN_1=1":
        page_range = 1
    while page_ <= page_range:
        time.sleep(2)
        url += str(page_)
        response = requests.get(url, headers=headers).text
        soup = BeautifulSoup(response, "lxml")
        cards = soup.find("ul", class_="card__list").find_all("li", class_="celement-new")
        for card in cards:
            number += 1
            print(str(number) + ")")
            page4.write(row, column, number)

            name = card.find("a", class_="celement__name").text
            print(name)
            page4.write(row, column+1, name)

            href = "https://gortorgsnab.ru" + card.find("a", class_="celement__name").get("href")
            print(href)
            page4.write(row, column+3, href)

            price = card.find("div", class_="celement-new__price").text.strip().replace("р.", "")
            print(price)
            page4.write(row, column+4, price)

            # load_capacity = card.find_all("span", class_="celement__char-value")[0].text.strip()
            # print(load_capacity)
            row += 1
            print("\n")
        print(url)
        url = url[0:-1]
        page_ += 1


for link in links:
    parcer4(link)


workbook.close()














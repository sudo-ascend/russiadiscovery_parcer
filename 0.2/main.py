from selenium import webdriver
from selenium_stealth import stealth
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
import time
import xlsxwriter as excel

options = webdriver.ChromeOptions()
options.add_argument("start-maximized")

# options.add_argument("--headless")

options.add_experimental_option("excludeSwitches", ["enable-automation"])
options.add_experimental_option('useAutomationExtension', False)
browser = webdriver.Chrome(options=options)

stealth(browser,
        languages=["en-US", "en"],
        vendor="Google Inc.",
        platform="Win32",
        webgl_vendor="Intel Inc.",
        renderer="Intel Iris OpenGL Engine",
        fix_hairline=True,
        )

url = "https://mynickname.com/ru/generate"
browser.get(url)

data = []

# создание таблицы excel
workbook = excel.Workbook(r"C:\Users\ИЛЬЯ-ПК1\Desktop\DataBase_mynickname_1.xlsx")
page = workbook.add_worksheet("никнеймы")
page.set_column("A:A", 20)
row = 0
column = 0

for i in range(200):
    browser.find_element(By.TAG_NAME, "table").find_element(By.TAG_NAME, "input").click()
    nick = browser.find_element(By.ID, "register").get_attribute("href")[37:]
    data.append(nick)
    page.write(row, column, nick)
    row += 1
    print(str(row) + ")" + nick)


workbook.close()
browser.quit()


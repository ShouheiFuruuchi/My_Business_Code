import time
import csv
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

# ChromeDriverのパス（環境に合わせて変更）
CHROMEDRIVER_PATH = "C:/path/to/chromedriver.exe"

# 対象ブランドの一覧ページ（例：JUNOAHのセール商品）
#LIST_URL = "https://zozo.jp/brand/junoah/goods-sale.html"
LIST_URL = "https://zozo.jp/shop/classicalelf/"
# Chromeオプション設定
options = Options()
options.add_argument('--headless')
options.add_argument('--disable-gpu')
options.add_argument("user-agent=Mozilla/5.0")

driver = webdriver.Chrome()#service=Service(CHROMEDRIVER_PATH), options=options)
wait = WebDriverWait(driver, 10)

def get_product_links(list_url):
    driver.get(list_url)
    time.sleep(3)

    product_elements = driver.find_elements(By.CLASS_NAME, "c-catalog-header__link")#c-catalog-header__link/goodsItemLink
    product_links = [el.get_attribute("href") for el in product_elements if el.get_attribute("href")]
    return product_links

def get_product_data(url):
    driver.get(url)
    try:
        wait.until(EC.presence_of_element_located((By.CLASS_NAME, "contbox")))
        name = driver.find_element(By.CLASS_NAME, "p-goods-information__heading").text.strip()#p-goods-information__heading/goodsTitle
        description = driver.find_element(By.CLASS_NAME, "contbox").text.strip()#contbox/goodsExplainTxt
        return {"name": name, "description": description, "url": url}
    except:
        return None

# 実行処理
all_data = []
product_links = get_product_links(LIST_URL)
print(f"{len(product_links)}件の商品を取得します...")

for link in product_links:
    item = get_product_data(link)
    if item:
        all_data.append(item)
        print(f"✔ {item['name']}\n{item['description']}\n---")

driver.quit()

# （任意）CSVに保存
with open("zozo_products.csv", "w", newline='', encoding="utf-8") as f:
    writer = csv.DictWriter(f, fieldnames=["name", "description", "url"])
    writer.writeheader()
    writer.writerows(all_data)

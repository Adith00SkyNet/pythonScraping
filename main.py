import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.drawing.image import Image as ExcelImage
from urllib.parse import urlparse
from datetime import datetime
import os
import time

# ================= CONFIG =================
STORE_URL = "https://www.sheinindia.in/s/women-195094"

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)",
    "Accept-Language": "en-US,en;q=0.9",
}

# ================= CATEGORY NAME =================
def get_category_name(url):
    path = urlparse(url).path
    parts = path.split("/")
    for i, part in enumerate(parts):
        if part == "_i.html" and i > 0:
            return parts[i - 1].replace("-", "_")
    return "category"

CATEGORY = get_category_name(STORE_URL)
print(f"Category: {CATEGORY}")

# ================= IMAGE DIR =================
IMAGE_DIR = f"images/{CATEGORY}"
os.makedirs(IMAGE_DIR, exist_ok=True)

# ================= MPN SCRAPER =================
def get_mpn(product_url):
    try:
        res = requests.get(product_url, headers=HEADERS, timeout=30)
        if res.status_code != 200:
            return "N/A"

        soup = BeautifulSoup(res.text, "lxml")

        # Primary semantic selector
        mpn_tag = soup.select_one(
            ".ux-labels-values--mpn .ux-labels-values__values-content span"
        )
        if mpn_tag:
            return mpn_tag.get_text(strip=True)

        # Fallback: scan by label
        for row in soup.select(".ux-labels-values"):
            label = row.select_one(".ux-labels-values__labels span")
            if label and label.get_text(strip=True) == "MPN":
                value = row.select_one(".ux-labels-values__values span")
                if value:
                    return value.get_text(strip=True)

        return "N/A"

    except Exception:
        return "N/A"

# ================= SCRAPING =================
products = []
page = 1

while True:
    print(f"\nFetching page {page}...")
    url = f"{STORE_URL}&_ipg=240&_pgn={page}"
    response = requests.get(url, headers=HEADERS, timeout=30)

    if response.status_code != 200:
        print("Request failed")
        break

    soup = BeautifulSoup(response.text, "lxml")
    cards = soup.select("li.s-card")

    print(f"Products found: {len(cards)}")
    if not cards:
        break

    for card in cards:
        # TITLE
        title_tag = card.select_one(".s-card__title span")
        title = title_tag.get_text(strip=True) if title_tag else "N/A"

        # PRICE
        price_tag = card.select_one(".s-card__price")
        price = price_tag.get_text(strip=True) if price_tag else "N/A"

        # PRODUCT URL
        link_tag = card.select_one("a.s-card__link")
        product_url = link_tag["href"].split("?")[0] if link_tag else "N/A"

        # IMAGE
        img_tag = card.select_one("img.s-card__image")
        image_path = None

        if img_tag and img_tag.get("src"):
            img_url = img_tag["src"].replace("s-l500", "s-l1600")
            image_path = f"{IMAGE_DIR}/{len(products) + 1}.jpg"

            try:
                img_data = requests.get(img_url, timeout=20).content
                with open(image_path, "wb") as f:
                    f.write(img_data)
            except:
                image_path = None

        # MPN (from product page)
        mpn = "N/A"
        if product_url != "N/A":
            mpn = get_mpn(product_url)
            time.sleep(0.8)

        products.append({
            "title": title,
            "price": price,
            "mpn": mpn,
            "image": image_path,
            "url": product_url
        })

    page += 1
    time.sleep(1.5)

print(f"\nTotal products scraped: {len(products)}")

# ================= EXCEL EXPORT =================
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
excel_file = f"{CATEGORY}_{timestamp}.xlsx"

wb = Workbook()
ws = wb.active
ws.title = CATEGORY

ws.append(["Image", "Title", "Price", "MPN", "Product URL"])

ws.column_dimensions["A"].width = 20
ws.column_dimensions["B"].width = 55
ws.column_dimensions["C"].width = 15
ws.column_dimensions["D"].width = 25
ws.column_dimensions["E"].width = 70

row = 2

for product in products:
    ws.row_dimensions[row].height = 110

    ws.cell(row=row, column=2, value=product["title"])
    ws.cell(row=row, column=3, value=product["price"])
    ws.cell(row=row, column=4, value=product["mpn"])
    ws.cell(row=row, column=5, value=product["url"])

    if product["image"] and os.path.exists(product["image"]):
        img = ExcelImage(product["image"])
        img.width = 100
        img.height = 100
        ws.add_image(img, f"A{row}")

    row += 1

wb.save(excel_file)

print(f"\nExcel created: {excel_file}")
print("Images + MPN extracted successfully ✅")

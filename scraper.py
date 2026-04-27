import requests
from bs4 import BeautifulSoup
import openpyxl
from datetime import datetime

URL = "https://books.toscrape.com"

def get_books(page_url):
    response = requests.get(page_url)
    response.encoding = "utf-8"
    soup = BeautifulSoup(response.text, "html.parser")

    books = []
    for item in soup.select("article.product_pod"):
        title = item.h3.a["title"]
        price = item.select_one("p.price_color").text.strip().replace("£", "$")
        rating_map = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}
        rating_word = item.p["class"][1]
        rating = rating_map.get(rating_word, 0)
        books.append((title, price, rating))

    return books

def save_to_excel(books):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Книги"

    ws.append(["Название", "Цена", "Рейтинг (из 5)"])

    for row in books:
        ws.append(row)

    # Ширина колонок
    ws.column_dimensions["A"].width = 60
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 15

    filename = f"books_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    wb.save(filename)
    print(f"Сохранено {len(books)} книг в файл: {filename}")

def main():
    all_books = []
    page = 1

    while page <= 3:  # берём первые 3 страницы (60 книг)
        if page == 1:
            url = URL
        else:
            url = f"{URL}/catalogue/page-{page}.html"

        print(f"Парсим страницу {page}...")
        books = get_books(url)
        all_books.extend(books)
        page += 1

    save_to_excel(all_books)

if __name__ == "__main__":
    main()

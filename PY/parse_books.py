import csv
import os
from pathlib import Path

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook


DEFAULT_URL = "https://books.toscrape.com/"
OUTPUT_DIR = Path(__file__).resolve().parent


def fetch_page(url: str) -> BeautifulSoup:
    response = requests.get(url, timeout=30)
    response.raise_for_status()
    return BeautifulSoup(response.text, "lxml")


def extract_books(soup: BeautifulSoup):
    books = []

    for card in soup.select("article.product_pod"):
        title_tag = card.select_one("h3 a")
        price_tag = card.select_one("p.price_color")

        if not title_tag or not price_tag:
            continue

        title = title_tag.get("title") or title_tag.get_text(" ", strip=True)
        price = price_tag.get_text(" ", strip=True)

        books.append({
            "title": title,
            "price": price,
        })

    return books


def save_csv(rows, path: Path):
    with path.open("w", encoding="utf-8", newline="") as file:
        writer = csv.DictWriter(file, fieldnames=["title", "price"])
        writer.writeheader()
        writer.writerows(rows)


def save_xlsx(rows, path: Path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Books"
    sheet.append(["title", "price"])

    for row in rows:
        sheet.append([row["title"], row["price"]])

    workbook.save(path)


def main():
    soup = fetch_page(DEFAULT_URL)
    books = extract_books(soup)

    if not books:
        raise RuntimeError("Не удалось найти карточки товаров на странице.")

    csv_path = OUTPUT_DIR / "books.csv"
    xlsx_path = OUTPUT_DIR / "books.xlsx"

    save_csv(books, csv_path)
    save_xlsx(books, xlsx_path)

    print(f"Собрано {len(books)} записей")
    print(f"CSV: {csv_path}")
    print(f"XLSX: {xlsx_path}")


if __name__ == "__main__":
    main()

"""
Project: Book Price Scraper + Excel Report Generator
------------------------------------------------------
Ye script books.toscrape.com (ek practice website jo scraping allow karti hai)
se book ka naam, price, aur rating scrape karke ek Excel report banati hai.

Real client ke liye tum sirf URL aur CSS selectors badal dete ho -
baaki logic same rehta hai. Isliye ye ek reusable template ban jaata hai.
"""

import requests
from bs4 import BeautifulSoup
import pandas as pd
from datetime import datetime

def scrape_books(pages=2):
    """Multiple pages se book data scrape karta hai."""
    all_books = []

    for page in range(1, pages + 1):
        url = f"https://books.toscrape.com/catalogue/page-{page}.html"
        print(f"Scraping page {page}...")

        response = requests.get(url)
        if response.status_code != 200:
            print(f"Page {page} nahi mili, ruk gaye.")
            break

        soup = BeautifulSoup(response.text, "html.parser")
        books = soup.find_all("article", class_="product_pod")

        for book in books:
            title = book.h3.a["title"]
            price = book.find("p", class_="price_color").text.strip()
            rating_class = book.find("p", class_="star-rating")["class"]
            rating = rating_class[1]  # e.g. "Three", "Four"

            all_books.append({
                "Title": title,
                "Price": price,
                "Rating": rating,
                "Scraped On": datetime.now().strftime("%Y-%m-%d %H:%M")
            })

    return all_books


def clean_price(price_str):
    """Price string se sirf number nikalta hai (e.g. '£51.77' -> 51.77)."""
    return float(price_str.replace("£", "").strip())


def generate_report(data, filename="book_report.xlsx"):
    """Data ko clean karke ek formatted Excel file banata hai."""
    df = pd.DataFrame(data)

    # Price ko number me convert karo taaki sorting/filtering ho sake
    df["Price (GBP)"] = df["Price"].apply(clean_price)
    df = df.drop(columns=["Price"])

    # Price ke hisaab se sort karo (highest first) - ye client ko impress karta hai
    df = df.sort_values(by="Price (GBP)", ascending=False)

    # Excel me save karo
    with pd.ExcelWriter(filename, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Book Report")

        # Column width auto-adjust karo
        worksheet = writer.sheets["Book Report"]
        for i, col in enumerate(df.columns):
            max_len = max(df[col].astype(str).map(len).max(), len(col)) + 2
            worksheet.column_dimensions[chr(65 + i)].width = max_len

    print(f"\nReport ban gayi: {filename}")
    print(f"Total books scraped: {len(df)}")


if __name__ == "__main__":
    data = scrape_books(pages=2)
    generate_report(data)

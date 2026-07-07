# 📊 Book Price Scraper & Excel Report Generator

A Python automation tool that scrapes product data from an e-commerce site and generates a clean, formatted Excel report — useful for price monitoring, competitor analysis, and inventory tracking.

## What it does
- Scrapes book titles, prices, and ratings from multiple pages of a website
- Cleans and structures raw scraped data
- Generates an auto-formatted Excel report, sorted by price
- Fully customizable for any e-commerce site (just update the URL and selectors)

## Tech Stack
- **Python** – core scripting
- **Requests** – fetching web pages
- **BeautifulSoup** – parsing HTML and extracting data
- **Pandas** – data cleaning and structuring
- **OpenPyXL** – Excel report generation with formatting

## Example Use Case
Businesses often need to track competitor pricing or organize product catalogs from supplier websites. This script automates that entire process — turning a manual, hours-long task into a script that runs in seconds.

## How to Run
```bash
pip install requests beautifulsoup4 openpyxl pandas
python book_scraper.py
```

## Sample Output
The script generates `book_report.xlsx` with:
- Product title
- Price (cleaned, numeric)
- Rating
- Timestamp of when data was scraped

## Available for Freelance Work
I build custom web scrapers and Excel/data automation tools for businesses. If you need:
- Price monitoring tools
- Lead generation scrapers
- Automated Excel/report generation
- Any repetitive data task automated

Feel free to reach out!

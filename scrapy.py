import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook

# Step 1: Fetch the webpage
url = "https://test-scrape-site.onrender.com/quotes.html"
response = requests.get(url)
response.raise_for_status()  # Ensure we got a successful response

# Step 2: Parse the HTML content
soup = BeautifulSoup(response.text, 'html.parser')

# Step 3: Find quotes
quotes_data = []
quote_blocks = soup.find_all("div", class_="quote")  # Adjust this selector if needed

# If no quote blocks found by class, try processing raw <body> text instead
if not quote_blocks:
    raw_text = soup.get_text(separator="\n")
    lines = [line.strip() for line in raw_text.split("\n") if line.strip()]

    for i in range(0, len(lines), 2):  # assuming every 2 lines: quote and author
        try:
            quote = lines[i]
            author_line = lines[i + 1]
            if "—" in author_line:
                author, year = author_line.replace("—", "").rsplit(",", 1)
                quotes_data.append({
                    "Quote": quote,
                    "Author": author.strip(),
                    "Year": year.strip()
                })
        except IndexError:
            continue
else:
    for block in quote_blocks:
        quote = block.find("p", class_="text").text.strip()
        author_info = block.find("p", class_="author").text.strip()
        author, year = author_info.replace("—", "").rsplit(",", 1)
        quotes_data.append({
            "Quote": quote,
            "Author": author.strip(),
            "Year": year.strip()
        })

# Step 4: Write to Excel
wb = Workbook()
ws = wb.active
ws.title = "Famous Quotes"
ws.append(["Quote", "Author", "Year"])

for item in quotes_data:
    ws.append([item["Quote"], item["Author"], item["Year"]])

excel_filename = "famous_quotes.xlsx"
wb.save(excel_filename)

print(f"Data scraped and saved to {excel_filename}")
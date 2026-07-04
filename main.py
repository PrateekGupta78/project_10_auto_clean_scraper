# Import libraries
import requests
from bs4 import BeautifulSoup
import pandas as pd

# Website url
url = "https://books.toscrape.com/"

# Headers & requesting 
headers = {"User-agent": "Mozilla/5.0"}
response = requests.get(url, headers=headers)

# Parsing HTML data from website
soup = BeautifulSoup(response.text, "html.parser")

# Scraping products
products = soup.find_all("article", class_="product_pod")

# Creating Empty list
final_data = []

# Loop
for product in products:

    name = product.h3.a["title"]
    name = name.lower()

    price = product.find("p", class_="price_color").text
    price = price.replace("Â£", "")
    price = float(price)

    rating = product.find("p", class_="star-rating")["class"][1]
    rating = rating.lower()

    final_data.append([name, price, rating])

# Removing duplicates
final_data = list(dict.fromkeys(tuple(row) for row in final_data))

# Dataframe
df = pd.DataFrame(

    final_data,

    columns=["Name", "Price", "Rating"]

)


# Saving Excel
df.to_excel("auto_clean_books.xlsx", index=False)

import pandas as pd
# Reading cleaned Excel file
df = pd.read_excel("auto_clean_books.xlsx")

# -----------------------------
# MOST EXPENSIVE BOOKS 😎
# -----------------------------

most_expensive = df.sort_values(
    by="Price",
    ascending=False
).head()

print("\nMost Expensive Books 😎")

print(most_expensive)

# -----------------------------
# RATING COUNTS 😎
# -----------------------------

rating_counts = df["Rating"].value_counts()

print("\nRating Counts 😎")

print(rating_counts)

# -----------------------------
# AVERAGE PRICE 😎
# -----------------------------

average_price = df["Price"].mean()

print("\nAverage Price 😎")

print(average_price)

# -----------------------------
# CHEAP BOOKS 😎
# -----------------------------

cheap_books = df[df["Price"] < 20]

print("\nCheap Books Under 20 😎")

print(cheap_books)

# -----------------------------
# SAVING EVERYTHING 😎
# -----------------------------

with pd.ExcelWriter("mini_analysis_report.xlsx") as writer:

    # Most expensive books sheet
    most_expensive.to_excel(
        writer,
        sheet_name="Most Expensive",
        index=False
    )

    # Rating counts sheet
    rating_counts.to_frame().to_excel(
        writer,
        sheet_name="Rating Counts"
    )

    # Cheap books sheet
    cheap_books.to_excel(
        writer,
        sheet_name="Cheap Books",
        index=False
    )

print("\nMini analysis report saved successfully 😎")

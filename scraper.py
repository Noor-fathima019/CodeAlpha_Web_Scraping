# CodeAlpha Internship
# Task 1: Web Scraping
# Project: World Country Information Scraper

import requests
from bs4 import BeautifulSoup
import pandas as pd

print("WORLD COUNTRY INFORMATION SCRAPER")
print("-----------------------------------")

# Website URL
url = "https://en.wikipedia.org/wiki/List_of_countries_and_dependencies_by_population"

# Send request to website
headers = {
    "User-Agent": "CodeAlphaWebScraper/1.0 (educational project)"
}

response = requests.get(url, headers=headers, timeout=20)

# Check connection
if response.status_code == 200:

    print("Successfully connected to Wikipedia!")

    # Extract website HTML
    soup = BeautifulSoup(response.text, "html.parser")

    # Find country population table
    tables = soup.find_all("table", class_="wikitable")

    country_table = None

    for table in tables:
        table_headers = [
            th.get_text(" ", strip=True).lower()
            for th in table.find_all("th")
        ]

        if any("location" in h for h in table_headers) and any(
            "population" in h for h in table_headers
        ):
            country_table = table
            break

    if country_table is None:

        print("Country table not found!")

    else:

        countries = []

        rows = country_table.find_all("tr")

        # Extract country information
        for row in rows[1:]:

            cells = row.find_all(["td", "th"], recursive=False)

            if len(cells) >= 4:

                name = cells[0].get_text(" ", strip=True)
                population = cells[1].get_text(" ", strip=True)
                world_share = cells[2].get_text(" ", strip=True)
                date = cells[3].get_text(" ", strip=True)

                if name.lower() == "world":
                    continue

                countries.append({
                    "Country": name,
                    "Population": population,
                    "World Share": world_share,
                    "Date": date
                })

        print("\nCountry Information Extracted Successfully!")
        print("Total Records:", len(countries))

        # Display first 10 extracted records
        print("\nExtracted Country Details:")

        for country in countries[:10]:
            print(country)

        # Convert data into DataFrame
        df = pd.DataFrame(countries)

        # Clean population values
        df["Population"] = (
            df["Population"]
            .str.replace(",", "", regex=False)
            .str.replace(r"\[.*?\]", "", regex=True)
            .str.strip()
        )

        # Remove invalid population records
        df = df[df["Population"].str.isdigit()]

        # Convert population into integer
        df["Population"] = df["Population"].astype(int)

        # Clean world population share
        df["World Share"] = (
            df["World Share"]
            .str.replace("%", "", regex=False)
            .str.strip()
        )

        # Remove duplicate records
        df.drop_duplicates(subset=["Country"], inplace=True)

        # Save data into CSV
        df.to_csv("country_population_data.csv", index=False)

        print("\nData Cleaning Completed!")
        print("Dataset saved successfully!")

        # Display dataset information
        print("\n========== DATASET SUMMARY ==========")

        print("\nTotal Countries:", len(df))

        print("\nDataset Columns:")
        print(df.columns.tolist())

        print("\nFirst 10 Countries:")
        print(df.head(10).to_string(index=False))

        # Find the country with the highest population
        largest = df.loc[df["Population"].idxmax()]

        print("\nCountry with Highest Population:")
        print("Country:", largest["Country"])
        print("Population:", largest["Population"])

        # Find the country with the lowest population
        smallest = df.loc[df["Population"].idxmin()]

        print("\nCountry with Lowest Population:")
        print("Country:", smallest["Country"])
        print("Population:", smallest["Population"])

        print("\n========== SCRAPING COMPLETED ==========")

else:

    print("Connection failed:", response.status_code)


# Create a professionally formatted Excel file
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter

excel_file = "country_population_data.xlsx"

# Convert numeric columns into numbers
df["Population"] = pd.to_numeric(df["Population"], errors="coerce")
df["World Share"] = pd.to_numeric(df["World Share"], errors="coerce")

with pd.ExcelWriter(excel_file, engine="openpyxl") as writer:
    df.to_excel(writer, index=False, sheet_name="Country Data")

    ws = writer.sheets["Country Data"]

    # Format the heading row
    for cell in ws[1]:
        cell.fill = PatternFill(
            start_color="17365D",
            end_color="17365D",
            fill_type="solid"
        )
        cell.font = Font(color="FFFFFF", bold=True, size=12)
        cell.alignment = Alignment(horizontal="center")

    # Add borders and alignment
    thin_border = Border(
        left=Side(style="thin", color="D9E2F3"),
        right=Side(style="thin", color="D9E2F3"),
        top=Side(style="thin", color="D9E2F3"),
        bottom=Side(style="thin", color="D9E2F3")
    )

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.border = thin_border
            cell.alignment = Alignment(vertical="center")

    # Format population with commas
    for cell in ws["B"][1:]:
        cell.number_format = "#,##0"

    # Format world share
    for cell in ws["C"][1:]:
        cell.number_format = "0.0"

    # Adjust column widths
    for column in ws.columns:
        max_length = max(
            len(str(cell.value or "")) for cell in column
        )
        ws.column_dimensions[
            get_column_letter(column[0].column)
        ].width = min(max_length + 5, 35)

    # Freeze the heading row
    ws.freeze_panes = "A2"

    # Add Excel table and filters
    table = Table(
        displayName="CountryPopulationTable",
        ref=ws.dimensions
    )

    style = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False
    )

    table.tableStyleInfo = style
    ws.add_table(table)

print("Excel file created successfully:", excel_file)

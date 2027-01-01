"""Scrapes Wikipedia's largest US companies table, cleans it with pandas
and saves CSV and Excel files."""
import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl.styles import Font, PatternFill

URL = ("https://en.wikipedia.org/wiki/"
       "List_of_largest_companies_in_the_United_States_by_revenue")
HEADERS = {"User-Agent": "PortfolioScraper/1.0 (learning project)"}


def scrape():
    response = requests.get(URL, headers=HEADERS, timeout=30)
    response.raise_for_status()
    soup = BeautifulSoup(response.content, "lxml")
    table = soup.select_one("table.wikitable.sortable")
    if table is None:
        raise SystemExit("Table not found. The page layout may have changed.")
    rows = table.find_all("tr")
    header = [c.get_text(strip=True) for c in rows[0].find_all("th")]
    data = []
    for row in rows[1:]:
        cells = [c.get_text(strip=True) for c in row.find_all(["th", "td"])]
        if len(cells) == len(header):
            data.append(cells)
    return pd.DataFrame(data, columns=header)


def to_number(column):
    text = column.astype(str).str.replace("\u2212", "-")
    return pd.to_numeric(text.str.replace(r"[^\d.\-]", "", regex=True),
                         errors="coerce")


def clean(df):
    df = df.drop_duplicates().copy()
    for name in ["Rank", "Revenue (USD millions)", "Employees"]:
        df[name] = to_number(df[name])
    df["Revenue growth"] = to_number(df["Revenue growth"]) / 100
    return df


def save_excel(df, path="largest_us_companies.xlsx"):
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Companies")
        ws = writer.sheets["Companies"]
        for row in ws.iter_rows():
            for cell in row:
                cell.font = Font(name="Arial", bold=cell.row == 1,
                                 color="FFFFFF" if cell.row == 1 else "000000")
        for cell in ws[1]:
            cell.fill = PatternFill("solid", fgColor="1F4E78")
        for letter, width in zip("ABCDEFG", [8, 34, 34, 25, 18, 14, 30]):
            ws.column_dimensions[letter].width = width
        for row in range(2, ws.max_row + 1):
            ws[f"D{row}"].number_format = "#,##0"
            ws[f"E{row}"].number_format = "0.0%"
            ws[f"F{row}"].number_format = "#,##0"
        ws.freeze_panes = "C2"
        ws.auto_filter.ref = ws.dimensions


if __name__ == "__main__":
    companies = clean(scrape())
    if companies.empty:
        raise SystemExit("No rows collected.")
    companies.to_csv("largest_us_companies.csv", index=False)
    save_excel(companies)
    print(f"Saved {len(companies)} companies")

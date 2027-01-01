# US Companies Data Scraper (Python, Pandas)

Sample project that scrapes a table of the largest US companies by revenue, cleans it and exports it to CSV and Excel.

## Features
- Converts text such as "680,985" and "5.1%" into real numbers
- Removes duplicate rows
- Formatted Excel sheet with filters

## Run
```bash
pip install -r requirements.txt
python company_scraper.py
```

## Data source
[Wikipedia: List of largest companies in the United States by revenue](https://en.wikipedia.org/wiki/List_of_largest_companies_in_the_United_States_by_revenue), available under CC BY-SA 4.0. The included files are a cleaned snapshot.

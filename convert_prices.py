# This file downloads the original Open Prices data, changes every price into
# US dollars, and saves the result as a CSV file.
#
# "final 3.1 code.py" imports make_price_csv() from this file.
# You can also run this file by itself:  python convert_prices.py
#
# Data source: Open Prices by Open Food Facts (ODbL licence)
# https://huggingface.co/datasets/openfoodfacts/open-prices
# Exchange rates: European Central Bank

from pathlib import Path

import pandas as pd
import requests
from currency_converter import CurrencyConverter

# Where the two original files are on the internet.
PRICES_URL = "https://huggingface.co/datasets/openfoodfacts/open-prices/resolve/main/prices.parquet"
RATES_URL = "https://www.ecb.europa.eu/stats/eurofxref/eurofxref-hist.zip"

# Where the files are saved: the same folder as this Python file.
FOLDER = Path(__file__).parent
PRICES_FILE = FOLDER / "prices.parquet"
RATES_FILE = FOLDER / "eurofxref-hist.zip"
CSV_FILE = FOLDER / "open_prices_usd.csv"

# The columns we keep. Left = original name, right = our shorter name.
COLUMNS = {
    "date": "date",
    "location_osm_address_country_code": "country_code",
    "product_code": "barcode",
    "product_product_name": "product_name",
    "category_tag": "category",
    "price": "price",
    "currency": "currency",
    "price_usd": "price_usd",
    "price_is_discounted": "discounted",
}


def download_file(url, path):
    """Download one file, unless we already have it."""
    if path.exists():
        return
    print("Downloading", path.name)
    response = requests.get(url, timeout=300)
    response.raise_for_status()  # stop with an error if the download failed
    path.write_bytes(response.content)


def add_usd_price(df):
    """Add a price_usd column, using the exchange rate from each price's own date."""
    # fallback_on_missing_rate: there are no rates on weekends and holidays,
    # so the package estimates one from the closest days before and after.
    # fallback_on_wrong_date: if a date is outside the file, use the closest date.
    converter = CurrencyConverter(str(RATES_FILE), fallback_on_missing_rate=True, fallback_on_wrong_date=True)

    # Keep only the rows we can convert: the row needs a date, and the bank needs
    # to have a rate for that currency. We leave out the Russian rouble (RUB)
    # because the bank stopped publishing its rate in March 2022.
    df["date"] = pd.to_datetime(df["date"], errors="coerce")
    usable_currencies = converter.currencies - {"RUB"}
    df = df[df["currency"].isin(usable_currencies) & df["date"].notna()]

    # Many rows share the same currency and date, so we look up each pair once.
    # This is much faster than looking up a rate for every row.
    rates = df[["currency", "date"]].drop_duplicates()
    rate_list = []
    for currency, date in zip(rates["currency"], rates["date"]):
        # "How many US dollars is 1 unit of this currency on this date?"
        rate_list.append(converter.convert(1, currency, "USD", date=date.date()))
    rates["rate"] = rate_list

    # Put the matching rate next to every price, then multiply.
    df = df.merge(rates, on=["currency", "date"])
    df["price_usd"] = (df["price"].astype(float) * df["rate"]).round(2)
    return df


def make_price_csv():
    """Do all the steps and save the CSV. Returns the location of the CSV."""
    # If the CSV is already there, there is nothing to do.
    # Delete open_prices_usd.csv if you want to make it again.
    if CSV_FILE.exists():
        return CSV_FILE

    # Step 1: download the two original files.
    download_file(PRICES_URL, PRICES_FILE)
    download_file(RATES_URL, RATES_FILE)

    # Step 2: read the original prices. A parquet file is a table, like a CSV, but smaller.
    original = pd.read_parquet(PRICES_FILE)

    # Step 3: change the prices into US dollars.
    converted = add_usd_price(original)

    # Step 4: keep the useful columns, rename them, and save.
    # utf-8-sig helps Excel show letters like é and ø correctly.
    result = converted[list(COLUMNS)].rename(columns=COLUMNS)
    result["date"] = result["date"].dt.date  # keep the day, drop the 00:00:00
    result.to_csv(CSV_FILE, index=False, encoding="utf-8-sig")

    print("Original rows:", len(original))
    print("Saved rows:   ", len(result))
    return CSV_FILE


# This part runs only when you run this file by itself, not when it is imported.
if __name__ == "__main__":
    print("The CSV is here:", make_price_csv())

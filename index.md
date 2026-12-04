---
layout: default
title: Online Retail Country Dashboard
---

<!-- The block above is YAML front matter: Jekyll uses it to choose the layout and page title. -->
<!-- Edit the Markdown below to change the introduction and write-up. -->
<!-- This file does not contain the chart logic; that is in retail_dashboard.py. -->

# Online Retail Country Dashboard

**IS445 Final Project Part 3**

This project explores how sales vary across countries and months for a UK-based online retailer. The dashboard lets readers compare markets, select a country, and examine its monthly patterns and best-selling products.

<!-- Link syntax: [text the reader sees](relative filename or website URL). -->
<!-- Keep this filename consistent with the HTML dashboard uploaded beside index.md. -->
[Open the interactive dashboard](retail_dashboard.html)

[View the Python source](retail_dashboard.py)

> Draft: complete the TODO sections with your own analysis and check the final assignment requirements before submitting.

## Dataset and preparation

The [UCI Online Retail dataset](https://archive.ics.uci.edu/dataset/352/online+retail), provided by Daqing Chen, describes transactions from December 1, 2010 to December 9, 2011. Each row is an invoice line, rather than a whole order or a unique customer. The original file has 541,909 rows and eight columns, including country, invoice date, product code, quantity, unit price, and customer ID.

The dashboard script retains positive quantities and prices, excludes cancellation invoices, and keeps stock codes beginning with five digits. These rules retain 527,725 invoice lines. It calculates sales value as `Quantity * UnitPrice` in GBP. The dashboard labels this measure “Revenue”; because returns are excluded, it represents retained positive sales rather than net revenue after returns. The stock-code rule is a basic filter, not a complete audit of every product or charge.

Dataset citation: Chen, D. (2015). *Online Retail*. UCI Machine Learning Repository. [https://doi.org/10.24432/C5BW33](https://doi.org/10.24432/C5BW33). License: CC BY 4.0.

## How to use the dashboard

1. Open the dashboard using the link above.
2. Choose a measure: Revenue, Orders, Customers, Units sold, or Avg order value.
3. Choose the month range or a quarter preset. Region buttons filter which countries are shown.
4. Click a country bar. The monthly trend, product chart, and summary cards update to that country.
5. Click the selected country again, or use the clear-selection button in the drill-down tag, to return to the broader comparison.
6. Use Hide United Kingdom to compare smaller markets, Log scale to change the main chart's scale, or View as table to inspect the values.

The heatmap compares countries month by month. Each country's row is scaled to its own peak, so its color shows relative seasonality rather than absolute sales compared with other countries.

## Questions and starting observations

The main question is: **Which countries account for the most sales, and how do their purchasing patterns change over time?**

Across the full cleaned dataset, the UK accounts for approximately 85.2% of sales value. The largest non-UK markets by that measure are the Netherlands, EIRE, and Germany. These observations describe the full period; applying dashboard filters can change the rankings and totals.

**TODO:** Add your main finding from exploring the dashboard. State the measure, selected countries, and date range so another reader can reproduce it. Explain what the visualization supports and which explanations would need more evidence.

## Design choices and peer feedback

The country bar chart supports comparisons between markets, while the linked monthly trend and product chart provide details about a selected country. Region colors identify broad geographic groups. The UK starts hidden because its much larger sales total can make smaller markets difficult to compare.

**TODO:** Describe the actual peer's question, feedback, and any design changes made in response. Do not claim a user test or interview that did not take place.

## Related data and context

[Online Retail II](https://archive.ics.uci.edu/dataset/502/online+retail+ii) contains earlier transactions from the same retailer. Its earlier-year data could help compare seasonal patterns across years. It is not a second store, and its overlapping transactions should not be appended to this dataset.

**TODO:** Add the contextual visualization and discussion required by your Part 3 prompt, or replace this candidate with a contextual source that better answers your question. The current dashboard does not include this second dataset.

## Limitations

- December 2011 ends on the 9th and is not comparable to a complete month without adjustment.
- Missing customer IDs are excluded from identified-customer counts, while their retained sales lines still contribute to sales and orders.
- The product panel uses a cached set of each country's top 25 products across the full period. Its top-ten view is therefore not a ranking of the entire product catalog for every selected date range.
- Region groupings are approximate. Sales differences alone do not establish why customers purchased different amounts.

## Reproducing the dashboard

Download the original Excel file from the UCI dataset page and place it beside `retail_dashboard.py`. Run these commands in that folder:

```powershell
python -m pip install pandas openpyxl plotly
python retail_dashboard.py "Online Retail.xlsx" retail_dashboard.html
```

Upload the regenerated HTML file to update the published charts. The published dashboard contains its data and JavaScript, so visitors do not need a running Python session.

## Team contributions

**TODO:** List each teammate's name and actual contributions, including code, data preparation, analysis, design, testing, and writing where applicable.

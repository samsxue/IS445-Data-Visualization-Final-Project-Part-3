---
# CHANGE 3 - Project information: YAML describes this project page.
# layout selects the theme template; permalink gives the page its address.
layout: page
name: Online Retail Country Dashboard
title: Online Retail Country Dashboard
tools: [Python, pandas, Plotly, Streamlit]
description: "Country comparisons, monthly trends, and purchasing seasonality in Online Retail."
permalink: /projects/online-retail/
# This course-template field is empty because the charts run in our existing
# Streamlit app. There are no Vega-Lite charts or custom chart scripts on this page.
custom_js: []
---

[Back to the interactive dashboard]({{ '/' | relative_url }})

**IS445 Final Project Part 3**

The interactive charts run in the existing Streamlit app. This page contains the project writeup and links to the data and Python analysis.

Dataset: [UCI Online Retail, Daqing Chen (2015)](https://doi.org/10.24432/C5BW33), licensed under CC BY 4.0.

<!-- CHANGE 4 - Project writeup: ordinary Markdown text on this separate page.
     ## makes a heading. Blank lines separate paragraphs.
     Editing this page does not edit the writeup already inside the Streamlit app. -->
## Project writeup

The shop in this data is a small online store in the United Kingdom that sells gifts and homeware. The data covers every sale from 1 December 2010 to 9 December 2011. Each row is one item on one order, along with the price, the date, and the country the buyer lives in. Before making the charts, we took out returns, cancelled orders, and fees like postage. That left about 528,000 rows. The UK makes up about 85% of the shop's money. That is so much bigger than everywhere else that the bar chart and the line chart hide it at first. You can turn it back on with a button.

Our main chart is a bar chart with one bar for each country. We chose bars because they make it easy to compare countries side by side. The colours show which part of the world each country is in. A menu lets you switch between money made, orders, customers, and the average size of an order. What we noticed is that the answer changes depending on what you pick. Without the UK, the Netherlands makes the most money, about £284,000. But it only had 93 orders. Germany had 443 and France had 382. The Dutch orders were simply much bigger, around £3,000 each on average.

The second chart is a line chart of sales by month, with one line for each part of the world. We used lines because they show how things change over time. Europe is far above the other lines, so it is the easiest one to follow. It dips in April 2011 and then climbs to its highest point in October. The line drops at the very end, but that is only because the data stops on 9 December. Under the chart there is a slider, so you can zoom in on just a few months.

The third chart is a grid of coloured squares. Each row is a country and each column is a month. A dark square means that country bought a lot that month, compared with its own best month. A light square means it was a quiet month. We used shades of one colour because the grid only shows more or less, not different kinds of things. Many countries are darkest in October or November 2011, so that seems to be when they buy the most. We can't tell the reason from this data. The last column is light because December is only partly covered.

<!-- CHANGE 5 - Data and Analysis buttons: ordinary links styled to look like buttons.
     href is the destination. The words between the a tags are the visible label.
     These buttons need no JavaScript or additional files. -->
<div style="display: flex; gap: 12px; flex-wrap: wrap; margin-top: 24px;">
  <a href="https://github.com/samsxue/IS445-Data-Visualization-Final-Project-Part-3/blob/main/Online%20Retail.xlsx" style="display: inline-block; padding: 10px 16px; border: 1px solid #2a7ae2; border-radius: 4px;">The Data</a>
  <a href="https://github.com/samsxue/IS445-Data-Visualization-Final-Project-Part-3/blob/main/final%203.1%20code.py" style="display: inline-block; padding: 10px 16px; border: 1px solid #2a7ae2; border-radius: 4px;">The Analysis</a>
</div>

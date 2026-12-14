from pathlib import Path
from urllib.request import urlretrieve

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import plotly.express as px
import streamlit as st

# Our own file, convert_prices.py, in the same folder as this one.
from convert_prices import make_price_csv

FILE = "Online Retail.xlsx"

REGION_COLORS = {
    "Europe": "#257de0",
    "Asia-Pacific": "#f47230",
    "Middle East": "#00b894",
    "Americas": "#f2a600",
    "Africa & other": "#ee7fac",
}
UK_COLOR = "#0e3d7e"
REGION_OF = {
    **{c: "Europe" for c in [
        "United Kingdom", "France", "Netherlands", "Germany", "Norway", "EIRE", "Switzerland", "Spain",
        "Poland", "Portugal", "Italy", "Belgium", "Lithuania", "Iceland", "Channel Islands", "Denmark",
        "Cyprus", "Sweden", "Austria", "Finland", "Greece", "Czech Republic", "European Community", "Malta"]},
    **{c: "Asia-Pacific" for c in ["Australia", "Japan", "Hong Kong", "Singapore"]},
    **{c: "Middle East" for c in ["Israel", "Bahrain", "Lebanon", "United Arab Emirates", "Saudi Arabia"]},
    **{c: "Americas" for c in ["Canada", "Brazil", "USA"]},
    **{c: "Africa & other" for c in ["RSA", "Unspecified"]},
}
METRICS = {
    "Revenue": "revenue",
    "Orders": "orders",
    "Customers": "customers",
    "Units sold": "units",
    "Average order value": "avg_order",
}
AXIS_TITLES = {
    "revenue": "Revenue (£)",
    "orders": "Number of orders",
    "customers": "Number of customers",
    "units": "Units sold",
    "avg_order": "Average order value (£)",
}
IS_MONEY = {"revenue": True, "avg_order": True, "orders": False, "customers": False, "units": False}
FONT = "Arial, Helvetica, sans-serif"
GRID = "#e6e6e6"


def load_data(path):
    df = pd.read_excel(path, dtype={"InvoiceNo": str, "StockCode": str})
    df = df[~df["InvoiceNo"].str.startswith("C")]
    df = df[(df["Quantity"] > 0) & (df["UnitPrice"] > 0)]
    df = df[df["StockCode"].str.match(r"^\d{5}")].copy()
    df["Revenue"] = df["Quantity"] * df["UnitPrice"]
    df["Month"] = df["InvoiceDate"].dt.to_period("M")
    df["Region"] = df["Country"].map(REGION_OF).fillna("Africa & other")
    return df


def summarise(d, by):
    g = d.groupby(by).agg(
        revenue=("Revenue", "sum"),
        orders=("InvoiceNo", "nunique"),
        customers=("CustomerID", "nunique"),
        units=("Quantity", "sum"),
    )
    g["avg_order"] = g["revenue"] / g["orders"]
    return g


def pretty(value, key):
    prefix = "£" if IS_MONEY[key] else ""
    if key == "avg_order":
        return f"{prefix}{value:,.2f}"
    if value >= 1_000_000:
        return f"{prefix}{value / 1_000_000:.2f}M"
    if value >= 10_000:
        return f"{prefix}{value / 1_000:.0f}K"
    if value >= 1_000:
        return f"{prefix}{value / 1_000:.1f}K"
    return f"{prefix}{value:,.0f}"


def full_value(value, key):
    prefix = "£" if IS_MONEY[key] else ""
    return f"{prefix}{value:,.2f}" if key == "avg_order" else f"{prefix}{value:,.0f}"


def base_layout(title, subtitle, height, left, right):
    return dict(
        title=dict(text=f"<b>{title}</b><br><sup>{subtitle}</sup>", x=0.01, xanchor="left", y=0.97, yanchor="top",
                   font=dict(size=26, family=FONT)),
        font=dict(size=15, family=FONT, color="#191919"),
        template="plotly_white",
        height=height,
        margin=dict(t=150, l=left, r=right, b=70, autoexpand=False),
        hoverlabel=dict(font=dict(size=15, family=FONT)),
        legend=dict(font=dict(size=15), title=dict(text="Region (click to hide or show)", font=dict(size=15))),
    )


def metric_menu(args_for, x, y):
    buttons = [dict(label=label, method="update", args=args_for(key, label)) for label, key in METRICS.items()]
    return dict(type="dropdown", buttons=buttons, x=x, y=y, xanchor="left", yanchor="bottom",
                bgcolor="white", bordercolor="#999999", font=dict(size=15), showactive=True, pad=dict(l=0, t=0))


def uk_menu(trace_index, x, y):
    buttons = [
        dict(label="Hide United Kingdom", method="restyle", args=[{"visible": ["legendonly"]}, [trace_index]]),
        dict(label="Show United Kingdom", method="restyle", args=[{"visible": [True]}, [trace_index]]),
    ]
    return dict(type="buttons", direction="right", buttons=buttons, active=0, x=x, y=y, xanchor="left",
                yanchor="bottom", bgcolor="white", bordercolor="#999999", font=dict(size=15))


def central_plot(df):
    stats = summarise(df, "Country")
    stats["Region"] = [REGION_OF.get(c, "Africa & other") for c in stats.index]
    groups = []
    for region in REGION_COLORS:
        part = stats[(stats["Region"] == region) & (stats.index != "United Kingdom")]
        groups.append((region if region != "Europe" else "Europe (without UK)", region, part))
    groups.append(("United Kingdom", "Europe", stats.loc[["United Kingdom"]]))
    uk_index = len(groups) - 1

    hover = ("<b>%{y}</b> · %{meta}<br>Revenue: £%{customdata[0]:,.0f}<br>Orders: %{customdata[1]:,.0f}"
             "<br>Customers: %{customdata[2]:,.0f}<br>Units sold: %{customdata[3]:,.0f}"
             "<br>Average order: £%{customdata[4]:,.2f}<extra></extra>")

    def title_for(label):
        return f"<b>{label} by country</b><br><sup>Each bar is one country, coloured by region. Use the menus above to change what is measured.</sup>"

    fig = go.Figure()
    for name, region, part in groups:
        is_uk = name == "United Kingdom"
        fig.add_trace(go.Bar(
            name=name, y=list(part.index), x=part["revenue"].tolist(), orientation="h",
            marker_color=UK_COLOR if is_uk else REGION_COLORS[region],
            text=[pretty(v, "revenue") for v in part["revenue"]], textposition="outside", cliponaxis=False,
            textfont=dict(size=13),
            customdata=part[["revenue", "orders", "customers", "units", "avg_order"]].values.tolist(),
            meta=region, hovertemplate=hover, visible="legendonly" if is_uk else True,
        ))

    def args_for(key, label):
        data = {"x": [part[key].tolist() for _, _, part in groups],
                "text": [[pretty(v, key) for v in part[key]] for _, _, part in groups]}
        layout = {"title.text": title_for(label), "xaxis.title.text": AXIS_TITLES[key],
                  "xaxis.tickprefix": "£" if IS_MONEY[key] else ""}
        return [data, layout]

    scale_buttons = [
        dict(label="Linear scale", method="relayout", args=[{"xaxis.type": "linear"}]),
        dict(label="Log scale", method="relayout", args=[{"xaxis.type": "log"}]),
    ]
    layout = base_layout("Revenue by country",
                         "Each bar is one country, coloured by region. Use the menus above to change what is measured.",
                         max(760, len(stats) * 24 + 260), 215, 250)
    layout.update(
        barmode="overlay", bargap=0.25,
        xaxis=dict(title=dict(text=AXIS_TITLES["revenue"], font=dict(size=18)), tickprefix="£", tickformat=",.0f",
                   tickfont=dict(size=14), gridcolor=GRID, zeroline=False),
        yaxis=dict(title=dict(text="Country", font=dict(size=18)), categoryorder="total ascending",
                   tickfont=dict(size=14), automargin=False),
        updatemenus=[
            metric_menu(args_for, 0.0, 1.0),
            uk_menu(uk_index, 0.26, 1.0),
            dict(type="buttons", direction="right", buttons=scale_buttons, active=0, x=0.70, y=1.0, xanchor="left",
                 yanchor="bottom", bgcolor="white", bordercolor="#999999", font=dict(size=15)),
        ],
    )
    fig.update_layout(**layout)
    return fig


def trend_plot(df):
    months = pd.period_range(df["Month"].min(), df["Month"].max(), freq="M")
    x = months.to_timestamp()
    non_uk = df[df["Country"] != "United Kingdom"]
    series = []
    for region in REGION_COLORS:
        part = non_uk[non_uk["Region"] == region]
        if not part.empty:
            series.append((region if region != "Europe" else "Europe (without UK)", REGION_COLORS[region], "solid",
                           summarise(part, "Month").reindex(months)))
    series.append(("United Kingdom", UK_COLOR, "dash",
                   summarise(df[df["Country"] == "United Kingdom"], "Month").reindex(months)))
    uk_index = len(series) - 1

    def values(table, key):
        col = table[key]
        if key != "avg_order":
            col = col.fillna(0)
        return [None if pd.isna(v) else float(v) for v in col]

    def title_for(label):
        return (f"<b>{label} by month</b><br><sup>One line per region. Drag the slider under the chart to zoom in on "
                "a time period. December 2011 is a partial month (the data stops on 9 December).</sup>")

    fig = go.Figure()
    for name, color, dash, table in series:
        is_uk = name == "United Kingdom"
        fig.add_trace(go.Scatter(
            name=name, x=list(x), y=values(table, "revenue"), mode="lines+markers",
            line=dict(color=color, width=3, dash=dash), marker=dict(size=9, color=color, line=dict(color="white", width=2)),
            hovertemplate="%{y:,.0f}", visible="legendonly" if is_uk else True,
        ))

    def args_for(key, label):
        data = {"y": [values(table, key) for _, _, _, table in series]}
        layout = {"title.text": title_for(label), "yaxis.title.text": AXIS_TITLES[key],
                  "yaxis.tickprefix": "£" if IS_MONEY[key] else ""}
        return [data, layout]

    layout = base_layout("Revenue by month", "", 900, 120, 250)
    layout["margin"]["b"] = 210
    layout["title"]["text"] = title_for("Revenue")
    layout.update(
        hovermode="x unified",
        xaxis=dict(title=dict(text="Month", font=dict(size=18)), tickformat="%b %Y", dtick="M1", tickangle=-45,
                   tickfont=dict(size=14), gridcolor=GRID, rangeslider=dict(visible=True, thickness=0.09)),
        yaxis=dict(title=dict(text=AXIS_TITLES["revenue"], font=dict(size=18)), tickprefix="£", tickformat=",.0f",
                   tickfont=dict(size=14), gridcolor=GRID, rangemode="tozero"),
        updatemenus=[metric_menu(args_for, 0.0, 1.0), uk_menu(uk_index, 0.30, 1.0)],
    )
    fig.update_layout(**layout)
    return fig


def heatmap_plot(df):
    months = pd.period_range(df["Month"].min(), df["Month"].max(), freq="M")
    labels = [m.strftime("%b %Y") for m in months]
    top = summarise(df, "Country").sort_values("revenue", ascending=False).head(15).index
    monthly = summarise(df[df["Country"].isin(top)], ["Country", "Month"])

    def grids(key):
        raw = monthly[key].unstack().reindex(index=top, columns=months)
        shaded = raw.div(raw.max(axis=1), axis=0).fillna(0)
        text = [[("No sales" if pd.isna(v) else f"{full_value(v, key)} {AXIS_TITLES[key].split(' (')[0].lower()}")
                 for v in row] for row in raw.values]
        return shaded.values.tolist(), text

    def title_for(label):
        return (f"<b>When each country buys: {label.lower()}</b><br><sup>Each row is compared with that country's own "
                "best month: dark = close to its best month, light = a quiet month. Hover for the real numbers.</sup>")

    z, text = grids("revenue")
    fig = go.Figure(go.Heatmap(
        z=z, x=labels, y=list(top), text=text, hovertemplate="<b>%{y}</b> · %{x}<br>%{text}<extra></extra>",
        colorscale="Blues", zmin=0, zmax=1, xgap=3, ygap=3,
        colorbar=dict(tickvals=[0, 0.5, 1], ticktext=["Quiet", "Medium", "Best month"], tickfont=dict(size=14),
                      thickness=18, len=0.8),
    ))

    def args_for(key, label):
        z_new, text_new = grids(key)
        return [{"z": [z_new], "text": [text_new]}, {"title.text": title_for(label)}]

    layout = base_layout("When each country buys", "", 800, 190, 150)
    layout["margin"]["b"] = 130
    layout["title"]["text"] = title_for("Revenue")
    layout["legend"] = None
    layout.update(
        xaxis=dict(title=dict(text="Month", font=dict(size=18)), tickangle=-45, tickfont=dict(size=14), showgrid=False),
        yaxis=dict(title=dict(text="Country (top 15 by revenue)", font=dict(size=18)), autorange="reversed",
                   tickfont=dict(size=14), showgrid=False, automargin=False),
        updatemenus=[metric_menu(args_for, 0.0, 1.0)],
    )
    fig.update_layout(**layout)
    return fig


URL = "https://huggingface.co/datasets/openfoodfacts/open-prices/resolve/main/prices.parquet"
PRICES_FILE = Path(__file__).with_name("prices.parquet")
COLUMNS = [
    "product_name", "product_product_name", "category_tag", "price", "price_per",
    "currency", "date", "duplicate_of", "location_osm_brand", "location_osm_name",
    "location_osm_address_country_code", "product_nutriscore_grade",
]



@st.cache_data(show_spinner="Loading prices (the first run downloads about 79 MB)...")
def load():
    if not PRICES_FILE.exists():
        part = PRICES_FILE.with_suffix(".part")
        urlretrieve(URL, part)
        part.rename(PRICES_FILE)
    df = pd.read_parquet(PRICES_FILE, columns=COLUMNS)
    df = df[df["duplicate_of"].isna() & df["currency"].notna()].copy()
    df["price"] = df["price"].astype(float)
    df = df[df["price"] > 0]
    df["product"] = (df["product_product_name"].replace("", None)
                     .fillna(df["product_name"])
                     .fillna(df["category_tag"]).fillna("(unnamed)"))
    df["store"] = df["location_osm_brand"].replace("", None).fillna(df["location_osm_name"])
    df["country"] = df["location_osm_address_country_code"]
    df["date"] = pd.to_datetime(df["date"])
    df["basis"] = (df["price_per"] == "KILOGRAM").map({True: "Per kilogram", False: "Per item or pack"})
    return df[["product", "store", "country", "currency", "price", "date", "basis",
               "product_nutriscore_grade"]]


if __name__ == "__main__":
    # This block runs when Streamlit executes this file.
    # In a terminal, run: python -m streamlit run "final 3.1 code.py"

    # Set the browser-tab title and give the charts a wide page.
    st.set_page_config(page_title="Online Retail", layout="wide")

    # Write a visible heading at the top of the page.
    st.title("Online Retail Dashboard")

    st.markdown("made by Thea Kidewell and Sicheng Xue")

    st.markdown("This dashboard shows sales data of the a gift centered store selling online to businesses around the world, arranged by countries")
    st.markdown("The data is coming from https://archive.ics.uci.edu/dataset/352/online%2Bretail, by Daqin Chen, in University of California Irvine, license CC BY 04 license")

    # Streamlit can rerun the script when a user changes a Streamlit widget.
    # This decorator remembers the cleaned data instead of rereading Excel
    # on every rerun. Existing Plotly dropdowns work within each chart.
    @st.cache_data
    def get_data():
        # __file__ is this Python file's location; .parent is its folder.
        # Keep Online Retail.xlsx in the same folder as this script.
        return load_data(Path(__file__).parent / FILE)

    # Call the cached function and keep its dataframe in the variable data.
    data = get_data()

    # Make open_prices_usd.csv: grocery prices from many countries, in US dollars.
    # The first run downloads the original data and converts it. After that the
    # CSV already exists, so this line does nothing. No chart uses the CSV yet.
    make_price_csv()

    # Each existing plotting function RETURNS a Plotly figure.
    # st.plotly_chart DISPLAYS that figure inside this Streamlit page.
    # theme=None preserves the colors and styling defined in our figures.
    # The three calls put the charts one below another on the same page.
    st.plotly_chart(central_plot(data), theme=None)
    st.plotly_chart(trend_plot(data), theme=None)
    st.plotly_chart(heatmap_plot(data), theme=None)

    st.divider()

    df = load()

    st.title("Open Prices explorer")
    st.caption("Data: Open Food Facts, Open Prices (ODbL). Crowdsourced, so coverage is uneven.")

    with st.sidebar:
        st.header("Filters")
        currency = st.selectbox("Currency", df["currency"].value_counts().index)
        basis = st.radio("Priced", ["Per item or pack", "Per kilogram"])
        view = df[(df["currency"] == currency) & (df["basis"] == basis)]
        countries = st.multiselect("Countries", sorted(view["country"].dropna().unique()))
        if countries:
            view = view[view["country"].isin(countries)]
        search = st.text_input("Product name contains")
        if search:
            view = view[view["product"].str.contains(search, case=False, regex=False)]
        stores = st.multiselect("Stores", view["store"].value_counts().index)
        if stores:
            view = view[view["store"].isin(stores)]

    if view.empty:
        st.info("No records match. Try loosening a filter.")
        st.stop()

    a, b, c = st.columns(3)
    a.metric("Records", f"{len(view):,}")
    b.metric("Median price", f"{view['price'].median():.2f} {currency}")
    c.metric("Store chains", f"{view['store'].nunique():,}")

    left, right = st.columns(2)

    with left:
        st.subheader("How prices are spread")
        trimmed = view[view["price"] <= view["price"].quantile(0.98)]
        st.plotly_chart(px.histogram(trimmed, x="price", nbins=40,
                                     labels={"price": f"Price ({currency})"}))
        st.caption("The top 2% of prices are hidden here so the shape is readable.")

        st.subheader("Busiest store chains")
        top = (view.groupby("store")["price"].agg(median="median", records="size")
               .nlargest(10, "records").reset_index())
        fig = px.bar(top, x="median", y="store", orientation="h", hover_data=["records"],
                     labels={"median": f"Median price ({currency})", "store": ""})
        fig.update_yaxes(autorange="reversed")
        st.plotly_chart(fig)

    with right:
        st.subheader("Price by Nutri-Score")
        graded = view[view["product_nutriscore_grade"].isin(list("abcde"))]
        if graded.empty:
            st.write("No Nutri-Score data for this selection.")
        else:
            nutri = (graded.groupby("product_nutriscore_grade")["price"]
                     .agg(median="median", records="size").reset_index())
            st.plotly_chart(px.bar(nutri, x="product_nutriscore_grade", y="median",
                                   hover_data=["records"],
                                   labels={"product_nutriscore_grade": "Nutri-Score",
                                           "median": f"Median price ({currency})"}))

        st.subheader("Price by month")
        monthly = (view.dropna(subset=["date"])
                   .groupby(view["date"].dt.strftime("%Y-%m"))["price"]
                   .agg(median="median", records="size").tail(24).reset_index())
        fig = px.line(monthly, x="date", y="median", markers=True, hover_data=["records"],
                      labels={"date": "Month", "median": f"Median price ({currency})"})
        fig.update_xaxes(type="category")
        st.plotly_chart(fig)
        st.caption("The mix of products changes month to month, so this isn't inflation.")

    st.subheader("Most recent matching records")
    st.dataframe(view.sort_values("date", ascending=False).head(100), hide_index=True)

    # Each chart keeps its own controls; they do not filter each other yet.
    # This replaces write_html() / fig.show(): it displays a Streamlit app
    # rather than saving HTML files or opening separate chart windows.

    # Streamlit displays content in the order these commands run, so this
    # writeup appears below all three charts. The divider adds a horizontal line.
    st.divider()

    # st.markdown() displays formatted text. ## makes a section heading;
    # blank lines separate paragraphs. Triple quotes hold multiple lines
    # inside one Python string. Edit the text inside them to revise the writeup.
    # This text comes from part_3_write_up.txt and is embedded here, so the
    # deployed app does not need to open another file to display the writeup.
    st.markdown("""
## Project writeup

The shop in this data is a small online store in the United Kingdom that sells gifts and homeware. The data covers every sale from 1 December 2010 to 9 December 2011. Each row is one item on one order, along with the price, the date, and the country the buyer lives in. Before making the charts, we took out returns, cancelled orders, and fees like postage. That left about 528,000 rows. The UK makes up about 85% of the shop's money. That is so much bigger than everywhere else that the bar chart and the line chart hide it at first. You can turn it back on with a button.

Our main chart is a bar chart with one bar for each country. We chose bars because they make it easy to compare countries side by side. The colours show which part of the world each country is in. A menu lets you switch between money made, orders, customers, and the average size of an order. What we noticed is that the answer changes depending on what you pick. Without the UK, the Netherlands makes the most money, about £284,000. But it only had 93 orders. Germany had 443 and France had 382. The Dutch orders were simply much bigger, around £3,000 each on average.

The second chart is a line chart of sales by month, with one line for each part of the world. We used lines because they show how things change over time. Europe is far above the other lines, so it is the easiest one to follow. It dips in April 2011 and then climbs to its highest point in October. The line drops at the very end, but that is only because the data stops on 9 December. Under the chart there is a slider, so you can zoom in on just a few months.

The third chart is a grid of coloured squares. Each row is a country and each column is a month. A dark square means that country bought a lot that month, compared with its own best month. A light square means it was a quiet month. We used shades of one colour because the grid only shows more or less, not different kinds of things. Many countries are darkest in October or November 2011, so that seems to be when they buy the most. We can't tell the reason from this data. The last column is light because December is only partly covered.
    """)

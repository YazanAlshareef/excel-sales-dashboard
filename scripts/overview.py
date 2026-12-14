"""Numbers behind the overview picture, computed in pandas from the same cleaned data the workbook uses.

The workbook computes these with Excel formulas. This module repeats them in pandas so a picture
can be drawn without Excel, and the tests check that both agree with the figures in the README.
"""
from pathlib import Path

from cleaning import clean, load_raw

DATA = Path(__file__).resolve().parent.parent / "data" / "raw_sample.csv"


def overview(path=DATA):
    """Returns a dict with the KPI values and the four chart tables (unfiltered, metric = Revenue)."""
    df, _ = clean(load_raw(path))
    df["Type"] = df.InvoiceNo.str.startswith("C").map({True: "Return", False: "Sale"})
    df["Revenue"] = df.Quantity * df.UnitPrice
    df["Month"] = df.InvoiceDate.dt.strftime("%Y-%m")
    first = ~df.duplicated(subset="InvoiceNo", keep="first")
    df["OrderFlag"] = (first & (df.Type == "Sale")).astype(int)

    sales = df.loc[df.Type == "Sale", "Revenue"].sum()
    returns = df.loc[df.Type == "Return", "Revenue"].sum()
    orders = int(df.OrderFlag.sum())
    monthly = df.groupby("Month").agg(revenue=("Revenue", "sum"), orders=("OrderFlag", "sum"))
    products = (df.groupby(["StockCode"]).agg(desc=("Description", "first"), value=("Revenue", "sum"))
                .sort_values("value", ascending=False).head(10))
    products["desc"] = products["desc"].str.slice(0, 28)
    countries = (df[df.Country != "United Kingdom"].groupby("Country")["Revenue"].sum()
                 .sort_values(ascending=False).head(8))
    return {
        "net": df.Revenue.sum(), "sales": sales, "returns": returns, "orders": orders,
        "aov": sales / orders if orders else 0.0, "return_rate": -returns / sales if sales else 0.0,
        "monthly": monthly, "products": products, "countries": countries,
    }

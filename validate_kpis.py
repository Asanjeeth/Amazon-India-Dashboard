
import pandas as pd

df = pd.read_excel("data/Amazon Sales Data India.xlsx")
df["Order_Date"] = pd.to_datetime(df["Order_Date"])

delivered = df[df["Order_Status"] == "Delivered"]
shipped = df[df["Order_Status"] == "Shipped"]
returned = df[df["Order_Status"] == "Returned"]
cancelled = df[df["Order_Status"] == "Cancelled"]

print("\n========== MANAGEMENT KPIs ==========")

total_orders = df["Order_ID"].nunique()
completed_sales = delivered["Total_Sales_INR"].sum()
completed_profit = delivered["Profit_INR"].sum()

kpis = {
    "Total Orders": total_orders,
    "Delivered Orders": len(delivered),
    "Completed Sales": completed_sales,
    "Completed Profit": completed_profit,
    "Delivered AOV": completed_sales / len(delivered),
    "Return Rate (%)": len(returned) / total_orders * 100,
    "Cancellation Rate (%)": len(cancelled) / total_orders * 100,
    "Shipped Orders": len(shipped),
}

for name, value in kpis.items():
    print(f"{name}: {value:,.2f}")

print("\n========== DELIVERED CATEGORY PERFORMANCE ==========")
print(
    delivered.groupby("Category").agg(
        Sales=("Total_Sales_INR", "sum"),
        Profit=("Profit_INR", "sum"),
        Orders=("Order_ID", "count")
    ).sort_values("Sales", ascending=False).round(2).to_string()
)

print("\n========== DELIVERED STATE PERFORMANCE ==========")
print(
    delivered.groupby("Ship_State").agg(
        Sales=("Total_Sales_INR", "sum"),
        Profit=("Profit_INR", "sum"),
        Orders=("Order_ID", "count")
    ).sort_values("Sales", ascending=False).round(2).to_string()
)

print("\n========== MONTHLY SALES TREND ==========")
print(
    delivered.groupby(delivered["Order_Date"].dt.to_period("M"))[
        "Total_Sales_INR"
    ].sum().to_string()
)

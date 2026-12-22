
import pandas as pd

df = pd.read_excel("data/Amazon Sales Data India.xlsx")

# Convert order dates into proper dates
df["Order_Date"] = pd.to_datetime(df["Order_Date"])

print("\n========== ORDER STATUS ANALYSIS ==========")
print(
    df.groupby("Order_Status").agg(
        Orders=("Order_ID", "count"),
        Sales=("Total_Sales_INR", "sum"),
        Profit=("Profit_INR", "sum"),
        Units=("Quantity", "sum")
    ).round(2).to_string()
)

print("\n========== CATEGORY PERFORMANCE ==========")
print(
    df.groupby("Category").agg(
        Orders=("Order_ID", "count"),
        Sales=("Total_Sales_INR", "sum"),
        Profit=("Profit_INR", "sum"),
        Units=("Quantity", "sum")
    ).round(2).sort_values(
        "Sales", ascending=False
    ).to_string()
)

print("\n========== PAYMENT METHODS ==========")
print(df["Payment_Method"].value_counts().to_string())

print("\n========== FULFILLMENT METHODS ==========")
print(df["Fulfillment"].value_counts().to_string())

print("\n========== GEOGRAPHIC PERFORMANCE ==========")
print(
    df.groupby("Ship_State").agg(
        Orders=("Order_ID", "count"),
        Sales=("Total_Sales_INR", "sum"),
        Profit=("Profit_INR", "sum")
    ).round(2).sort_values(
        "Sales", ascending=False
    ).to_string()
)

print("\n========== DATE VALIDATION ==========")
print("Earliest:", df["Order_Date"].min())
print("Latest:", df["Order_Date"].max())

print("\n========== PROFIT VALIDATION ==========")
print("Zero-profit records:", (df["Profit_INR"] == 0).sum())
print("Negative-profit records:", (df["Profit_INR"] < 0).sum())

print("\n========== AUDIT COMPLETE ==========")

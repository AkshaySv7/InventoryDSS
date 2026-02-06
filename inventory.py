import pandas as pd
from datetime import datetime

# Read Inventory
def load_inventory():
    return pd.read_excel("inventory.xlsx")

# Record a sale and update stock
def record_sale(product_id, quantity_sold):
    inventory = load_inventory()
    sales = pd.read_excel("sales.xlsx")
    
    # Add sale
    new_sale = pd.DataFrame({
        "Product ID": [product_id],
        "Quantity Sold": [quantity_sold],
        "Date": [datetime.today().strftime("%Y-%m-%d")]
    })
    sales = pd.concat([sales, new_sale], ignore_index=True)
    sales.to_excel("sales.xlsx", index=False)
    
    # Update inventory
    inventory.loc[inventory["Product ID"] == product_id, "Current Stock"] -= quantity_sold
    inventory.to_excel("inventory.xlsx", index=False)
    print(f"Sale of {quantity_sold} units of product {product_id} recorded.")

# Low stock alert
def low_stock_alert():
    inventory = load_inventory()
    low_stock = inventory[inventory["Current Stock"] <= inventory["Reorder Level"]]
    return low_stock

# Most demanded product
def most_demanded_product():
    sales = pd.read_excel("sales.xlsx")
    if sales.empty:
        return None
    total_sales = sales.groupby("Product ID")["Quantity Sold"].sum()
    return total_sales.idxmax()

# Daily sales report
def daily_sales_report(date_str):
    sales = pd.read_excel("sales.xlsx")
    daily_sales = sales[sales["Date"] == date_str]
    if daily_sales.empty:
        return pd.DataFrame()
    report = daily_sales.groupby("Product ID")["Quantity Sold"].sum().reset_index()
    return report

# Fast-moving / slow-moving products
def product_movement():
    sales = pd.read_excel("sales.xlsx")
    if sales.empty:
        return pd.DataFrame(), pd.DataFrame()
    total_sales = sales.groupby("Product ID")["Quantity Sold"].sum()
    
    # Thresholds (example: fast >=20, slow <20)
    fast_moving = total_sales[total_sales >= 20].reset_index()
    slow_moving = total_sales[total_sales < 20].reset_index()
    return fast_moving, slow_moving

# DSS Recommendation Report
def generate_dss_report():
    inventory = load_inventory()
    low_stock = inventory[inventory["Current Stock"] <= inventory["Reorder Level"]]
    low_stock["Recommendation"] = "Restock"
    low_stock.to_excel("dss_report.xlsx", index=False)
    return low_stock


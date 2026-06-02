import pandas as pd
import sys
from datetime import datetime, timedelta
import random

if len(sys.argv) < 3:
    print("Usage: python3 excel_cleaner.py <input_file> <output_file>")
    sys.exit(1)

input_file = sys.argv[1]
output_file = sys.argv[2]

# Load Excel
df = pd.read_excel(input_file)

# ---------------- CLEANING ----------------
df = df.drop_duplicates()
df = df.fillna(0)

# Trim whitespace in text columns
for col in df.select_dtypes(include=['object']).columns:
    df[col] = df[col].str.strip()

# ---------------- DATE HANDLING ----------------
if "Date" not in df.columns:
    print("⚠️ No 'Date' column found, adding random dates...")
    start_date = datetime(2024, 1, 1)
    df["Date"] = [
        start_date + timedelta(days=random.randint(0, 600)) for _ in range(len(df))
    ]
else:
    # Convert to datetime
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    # Replace missing/invalid dates with today
    df["Date"] = df["Date"].fillna(pd.Timestamp.today())

# Save cleaned file
df.to_excel(output_file, index=False)
print(f"✅ Cleaned Excel saved as {output_file}")

# ---------------- REPORT ----------------
sales_by_person = df.groupby("Salesperson")["Sales"].sum().reset_index()
sales_by_product = df.groupby("Product")["Sales"].sum().reset_index()
sales_by_month = df.groupby(df["Date"].dt.to_period("M"))["Sales"].sum().reset_index()
sales_by_month["Date"] = sales_by_month["Date"].astype(str)

with pd.ExcelWriter("sales_report.xlsx", engine="openpyxl") as writer:
    sales_by_person.to_excel(writer, sheet_name="By Salesperson", index=False)
    sales_by_product.to_excel(writer, sheet_name="By Product", index=False)
    sales_by_month.to_excel(writer, sheet_name="By Month", index=False)

print("✅ Sales report saved as sales_report.xlsx")

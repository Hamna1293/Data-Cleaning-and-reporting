import pandas as pd
import random
from datetime import datetime, timedelta

# Salespeople and products (intentionally messy with spaces)
salespeople = [" Aisha", "Bilal ", "Celine", "Danish", "Emaan", "Farah ", " Ghulam"]
products = [" Pen", "Notebook ", " Pencil", "Marker", "Eraser ", " Highlighter"]

# Generate 2000 random rows of messy data
data = []
for i in range(2000):
    person = random.choice(salespeople)
    product = random.choice(products)
    
    # Random sales (with some missing values)
    sales = random.choice([random.randint(10, 500), None, 0])
    
    # Random dates between Jan 2023 and Sep 2025
    random_days = random.randint(0, 1000)
    date = datetime(2023, 1, 1) + timedelta(days=random_days)
    
    # Add duplicates 10% of the time
    if random.random() < 0.1:
        data.append({"Salesperson": person, "Product": product, "Sales": sales, "Date": date})
    
    data.append({"Salesperson": person, "Product": product, "Sales": sales, "Date": date})

# Save to Excel
df = pd.DataFrame(data)
df.to_excel("big_raw_sales.xlsx", index=False, engine="openpyxl")

print("✅ Created big_raw_sales.xlsx with 2000+ messy rows")

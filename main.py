import pandas as pd
import os

# Read transaction data from Excel
df = pd.read_excel(
    "financial_data.xlsx",
    sheet_name="Transactions"
)

# Convert Date column into date format
df["Date"] = pd.to_datetime(
    df["Date"],
    errors="coerce",
    dayfirst=True
)

# Remove rows with invalid dates
df = df.dropna(subset=["Date"])

# Extract month and year
df["Month"] = df["Date"].dt.to_period("M").astype(str)

# Calculate monthly income and expenses
monthly_report = df.pivot_table(
    index="Month",
    columns="Type",
    values="Amount",
    aggfunc="sum",
    fill_value=0
)

# Make sure both columns exist
if "Income" not in monthly_report.columns:
    monthly_report["Income"] = 0

if "Expense" not in monthly_report.columns:
    monthly_report["Expense"] = 0

# Calculate monthly profit
monthly_report["Net Profit"] = (
    monthly_report["Income"]
    - monthly_report["Expense"]
)

# Rename columns
monthly_report = monthly_report.rename(
    columns={
        "Income": "Total Revenue",
        "Expense": "Total Expenses"
    }
)

# Arrange columns
monthly_report = monthly_report[
    ["Total Revenue", "Total Expenses", "Net Profit"]
]

# Create category-wise expense analysis
category_report = df[
    df["Type"] == "Expense"
].groupby(
    ["Month", "Category"]
)["Amount"].sum().reset_index()

# Rename category report column
category_report = category_report.rename(
    columns={"Amount": "Total Expense"}
)

# Create reports folder
os.makedirs("reports", exist_ok=True)

# Export reports into Excel
with pd.ExcelWriter(
    "reports/Monthly_Financial_Performance.xlsx",
    engine="openpyxl"
) as writer:

    monthly_report.to_excel(
        writer,
        sheet_name="Monthly Summary"
    )

    category_report.to_excel(
        writer,
        sheet_name="Category Analysis",
        index=False
    )

# Display results
print("MONTHLY FINANCIAL PERFORMANCE")
print("--------------------------------")

print(monthly_report)

print("--------------------------------")
print("CATEGORY-WISE EXPENSE ANALYSIS")

print(category_report)

print("--------------------------------")
print("Monthly Financial Report Generated Successfully!")

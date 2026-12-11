import pandas as pd
import random
from faker import Faker

fake = Faker()

# =========================
# BRANCH DETAILS
# =========================

branches = []

cities = [
    "Hyderabad",
    "Bangalore",
    "Mumbai",
    "Chennai",
    "Pune"
]

regions = [
    "South",
    "South",
    "West",
    "South",
    "West"
]

for i in range(20):
    branches.append({
        "Branch_ID": f"B{i+1:03d}",
        "Branch_Name": f"Branch_{i+1}",
        "City": cities[i % len(cities)],
        "Region": regions[i % len(regions)]
    })

branch_df = pd.DataFrame(branches)

# =========================
# CUSTOMER DETAILS
# =========================

customers = []

employment_types = [
    "Salaried",
    "Business",
    "Self Employed",
    "Government"
]

for i in range(500):
    customers.append({
        "Customer_ID": f"C{i+1:03d}",
        "Customer_Name": fake.name(),
        "Age": random.randint(18, 65),
        "Employment_Type": random.choice(employment_types),
        "Monthly_Income": random.randint(20000, 150000),
        "City": random.choice(cities),
        "Branch_ID": f"B{random.randint(1,20):03d}"
    })

customer_df = pd.DataFrame(customers)

# =========================
# LOAN APPLICATIONS
# =========================

loan_types = [
    "Personal",
    "Home",
    "Vehicle"
]

loan_statuses = [
    "Approved",
    "Rejected",
    "Pending"
]

loans = []

for i in range(700):

    loan_amount = random.randint(100000, 5000000)
    tenure = random.choice([12, 24, 36, 48, 60])
    interest_rate = round(random.uniform(6, 15), 2)

    loans.append({
        "Loan_ID": f"L{i+1:03d}",
        "Customer_ID": f"C{random.randint(1,500):03d}",
        "Loan_Type": random.choice(loan_types),
        "Loan_Amount": loan_amount,
        "Interest_Rate": interest_rate,
        "Loan_Tenure_Months": tenure,
        "EMI_Amount": round(loan_amount / tenure, 2),
        "Application_Date": fake.date_between(
            start_date="-2y",
            end_date="today"
        ),
        "Loan_Status": random.choice(loan_statuses),
        "Branch_ID": f"B{random.randint(1,20):03d}"
    })

loan_df = pd.DataFrame(loans)

# =========================
# REPAYMENT HISTORY
# =========================

repayments = []

payment_statuses = [
    "Paid",
    "Pending",
    "Partial"
]

for i in range(3000):

    amount_due = random.randint(5000, 50000)
    amount_paid = random.randint(0, amount_due)

    repayments.append({
        "Repayment_ID": f"R{i+1:04d}",
        "Loan_ID": f"L{random.randint(1,700):03d}",
        "Due_Date": fake.date_between(
            start_date="-2y",
            end_date="today"
        ),
        "Payment_Date": fake.date_between(
            start_date="-2y",
            end_date="today"
        ),
        "Amount_Due": amount_due,
        "Amount_Paid": amount_paid,
        "Payment_Status": random.choice(payment_statuses)
    })

repayment_df = pd.DataFrame(repayments)

# =========================
# CREATE DATA QUALITY ISSUES
# =========================

# Duplicate customer
customer_df = pd.concat(
    [customer_df, customer_df.iloc[[0]]],
    ignore_index=True
)

# Missing income
customer_df.loc[10, "Monthly_Income"] = None

# Missing employment type
customer_df.loc[20, "Employment_Type"] = None

# Inconsistent city names
customer_df.loc[30, "City"] = "hyd"
customer_df.loc[31, "City"] = "HYD"

# Invalid age
customer_df.loc[40, "Age"] = 120

# Negative income
customer_df.loc[50, "Monthly_Income"] = -5000

# Inconsistent loan status
loan_df.loc[5, "Loan_Status"] = "approved"
loan_df.loc[6, "Loan_Status"] = "APPROVED"

# Missing payment date
repayment_df.loc[15, "Payment_Date"] = None

# =========================
# EXPORT EXCEL FILE
# =========================

with pd.ExcelWriter(
    "Banking_Risk_Analysis_Raw.xlsx",
    engine="openpyxl"
) as writer:

    customer_df.to_excel(
        writer,
        sheet_name="Customer_Details",
        index=False
    )

    loan_df.to_excel(
        writer,
        sheet_name="Loan_Applications",
        index=False
    )

    repayment_df.to_excel(
        writer,
        sheet_name="Repayment_History",
        index=False
    )

    branch_df.to_excel(
        writer,
        sheet_name="Branch_Details",
        index=False
    )

print("===================================")
print("Workbook Created Successfully")
print("File: Banking_Risk_Analysis_Raw.xlsx")
print("===================================")
#!/usr/bin/env python
# coding: utf-8

# In[12]:


import pandas as pd
import numpy as np
import os
from datetime import datetime

print("Customer Intelligence Automation Started!")
print("Date:", datetime.now().strftime("%d-%m-%Y"))
print("All libraries imported successfully.")


# In[13]:


import pandas as pd
import os

file_path = r"C:\Users\Lenovo\Desktop\Customer_Performance_Intelligence\Claened_Data\Customer_Performance_Cleaneed_Data.xlsx"

df = pd.read_excel(file_path)

print("Dataset loaded successfully!")
print("Rows:", df.shape[0])
print("Columns:", df.shape[1])

df.head()


# In[14]:


# Display all column names

for i, col in enumerate(df.columns, 1):
    print(i, col)

print("\nTotal Columns:", len(df.columns))


# In[15]:


print("===== DATA QUALITY REPORT =====")

print("Total Customers:", len(df))
print("Total Columns:", len(df.columns))

print("Duplicate Rows:", df.duplicated().sum())

print("\nMissing Values:")
print(df.isnull().sum()[df.isnull().sum() > 0])

print("\nUnique Customer IDs:", df["ID"].nunique())

print("\n===== CHECK COMPLETED =====")


# In[16]:


print("Original Income Missing:",
      df["Income"].isnull().sum())

print("Cleaned Income Missing:",
      df["Income_cleaned"].isnull().sum())

print("Original Income Average:",
      df["Income"].mean())

print("Cleaned Income Average:",
      df["Income_cleaned"].mean())


# In[17]:


#Generate Automated Excel Reports:
import os
import pandas as pd

report_folder = r"C:\Users\Lenovo\Desktop\Customer_Performance_Intelligence\Automation"

os.makedirs(report_folder, exist_ok=True)

quality_report = pd.DataFrame({
    "Metric": [
        "Total Customers",
        "Total Columns",
        "Duplicate Rows",
        "Unique Customer IDs",
        "Original Income Missing",
        "Cleaned Income Missing"
    ],
    "Value": [
        len(df),
        len(df.columns),
        df.duplicated().sum(),
        df["ID"].nunique(),
        df["Income"].isnull().sum(),
        df["Income_cleaned"].isnull().sum()
    ]
})

file_name = os.path.join(
    report_folder,
    "Customer_Data_Quality_Report.xlsx"
)

quality_report.to_excel(file_name, index=False)

print("Automated Report Generated Successfully!")
print(file_name)


# In[18]:


print(df.columns.tolist())


# In[19]:


# AUTOMATED BUSINESS KPI REPORT

total_customers = df["ID"].nunique()

total_spending = df["Total Spending"].sum()

avg_spending = df["Total Spending"].mean()

avg_income = df["Income_cleaned"].mean()

campaign_response_rate = df["Response"].mean() * 100

avg_age = df["Age"].mean()


kpi_report = pd.DataFrame({
    "KPI": [
        "Total Customers",
        "Total Spending",
        "Average Spending",
        "Average Income",
        "Campaign Response Rate",
        "Average Age"
    ],

    "Value": [
        total_customers,
        total_spending,
        avg_spending,
        avg_income,
        campaign_response_rate,
        avg_age
    ]
})

print("===== CUSTOMER BUSINESS KPI REPORT =====")

display(kpi_report.round(2))


# In[20]:


# Export Automated KPI Report

kpi_file = os.path.join(
    report_folder,
    "Customer_Business_KPI_Report.xlsx"
)

kpi_report.to_excel(kpi_file, index=False)

print("KPI Report Generated Successfully!")
print("Saved at:", kpi_file)


# In[21]:


#Customer Segmentation Automation:
print("Income Groups:")
print(df["Income Group"].value_counts())

print("\nSpending Segments:")
print(df["Spending Segment"].value_counts())

print("\nAge Groups:")
print(df["Age_group"].value_counts())

print("\nRecency Groups:")
print(df["Recency Group"].value_counts())


# In[22]:


# Customer Segmentation Automation

segmentation_file = os.path.join(
    report_folder,
    "Customer_Segmentation_Report.xlsx"
)

with pd.ExcelWriter(segmentation_file) as writer:

    df["Income Group"].value_counts().rename_axis(
        "Income Group"
    ).reset_index(name="Customers").to_excel(
        writer, sheet_name="Income", index=False
    )

    df["Spending Segment"].value_counts().rename_axis(
        "Spending Segment"
    ).reset_index(name="Customers").to_excel(
        writer, sheet_name="Spending", index=False
    )

    df["Age_group"].value_counts().rename_axis(
        "Age Group"
    ).reset_index(name="Customers").to_excel(
        writer, sheet_name="Age", index=False
    )

    df["Recency Group"].value_counts().rename_axis(
        "Recency Group"
    ).reset_index(name="Customers").to_excel(
        writer, sheet_name="Recency", index=False
    )

print("Segmentation Report Generated Successfully!")
print(segmentation_file)


# In[ ]:





# In[ ]:





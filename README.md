# 📊 FP\&A Monthly Close Pack — Excel VBA Automation

### **One‑Click Close Pack Generator | Automated ETL | Financial Dashboards | Variance Analysis**

This project showcases a **fully automated FP\&A Monthly Close Pack** built entirely in **Excel using VBA macros**.  
With a single click, the system imports raw transactions, cleans and maps them using configurable rules, refreshes pivots and dashboards, and exports a professional PDF close pack for executive review.

It demonstrates strong **FP\&A domain expertise** combined with **Excel automation engineering**, making it ideal for finance, business analyst, and data roles.

***

## ⭐ What This Project Does

This automated close pack performs the full month‑end workflow:

### ✔ **1. Import Transactions**

*   User selects a CSV file
*   Data is validated and appended to the raw table
*   Automatically prepares the dataset for mapping

### ✔ **2. Clean & Categorize the Data**

A rule‑based engine uses **vendor** and **keyword** matching to automatically assign:

*   Category
*   P\&L Line
*   Department
*   Month (derived from transaction date)
*   Mapping status (Yes/No)

Unmapped items are flagged for review.

### ✔ **3. Refresh All FP\&A Outputs**

The macros update:

*   Actuals pivot
*   Budget pivot
*   Variance calculations
*   KPI summary tiles
*   Spend by category chart
*   Monthly trend chart
*   Variance comments

### ✔ **4. Export a Professional PDF Close Pack**

The final PDF includes:

*   Dashboard
*   P\&L summary
*   Variance commentary

One click produces the complete management-ready package.

***

## 📌 Financial Insights Example (January 2026)

**Total Spend:** $46,331.96  
**Budget:** $62,500  
**Variance:** –$16,168.04 (Favorable)  
**Variance %:** –25.87%

### **Top Over‑Budget Categories**

*   Travel
*   Office Supplies
*   Shipping

### **Top Under‑Budget Categories**

*   Marketing
*   Rent
*   SaaS

***

## 🧠 Skills Demonstrated

### **FP\&A & Finance Skills**

*   Month‑end close
*   Budgeting & forecasting
*   Variance analysis (Actual vs Budget)
*   Spend categorization
*   Financial storytelling
*   Executive dashboard design

### **Technical Skills**

*   VBA automation (modular macros)
*   Excel pivot tables & data modeling
*   ETL workflow inside Excel (Import → Transform → Output)
*   Rule-based mapping using dictionaries
*   Automated PDF reporting
*   Clean UI with dashboard KPIs and charts

***

## 🔧 Overview of VBA Automation

### **Master Macro**

A single button triggers the entire pipeline:

```vba
Run_ClosePack
```

This macro runs:

1.  `Import_TransactionsCSV`
2.  `Clean_And_Map_Transactions`
3.  `Refresh_All`
4.  `Export_ClosePackPDF`

***

### **Import Module**

Handles:

*   File selection
*   Raw data import
*   Validation of rows
*   Appending to `tblRaw`

***

### **Clean & Mapping Module**

Implements:

*   Vendor matching
*   Keyword matching
*   Category + P\&L Line assignment
*   Month derivation
*   Unmapped detection
*   Dictionary-driven rules engine

***

### **Export Module**

Produces a clean, timestamped PDF containing:

*   Dashboard
*   P\&L
*   Variance Comments

***

## 📈 Dashboard Elements

Your dashboard includes:

*   **KPI Cards:** Total Spend, Budget, Variance $, Variance %
*   **Spend by Category Chart**
*   **Monthly Trend Chart**
*   **Variance Drivers Section**
*   **Last Refresh Timestamp**
*   Clean FP\&A‑standard styling for executives

***

## 🚀 How to Use This Workbook

1.  Open `FPnA_ClosePack.xlsm`
2.  Enable Macros
3.  Go to the **Dashboard** tab
4.  Click **Run Monthly Close**
5.  Select your CSV file when prompted
6.  Wait for automation to complete
7.  Your PDF Close Pack is generated automatically

***

## 🔮 Future Enhancements

*   Power BI version of the dashboard
*   Rolling 12‑month close pack
*   Automated email delivery of the PDF
*   Office Scripts version for Excel Web
*   Vendor‑level spend analysis
*   Forecast integration

***

## Sruthi Swaminathan
**FP\&A Automation | Excel VBA | Financial Modeling | Data Analytics**




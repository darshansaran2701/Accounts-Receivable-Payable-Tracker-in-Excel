# 📊 Accounts Receivable & Accounts Payable (AR/AP) Management Tracker

A comprehensive, corporate-grade **Accounts Receivable (AR) and Accounts Payable (AP) Tracker** built in Microsoft Excel (`Accounts_Receivable_Payable_Tracker.xlsx`). Designed to simulate real-world small-to-medium enterprise (SME) working capital operations, this workbook automates customer invoice collections, vendor bill disbursements, overdue aging schedules, and monthly net cash flow reporting.

## 🎯 Project Overview

Managing liquidity requires real-time visibility into incoming customer payments and outgoing supplier obligations. Instead of static spreadsheets, this workbook functions as a fully linked, scalable financial management system featuring:

- **Executive KPI Dashboard:** Real-time visibility into gross receivables/payables, settled vs. open balances, overdue invoice counts, and net operating cash flow.
- **Automated Aging & Status Engine:** Zero-maintenance formulas that dynamically classify every transaction into `Paid`, `Partially Paid`, `Pending`, or `Overdue` and compute exact days past due.
- **Scalable Data Architecture:** Built using structured Excel Tables (`AR_Invoices_Table` and `AP_Bills_Table`) and dynamic formula ranges so new transactions roll up automatically without breaking references.
- **Indian Corporate Context:** Pre-populated with 56 realistic Indian B2B transactions (28 AR invoices, 28 AP bills) across Q1–Q3 FY 2026–27, formatted in Indian Rupees (`₹`) and `DD-MM-YYYY` dates.

## 🗂️ Workbook Architecture

The workbook is organized into five interconnected worksheets:

| Worksheet | Purpose & Key Components |
| :--- | :--- |
| **`Dashboard`** | Executive summary featuring 10 live KPI cards, 4 financial charts (Collections vs. Payments, Net Cash Flow Trend, AR vs. AP Comparison, Payment Status Mix), and an actionable Overdue Exposure watchlist. |
| **`Accounts Receivable`** | Structured ledger tracking customer invoices, partial/full receipts, auto-calculated outstanding balances, aging days, conditional formatting, and customer dropdown validation. |
| **`Accounts Payable`** | Structured ledger tracking supplier bills, disbursements, vendor credit terms, aging schedules, conditional formatting, and vendor dropdown validation. |
| **`Monthly Summary`** | Automated monthly cash inflow/outflow rollup (`Apr-26` to `Dec-26`), Customer-wise Outstanding AR breakdown, Supplier-wise Outstanding AP breakdown, and status count summaries. |
| **`Instructions & Data Guide`** | Built-in Standard Operating Procedure (SOP) detailing workflows for logging invoices, recording partial payments, and interpreting dashboard metrics. |

## ⚙️ Excel Formulas & Technical Features

- **Dynamic Conditional Aggregations (`SUMIFS`, `COUNTIF`, `EOMONTH`):**
  - Automatically rolls up monthly invoiced sales, collections, supplier bills, and disbursements across expandable table ranges (`Rows 7:200`).
- **Automated Payment Status Logic (`IF`, `TODAY`):**
  ```excel
  =IF(E7="","",IF(G7<=0,"Paid",IF(TODAY()>D7,"Overdue",IF(F7>0,"Partially Paid","Pending"))))
  ```
- **Error-Proof Overdue Aging (`IF`, `OR`, `TODAY`):**
  ```excel
  =IF(OR(E7="",G7<=0,TODAY()<=D7),0,TODAY()-D7)
  ```
  *(Guarantees that fully settled invoices/bills reset to `0` days overdue regardless of payment date).*
- **Conditional Formatting Rules:** Visual status badges that automatically highlight rows/cells in **Red** (`Overdue`), **Green** (`Paid`), **Orange** (`Partially Paid`), and **Yellow** (`Pending`).
- **Data Validation:** Controlled dropdown lists for Customer Names and Supplier Names to ensure clean party-wise reporting.
- **Structured Excel Tables:** Auto-expanding tables that propagate formulas and formatting seamlessly when new rows are added.

## 🚀 How to Use

1. **Download the Workbook:** Clone this repository or download `Accounts_Receivable_Payable_Tracker.xlsx` directly.
2. **Open in Microsoft Excel:** Open the file in Microsoft Excel (Desktop or Excel 365) to ensure full support for dynamic formulas and chart rendering.
3. **Log New Transactions:**
   - Navigate to `Accounts Receivable` or `Accounts Payable`.
   - Enter a new record in the first blank row immediately below the table—formulas, dropdowns, and conditional formatting will expand automatically.
4. **Update Payments:**
   - Update the **Amount Received (₹)** or **Amount Paid (₹)** column and enter the **Payment Date**. All statuses, aging counters, monthly summaries, and dashboard KPIs update instantaneously.

## 📈 Key Financial Metrics Tracked

- **Gross Accounts Receivable & Payable:** Total billed revenue vs. total vendor obligations.
- **Collection & Payment Realization:** Total cash collected vs. disbursed to date.
- **Open Working Capital Exposure:** Remaining unpaid customer receivables vs. unpaid vendor payables.
- **Overdue Aging Risk:** Count of past-due customer invoices and vendor bills requiring immediate treasury action.
- **Net Operating Cash Flow:** `Total Amount Received - Total Amount Paid`

## 🛠️ Tools & Skills Demonstrated

- **Financial Modeling & Accounting:** Working Capital Management, AR/AP Aging Analysis, Cash Flow Tracking.
- **Microsoft Excel:** Nested Logical Formulas (`IF`, `OR`, `IFERROR`), Dynamic Date Math (`TODAY`, `EOMONTH`), Multi-Criteria Aggregations (`SUMIFS`, `COUNTIF`), Structured Tables, Data Validation, Conditional Formatting, and Executive Dashboard Design.

## 📄 License

This project is open-source and available under the [MIT License](LICENSE). Feel free to fork, customize, and adapt it for personal portfolios or business operations.

# Finance Portfolio · Amr Abouraya

Excel models and Python tools for finance teams: cash forecasting, management reporting, budgeting, valuation and month-end automation.

Everything here runs on **made-up, illustrative numbers**. No employer or client data is used.

---

## 📊 Excel model templates

Five ready-to-use models, built to the same standard: inputs in blue on yellow cells, formulas in black, links in green, a cover sheet with instructions, and no hard-coded results.

These are **lite versions** for portfolio use. The full versions include extra sheets (listed below).

| # | Template | What it does | Lite includes | Full version adds |
|---|---|---|---|---|
| 1 | [13-Week Cash Flow Forecast](excel-templates/01_13-Week_Cash_Flow_Forecast_LITE.xlsx) | Weekly cash in and out for the next 13 weeks, with low-cash alerts | Inputs, Forecast | Actual vs Forecast |
| 2 | [Monthly Reporting Pack](excel-templates/02_Monthly_Reporting_Pack_LITE.xlsx) | Trial balance → management P&L and balance sheet | TB Input, P&L, Balance Sheet | KPIs, Action Note |
| 3 | [Annual Budget & Headcount](excel-templates/03_Annual_Budget_and_Headcount_LITE.xlsx) | Driver-based 12-month budget with a headcount plan | Drivers, Headcount, Budget | Actuals, Budget vs Actual |
| 4 | [DCF Valuation](excel-templates/04_DCF_Valuation_LITE.xlsx) | 5-year discounted cash flow with WACC and terminal value | Inputs, DCF | Sensitivity, Summary |
| 5 | [3-Statement Model](excel-templates/05_3-Statement_Financial_Model_LITE.xlsx) | Linked P&L, balance sheet and cash flow that balances every year | Inputs, P&L, Balance Sheet, Cash Flow | Ratios |

### Previews

**13-week cash flow forecast**: closing cash by week, headroom against the minimum, and low-cash flags.

![13-week cash flow forecast](excel-templates/screenshots/01_Forecast.png)

**Management P&L**: actual vs prior month and budget, with favourable and adverse variances.

![Management P&L](excel-templates/screenshots/02_PandL.png)

**Annual budget**: revenue drivers, people costs from the headcount plan, EBITDA by month.

![Annual budget](excel-templates/screenshots/03_Budget.png)

**DCF valuation**: free cash flow, discounting, terminal value and equity value.

![DCF valuation](excel-templates/screenshots/04_DCF.png)

**3-statement model**: the balance sheet balances in every year (check row = 0).

![3-statement balance sheet](excel-templates/screenshots/05_Balance_Sheet.png)

---

## 🐍 Python finance tools

| Tool | What it does |
|---|---|
| [Bank-to-ledger reconciliation matcher](python-tools/bank-reconciliation/) | Matches bank lines to ledger lines in four passes (reference, amount and date, similar text, batch payments), then builds the bank reconciliation in Excel. Comes with sample data and tests. |

More tools coming: duplicate invoice finder, weekly cash forecast builder, AI-drafted variance commentary.

---

## About

Finance professional in Cairo working in multinational group finance: record-to-report, cash forecasting, IFRS, audit and finance automation. FMVA®, ACCA in progress.

See my [GitHub profile](https://github.com/amrashrafabouraya) for more.

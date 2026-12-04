# Bank-to-ledger reconciliation matcher

A small Python tool that matches bank statement lines to cash-book (ledger) lines, lists what is left over, and builds the bank reconciliation statement in Excel.

It automates the slowest part of a month-end bank rec: ticking off hundreds of lines by hand, including the awkward ones such as batch payments, typos in references and timing differences.

## How it matches

| Pass | Rule | Catches |
|---|---|---|
| 1 | Same amount **and** same reference (ignoring spaces, dashes and case) | `INV-1043` in the ledger vs `INV1043` on the bank line |
| 2 | Same amount within ±3 days, only one candidate | Payments with no reference on the bank line |
| 3 | Same amount and similar reference or description (≥ 80% similar) | Typos and truncation, for example `INV 1O44` vs `INV-1044` |
| 4 | One bank line equals the sum of 2–3 ledger lines | Payroll batches, combined customer deposits |

What is left over is classified for follow-up:

- **Bank only**: fees, interest, direct debits not yet booked in the ledger
- **Ledger only**: deposits in transit and outstanding payments

## Output

`reconciliation.xlsx` with four sheets:

| Sheet | Content |
|---|---|
| Reconciliation | Bank balance → adjusted bank balance, ledger balance → adjusted ledger balance, **difference (must be zero)** |
| Matched | Every match with the rule that made it |
| Bank only | Items to book, with a suggested action |
| Ledger only | Items in transit or outstanding, with a suggested action |

## Run it

```bash
pip install -r requirements.txt
python bank_rec.py sample_data/bank_statement.csv sample_data/ledger.csv --opening 50000 --out reconciliation.xlsx
```

Result on the sample data:

```
Bank lines matched: 14/17  |  ledger lines matched: 17/20
  1. Amount + reference: 10
  2. Amount + date: 1
  3. Amount + similar text: 1
  4. One-to-many: 2

  Closing balance per bank statement                         50,517.10
  Add: deposits in transit                                    3,300.00
  Less: outstanding payments                                 -4,500.00
  Adjusted bank balance                                      49,317.10

  Closing balance per ledger                                 49,620.00
  Add / (less): bank-only items to book                        -302.90
  Adjusted ledger balance                                    49,317.10

  Difference (must be zero)                                       0.00
```

## Your own data

Export the bank statement and the cash-book from your system (Odoo, SAP, Excel…) as CSV files with these columns:

| Column | Format |
|---|---|
| `date` | `YYYY-MM-DD` |
| `description` | text |
| `reference` | text (can be empty) |
| `amount` | number: positive = money in, negative = money out |

## Tests

```bash
python -m pytest -q tests
```

The tests check that the reconciliation balances to zero, that every matching rule is used, and that the right items are left unmatched.

---

*Sample data is made up for illustration ("Example Co", November 2026). No real company or bank data is used.*

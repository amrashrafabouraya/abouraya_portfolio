"""Bank-to-ledger reconciliation matcher.

Matches bank statement lines to cash-book (ledger) lines in four passes,
then builds the reconciliation statement and an Excel report.

Usage:
    python bank_rec.py sample_data/bank_statement.csv sample_data/ledger.csv \
        --opening 50000 --out reconciliation.xlsx

Both CSV files need the columns: date, description, reference, amount
(amount: positive = money in, negative = money out).
"""
from __future__ import annotations

import argparse
import re
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from itertools import combinations

import pandas as pd

REQUIRED = ["date", "description", "reference", "amount"]


# ---------------------------------------------------------------- loading
def load(path: str, source: str) -> pd.DataFrame:
    df = pd.read_csv(path, dtype={"reference": str})
    missing = [c for c in REQUIRED if c not in df.columns]
    if missing:
        raise ValueError(f"{path} is missing columns: {', '.join(missing)}")
    df = df[REQUIRED].copy()
    df["date"] = pd.to_datetime(df["date"], format="%Y-%m-%d")
    df["amount"] = df["amount"].astype(float).round(2)
    df["reference"] = df["reference"].fillna("")
    df["description"] = df["description"].fillna("")
    df.insert(0, "id", [f"{source}{i + 1:03d}" for i in range(len(df))])
    return df.reset_index(drop=True)


def norm_ref(text: str) -> str:
    """Upper-case and keep letters/digits only, so 'INV-1042 ' == 'inv1042'."""
    return re.sub(r"[^A-Z0-9]", "", str(text).upper())


# ---------------------------------------------------------------- matching
@dataclass
class Match:
    rule: str
    bank_ids: list[str]
    ledger_ids: list[str]
    amount: float


@dataclass
class Result:
    matches: list[Match] = field(default_factory=list)
    bank_open: set[str] = field(default_factory=set)
    ledger_open: set[str] = field(default_factory=set)


def reconcile(bank: pd.DataFrame, ledger: pd.DataFrame,
              date_window: int = 3, fuzzy_window: int = 10,
              fuzzy_threshold: float = 0.8, max_group: int = 3) -> Result:
    res = Result(bank_open=set(bank["id"]), ledger_open=set(ledger["id"]))
    b = bank.set_index("id")
    g = ledger.set_index("id")

    def take(rule, bids, lids):
        res.matches.append(Match(rule, list(bids), list(lids), round(float(b.loc[list(bids), "amount"].sum()), 2)))
        res.bank_open -= set(bids)
        res.ledger_open -= set(lids)

    def days(d1, d2):
        return abs((d1 - d2).days)

    # Pass 1: same amount + same reference, within the fuzzy window
    for bid in sorted(res.bank_open):
        r = b.loc[bid]
        ref = norm_ref(r["reference"])
        if not ref:
            continue
        cands = [lid for lid in sorted(res.ledger_open)
                 if g.loc[lid, "amount"] == r["amount"] and norm_ref(g.loc[lid, "reference"]) == ref
                 and days(g.loc[lid, "date"], r["date"]) <= fuzzy_window]
        if cands:
            take("1. Amount + reference", [bid], [min(cands, key=lambda x: days(g.loc[x, "date"], r["date"]))])

    # Pass 2: same amount, within the date window, only one candidate
    for bid in sorted(res.bank_open):
        r = b.loc[bid]
        cands = [lid for lid in sorted(res.ledger_open)
                 if g.loc[lid, "amount"] == r["amount"] and days(g.loc[lid, "date"], r["date"]) <= date_window]
        if len(cands) == 1:
            take("2. Amount + date", [bid], cands)

    # Pass 3: same amount, similar reference or description (typos, bank truncation)
    for bid in sorted(res.bank_open):
        r = b.loc[bid]
        best, score = None, 0.0
        for lid in sorted(res.ledger_open):
            l = g.loc[lid]
            if l["amount"] != r["amount"] or days(l["date"], r["date"]) > fuzzy_window:
                continue
            s = max(SequenceMatcher(None, norm_ref(r["reference"]), norm_ref(l["reference"])).ratio(),
                    SequenceMatcher(None, r["description"].upper(), l["description"].upper()).ratio())
            if s > score:
                best, score = lid, s
        if best is not None and score >= fuzzy_threshold:
            take("3. Amount + similar text", [bid], [best])

    # Pass 4: one bank line = sum of 2..max_group ledger lines (batch payments, combined deposits)
    for bid in sorted(res.bank_open):
        r = b.loc[bid]
        pool = [lid for lid in sorted(res.ledger_open)
                if days(g.loc[lid, "date"], r["date"]) <= date_window
                and (g.loc[lid, "amount"] > 0) == (r["amount"] > 0)]
        pool = pool[:15]  # keep the search small
        found = None
        for n in range(2, max_group + 1):
            for combo in combinations(pool, n):
                if round(float(g.loc[list(combo), "amount"].sum()), 2) == r["amount"]:
                    found = combo
                    break
            if found:
                break
        if found:
            take("4. One-to-many", [bid], found)

    return res


# ---------------------------------------------------------------- reporting
def statement(bank: pd.DataFrame, ledger: pd.DataFrame, res: Result, opening: float) -> pd.DataFrame:
    bank_close = round(opening + bank["amount"].sum(), 2)
    ledger_close = round(opening + ledger["amount"].sum(), 2)
    lo = ledger[ledger["id"].isin(res.ledger_open)]
    bo = bank[bank["id"].isin(res.bank_open)]
    in_transit = round(lo.loc[lo["amount"] > 0, "amount"].sum(), 2)
    outstanding = round(lo.loc[lo["amount"] < 0, "amount"].sum(), 2)
    bank_only = round(bo["amount"].sum(), 2)
    adj_bank = round(bank_close + in_transit + outstanding, 2)
    adj_ledger = round(ledger_close + bank_only, 2)
    rows = [
        ("Closing balance per bank statement", bank_close),
        ("Add: deposits in transit (in ledger, not yet in bank)", in_transit),
        ("Less: outstanding payments (in ledger, not yet cleared)", outstanding),
        ("Adjusted bank balance", adj_bank),
        ("", None),
        ("Closing balance per ledger", ledger_close),
        ("Add / (less): bank-only items to book (fees, interest, direct debits)", bank_only),
        ("Adjusted ledger balance", adj_ledger),
        ("", None),
        ("Difference (must be zero)", round(adj_bank - adj_ledger, 2)),
    ]
    return pd.DataFrame(rows, columns=["Line", "Amount"])


def matched_table(bank, ledger, res: Result) -> pd.DataFrame:
    b, g = bank.set_index("id"), ledger.set_index("id")
    rows = []
    for i, m in enumerate(res.matches, 1):
        rows.append({
            "match_no": i, "rule": m.rule, "amount": m.amount,
            "bank_ids": ", ".join(m.bank_ids), "bank_date": b.loc[m.bank_ids[0], "date"].date(),
            "bank_description": b.loc[m.bank_ids[0], "description"],
            "ledger_ids": ", ".join(m.ledger_ids),
            "ledger_refs": ", ".join(g.loc[m.ledger_ids, "reference"].astype(str)),
        })
    return pd.DataFrame(rows)


def write_excel(path, bank, ledger, res, stmt):
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    bo = bank[bank["id"].isin(res.bank_open)].assign(suggested_action="Book in ledger (check: fee, interest, direct debit?)")
    lo = ledger[ledger["id"].isin(res.ledger_open)].copy()
    lo["suggested_action"] = lo["amount"].apply(lambda a: "Deposit in transit: check it clears next week" if a > 0
                                                else "Outstanding payment: check it clears, chase if old")
    sheets = {"Reconciliation": stmt, "Matched": matched_table(bank, ledger, res),
              "Bank only": bo, "Ledger only": lo}
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        for name, df in sheets.items():
            df.to_excel(xw, sheet_name=name, index=False)
            ws = xw.sheets[name]
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="2B2B2B")
            for i, col in enumerate(df.columns, 1):
                width = max([len(str(col))] + [len(str(v)) for v in df[col].tolist()]) + 2
                ws.column_dimensions[get_column_letter(i)].width = min(width, 70)
            for row in ws.iter_rows(min_row=2):
                for c in row:
                    if isinstance(c.value, float):
                        c.number_format = "#,##0.00;(#,##0.00);-"
                    c.font = Font(name="Arial", size=10, bold=c.font.bold)


# ---------------------------------------------------------------- CLI
def main(argv=None):
    ap = argparse.ArgumentParser(description="Match bank statement lines to ledger lines and build the bank reconciliation.")
    ap.add_argument("bank_csv")
    ap.add_argument("ledger_csv")
    ap.add_argument("--opening", type=float, required=True, help="Opening balance (same in bank and ledger)")
    ap.add_argument("--out", default="reconciliation.xlsx")
    ap.add_argument("--date-window", type=int, default=3)
    a = ap.parse_args(argv)

    bank, ledger = load(a.bank_csv, "B"), load(a.ledger_csv, "L")
    res = reconcile(bank, ledger, date_window=a.date_window)
    stmt = statement(bank, ledger, res, a.opening)
    write_excel(a.out, bank, ledger, res, stmt)

    matched_lines = len(bank) - len(res.bank_open)
    print(f"Bank lines matched: {matched_lines}/{len(bank)}  |  ledger lines matched: {len(ledger) - len(res.ledger_open)}/{len(ledger)}")
    for rule in sorted({m.rule for m in res.matches}):
        print(f"  {rule}: {sum(1 for m in res.matches if m.rule == rule)}")
    print()
    for _, r in stmt.iterrows():
        print(f"  {r['Line']:<72}{'' if pd.isna(r['Amount']) else f'{r.Amount:>14,.2f}'}")
    print(f"\nReport saved to {a.out}")
    return res, stmt


if __name__ == "__main__":
    main()

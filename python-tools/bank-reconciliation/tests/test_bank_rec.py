from pathlib import Path
import sys

HERE = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(HERE))
import bank_rec  # noqa: E402

DATA = HERE / "sample_data"


def run(tmp_path):
    return bank_rec.main([str(DATA / "bank_statement.csv"), str(DATA / "ledger.csv"),
                          "--opening", "50000", "--out", str(tmp_path / "rec.xlsx")])


def test_reconciliation_balances(tmp_path):
    res, stmt = run(tmp_path)
    diff = stmt.loc[stmt["Line"] == "Difference (must be zero)", "Amount"].iloc[0]
    assert diff == 0
    assert (tmp_path / "rec.xlsx").exists()


def test_each_rule_is_used(tmp_path):
    res, _ = run(tmp_path)
    rules = {m.rule for m in res.matches}
    assert rules == {"1. Amount + reference", "2. Amount + date", "3. Amount + similar text", "4. One-to-many"}


def test_unmatched_items(tmp_path):
    res, _ = run(tmp_path)
    bank, ledger = bank_rec.load(DATA / "bank_statement.csv", "B"), bank_rec.load(DATA / "ledger.csv", "L")
    bank_only = sorted(bank.set_index("id").loc[sorted(res.bank_open), "description"])
    ledger_only = sorted(ledger.set_index("id").loc[sorted(res.ledger_open), "reference"])
    assert bank_only == ["BANK CHARGES NOV", "DIRECT DEBIT TELECOM", "INTEREST CREDIT NOV"]
    assert ledger_only == ["INV-1048", "INV-561", "PO-7810"]


def test_payroll_batch_matches_three_lines(tmp_path):
    res, _ = run(tmp_path)
    batch = [m for m in res.matches if m.amount == -18600.0]
    assert len(batch) == 1 and len(batch[0].ledger_ids) == 3


def test_reference_normalisation():
    assert bank_rec.norm_ref(" inv-1042 ") == bank_rec.norm_ref("INV1042")

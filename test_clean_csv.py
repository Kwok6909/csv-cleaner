"""Run: python3 -m pytest test_clean_csv.py -v  (or: python3 test_clean_csv.py)"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
from clean_csv import clean_amount, clean_date, clean_row


def test_amount():
    assert clean_amount("$1,234.50") == 1234.5
    assert clean_amount("  99 ") == 99.0
    assert clean_amount("not-a-number") is None
    assert clean_amount("") is None


def test_date():
    assert clean_date("2026/11/01") == "2026-11-01"
    assert clean_date("01-11-2026") == "2026-11-01"
    assert clean_date("Nov 2, 2026") == "2026-11-02"
    assert clean_date("not-a-date") is None


def test_row_ok_and_bad():
    good, err = clean_row({"vendor": " acme ltd ", "invoice_no": "INV-001",
                           "date": "2026/11/01", "amount": "$1,234.50", "notes": ""}, 2)
    assert err is None and good["vendor"] == "Acme Ltd" and good["amount"] == 1234.5
    _, err2 = clean_row({"vendor": "", "invoice_no": "", "date": "bad",
                         "amount": "bad", "notes": ""}, 3)
    assert err2 is not None


if __name__ == "__main__":
    test_amount(); test_date(); test_row_ok_and_bad()
    print("All tests passed.")

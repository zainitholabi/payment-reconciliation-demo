import sys
import unittest
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from generate_sample_data import build_rows
from reconcile import _validate, reconcile


def frames():
    sales_rows, settlement_rows = build_rows()
    sales = _validate(pd.DataFrame(sales_rows), ["transaction_id", "amount_idr"], "sales")
    settlement = _validate(
        pd.DataFrame(settlement_rows),
        ["transaction_id", "amount_idr", "fee_idr"],
        "settlement",
    )
    sales["sale_date"] = pd.to_datetime(sales["sale_date"])
    settlement["settlement_date"] = pd.to_datetime(settlement["settlement_date"])
    return sales, settlement


class ReconcileTest(unittest.TestCase):
    def test_planted_anomalies_are_classified(self):
        sales, settlement = frames()
        summary = reconcile(sales, settlement)["summary"]
        self.assertEqual(summary["sales_rows"], 120)
        self.assertEqual(summary["matched"], 105)
        self.assertEqual(summary["matched_late"], 4)
        self.assertEqual(summary["amount_mismatch"], 5)
        self.assertEqual(summary["missing_in_settlement"], 6)
        self.assertEqual(summary["missing_in_sales"], 4)
        self.assertEqual(summary["duplicate_settlement"], 3)
        self.assertEqual(summary["duplicate_sales"], 0)

    def test_control_totals_balance(self):
        sales, settlement = frames()
        summary = reconcile(sales, settlement)["summary"]
        self.assertEqual(summary["control_total_gate"], "PASS")
        self.assertEqual(summary["sales_total_idr"], int(sales["amount_idr"].sum()))
        self.assertEqual(
            summary["settlement_total_idr"], int(settlement["amount_idr"].sum())
        )

    def test_missing_column_is_rejected(self):
        bad = pd.DataFrame([{"transaction_id": "TXN-1"}])
        with self.assertRaises(ValueError):
            _validate(bad, ["transaction_id", "amount_idr"], "sales")

    def test_negative_amount_is_rejected(self):
        bad = pd.DataFrame([{"transaction_id": "TXN-1", "amount_idr": -500}])
        with self.assertRaises(ValueError):
            _validate(bad, ["transaction_id", "amount_idr"], "sales")


if __name__ == "__main__":
    unittest.main()

"""Generate the synthetic sample data used by the reconciliation demo.

Deterministic (fixed seed). The anomalies are planted on purpose so the
demo output is stable and every status in the report can be verified:

- 105 matched on time
-   4 matched late (settled more than 2 days after the sale)
-   5 amount mismatches
-   6 sales missing from the settlement file
-   4 settlement rows with no matching sale
-   3 duplicate settlement rows
"""

from __future__ import annotations

import csv
import random
from datetime import date, timedelta
from pathlib import Path

MERCHANTS = ["Kopi Senja", "Laundry Kilat", "Barber Rapi", "Toko Berkah", "Apotek Sehat"]
CHANNELS = ["QRIS", "E-Wallet", "Debit Card"]
FEE_RATE = {"QRIS": 0.007, "E-Wallet": 0.015, "Debit Card": 0.01}

SALES_COUNT = 120
LATE_IDS = {7, 23, 58, 91}
MISMATCH_IDS = {12, 34, 47, 76, 105}
MISSING_IN_SETTLEMENT_IDS = {3, 19, 41, 63, 88, 112}
DUPLICATE_SETTLEMENT_IDS = {15, 52, 97}


def build_rows() -> tuple[list[dict], list[dict]]:
    rng = random.Random(42)
    sales, settlement = [], []

    for i in range(1, SALES_COUNT + 1):
        txn_id = f"TXN-{1000 + i}"
        merchant = MERCHANTS[i % len(MERCHANTS)]
        channel = CHANNELS[i % len(CHANNELS)]
        amount = rng.randrange(20, 401) * 500  # IDR 10,000 - 200,000
        sale_date = date(2026, 12, 1) + timedelta(days=i % 5)
        sales.append(
            {
                "transaction_id": txn_id,
                "sale_date": sale_date.isoformat(),
                "merchant": merchant,
                "channel": channel,
                "amount_idr": amount,
            }
        )

        if i in MISSING_IN_SETTLEMENT_IDS:
            continue

        settle_amount = amount
        if i in MISMATCH_IDS:
            settle_amount = amount - rng.choice([1_000, 2_500, 5_000])
        lag = 4 if i in LATE_IDS else 1
        row = {
            "transaction_id": txn_id,
            "settlement_date": (sale_date + timedelta(days=lag)).isoformat(),
            "merchant": merchant,
            "channel": channel,
            "amount_idr": settle_amount,
            "fee_idr": round(settle_amount * FEE_RATE[channel]),
        }
        settlement.append(row)
        if i in DUPLICATE_SETTLEMENT_IDS:
            settlement.append(dict(row))

    # Settlement rows that have no matching sale.
    for j in range(1, 5):
        amount = rng.randrange(20, 201) * 500
        channel = CHANNELS[j % len(CHANNELS)]
        settlement.append(
            {
                "transaction_id": f"TXN-9{j:03d}",
                "settlement_date": (date(2026, 12, 2) + timedelta(days=j)).isoformat(),
                "merchant": MERCHANTS[j % len(MERCHANTS)],
                "channel": channel,
                "amount_idr": amount,
                "fee_idr": round(amount * FEE_RATE[channel]),
            }
        )

    settlement.sort(key=lambda r: (r["settlement_date"], r["transaction_id"]))
    return sales, settlement


def main() -> None:
    sales, settlement = build_rows()
    data_dir = Path(__file__).parent / "data"
    data_dir.mkdir(exist_ok=True)
    for name, rows in (("sample_sales.csv", sales), ("sample_settlement.csv", settlement)):
        with open(data_dir / name, "w", newline="") as fh:
            writer = csv.DictWriter(fh, fieldnames=list(rows[0].keys()))
            writer.writeheader()
            writer.writerows(rows)
        print(f"Wrote {len(rows)} rows to data/{name}")


if __name__ == "__main__":
    main()

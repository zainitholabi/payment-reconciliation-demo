# Payment Reconciliation Demo

A small, production-minded reconciliation engine: it matches a sales export
against a payment settlement file, classifies every record, verifies control
totals, and writes a formatted Excel report that shows exactly what matched,
what did not, and why.

> **All data in this repository is synthetic.** Merchant names, transaction
> IDs, and amounts were generated for this demo. No real customer, merchant,
> or employer data is used anywhere. The design — validation gates, duplicate
> handling, audit trail — mirrors how I build reconciliation automation
> professionally, rebuilt here from scratch on dummy data.

## The problem

Every business that accepts QRIS, e-wallet, or card payments ends up with two
versions of the truth: what the sales system recorded, and what the payment
provider actually settled. The two disagree in predictable ways:

- a sale that never appears in the settlement file,
- a settlement row with no matching sale,
- an amount that settled for less than it sold for,
- the same settlement row delivered twice,
- money that arrives, but days late.

Checking this by eye in a spreadsheet works until it doesn't. This tool does
it deterministically and refuses to produce a report it cannot account for.

## Sample run

```text
$ python generate_sample_data.py
Wrote 120 rows to data/sample_sales.csv
Wrote 121 rows to data/sample_settlement.csv

$ python reconcile.py
Run ID: 7b7661c38441
Control-total gate: PASS
Sales: 120 rows, IDR 12,602,000
Settlement: 121 rows, IDR 12,768,000
Matched: 105 (+4 late), match rate 90.83%
Exceptions: 5 amount mismatch, 6 missing in settlement, 4 missing in sales, 3 duplicate settlement
Report written to output/reconciliation_report.xlsx
```

The sample data plants each anomaly type on purpose, so every number above
can be verified by hand. Running `python reconcile.py` writes the report to
`output/reconciliation_report.xlsx`.

## Report contents

| Sheet | Contents |
|---|---|
| `Summary` | Run ID, control-total gate result, row counts, totals, match rate, exception counts |
| `Matched` | Transactions that reconciled, including late settlements with their lag in days |
| `Exceptions` | Amount mismatches and records missing from either side, with the rupiah difference |
| `Duplicates` | Extra occurrences of a transaction ID on either side — reported, never silently dropped |
| `Audit_Log` | Run ID, generation timestamp, gate result, and the full summary as JSON |

## Design decisions

- **Control-total gate.** Every rupiah on both sides must be accounted for
  by exactly one status bucket. If the buckets do not sum back to the input
  totals, the run fails instead of emitting an untrustworthy report.
- **Duplicates are defects, not noise.** The first occurrence of a
  transaction ID is matched; extra occurrences are quarantined in the
  `Duplicates` sheet. Nothing is deduplicated silently.
- **Fail loudly on bad input.** Missing columns, blank transaction IDs, and
  negative amounts raise errors before any matching happens.
- **Reproducible runs.** The run ID is a hash of the two input files, so the
  same inputs always produce the same run ID and the same report.
- **Late is not missing.** A settlement that arrives more than 2 days after
  the sale is `MATCHED_LATE`, tracked separately from true exceptions —
  operations teams chase those two problems differently.

## Run it yourself

```bash
pip install -r requirements.txt
python generate_sample_data.py   # regenerate the synthetic sample data
python reconcile.py              # reconcile and write the Excel report
python -m unittest discover -s tests -v
```

To reconcile your own files:

```bash
python reconcile.py --sales path/to/sales.csv \
                    --settlement path/to/settlement.csv \
                    --out path/to/report.xlsx
```

Expected columns — sales: `transaction_id, sale_date, merchant, channel,
amount_idr`; settlement: `transaction_id, settlement_date, merchant,
channel, amount_idr, fee_idr`.

## Project layout

```text
reconcile.py              matching engine, control-total gate, Excel report
generate_sample_data.py   deterministic synthetic data with planted anomalies
data/                     sample sales and settlement CSVs
output/                   generated Excel report (created by reconcile.py)
tests/                    unittest suite (classification, gate, input validation)
```

## Author

Ahmad Zaini Tholabi — Python automation and data reconciliation.
[github.com/zainitholabi](https://github.com/zainitholabi)

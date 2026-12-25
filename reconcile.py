"""Payment reconciliation demo.

Reconciles a sales export against a payment settlement file, classifies
every record, verifies control totals, and writes a formatted Excel report.

All sample data in this repository is synthetic. No real customer,
merchant, or employer data is used anywhere.
"""

from __future__ import annotations

import argparse
import hashlib
import json
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

SALES_COLUMNS = ["transaction_id", "sale_date", "merchant", "channel", "amount_idr"]
SETTLEMENT_COLUMNS = [
    "transaction_id",
    "settlement_date",
    "merchant",
    "channel",
    "amount_idr",
    "fee_idr",
]

LATE_SETTLEMENT_DAYS = 2

STATUS_MATCHED = "MATCHED"
STATUS_MATCHED_LATE = "MATCHED_LATE"
STATUS_AMOUNT_MISMATCH = "AMOUNT_MISMATCH"
STATUS_MISSING_IN_SETTLEMENT = "MISSING_IN_SETTLEMENT"
STATUS_MISSING_IN_SALES = "MISSING_IN_SALES"
STATUS_DUPLICATE_SALES = "DUPLICATE_SALES"
STATUS_DUPLICATE_SETTLEMENT = "DUPLICATE_SETTLEMENT"


def _validate(df: pd.DataFrame, required: list[str], label: str) -> pd.DataFrame:
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(f"{label} file is missing required columns: {missing}")

    df = df.copy()
    df["transaction_id"] = df["transaction_id"].astype(str).str.strip()
    if (df["transaction_id"] == "").any() or (df["transaction_id"] == "nan").any():
        raise ValueError(f"{label} file contains blank transaction_id values")

    for col in ("amount_idr", "fee_idr"):
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="raise").astype(int)
            if (df[col] < 0).any():
                raise ValueError(f"{label} file contains negative {col} values")
    return df


def load_inputs(sales_path: Path, settlement_path: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    sales = _validate(pd.read_csv(sales_path), SALES_COLUMNS, "sales")
    settlement = _validate(pd.read_csv(settlement_path), SETTLEMENT_COLUMNS, "settlement")
    sales["sale_date"] = pd.to_datetime(sales["sale_date"], errors="raise")
    settlement["settlement_date"] = pd.to_datetime(
        settlement["settlement_date"], errors="raise"
    )
    return sales, settlement


def _split_duplicates(df: pd.DataFrame, status: str) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Keep the first occurrence of each transaction_id for matching.

    Extra occurrences are never silently dropped: they are returned
    separately so they appear in the report as duplicates.
    """
    dup_mask = df.duplicated(subset="transaction_id", keep="first")
    duplicates = df[dup_mask].copy()
    duplicates["status"] = status
    return df[~dup_mask].copy(), duplicates


def reconcile(sales: pd.DataFrame, settlement: pd.DataFrame) -> dict:
    sales_main, sales_dups = _split_duplicates(sales, STATUS_DUPLICATE_SALES)
    settle_main, settle_dups = _split_duplicates(
        settlement, STATUS_DUPLICATE_SETTLEMENT
    )

    merged = sales_main.merge(
        settle_main,
        on="transaction_id",
        how="outer",
        suffixes=("_sales", "_settlement"),
        indicator=True,
    )

    def classify(row: pd.Series) -> str:
        if row["_merge"] == "left_only":
            return STATUS_MISSING_IN_SETTLEMENT
        if row["_merge"] == "right_only":
            return STATUS_MISSING_IN_SALES
        if int(row["amount_idr_sales"]) != int(row["amount_idr_settlement"]):
            return STATUS_AMOUNT_MISMATCH
        lag_days = (row["settlement_date"] - row["sale_date"]).days
        if lag_days > LATE_SETTLEMENT_DAYS:
            return STATUS_MATCHED_LATE
        return STATUS_MATCHED

    merged["status"] = merged.apply(classify, axis=1)
    merged["amount_diff_idr"] = (
        merged["amount_idr_settlement"].fillna(0).astype(int)
        - merged["amount_idr_sales"].fillna(0).astype(int)
    )
    merged["settlement_lag_days"] = (
        merged["settlement_date"] - merged["sale_date"]
    ).dt.days

    counts = merged["status"].value_counts().to_dict()
    summary = {
        "sales_rows": int(len(sales)),
        "settlement_rows": int(len(settlement)),
        "sales_total_idr": int(sales["amount_idr"].sum()),
        "settlement_total_idr": int(settlement["amount_idr"].sum()),
        "matched": int(counts.get(STATUS_MATCHED, 0)),
        "matched_late": int(counts.get(STATUS_MATCHED_LATE, 0)),
        "amount_mismatch": int(counts.get(STATUS_AMOUNT_MISMATCH, 0)),
        "missing_in_settlement": int(counts.get(STATUS_MISSING_IN_SETTLEMENT, 0)),
        "missing_in_sales": int(counts.get(STATUS_MISSING_IN_SALES, 0)),
        "duplicate_sales": int(len(sales_dups)),
        "duplicate_settlement": int(len(settle_dups)),
        "exception_amount_idr": int(
            merged.loc[
                merged["status"].isin(
                    [
                        STATUS_AMOUNT_MISMATCH,
                        STATUS_MISSING_IN_SETTLEMENT,
                        STATUS_MISSING_IN_SALES,
                    ]
                ),
                "amount_diff_idr",
            ]
            .abs()
            .sum()
        ),
    }
    matched_total = summary["matched"] + summary["matched_late"]
    summary["match_rate_pct"] = round(
        100 * matched_total / summary["sales_rows"], 2
    ) if summary["sales_rows"] else 0.0

    # Control-total gate: every rupiah on both sides must be accounted for
    # by exactly one status bucket. If this fails, the report is not trusted.
    sales_accounted = int(
        merged["amount_idr_sales"].fillna(0).sum() + sales_dups["amount_idr"].sum()
    )
    settlement_accounted = int(
        merged["amount_idr_settlement"].fillna(0).sum()
        + settle_dups["amount_idr"].sum()
    )
    summary["control_total_gate"] = (
        "PASS"
        if sales_accounted == summary["sales_total_idr"]
        and settlement_accounted == summary["settlement_total_idr"]
        else "FAIL"
    )
    if summary["control_total_gate"] != "PASS":
        raise ValueError(
            "Control totals do not balance: "
            f"sales {sales_accounted} vs {summary['sales_total_idr']}, "
            f"settlement {settlement_accounted} vs {summary['settlement_total_idr']}"
        )

    return {
        "summary": summary,
        "merged": merged,
        "sales_duplicates": sales_dups,
        "settlement_duplicates": settle_dups,
    }


HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(color="FFFFFF", bold=True)
TITLE_FONT = Font(size=14, bold=True, color="1F3864")
MONEY_FMT = '#,##0'


def _write_sheet(ws, df: pd.DataFrame) -> None:
    ws.append(list(df.columns))
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")
    for row in df.itertuples(index=False):
        ws.append(list(row))
    ws.freeze_panes = "A2"
    if len(df):
        ws.auto_filter.ref = ws.dimensions
    for idx, col in enumerate(df.columns, start=1):
        width = max(14, min(34, len(str(col)) + 6))
        ws.column_dimensions[get_column_letter(idx)].width = width
        if col.endswith("_idr"):
            for cell in ws[get_column_letter(idx)][1:]:
                cell.number_format = MONEY_FMT


def _report_frame(merged: pd.DataFrame, statuses: list[str]) -> pd.DataFrame:
    part = merged[merged["status"].isin(statuses)].copy()
    out = pd.DataFrame(
        {
            "transaction_id": part["transaction_id"],
            "status": part["status"],
            "merchant": part["merchant_sales"].fillna(part["merchant_settlement"]),
            "channel": part["channel_sales"].fillna(part["channel_settlement"]),
            "sale_date": part["sale_date"].dt.strftime("%Y-%m-%d"),
            "settlement_date": part["settlement_date"].dt.strftime("%Y-%m-%d"),
            "settlement_lag_days": part["settlement_lag_days"],
            "sales_amount_idr": part["amount_idr_sales"],
            "settlement_amount_idr": part["amount_idr_settlement"],
            "fee_idr": part["fee_idr"],
            "amount_diff_idr": part["amount_diff_idr"],
        }
    )
    return out.sort_values(["status", "transaction_id"]).reset_index(drop=True)


def write_report(result: dict, out_path: Path, run_id: str) -> None:
    summary = result["summary"]
    merged = result["merged"]
    wb = Workbook()

    ws = wb.active
    ws.title = "Summary"
    ws["A1"] = "Payment Reconciliation Summary"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = "Synthetic demo data only — no real transactions."
    labels = [
        ("Run ID", run_id),
        ("Control-total gate", summary["control_total_gate"]),
        ("Sales rows", summary["sales_rows"]),
        ("Settlement rows", summary["settlement_rows"]),
        ("Sales total (IDR)", summary["sales_total_idr"]),
        ("Settlement total (IDR)", summary["settlement_total_idr"]),
        ("Matched", summary["matched"]),
        ("Matched late (>2 days)", summary["matched_late"]),
        ("Match rate (%)", summary["match_rate_pct"]),
        ("Amount mismatch", summary["amount_mismatch"]),
        ("Missing in settlement", summary["missing_in_settlement"]),
        ("Missing in sales", summary["missing_in_sales"]),
        ("Duplicate sales rows", summary["duplicate_sales"]),
        ("Duplicate settlement rows", summary["duplicate_settlement"]),
        ("Exception amount (IDR)", summary["exception_amount_idr"]),
    ]
    row = 4
    for label, value in labels:
        ws.cell(row=row, column=1, value=label).font = Font(bold=True)
        cell = ws.cell(row=row, column=2, value=value)
        if "(IDR)" in label:
            cell.number_format = MONEY_FMT
        row += 1
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 24

    _write_sheet(
        wb.create_sheet("Matched"),
        _report_frame(merged, [STATUS_MATCHED, STATUS_MATCHED_LATE]),
    )
    _write_sheet(
        wb.create_sheet("Exceptions"),
        _report_frame(
            merged,
            [
                STATUS_AMOUNT_MISMATCH,
                STATUS_MISSING_IN_SETTLEMENT,
                STATUS_MISSING_IN_SALES,
            ],
        ),
    )

    dup_frames = []
    for key in ("sales_duplicates", "settlement_duplicates"):
        d = result[key]
        if len(d):
            dup_frames.append(
                pd.DataFrame(
                    {
                        "transaction_id": d["transaction_id"],
                        "status": d["status"],
                        "merchant": d["merchant"],
                        "channel": d["channel"],
                        "amount_idr": d["amount_idr"],
                    }
                )
            )
    duplicates = (
        pd.concat(dup_frames, ignore_index=True)
        if dup_frames
        else pd.DataFrame(
            columns=["transaction_id", "status", "merchant", "channel", "amount_idr"]
        )
    )
    _write_sheet(wb.create_sheet("Duplicates"), duplicates)

    audit = pd.DataFrame(
        [
            {"item": "run_id", "value": run_id},
            {
                "item": "generated_at_utc",
                "value": datetime.now(timezone.utc).isoformat(timespec="seconds"),
            },
            {"item": "control_total_gate", "value": summary["control_total_gate"]},
            {"item": "summary_json", "value": json.dumps(summary, sort_keys=True)},
        ]
    )
    _write_sheet(wb.create_sheet("Audit_Log"), audit)
    wb["Audit_Log"].column_dimensions["B"].width = 90

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def _run_id(sales_path: Path, settlement_path: Path) -> str:
    digest = hashlib.sha256()
    digest.update(sales_path.read_bytes())
    digest.update(settlement_path.read_bytes())
    return digest.hexdigest()[:12]


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--sales", default="data/sample_sales.csv")
    parser.add_argument("--settlement", default="data/sample_settlement.csv")
    parser.add_argument("--out", default="output/reconciliation_report.xlsx")
    args = parser.parse_args()

    sales_path, settlement_path, out_path = (
        Path(args.sales),
        Path(args.settlement),
        Path(args.out),
    )
    sales, settlement = load_inputs(sales_path, settlement_path)
    result = reconcile(sales, settlement)
    run_id = _run_id(sales_path, settlement_path)
    write_report(result, out_path, run_id)

    s = result["summary"]
    print(f"Run ID: {run_id}")
    print(f"Control-total gate: {s['control_total_gate']}")
    print(
        f"Sales: {s['sales_rows']} rows, IDR {s['sales_total_idr']:,}\n"
        f"Settlement: {s['settlement_rows']} rows, IDR {s['settlement_total_idr']:,}\n"
        f"Matched: {s['matched']} (+{s['matched_late']} late), "
        f"match rate {s['match_rate_pct']}%\n"
        f"Exceptions: {s['amount_mismatch']} amount mismatch, "
        f"{s['missing_in_settlement']} missing in settlement, "
        f"{s['missing_in_sales']} missing in sales, "
        f"{s['duplicate_settlement']} duplicate settlement"
    )
    print(f"Report written to {out_path}")


if __name__ == "__main__":
    main()

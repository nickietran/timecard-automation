"""Timecard automation for a staffing payroll team.

Replaces three manual Excel tasks:
1. Pivot timecards and calculate billing per client.
2. Split the results into one Excel file per client.
3. Flag California meal-period (lunch) penalty cases before payroll runs.

Usage:
    python timecard_automation.py sample_timecards.csv --out output
"""

from __future__ import annotations

import argparse
import re
from pathlib import Path

import pandas as pd

# California meal-period rules (simplified; see README for limits).
MEAL_MIN_MINUTES = 30            # a meal break must be at least 30 minutes
FIRST_MEAL_TRIGGER_HOURS = 5     # shifts over 5 hours need a meal break
FIRST_MEAL_DEADLINE_HOURS = 5    # ...that starts by the end of the 5th hour
SECOND_MEAL_TRIGGER_HOURS = 10   # shifts over 10 hours need a second meal break

REQUIRED_COLUMNS = [
    "employee_id",
    "employee_name",
    "client",
    "work_date",
    "time_in",
    "meal_out",
    "meal_in",
    "time_out",
    "bill_rate",
    "pay_rate",
]

PENALTY_COLUMNS = [
    "employee_id", "employee_name", "client", "work_date",
    "time_in", "meal_out", "meal_in", "time_out",
    "hours_worked", "meal_minutes", "reasons", "penalty_pay",
]


def _to_datetime(dates: pd.Series, times: pd.Series) -> pd.Series:
    """Combine a date column and a time column; blank times become NaT."""
    combined = dates.str.strip() + " " + times.str.strip()
    combined[times.str.strip() == ""] = None
    return pd.to_datetime(combined, format="%Y-%m-%d %H:%M", errors="raise")


def _roll_forward(earlier: pd.Series, later: pd.Series) -> pd.Series:
    """If a time is earlier than the one before it, the shift crossed midnight."""
    crossed = later.notna() & earlier.notna() & (later < earlier)
    return later.where(~crossed, later + pd.Timedelta(days=1))


def load_timecards(path: str | Path) -> pd.DataFrame:
    """Read a timecard CSV or Excel file, validate it, and compute hours worked per shift."""
    path = Path(path)
    if path.suffix.lower() in {".xlsx", ".xlsm"}:
        df = pd.read_excel(path, sheet_name="Timecards", dtype=str).fillna("")
    else:
        df = pd.read_csv(path, dtype=str).fillna("")
    return prepare_timecards(df)


def prepare_timecards(df: pd.DataFrame) -> pd.DataFrame:
    """Validate raw timecard rows and add meal minutes and hours worked."""
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(f"Missing required columns: {', '.join(missing)}")

    df = df.copy()
    for col in ["time_in", "meal_out", "meal_in", "time_out"]:
        df[col] = df[col].astype(str).replace("nan", "")
    df["work_date"] = df["work_date"].astype(str)
    # Client names are trimmed (as the VBA version does), so
    # "Acme Labs " and "Acme Labs" are the same client.
    df["client"] = df["client"].astype(str).str.strip()

    start = _to_datetime(df["work_date"], df["time_in"])
    meal_out = _roll_forward(start, _to_datetime(df["work_date"], df["meal_out"]))
    meal_in = _roll_forward(meal_out, _to_datetime(df["work_date"], df["meal_in"]))
    end = _roll_forward(start, _to_datetime(df["work_date"], df["time_out"]))

    if start.isna().any() or end.isna().any():
        raise ValueError("Every row needs a time_in and a time_out.")
    if (meal_out.isna() != meal_in.isna()).any():
        raise ValueError("meal_out and meal_in must both be filled or both be blank.")

    meal_minutes = ((meal_in - meal_out).dt.total_seconds() / 60).fillna(0)
    shift_minutes = (end - start).dt.total_seconds() / 60

    # Rates must be present, numeric, and not negative. A blank or
    # non-numeric rate used to become NaN and silently undercount billing,
    # so reject it here with a clear error instead.
    for col in ["bill_rate", "pay_rate"]:
        raw = df[col].astype(str).str.strip()
        if ((raw == "") | (raw.str.lower() == "nan")).any():
            raise ValueError(f"{col} must not be blank: every row needs a {col}.")
        values = pd.to_numeric(df[col], errors="coerce")
        if values.isna().any():
            raise ValueError(f"{col} must be a number (for example 42.50).")
        if (values < 0).any():
            raise ValueError(f"{col} must not be negative.")
        df[col] = values

    df["meal_minutes"] = meal_minutes.round(0).astype(int)
    df["hours_worked"] = ((shift_minutes - meal_minutes) / 60).round(2)

    # Sanity checks: a meal break cannot make hours negative (for example
    # a 0-minute shift with a 30-minute meal), and it cannot run past
    # the end of the shift. Either case is bad input, not a real shift.
    if (df["hours_worked"] < 0).any():
        raise ValueError(
            "hours_worked must not be negative: check time_in, time_out "
            "and the meal break for the affected row(s)."
        )
    if (meal_in.notna() & (meal_in > end)).any():
        raise ValueError("meal_in must not be after time_out.")

    df["minutes_before_meal"] = ((meal_out - start).dt.total_seconds() / 60).round(0)
    df["billing_amount"] = (df["hours_worked"] * df["bill_rate"]).round(2)
    return df


def billing_summary(df: pd.DataFrame) -> pd.DataFrame:
    """Pivot: total hours, shifts, workers, and billing amount per client."""
    summary = (
        df.groupby("client")
        .agg(
            workers=("employee_id", "nunique"),
            shifts=("employee_id", "size"),
            total_hours=("hours_worked", "sum"),
            billing_amount=("billing_amount", "sum"),
        )
        .reset_index()
        .sort_values("client")
    )
    summary["total_hours"] = summary["total_hours"].round(2)
    summary["billing_amount"] = summary["billing_amount"].round(2)
    return summary.reset_index(drop=True)


def billing_by_employee(df: pd.DataFrame) -> pd.DataFrame:
    """Pivot: hours and billing per employee within each client."""
    detail = (
        df.groupby(["client", "employee_id", "employee_name", "bill_rate"])
        .agg(total_hours=("hours_worked", "sum"), billing_amount=("billing_amount", "sum"))
        .reset_index()
        .sort_values(["client", "employee_name"])
    )
    detail["total_hours"] = detail["total_hours"].round(2)
    detail["billing_amount"] = detail["billing_amount"].round(2)
    return detail.reset_index(drop=True)


def meal_penalty_reasons(row: pd.Series) -> list[str]:
    """Return the meal-period problems for one shift (empty list = compliant)."""
    reasons: list[str] = []
    if row["hours_worked"] <= FIRST_MEAL_TRIGGER_HOURS:
        return reasons

    if row["meal_minutes"] == 0:
        reasons.append("No meal break recorded")
    else:
        if row["meal_minutes"] < MEAL_MIN_MINUTES:
            reasons.append(f"Meal break shorter than {MEAL_MIN_MINUTES} minutes")
        if row["minutes_before_meal"] > FIRST_MEAL_DEADLINE_HOURS * 60:
            reasons.append(f"Meal break started after hour {FIRST_MEAL_DEADLINE_HOURS}")

    if row["hours_worked"] > SECOND_MEAL_TRIGGER_HOURS:
        reasons.append(f"Second meal break required (over {SECOND_MEAL_TRIGGER_HOURS} hours)")
    return reasons


def find_meal_penalties(df: pd.DataFrame) -> pd.DataFrame:
    """List shifts that may owe a meal-period premium (1 hour of regular pay)."""
    if df.empty:
        # A header-only file is a valid empty week, not an error.
        return pd.DataFrame(columns=PENALTY_COLUMNS)
    reasons = df.apply(meal_penalty_reasons, axis=1)
    flagged = df[reasons.str.len() > 0].copy()
    flagged["reasons"] = reasons[reasons.str.len() > 0].str.join("; ")
    flagged["penalty_pay"] = flagged["pay_rate"].round(2)  # 1 hour at the regular rate
    return flagged[PENALTY_COLUMNS].sort_values(["client", "work_date", "employee_name"]).reset_index(drop=True)


def safe_filename(name: str) -> str:
    """Turn a client name into a safe file name."""
    cleaned = re.sub(r"[^A-Za-z0-9]+", "_", name).strip("_")
    return cleaned or "unknown_client"


def split_by_client(df: pd.DataFrame, out_dir: str | Path) -> list[Path]:
    """Write one Excel file per client with its timecards and billing summary."""
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    timecard_cols = [
        "employee_id", "employee_name", "work_date", "time_in", "meal_out",
        "meal_in", "time_out", "hours_worked", "bill_rate", "billing_amount",
    ]
    written = []
    used_names: set[str] = set()
    for client, rows in df.groupby("client"):
        # Different client names can sanitise to the same file name
        # ("Acme Labs", "Acme-Labs", "Acme/Labs" -> Acme_Labs). Without
        # deduping, the later file would silently overwrite the earlier
        # one and its client's data would be lost.
        base = safe_filename(client)
        name = base
        suffix = 2
        while name.lower() in used_names:
            name = f"{base}_{suffix}"
            suffix += 1
        used_names.add(name.lower())
        path = out_dir / f"{name}.xlsx"
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            rows[timecard_cols].sort_values(["work_date", "employee_name"]).to_excel(
                writer, sheet_name="Timecards", index=False
            )
            billing_by_employee(rows).drop(columns="client").to_excel(
                writer, sheet_name="Billing", index=False
            )
        written.append(path)
    return written


def run(input_csv: str | Path, out_dir: str | Path) -> dict:
    """Run the full workflow and return a short summary."""
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    df = load_timecards(input_csv)
    summary = billing_summary(df)
    penalties = find_meal_penalties(df)

    with pd.ExcelWriter(out_dir / "billing_summary.xlsx", engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="By client", index=False)
        billing_by_employee(df).to_excel(writer, sheet_name="By employee", index=False)
    penalties.to_excel(out_dir / "meal_penalties.xlsx", index=False, sheet_name="Meal penalties")
    client_files = split_by_client(df, out_dir / "clients")

    return {
        "shifts": len(df),
        "clients": len(summary),
        "total_billing": round(float(summary["billing_amount"].sum()), 2),
        "penalty_cases": len(penalties),
        "client_files": len(client_files),
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Timecard billing and meal-period checks.")
    parser.add_argument("input_csv", help="Path to the timecard file (.csv or .xlsx)")
    parser.add_argument("--out", default="output", help="Folder for the Excel results")
    args = parser.parse_args()

    result = run(args.input_csv, args.out)
    print(f"Processed {result['shifts']} shifts for {result['clients']} clients.")
    print(f"Total billing: ${result['total_billing']:,.2f}")
    print(f"Meal-period cases to review: {result['penalty_cases']}")
    print(f"Wrote {result['client_files']} client files to {Path(args.out) / 'clients'}")


if __name__ == "__main__":
    main()

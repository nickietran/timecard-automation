"""Unit tests for timecard_automation.py. Run with: pytest"""

from pathlib import Path

import pandas as pd
import pytest

from timecard_automation import (
    billing_summary,
    find_meal_penalties,
    load_timecards,
    prepare_timecards,
    run,
    safe_filename,
    split_by_client,
)

SAMPLE = Path(__file__).parent / "sample_timecards.csv"


def make_row(time_in, meal_out, meal_in, time_out, client="Test Client", rate="40", pay="25"):
    return {
        "employee_id": "E1",
        "employee_name": "Test Worker",
        "client": client,
        "work_date": "2026-11-16",
        "time_in": time_in,
        "meal_out": meal_out,
        "meal_in": meal_in,
        "time_out": time_out,
        "bill_rate": rate,
        "pay_rate": pay,
    }


def prepare(*rows):
    return prepare_timecards(pd.DataFrame(list(rows)))


# --- Hours worked -----------------------------------------------------------

def test_hours_subtract_meal_break():
    df = prepare(make_row("08:00", "12:00", "12:30", "16:30"))
    assert df.loc[0, "hours_worked"] == 8.0
    assert df.loc[0, "meal_minutes"] == 30


def test_overnight_shift_crosses_midnight():
    df = prepare(make_row("22:00", "02:00", "02:30", "06:30"))
    assert df.loc[0, "hours_worked"] == 8.0


def test_billing_amount_is_hours_times_rate():
    df = prepare(make_row("08:00", "12:00", "12:30", "16:30", rate="42.50"))
    assert df.loc[0, "billing_amount"] == 340.0


# --- Validation -------------------------------------------------------------

def test_missing_column_raises():
    bad = pd.DataFrame([make_row("08:00", "", "", "16:00")]).drop(columns="client")
    with pytest.raises(ValueError, match="client"):
        prepare_timecards(bad)


def test_half_filled_meal_break_raises():
    with pytest.raises(ValueError, match="meal_out and meal_in"):
        prepare(make_row("08:00", "12:00", "", "16:00"))


def test_blank_bill_rate_raises():
    with pytest.raises(ValueError, match="bill_rate must not be blank"):
        prepare(make_row("08:00", "12:00", "12:30", "16:30", rate=""))


def test_blank_pay_rate_raises():
    with pytest.raises(ValueError, match="pay_rate must not be blank"):
        prepare(make_row("08:00", "12:00", "12:30", "16:30", pay=""))


def test_non_numeric_bill_rate_raises():
    with pytest.raises(ValueError, match="bill_rate must be a number"):
        prepare(make_row("08:00", "12:00", "12:30", "16:30", rate="$40"))


def test_negative_rate_raises():
    with pytest.raises(ValueError, match="must not be negative"):
        prepare(make_row("08:00", "12:00", "12:30", "16:30", rate="-5"))


def test_negative_hours_raises():
    # A 0-minute shift with a 30-minute meal would give -0.5 hours.
    with pytest.raises(ValueError, match="must not be negative"):
        prepare(make_row("08:00", "08:00", "08:30", "08:00"))


def test_meal_break_after_time_out_raises():
    with pytest.raises(ValueError, match="meal_in must not be after time_out"):
        prepare(make_row("08:00", "12:00", "17:00", "16:30"))


def test_client_name_whitespace_is_stripped():
    df = prepare(
        make_row("08:00", "12:00", "12:30", "16:30", client="Acme Labs "),
        make_row("08:00", "12:00", "12:30", "16:30", client="Acme Labs"),
    )
    assert df["client"].tolist() == ["Acme Labs", "Acme Labs"]
    assert billing_summary(df).loc[0, "shifts"] == 2


# --- Billing pivot ----------------------------------------------------------

def test_billing_summary_groups_by_client():
    df = prepare(
        make_row("08:00", "12:00", "12:30", "16:30", client="A"),
        make_row("08:00", "12:00", "12:30", "16:30", client="A"),
        make_row("09:00", "", "", "13:00", client="B"),
    )
    summary = billing_summary(df).set_index("client")
    assert summary.loc["A", "total_hours"] == 16.0
    assert summary.loc["A", "billing_amount"] == 640.0
    assert summary.loc["B", "shifts"] == 1


# --- Meal-period checks -----------------------------------------------------

def reasons_for(row):
    flagged = find_meal_penalties(prepare(row))
    return flagged.loc[0, "reasons"] if len(flagged) else ""


def test_compliant_shift_is_not_flagged():
    assert reasons_for(make_row("08:00", "12:00", "12:30", "16:30")) == ""


def test_short_shift_without_meal_is_not_flagged():
    assert reasons_for(make_row("10:00", "", "", "15:00")) == ""  # exactly 5 hours


def test_no_meal_break_is_flagged():
    assert "No meal break" in reasons_for(make_row("10:00", "", "", "16:00"))


def test_short_meal_break_is_flagged():
    assert "shorter than 30" in reasons_for(make_row("09:00", "13:00", "13:20", "17:30"))


def test_late_meal_break_is_flagged():
    assert "after hour 5" in reasons_for(make_row("07:00", "12:30", "13:00", "15:30"))


def test_long_shift_needs_second_meal():
    assert "Second meal" in reasons_for(make_row("07:00", "11:00", "11:30", "19:00"))


def test_penalty_pay_is_one_hour_of_regular_pay():
    flagged = find_meal_penalties(prepare(make_row("10:00", "", "", "16:00", pay="30")))
    assert flagged.loc[0, "penalty_pay"] == 30.0


# --- Output files -----------------------------------------------------------

def test_safe_filename():
    assert safe_filename("Acme Labs / West") == "Acme_Labs_West"


def test_split_writes_one_file_per_client(tmp_path):
    df = load_timecards(SAMPLE)
    files = split_by_client(df, tmp_path)
    assert len(files) == df["client"].nunique()
    with pd.ExcelFile(files[0]) as xls:
        sheets = xls.sheet_names
    assert sheets == ["Timecards", "Billing"]


def test_excel_input_matches_csv_input():
    from_csv = load_timecards(SAMPLE)
    from_xlsx = load_timecards(SAMPLE.with_suffix(".xlsx"))
    assert from_xlsx["hours_worked"].tolist() == from_csv["hours_worked"].tolist()
    assert from_xlsx["billing_amount"].sum() == from_csv["billing_amount"].sum()


def test_full_run_on_sample_data(tmp_path):
    result = run(SAMPLE, tmp_path)
    assert result["shifts"] == 18
    assert result["clients"] == 3
    assert result["total_billing"] == 6495.96
    assert result["penalty_cases"] == 7
    assert (tmp_path / "billing_summary.xlsx").exists()
    assert (tmp_path / "meal_penalties.xlsx").exists()
    with pd.ExcelFile(tmp_path / "meal_penalties.xlsx") as xls:
        assert xls.sheet_names == ["Meal penalties"]


# --- Empty input ------------------------------------------------------------

def test_empty_input_returns_empty_penalties():
    empty = pd.read_csv(SAMPLE, nrows=0)
    penalties = find_meal_penalties(prepare_timecards(empty))
    assert len(penalties) == 0
    assert list(penalties.columns) == [
        "employee_id", "employee_name", "client", "work_date",
        "time_in", "meal_out", "meal_in", "time_out",
        "hours_worked", "meal_minutes", "reasons", "penalty_pay",
    ]


def test_full_run_on_header_only_file(tmp_path):
    header_only = tmp_path / "empty.csv"
    header_only.write_text(SAMPLE.read_text().splitlines()[0] + "\n")
    result = run(header_only, tmp_path / "out")
    assert result == {
        "shifts": 0,
        "clients": 0,
        "total_billing": 0.0,
        "penalty_cases": 0,
        "client_files": 0,
    }
    assert (tmp_path / "out" / "billing_summary.xlsx").exists()
    assert (tmp_path / "out" / "meal_penalties.xlsx").exists()


# --- Filename collisions ----------------------------------------------------

def test_client_filename_collision_writes_two_files(tmp_path):
    df = prepare(
        make_row("08:00", "12:00", "12:30", "16:30", client="Acme Labs"),
        make_row("08:00", "12:00", "12:30", "16:30", client="Acme-Labs"),
        make_row("08:00", "12:00", "12:30", "16:30", client="Acme/Labs"),
    )
    files = split_by_client(df, tmp_path)
    assert len(files) == 3
    assert len({p.name for p in files}) == 3
    assert files[0].name == "Acme_Labs.xlsx"
    assert files[1].name == "Acme_Labs_2.xlsx"
    assert files[2].name == "Acme_Labs_3.xlsx"
    for path, client in zip(files, ["Acme Labs", "Acme-Labs", "Acme/Labs"]):
        with pd.ExcelFile(path) as xls:
            rows = pd.read_excel(xls, sheet_name="Timecards")
        assert rows["employee_name"].tolist() == ["Test Worker"]
        assert len(rows) == 1

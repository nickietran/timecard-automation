# Timecard Automation

**Turn a payroll cycle's timecards into client billing, one file per client, and a list of meal-period cases to review.**

![How the tool works on the fictional sample: 18 shifts become a billing pivot, three client files, and 7 shifts flagged for review](docs/how-it-works.gif)

*Animated walkthrough of one run on the fictional sample data. Every number in it comes from the tool's real output.*

### At a glance

| | |
|---|---|
| **Users** | The payroll team at a staffing company, which I am part of |
| **Problem** | Billing pivots, per-client files and lunch-penalty checks were done by hand in Excel each payroll cycle |
| **What I built** | An Excel VBA macro the team uses in live work, then the same workflow in Python so the rules can be tested |
| **Quality** | 27 automated tests on the Python version; the VBA version was checked by hand on the sample data |
| **Scope decision** | The tool flags cases and shows the premium owed; a person reviews every flag before payroll runs |
| **Full story** | [docs/CASE_STUDY.md](docs/CASE_STUDY.md): problem, decisions, what I learned |
| **Companion tool** | [timecard-checker](https://github.com/nickietran/timecard-checker) screens the weekly punch export before payroll |

A tool that automates three manual, error-prone payroll tasks at a staffing company:

1. **Billing pivot** – totals hours worked and billing amount per client and per worker.
2. **Per-client files** – splits the results into one Excel file per client.
3. **Meal-period check** – flags shifts that may owe a California meal-period (lunch) premium, so they can be reviewed before payroll runs.

The workflow is built twice: as an **Excel VBA macro** that the whole payroll team uses in live work, and as a **Python** program (easier to test, maintain and extend). Both are designed to give the same results on the sample data. Only the Python version has automated tests; the VBA version was checked by hand on the sample data.

## The problem

I work as an Accounting Associate at a staffing company. Each payroll cycle, our team used to pivot timecards, calculate client billing and look for lunch-penalty cases by hand in Excel. That meant retyping totals, splitting files client by client, and reading every shift to check whether a meal break was missing, too short, or too late. One wrong total or one missed lunch case meant pay or billing was wrong, and the error was only found when someone checked the numbers again by hand.

I built this tool for the team I work on, starting from the exact Excel process we already used. The VBA macro runs where the team already works, in Excel. I then rebuilt the same workflow in Python so the rules could be tested the same way every time, instead of checked by hand.

All data in this repository is fictional. No real clients, workers or pay information are included.

## My role

I defined the workflow from our team's real process, wrote the rules for hours, billing and meal-period screening, built the VBA version first, rebuilt it in Python, and tested both against the sample data. I checked the cases that matter most by hand: overnight shifts, blank meal breaks, half-filled meal breaks, and each meal-period rule.

## Decisions I made

- **VBA first:** the team already works in Excel, so the macro needed no new install and no new workflow. It runs in the workbook the team already opens.
- **Python second:** VBA is hard to test. Rebuilding in Python with pandas and pytest gives repeatable checks — the same input always produces the same output, and a broken rule fails a test instead of slipping into payroll.
- **Flag, do not decide pay:** the tool screens shifts and lists the reason and the premium owed. A person reviews every flagged case before payroll runs. The tool never changes pay on its own.
- **Simplified rules, on purpose:** the meal-period check is a screening tool, not a compliance engine. Waivers, overtime, rest breaks and multiple shifts per day are deliberately out of scope, and are listed under Limits below.

## Repository structure

```
timecard-automation/
├── timecard_automation.py        Python version
├── test_timecard_automation.py   Unit tests (pytest)
├── vba/
│   └── TimecardAutomation.bas    Excel VBA version
├── docs/
│   ├── CASE_STUDY.md             Problem, decisions and what I learned
│   ├── how-it-works.gif          Animated walkthrough of one run
│   └── demo.gif                  Terminal run and test results
├── sample_timecards.csv          Sample input (CSV)
├── sample_timecards.xlsx         Sample input (Excel, sheet "Timecards")
├── sample_output/                Results produced from the sample input
│   ├── billing_summary.xlsx
│   ├── meal_penalties.xlsx
│   └── clients/
│       ├── Acme_Labs.xlsx
│       ├── Bluebird_Research.xlsx
│       └── Northwind_Clinic.xlsx
├── requirements.txt
├── LICENSE
└── .python-version
```

## Python version

Requires Python 3.10 or later (developed and tested on Python 3.12).

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python3 timecard_automation.py sample_timecards.xlsx --out output
```

The input can be a `.csv` file or an `.xlsx` file with a sheet named `Timecards`.

![Terminal run: the tool processes the sample, writes the output files, and all 27 tests pass](docs/demo.gif)

Example output, on the fictional sample data:

```
Processed 18 shifts for 3 clients.
Total billing: $6,495.96
Meal-period cases to review: 7
Wrote 3 client files to output/clients
```

That is 7 meal-period cases flagged for review out of 18 shifts in the sample.

| File | Contents |
|---|---|
| `billing_summary.xlsx` | Hours and billing by client, and by worker |
| `meal_penalties.xlsx` | Shifts flagged for review, with the reason and premium owed |
| `clients/<Client>.xlsx` | One file per client: its timecards and billing |

## Excel VBA version

1. Open `sample_timecards.xlsx` in Excel and save the workbook first, so the client files have a folder to go in.
2. Press **Alt+F11** (Windows) or **Option+F11** (Mac; Fn+Option+F11 on Mac laptops), choose **File > Import File**, and select `vba/TimecardAutomation.bas`.
3. Press **Alt+F8**, run **RunTimecardAutomation**.
4. Save the workbook as `.xlsm` if you want to keep the macro.

The macro adds two sheets to the workbook, **Billing Summary** and **Meal Penalties**, and saves one file per client in a `clients` folder next to the workbook.

## Input format

One row per shift:

| Column | Example | Notes |
|---|---|---|
| `employee_id` | E001 | |
| `employee_name` | Rowan Ellis | |
| `client` | Acme Labs | |
| `work_date` | 2026-11-16 | YYYY-MM-DD |
| `time_in`, `time_out` | 08:00, 16:30 | 24-hour time; overnight shifts are handled |
| `meal_out`, `meal_in` | 12:00, 12:30 | Leave both blank if no meal break was taken |
| `bill_rate` | 42.50 | Hourly rate billed to the client |
| `pay_rate` | 28.00 | Worker's regular hourly pay |

Blank or non-numeric rates are rejected with a clear error instead of being counted as zero. Hours are checked so a shift cannot end up negative, and a meal break cannot end after the shift ends.

## Meal-period rules checked

A shift worked for **more than 5 hours** is flagged if:

- no meal break was recorded,
- the meal break was shorter than 30 minutes, or
- the meal break started after the end of the 5th hour.

A shift over **10 hours** is also flagged because it needs a second meal break. Each flagged shift shows a premium of one hour of the worker's regular pay. One premium is shown per flagged shift, however many reasons apply. The check uses net hours worked (after the meal break), not gross shift length.

**Limits:** this is a simplified screening tool, not legal advice. It does not model meal-break waivers (allowed for some shifts of 6 hours or less, or 12 hours or less for the second meal), rest breaks, overtime, or multiple shifts per day. Flagged cases should be reviewed by a person.

## What I learned

Rebuilding the VBA workflow in Python taught me why testability matters more than the first working version. In Excel, a wrong rule only shows up when someone spots it. In Python, the same rule is a test — overnight shifts, a 29-minute meal, a meal that starts one minute late — and it fails loudly instead of slipping through. That is why the Python version exists, even though the team works in Excel day to day.

Next, I would add overtime rules, waiver handling, and multiple shifts per day, and run the tests automatically on every push.

## Tests

```bash
pytest
```

The 27 unit tests cover hours calculation (including overnight shifts), input validation, CSV and Excel input, the billing pivot, each meal-period rule, and the output files.

## Tech

Python 3, pandas, openpyxl, pytest · Excel VBA

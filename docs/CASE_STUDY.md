# Case study: Timecard Automation

## Problem

I work as an Accounting Associate at a staffing company. Each payroll cycle, our team pivoted timecards, calculated client billing and checked lunch-penalty cases by hand in Excel. The work was slow, it was easy to mistype a total, and a missed lunch case meant pay or billing was wrong. The check only happened when someone read the numbers again by hand.

The users are the payroll team — including me. The tool had to fit the way the team already worked, not ask the team to learn a new system.

## What the manual process looked like

1. Read each timecard row: time in, meal out and in, time out.
2. Work out hours per shift, subtract the meal break, multiply by the bill rate.
3. Pivot the totals by client, then by worker.
4. Split the results into one file per client.
5. Read every shift again for meal-period problems: no meal, a meal under 30 minutes, a meal that started after the fifth hour, or a shift over 10 hours that needed a second meal.

Steps 1 to 5 were done in Excel, by hand, for every shift.

## What I changed

I built the workflow twice, in the order the team needed it:

- **VBA first.** A macro that runs in the Excel workbook the team already opens. The whole payroll team uses it in live work. It adds a Billing Summary sheet and a Meal Penalties sheet, and saves one file per client.
- **Python second.** The same workflow rebuilt in Python with pandas, so the rules could be tested the same way every time. The Python version reads a CSV or an Excel file, writes the billing summary, the meal-penalty list, and one file per client, and prints a short summary.

The pipeline is:

```
Timecards → Validate → Hours and billing → Split by client → Flag meal cases → Human review
```

## Decisions

- **VBA first, because the team already works in Excel.** No new install, no new workflow.
- **Python second, because VBA is hard to test.** With pytest, a broken rule fails a test instead of slipping into payroll.
- **Flag, do not decide pay.** The tool lists flagged shifts with the reason and the premium owed. A person reviews every flagged case before payroll runs.
- **Simplified rules, on purpose.** The check is a screening tool, not a compliance engine. Waivers, overtime, rest breaks and multiple shifts per day are out of scope by design.

## How I know it works

- 27 unit tests, run with `pytest`. They cover hours calculation including overnight shifts, input validation, CSV and Excel input, the billing pivot, each meal-period rule, and the output files.
- Sample run, on fictional data: 18 shifts, 3 clients, $6,495.96 total billing, 7 meal-period cases flagged for review out of 18 shifts. The sample output files in `sample_output/` were produced by running the code on the sample input, not written by hand.
- I checked the edge cases by hand: overnight shifts, blank meal breaks, half-filled meal breaks, a meal of exactly 30 minutes, a meal starting exactly at the end of the fifth hour, and a shift of exactly 5 and exactly 10 hours.

## Limits

- Simplified California meal-period rules only. No waivers, no overtime, no rest breaks, no multiple shifts per day.
- A shift over 10 hours is always flagged for a second meal break, because the input has only one meal break per shift.
- The VBA and Python versions are designed to give the same results on the sample data. Only the Python version has automated tests; the VBA version was checked by hand on the sample data.
- All data in this repository is fictional. No real clients, workers or pay information are included.

## What I would do next

- Add overtime rules and waiver handling.
- Handle multiple shifts per day for the same worker.
- Run the tests automatically on every push.
- Keep the VBA version in step with the Python version, including the same row ordering and the same per-worker billing sheet.

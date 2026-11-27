# sheet-to-dashboard

Drop in a CSV or Excel file. Get one HTML dashboard with KPI cards, bar charts and a preview table.

**What it is:** a single Python script. No installs, no internet, no accounts.
**When to use it:** you have a sheet and need a quick visual for a meeting or a report, without opening a BI tool.

## 3 steps

1. Install Python 3.8 or newer.
2. Run: `python src/dashboard.py your_file.xlsx --out dashboard.html`
3. Open `dashboard.html` in any browser. Print to PDF if you need to share it.

## What it does

- Reads `.csv` and the first sheet of `.xlsx` (standard library only).
- Finds numeric columns automatically (90 percent numeric values or more).
- Uses the first text column as the category.
- One card per numeric column: total, average, maximum.
- One bar chart per numeric column: top 10 categories by total.

## Try it

`samples/sales.csv` is synthetic data. `samples/sales-dashboard.html` is the output.

```
python src/dashboard.py samples/sales.csv --title "My dashboard"
```

## Limits

Charts are bar charts only. Dates are treated as text. Formulas in Excel are read as the value Excel last saved.

By Khaled Dawod. MIT license.

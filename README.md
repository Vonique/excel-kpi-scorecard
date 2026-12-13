# Excel KPI scorecard generator

A Python script that builds a one-page Excel business scorecard with openpyxl. It uses formulas only, with no macros.

![preview](preview.png)

- A month selector (data validation) drives four KPI cards through INDEX/MATCH.
- Each card shows the month-on-month change, turning red when negative.
- It includes a stacked bar chart of revenue by channel and a gross margin trend line.
- Months without data stay empty in the charts, because the formulas return NA().
- All numbers are fictional.

## Run

    pip install openpyxl
    python make_scorecard.py "KPI scorecard - sample.xlsx"

To use real figures, enter them in the Monthly Data sheet. The Scorecard sheet updates on its own.

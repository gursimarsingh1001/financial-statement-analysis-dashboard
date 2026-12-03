# Financial Statement Analysis Dashboard

An AI-assisted beginner Excel project illustrating analysis of a fictional company's financial performance over three financial years. All inputs are synthetic, not reported results of a real company.

## Generate the Excel workbook

```sh
python -m pip install -r requirements.txt
python generate_workbook.py
```

This produces `Financial_Statement_Analysis.xlsx` locally. The workbook generator reproduces the sample data, formulas and charts.

## How to use
Open `Financial_Statement_Analysis.xlsx` in Excel. Edit the blue input cells on the Financials sheet. The Dashboard sheet shows revenue, operating profit and net profit trends.

## Calculations
- Operating profit = revenue minus operating expenses.
- Net profit = operating profit minus interest and taxes.
- Operating and net margins = respective profit divided by revenue.
- Current ratio = current assets / current liabilities.
- Debt-to-equity = total debt / shareholders' equity.
- ROE uses closing equity as a simplified denominator, rather than average equity.
- Year-on-year revenue growth = current year revenue / previous year revenue minus one.

The illustrative FY2026 figures show revenue of INR 132 crore, net profit of INR 23 crore and a net margin of 17.4%. These are practice figures, not investment advice.

## Data note
The workbook is an educational example with synthetic data.

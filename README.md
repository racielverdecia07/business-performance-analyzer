# Small Business Performance Analyzer

A Python and Excel tool that turns simulated sales data into the reports a manager uses to make decisions.

**Note:** All data is simulated (randomly generated). No real company data is used.

## What it does
- Generates a year of sales data for a fictional campus café (4 products, 12 months)
- Builds a monthly income statement: revenue, COGS, gross profit, operating expenses, net operating income
- Shows profitability by product
- Calculates statistics: average, standard deviation, correlation, R-squared, and regression of marketing spend vs. revenue
- Calculates break-even revenue
- Includes charts and editable assumptions (rent, wages, other costs)

## Files
- `business_performance_analyzer.py`: the Python script that generates the data and builds the report
- `business_performance_report.xlsx`: the finished Excel report

## How to run
1. Install Python 3 and openpyxl: `pip install openpyxl`
2. Run: `python business_performance_analyzer.py`
3. Open the new `business_performance_report.xlsx`

## Tools
Python (random, math, openpyxl), Excel (SUMIFS, COUNTIF, INDEX/MATCH, CORREL, RSQ, SLOPE, charts)

## Skills shown
Data analysis, financial statements, statistics, spreadsheet modeling, Python scripting

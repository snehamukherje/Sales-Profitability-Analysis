# Sales and profitability analysis (Excel)

One year of retail orders (April 2018 to March 2019): 500 orders, 1,500 order lines, monthly targets for three categories.

![dashboard](dashboard.png)

## The questions

Did each category hit its target, where is profit leaking, and what should change in the next plan?

## What I found

| Finding | Number |
| :--- | :--- |
| Sales vs target for the year | 431,502 vs 435,900 (99.0%) |
| Clothing | 79.9% of target, on target in 3 of 12 months |
| Electronics | 128.1% of target, on target in 9 of 12 months |
| Furniture | 95.7% of target, missed every month from April to October |
| Profit margin | Clothing 8.0%, Electronics 6.3%, Furniture 1.8% |
| Loss making sub-categories | Tables (-4,011), Electronic Games (-1,236) |
| Punjab, a top 5 state by orders | -3.6% margin |

The yearly total looks on plan, but it hides a large miss in Clothing covered by a large beat in Electronics.

## What I would do

1. Phase Furniture targets by season instead of a steady monthly increase, after checking the pattern against a second year.
2. Reset Clothing and Electronics targets from actual run rates.
3. Review pricing and discounting on Tables and Electronic Games before pushing volume.
4. Look at the product mix in Punjab, where Phones lose the most.

## A correction

The source file stored months such as "Apr-18", which had been read as 18 April of a later year. An earlier version of this project reported an 11.86% fall in the April Furniture target. That was comparing March 2019 with April 2018. With the dates fixed, the Furniture target rises every month.

## Files

| File | What it is |
| :--- | :--- |
| `Sales_Dashboard.xlsx` | Dashboard with a category picker. Summaries are live formulas over the data tabs |
| `build_dashboard.py` | Builds the workbook (`pip install pandas openpyxl`) |
| `data/` | Orders, order lines and monthly targets |

## Limits

One year of data, so seasonality cannot be confirmed. The data has no discount or cost fields, so the reason for each loss is not visible.

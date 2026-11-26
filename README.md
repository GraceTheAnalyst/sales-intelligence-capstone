# Sales Intelligence and Business Performance Analytics, 2016 to 2018
## Table of contents

- [The question](#the-question)
- [Tools](#tools)
- [The data](#the-data)
- [What I did](#what-i-did)
- [Key results](#key-results-original-data)
- [What the data showed](#what-the-data-showed)
- [Recommendations](#recommendations)
- [Product Performance Index](#product-performance-index)
- [Measures](#measures)
- [A problem I solved](#a-problem-i-solved)
- [Refresh test](#refresh-test)
- [Limitations](#limitations)
- [Author](#author)

An Excel and Power Query project that turns three years of messy sales records into one clean data source and an interactive dashboard that refreshes with one click.

Built as my AltSchool data analysis capstone.

## The question

Management keeps sales in a separate Excel sheet for each year. Can the three years become one reliable report that updates itself when new orders arrive?

## Tools

Excel, Power Query, the Excel Data Model (DAX measures), PivotTables, PivotCharts and slicers.

## The data

Three Excel Tables (Sales 2016, Sales 2017, Sales 2018) with 3,134 orders each. Each order has a customer, product, channel, currency, warehouse, delivery region, quantity, unit price, unit cost and revenue.

This is a practice dataset, so the findings describe the data and not a real company.

## What I did

**1. Cleaned each year in Power Query**
- Removed extra spaces and hidden characters (Trim and Clean).
- Fixed capital letters: UPPERCASE for codes, Capitalize Each Word for Channel.
- Set the right data types for dates, numbers and text.
- Kept missing values and unusual rows visible instead of deleting them. (There were no blanks or exact duplicates.)

**2. Appended the three years**
Used Append Queries as New to create `Consolidated Sales Data` with 9,402 orders. Loading from the Excel Tables, not fixed cell ranges, means new rows are picked up on refresh.

**3. Added time and profit columns**
Year, Month Name, Month Number, Quarter, Day of Week, Year-Month, Total Cost and Gross Profit.

**4. Built measures in the Data Model**
Revenue, orders, units, cost, gross profit, average order value, margin, prior-year comparison and growth, plus the product index and Pareto percentages.

**5. Analysed the results**
- Year-on-year growth
- Product Performance Index
- Pareto analysis for products and customers
- Monthly and quarterly trends
- Region and channel comparison

**6. Built the dashboard**
Six KPI cards, six charts, and slicers for year, month, product, region and channel.

## Key results (original data)

| Measure | Value |
|---|---|
| Total revenue | 180,413,700.60 |
| Total orders | 9,402 |
| Units sold | 79,290 |
| Gross profit | 67,431,890.64 |
| Gross profit margin | 37.38% |
| Average order value | 19,188.86 |

## What the data showed

- Wholesale brings in 54.3% of revenue, Distributor 31.0% and Export 14.7%.
- Five products (1, 7, 2, 11 and 5) carry about 71% of the Product Performance Index. Seven products score close to 2 each and need a review.
- Revenue does not follow the 80/20 rule. 7 of 14 products and 38 of 50 customers are needed to reach 80% of revenue.
- Best month is January, worst month is March. Q3 is the strongest quarter and Q2 the weakest.
- About 16% of orders (497 per year) show a ship date before the order date.

<img width="1823" height="746" alt="Dashboard 1" src="https://github.com/user-attachments/assets/bf3fc627-0093-4984-be9c-5d0310dc0ee2" />


## Recommendations

1. Protect the supply of the five top products.
2. Review pricing and range on the seven weakest products.
3. Grow Export and Distributor sales so Wholesale does not carry more than half of revenue alone.

## Product Performance Index

Each product's share of revenue, units and gross profit is weighted 50%, 30% and 20%, then added to give a score out of 100. All products together add up to 100.

## Measures

| Measure | Formula |
|---|---|
| Total Revenue Amount | `SUM('Consolidated Sales Data'[Total Revenue])` |
| Total Orders | `COUNTROWS('Consolidated Sales Data')` |
| Units Sold | `SUM('Consolidated Sales Data'[Order Quantity])` |
| Cost Amount | `SUM('Consolidated Sales Data'[Total Cost])` |
| Gross Profit Amount | `[Total Revenue Amount] - [Cost Amount]` |
| Average Order Value | `DIVIDE([Total Revenue Amount], [Total Orders])` |
| Gross Profit Margin | `DIVIDE([Gross Profit Amount], [Total Revenue Amount])` |
| Revenue Growth % | `DIVIDE([Total Revenue Amount] - [Revenue Prior Year], [Revenue Prior Year])` |
| Product Performance Index | `([Revenue Share] * 0.5 + [Units Share] * 0.3 + [Profit Share] * 0.2) * 100` |

Total Orders counts rows and not distinct order numbers, because new rows can reuse old order numbers. The prior-year, share and Pareto formulas are in [dax/measures.md](dax/measures.md).

## A problem I solved

After the append, the table had two columns named `Ship Date Issue` and `Ship Date Isssue`. One year's query had a typo in a column name and Append matches columns by exact name, so it treated them as different columns. Renaming the column in that query fixed it.

## Refresh test

I added 50 extra orders to each year (150 in total) and refreshed all. Total orders went from 9,402 to 9,552, and every card, chart, slicer, ranking and Pareto table updated automatically.

## Limitations

- The three years are identical apart from the dates, so year-on-year growth is 0%.
- The data has a Delivery Region ID only, with no territory names or city lookup, so the region ID is used as the territory.
- Amounts are in five currencies with no exchange rates, so they are added as reported.
- Each customer orders into many regions, so the region describes where an order is delivered, not where the customer is based.


## Author

Yetunde Grace Ajayi
[LinkedIn](https://linkedin.com/in/yetundegraceajayi) | [GitHub](https://github.com/GraceTheAnalyst)

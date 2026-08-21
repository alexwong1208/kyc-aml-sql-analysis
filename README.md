# KYC/AML Transaction Analysis — SQL & Excel Portfolio Project

## Overview

This is a self-directed data analysis project designed to demonstrate practical SQL and Excel skills using a simulated KYC/AML dataset. The project focuses on querying relational data, checking data quality, identifying patterns, and producing clear summaries that could support operational or compliance decision-making.

The dataset includes customer, transaction, and case review tables to simulate a realistic environment where information from multiple sources needs to be joined, checked, and analysed. The aim of the project is not only to identify risk-related patterns, but also to show core data analysis skills such as data extraction, cleaning, validation, aggregation, and reporting.

## Skills Demonstrated

- SQL querying, joins, aggregation, CTEs, CASE statements, and window functions
- Excel formulas, PivotTables, validation, and cross-checking
- Multi-source data review and structured analysis
- Turning fragmented records into clear summaries and usable insights

## Why I Built This

I created this project as part of my transition from operations and compliance work into data analytics. It combines my experience working with structured records, discrepancies, and reporting in regulated environments with hands-on SQL and Excel analysis.

## Dataset

Simulated relational dataset with three tables:

| Table | Rows | Description |
|---|---|---|
| `customers` | 300 | Customer profile: country, account type, risk rating, onboarding date, account balance |
| `transactions` | 856 | Transaction records: date, amount, type (Deposit/Withdrawal/Transfer) |
| `case_reviews` | 100 | Compliance case review records: reviewer, outcome (Cleared/Escalated) |

Data was synthetically generated to reflect realistic patterns (e.g. offshore jurisdictions and corporate accounts skew toward higher risk ratings).

## Tools Used

- **SQL** (SQLite via Python/pandas) — data querying, joins, aggregation, window functions
- **Excel / Google Sheets** — SUMIFS/COUNTIFS, XLOOKUP, Pivot Tables, conditional logic
- **Python (pandas)** — DataFrame manipulation as a cross-check against SQL results

## Key Analyses

1. **High-risk transaction screening** — Identified high-risk customers with transactions exceeding $100,000, flagging a concentration in `Transfer`-type transactions (a common AML red flag).
2. **New account / large transaction pattern** — Flagged customers who opened accounts recently but already show large-value transactions — a typical indicator for Enhanced Due Diligence (EDD).
3. **Dormant high-risk accounts** — Identified high-risk customers with no transaction history, useful for prioritizing periodic reviews.
4. **Compliance coverage gap analysis** — Identified high-risk customers who have never been escalated in a case review, highlighting potential monitoring gaps.
5. **Reviewer/outcome breakdown** — Summarized case review outcomes by reviewer and by month, including escalation rate trends.
6. **Customer activity segmentation** — Classified customers into No/Low/High activity tiers based on total transaction volume.

See [`queries.sql`](./queries.sql) for the full set of SQL queries and [`excel_formulas.md`](./excel_formulas.md) for the Excel/Sheets formulas used.

## Skills Demonstrated

**SQL:** SELECT, WHERE, JOIN (inner/left, multi-table), GROUP BY, HAVING, subqueries, CASE WHEN, window functions (ROW_NUMBER, PARTITION BY), CTEs, date functions, string functions

**Excel:** VLOOKUP/XLOOKUP, SUMIFS/COUNTIFS (single & multi-condition), nested IF/IFS, Pivot Tables (multi-dimensional), data validation, cross-sheet lookups

**Python/pandas:** filtering, groupby, merge (inner/left), pivot_table, handling missing data

## Background

This project was built as part of a self-directed transition from KYC/CDD compliance into data analytics, drawing on hands-on experience investigating corporate ownership structures, beneficial ownership, and customer risk profiles in regulated banking environments.

# Excel / Google Sheets Formulas — KYC/AML Analysis

Formulas used against the `customers`, `transactions`, and `case_reviews` sheets (300 customers / 856 transactions / 100 case reviews).

## Lookups

**Find a customer's first transaction type, with error handling:**
```
=IFERROR(XLOOKUP(A2, transactions!B:B, transactions!E:E), "No Transaction")
```

## Conditional Aggregation

**Total balance of high-risk customers:**
```
=SUMIFS(account_balance_range, risk_level_range, "High")
```

**Count of high-risk corporate customers:**
```
=COUNTIFS(risk_level_range, "High", account_type_range, "Corporate")
```

**Total balance of high-risk Cayman Islands corporate customers (3 conditions):**
```
=SUMIFS(account_balance_range, country_range, "Cayman Islands", account_type_range, "Corporate", risk_level_range, "High")
```

**Count of corporate customers with balance over 500,000:**
```
=COUNTIFS(account_balance_range, ">500000", account_type_range, "Corporate")
```

**Total balance of customers onboarded in 2023 (date range, two conditions on the same field):**
```
=SUMIFS(account_balance_range, onboarding_date_range, ">=2023-01-01", onboarding_date_range, "<=2023-12-31")
```

## Cross-Sheet Aggregation (One-to-Many)

**Total transaction value per customer (SUMIF handles multiple transactions per customer — XLOOKUP cannot):**
```
=SUMIF(transactions!B:B, A2, transactions!D:D)
```

## Cross-Sheet Reverse Lookup

**Flag customers who have never appeared in the case_reviews sheet:**
```
=COUNTIF(case_reviews!B:B, A2) = 0
```

**Count how many customers have never been reviewed:**
```
=COUNTIF(flag_range, "TRUE")
```

## Nested Conditional Logic

**Risk-based review priority classification:**
```
=IFS(
  AND(E2="High", G2>300000), "Priority Review",
  AND(E2="High", G2<=300000), "Standard Review",
  TRUE, "Low Priority"
)
```

## Pivot Tables

- **Risk level × count** — Rows: `risk_level`, Values: `customer_id` (Count)
- **Country × total balance** — Rows: `country`, Values: `account_balance` (Sum)
- **Risk level × account type cross-tab** — Rows: `risk_level`, Columns: `account_type`, Values: `account_balance` (Sum or Average)
- **Risk level × account type, customer count** — Values set to Count instead of Sum

## Notes on Google Sheets vs Excel

- Structured table references (`TableName[column]`, `[@column]`) are Excel-specific and may not resolve reliably in Google Sheets — plain range references (`A:A`, `A2`) are more portable across both.
- `SUMIFS`/`COUNTIFS` treat every condition pair as an implicit AND — there is no `"AND"` string argument; each condition is passed as its own range/value pair.

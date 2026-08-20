/* ============================================================
   KYC/AML Transaction Analysis — SQL Queries
   Tables: customers, transactions, case_reviews
   ============================================================ */


/* ------------------------------------------------------------
   1. HIGH-RISK TRANSACTION SCREENING
   High-risk customers with transactions over 100,000.
   ------------------------------------------------------------ */
SELECT c.name, c.risk_level, t.amount, t.transaction_type
FROM customers c
JOIN transactions t ON c.customer_id = t.customer_id
WHERE c.risk_level = 'High' AND t.amount > 100000;


/* ------------------------------------------------------------
   2. TRANSACTION VOLUME BY RISK LEVEL
   Total transaction count and value per risk tier.
   ------------------------------------------------------------ */
SELECT c.risk_level, COUNT(*) AS num_transactions, SUM(t.amount) AS total_amount
FROM customers c
JOIN transactions t ON c.customer_id = t.customer_id
GROUP BY c.risk_level;


/* ------------------------------------------------------------
   3. NEW ACCOUNT + LARGE TRANSACTION (EDD FLAG)
   Customers onboarded in 2024 with a transaction over 150,000.
   ------------------------------------------------------------ */
SELECT c.name, t.amount, c.onboarding_date
FROM customers c
JOIN transactions t ON c.customer_id = t.customer_id
WHERE c.onboarding_date >= '2024-01-01' AND t.amount > 150000;


/* ------------------------------------------------------------
   4. DORMANT / NO-TRANSACTION CUSTOMERS
   All customers with no transaction history (LEFT JOIN + NULL check).
   ------------------------------------------------------------ */
SELECT c.name
FROM customers c
LEFT JOIN transactions t ON c.customer_id = t.customer_id
WHERE t.transaction_id IS NULL;


/* ------------------------------------------------------------
   5. HIGH-RISK CUSTOMERS NEVER ESCALATED (COVERAGE GAP)
   Subquery + NOT IN to find high-risk customers with no
   'Escalated' outcome in their case review history.
   ------------------------------------------------------------ */
SELECT name, risk_level
FROM customers
WHERE risk_level = 'High'
AND customer_id NOT IN (
    SELECT customer_id FROM case_reviews WHERE outcome = 'Escalated'
);


/* ------------------------------------------------------------
   6. CUSTOMER ACTIVITY SEGMENTATION
   Classify each customer by total transaction volume using
   LEFT JOIN + GROUP BY + CASE WHEN.
   ------------------------------------------------------------ */
SELECT c.name, SUM(t.amount) AS total_amount,
CASE
  WHEN SUM(t.amount) >= 100000 THEN 'High Activity'
  WHEN SUM(t.amount) < 100000 THEN 'Low Activity'
  ELSE 'No Activity'
END AS activity_level
FROM customers c
LEFT JOIN transactions t ON c.customer_id = t.customer_id
GROUP BY c.customer_id;


/* ------------------------------------------------------------
   7. TOP TRANSACTION PER RISK LEVEL (WINDOW FUNCTION)
   Largest single transaction within each risk tier, via CTE.
   ------------------------------------------------------------ */
WITH ranked_transactions AS (
    SELECT c.name, c.risk_level, t.amount,
    ROW_NUMBER() OVER (PARTITION BY c.risk_level ORDER BY t.amount DESC) AS rank_in_risk
    FROM customers c
    JOIN transactions t ON c.customer_id = t.customer_id
)
SELECT * FROM ranked_transactions
WHERE rank_in_risk = 1;


/* ------------------------------------------------------------
   8. TOP 2 CUSTOMERS BY COUNTRY (WINDOW FUNCTION, MULTI-ROW)
   Top 2 customers per country by total transaction value.
   ------------------------------------------------------------ */
SELECT * FROM (
    SELECT c.name, c.country, SUM(t.amount) AS total_amount,
    ROW_NUMBER() OVER (PARTITION BY c.country ORDER BY SUM(t.amount) DESC) AS rank_in_country
    FROM customers c
    JOIN transactions t ON c.customer_id = t.customer_id
    GROUP BY c.customer_id
)
WHERE rank_in_country <= 2;


/* ------------------------------------------------------------
   9. MONTHLY TRANSACTION TREND
   Average transaction amount by month.
   ------------------------------------------------------------ */
SELECT strftime('%Y-%m', transaction_date) AS month, AVG(amount) AS avg_amount
FROM transactions
GROUP BY month
ORDER BY month;


/* ------------------------------------------------------------
   10. MONTHLY CASE REVIEW & ESCALATION RATE
   Case reviews per month with escalation rate (%),
   using conditional aggregation (SUM + CASE WHEN).
   ------------------------------------------------------------ */
SELECT strftime('%m', review_date) AS month,
COUNT(*) AS total_cases,
SUM(CASE WHEN outcome = 'Escalated' THEN 1 ELSE 0 END) AS escalated_cases,
SUM(CASE WHEN outcome = 'Escalated' THEN 1 ELSE 0 END) * 100.0 / COUNT(*) AS escalation_rate_pct
FROM case_reviews
GROUP BY month
ORDER BY month;


/* ------------------------------------------------------------
   11. THREE-TABLE JOIN
   Total transaction value for customers whose case outcome
   was 'Escalated' (customers + case_reviews + transactions).
   ------------------------------------------------------------ */
SELECT c.name, SUM(t.amount) AS total_amount
FROM customers c
JOIN case_reviews r ON c.customer_id = r.customer_id
JOIN transactions t ON c.customer_id = t.customer_id
WHERE r.outcome = 'Escalated'
GROUP BY c.customer_id
ORDER BY total_amount DESC;


/* ------------------------------------------------------------
   12. HIGH-RISK BUT CLEARED (QA FLAG)
   High-risk customers cleared during case review —
   candidates for quality assurance spot-checks.
   ------------------------------------------------------------ */
SELECT c.name
FROM customers c
JOIN case_reviews r ON c.customer_id = r.customer_id
WHERE r.outcome = 'Cleared' AND c.risk_level = 'High';

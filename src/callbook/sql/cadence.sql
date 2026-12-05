-- Per-account ordering rhythm as of a cutoff date, using only orders on or
-- before that date. Placeholders: {as_of} (a DATE literal), {min_orders},
-- {min_gap} (the floor on the usual gap, in days; 0 means no floor).
-- Input: clean_lines (from clean.sql).

-- One row per account per order day. Two invoices on the same day are one
-- order day, so a same-day gap of 0 can never pull the median down.
CREATE OR REPLACE TABLE order_days AS
SELECT
    customer_id,
    order_date,
    count(DISTINCT invoice)   AS invoices,
    sum(revenue)              AS revenue
FROM clean_lines
WHERE order_date <= {as_of}
GROUP BY customer_id, order_date;

-- One row per account per calendar month per country: the Data sheet of the
-- workbook. Country is the one on the invoice lines, so revenue is reported in
-- the market it was billed to. A few accounts bought from two countries in the
-- same month and get one row for each; no account has two countries on the same
-- day, so the order days still add up to the order_days table (a Checks row
-- would show it if that ever changed).
CREATE OR REPLACE TABLE account_months AS
SELECT
    customer_id,
    CAST(date_trunc('month', order_date) AS DATE)   AS month_start,
    country,
    count(DISTINCT order_date)                      AS order_days,
    sum(revenue)                                    AS revenue
FROM clean_lines
WHERE order_date <= {as_of}
GROUP BY customer_id, month_start, country;

CREATE OR REPLACE TABLE account_cadence AS
WITH gaps AS (
    SELECT
        customer_id,
        date_diff('day',
                  lag(order_date) OVER (PARTITION BY customer_id ORDER BY order_date),
                  order_date) AS gap_days
    FROM order_days
),
gap_stats AS (
    SELECT customer_id, median(gap_days) AS median_gap_days
    FROM gaps
    WHERE gap_days IS NOT NULL
    GROUP BY customer_id
),
country_lines AS (
    -- An account's country is the one on most of its lines (ties: alphabetical).
    SELECT customer_id, country,
           row_number() OVER (PARTITION BY customer_id
                              ORDER BY count(*) DESC, country) AS rk
    FROM clean_lines
    WHERE order_date <= {as_of}
    GROUP BY customer_id, country
),
window_start AS (
    -- Trailing 12 months = the as-of month and the 11 calendar months before it,
    -- the same window the workbook's SUMIFS uses (EDATE(as-of month, -11)).
    SELECT CAST(date_trunc('month', {as_of}) - INTERVAL 11 MONTH AS DATE) AS start_month
),
totals AS (
    SELECT
        o.customer_id,
        count(*)                                                    AS orders,
        min(o.order_date)                                           AS first_order,
        max(o.order_date)                                           AS last_order,
        sum(o.revenue) FILTER (WHERE o.order_date >= w.start_month) AS revenue_12m,
        sum(o.revenue)                                              AS revenue_all
    FROM order_days o CROSS JOIN window_start w
    GROUP BY o.customer_id
)
SELECT
    t.customer_id,
    c.country,
    t.orders,
    t.first_order,
    t.last_order,
    g.median_gap_days,
    -- The gap the ratio divides by: the median, but never less than the floor, so
    -- an account that orders every 2 or 3 days is not overdue after 5 quiet days.
    -- (greatest() skips NULLs, so an account with no gap is kept NULL explicitly.)
    CASE WHEN g.median_gap_days IS NOT NULL
         THEN greatest(g.median_gap_days, {min_gap})
    END                                                             AS gap_used_days,
    date_diff('day', t.last_order, {as_of})                         AS days_since_last,
    CASE WHEN greatest(g.median_gap_days, {min_gap}) > 0 AND g.median_gap_days IS NOT NULL
         THEN date_diff('day', t.last_order, {as_of}) / greatest(g.median_gap_days, {min_gap})
    END                                                             AS overdue_ratio,
    coalesce(t.revenue_12m, 0)                                      AS revenue_12m,
    t.revenue_all,
    t.orders >= {min_orders}                                        AS scorable
FROM totals t
JOIN country_lines c ON c.customer_id = t.customer_id AND c.rk = 1
LEFT JOIN gap_stats g ON g.customer_id = t.customer_id;

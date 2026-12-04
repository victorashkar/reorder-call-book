-- Classify every raw invoice line. Each line gets exactly one exclusion
-- reason (the first rule it breaks, in the order below) or NULL if it is kept.
-- Input: table raw_lines (all columns as text, as written by `callbook fetch`).

CREATE OR REPLACE TABLE classified_lines AS
WITH typed AS (
    SELECT
        invoice,
        stock_code,
        description,
        TRY_CAST(quantity AS BIGINT)                 AS quantity,
        TRY_CAST(invoice_date AS TIMESTAMP)          AS invoice_ts,
        TRY_CAST(price AS DECIMAL(12, 3))            AS price,
        customer_id,
        country,
        source_sheet,
        CAST(source_row AS INTEGER)                  AS source_row
    FROM raw_lines
),
sheet_start AS (
    -- First timestamp of each sheet. A line in an earlier sheet dated on or
    -- after a later sheet's start is a copy of the period both sheets cover.
    SELECT source_sheet, min(invoice_ts) AS first_ts
    FROM typed
    GROUP BY source_sheet
),
flagged AS (
    SELECT
        t.*,
        EXISTS (
            SELECT 1 FROM sheet_start s
            WHERE s.source_sheet > t.source_sheet AND t.invoice_ts >= s.first_ts
        ) AS in_overlap,
        row_number() OVER (
            PARTITION BY t.source_sheet, t.invoice, t.stock_code, t.description,
                         t.quantity, t.invoice_ts, t.price, t.customer_id, t.country
            ORDER BY t.source_row
        ) AS copy_number
    FROM typed t
)
SELECT
    *,
    CASE
        WHEN quantity IS NULL OR invoice_ts IS NULL OR price IS NULL
            THEN 'unparseable'
        WHEN in_overlap
            THEN 'sheet_overlap'
        WHEN customer_id IS NULL OR trim(customer_id) = ''
            THEN 'missing_customer_id'
        WHEN upper(invoice) LIKE 'C%'
            THEN 'cancellation'
        WHEN upper(stock_code) IN ('POST', 'DOT', 'M', 'C2', 'C3', 'D', 'S', 'B',
                                   'BANK CHARGES', 'AMAZONFEE', 'CRUK', 'GIFT')
          OR upper(stock_code) LIKE 'ADJUST%'
          OR upper(stock_code) LIKE 'TEST%'
          OR upper(stock_code) LIKE 'GIFT\_%' ESCAPE '\'
            THEN 'non_product_code'
        WHEN quantity <= 0
            THEN 'non_positive_quantity'
        WHEN price <= 0
            THEN 'non_positive_price'
        WHEN copy_number > 1
            THEN 'duplicate_line'
        ELSE NULL
    END AS exclusion_reason
FROM flagged;

-- Kept lines, typed, with line revenue rounded to the penny.
CREATE OR REPLACE TABLE clean_lines AS
SELECT
    invoice,
    stock_code,
    description,
    quantity,
    invoice_ts,
    CAST(invoice_ts AS DATE)                              AS order_date,
    price,
    CAST(ROUND(quantity * price, 2) AS DECIMAL(18, 2))   AS revenue,
    customer_id,
    country,
    source_sheet,
    source_row
FROM classified_lines
WHERE exclusion_reason IS NULL;

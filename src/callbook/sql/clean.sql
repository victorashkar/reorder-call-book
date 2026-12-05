-- Classify every raw invoice line. Each line gets exactly one exclusion
-- reason or NULL if it is kept. Input: table raw_lines (all columns as text,
-- as written by `callbook fetch`).
--
-- Step 1 applies the per-line rules in order (the first rule a line breaks
-- wins). Step 2 nets cancellations: each cancellation line (invoice starting
-- with C) takes its quantity back from the same customer's earlier kept lines
-- of the same stock code, most recent first. A kept line whose whole quantity
-- is taken back is dropped as cancelled_in_full; a partly cancelled line stays
-- with its quantity reduced.

-- Step 1: per-line rules.
CREATE OR REPLACE TABLE line_rules AS
WITH typed AS (
    SELECT
        invoice,
        stock_code,
        description,
        TRY_CAST(quantity AS BIGINT)                 AS quantity,
        TRY_CAST(invoice_date AS TIMESTAMP)          AS invoice_ts,
        TRY_CAST(price AS DECIMAL(12, 3))            AS price,
        -- One key per customer however the ID was written: '12345', ' 12345 ',
        -- '12345.0' (a float export) and '012345' all become '12345'. A blank
        -- ID stays NULL (missing_customer_id); one that is not a positive whole
        -- number is flagged bad_customer_id and counted as unparseable.
        CAST(id_key AS VARCHAR)                      AS customer_id,
        id_text IS NOT NULL AND id_key IS NULL       AS bad_customer_id,
        country,
        source_sheet,
        CAST(source_row AS INTEGER)                  AS source_row
    FROM (
        SELECT *,
               TRY_CAST(CASE WHEN id_number > 0 AND id_number = floor(id_number)
                             THEN id_number END AS BIGINT) AS id_key
        FROM (
            SELECT *,
                   nullif(trim(customer_id), '')                             AS id_text,
                   TRY_CAST(nullif(trim(customer_id), '') AS DECIMAL(38, 6)) AS id_number
            FROM raw_lines
        )
    )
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
        WHEN quantity IS NULL OR invoice_ts IS NULL OR price IS NULL OR bad_customer_id
            THEN 'unparseable'
        WHEN in_overlap
            THEN 'sheet_overlap'
        WHEN customer_id IS NULL OR trim(customer_id) = ''
            THEN 'missing_customer_id'
        -- Before cancellations: a cancelled postage or discount line is still
        -- not a product line, and there is no kept product line to net it against.
        WHEN upper(stock_code) IN ('POST', 'DOT', 'M', 'C2', 'C3', 'D', 'S', 'B',
                                   'BANK CHARGES', 'AMAZONFEE', 'CRUK', 'GIFT')
          OR upper(stock_code) LIKE 'ADJUST%'
          OR upper(stock_code) LIKE 'TEST%'
          OR upper(stock_code) LIKE 'GIFT\_%' ESCAPE '\'
            THEN 'non_product_code'
        -- An exact copy of a cancellation line must not take quantity back twice.
        WHEN upper(invoice) LIKE 'C%' AND copy_number > 1
            THEN 'duplicate_line'
        -- Placeholder, resolved to cancellation_matched or _unmatched in step 2.
        WHEN upper(invoice) LIKE 'C%'
            THEN 'cancellation'
        WHEN quantity <= 0
            THEN 'non_positive_quantity'
        WHEN price <= 0
            THEN 'non_positive_price'
        WHEN copy_number > 1
            THEN 'duplicate_line'
        ELSE NULL
    END AS rule_reason
FROM flagged;

-- Step 2: net cancellations against earlier kept lines, most recent first.
--
-- Within one customer and stock code, put the kept lines (+quantity) and the
-- cancellations (-quantity) in time order; at the same minute the order comes
-- first. Think of the quantity still open as a pile: each kept line adds a
-- layer on top, each cancellation removes layers from the top. A cancellation
-- larger than the pile removes the whole pile and the rest of it is unmatched
-- (the order it reverses is not among the kept lines, for example because it
-- was placed before the data starts).
--
-- `level_after` is the height of the pile after each event. A kept line fills
-- the levels [level_before, level_after). The units at a level are taken by the
-- first later cancellation that brings the pile down to or below that level, so
-- kept line i and cancellation j share the levels from max(level_before_i,
-- level_after_j) up to the lowest pile height seen from i up to just before j.
CREATE OR REPLACE TABLE cancel_events AS
WITH cancelled_items AS (
    SELECT DISTINCT customer_id, stock_code
    FROM line_rules
    WHERE rule_reason = 'cancellation'
),
events AS (
    SELECT
        source_sheet, source_row, customer_id, stock_code, is_cancel,
        CASE WHEN is_cancel THEN -greatest(-quantity, 0) ELSE quantity END AS signed_qty,
        row_number() OVER (
            PARTITION BY customer_id, stock_code
            ORDER BY invoice_ts, is_cancel, source_sheet, source_row
        ) AS seq
    FROM (
        SELECT l.*, l.rule_reason IS NOT NULL AS is_cancel
        FROM line_rules l
        JOIN cancelled_items USING (customer_id, stock_code)
        WHERE l.rule_reason IS NULL OR l.rule_reason = 'cancellation'
    )
),
running AS (
    SELECT *, sum(signed_qty) OVER w AS raw_level
    FROM events
    WINDOW w AS (PARTITION BY customer_id, stock_code ORDER BY seq
                 ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW)
),
clamped AS (
    -- Units cancelled so far that had nothing left to take back: how far the
    -- running total has ever gone below zero.
    SELECT *, greatest(0, -min(raw_level) OVER w) AS unmatched_so_far
    FROM running
    WINDOW w AS (PARTITION BY customer_id, stock_code ORDER BY seq
                 ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW)
)
SELECT
    *,
    raw_level + unmatched_so_far AS level_after,
    coalesce(lag(raw_level + unmatched_so_far) OVER (
        PARTITION BY customer_id, stock_code ORDER BY seq), 0) AS level_before
FROM clamped;

-- Quantity each cancellation takes back from each earlier kept line.
CREATE OR REPLACE TABLE cancel_matches AS
WITH pairs AS (
    -- For cancellation j, every earlier event k with the lowest pile height
    -- from k up to just before j.
    SELECT
        j.source_sheet AS cancel_sheet, j.source_row AS cancel_row,
        j.level_after  AS cancel_level_after,
        k.source_sheet, k.source_row, k.is_cancel, k.level_before,
        min(k.level_after) OVER (
            PARTITION BY j.source_sheet, j.source_row ORDER BY k.seq DESC
            ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW) AS lowest_since
    FROM cancel_events j
    JOIN cancel_events k
      ON k.customer_id = j.customer_id AND k.stock_code = j.stock_code AND k.seq < j.seq
    WHERE j.is_cancel
)
SELECT
    cancel_sheet, cancel_row,
    source_sheet AS order_sheet, source_row AS order_row,
    lowest_since - greatest(level_before, cancel_level_after) AS quantity
FROM pairs
WHERE NOT is_cancel
  AND lowest_since > greatest(level_before, cancel_level_after);

CREATE OR REPLACE TABLE classified_lines AS
WITH taken_back AS (
    SELECT order_sheet AS source_sheet, order_row AS source_row,
           sum(quantity) AS cancelled_quantity
    FROM cancel_matches GROUP BY ALL
),
gave_back AS (
    SELECT cancel_sheet AS source_sheet, cancel_row AS source_row,
           sum(quantity) AS matched_quantity
    FROM cancel_matches GROUP BY ALL
)
SELECT
    l.* EXCLUDE (rule_reason),
    coalesce(t.cancelled_quantity, 0)                         AS cancelled_quantity,
    CASE WHEN l.rule_reason = 'cancellation'
         THEN greatest(-l.quantity, 0) - coalesce(g.matched_quantity, 0)
    END                                                       AS unmatched_quantity,
    CASE
        WHEN l.rule_reason = 'cancellation' AND coalesce(g.matched_quantity, 0) > 0
            THEN 'cancellation_matched'
        WHEN l.rule_reason = 'cancellation'
            THEN 'cancellation_unmatched'
        WHEN l.rule_reason IS NULL AND t.cancelled_quantity >= l.quantity
            THEN 'cancelled_in_full'
        ELSE l.rule_reason
    END                                                       AS exclusion_reason
FROM line_rules l
LEFT JOIN taken_back t USING (source_sheet, source_row)
LEFT JOIN gave_back g USING (source_sheet, source_row);

-- Kept lines, typed, with the quantity left after cancellations and line
-- revenue rounded to the penny at the kept line's own price.
CREATE OR REPLACE TABLE clean_lines AS
SELECT
    invoice,
    stock_code,
    description,
    quantity - cancelled_quantity                         AS quantity,
    quantity                                              AS ordered_quantity,
    cancelled_quantity,
    invoice_ts,
    CAST(invoice_ts AS DATE)                              AS order_date,
    price,
    CAST(ROUND((quantity - cancelled_quantity) * price, 2) AS DECIMAL(18, 2)) AS revenue,
    customer_id,
    country,
    source_sheet,
    source_row
FROM classified_lines
WHERE exclusion_reason IS NULL;

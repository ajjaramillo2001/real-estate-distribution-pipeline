-- Fails if any investor's Distributions To-Date doesn't equal Prior Qtr + Current Qtr Cash
SELECT
    entity_name,
    sheet_name,
    period_key,
    prior_distributions_to_date,
    cash_distribution,
    distributions_to_date,
    expected_distributions_to_date,
    rollforward_diff
FROM {{ ref('fct_quarterly_distributions') }}
WHERE ABS(rollforward_diff) > 0.01
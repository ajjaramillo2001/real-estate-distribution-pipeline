WITH investor_rows AS (
    SELECT *
    FROM {{ ref('stg_statements') }}
    WHERE NOT is_total_sheet
),

with_prior AS (
    SELECT
        *,
        LAG(distributions_to_date) OVER (
            PARTITION BY entity_name, sheet_name
            ORDER BY year, quarter_num
        ) AS prior_distributions_to_date
    FROM investor_rows
)

SELECT
    entity_name,
    sheet_name,
    partner_name,
    year,
    quarter_num,
    period_key,
    original_investment,
    partner_pct,
    cash_distribution,
    cash_on_cash_rate,
    prior_distributions_to_date,
    distributions_to_date,
    CASE
        WHEN prior_distributions_to_date IS NOT NULL
        THEN ROUND(prior_distributions_to_date + cash_distribution, 2)
        ELSE NULL
    END AS expected_distributions_to_date,
    CASE
        WHEN prior_distributions_to_date IS NOT NULL
        THEN ROUND(distributions_to_date - (prior_distributions_to_date + cash_distribution), 2)
        ELSE 0.0
    END AS rollforward_diff,
    start_date,
    elapsed_years,
    j41_numer,
    j41_denom,
    remaining_at_risk,
    avg_annual_rate,
    pct_returned
FROM with_prior
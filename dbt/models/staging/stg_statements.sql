SELECT
    source_file,
    sheet_name,
    is_total_sheet,
    entity_name,
    partner_name,
    year,
    quarter_num,
    period_key,
    investment_period,
    original_investment,
    partner_pct,
    cash_distribution,
    cash_on_cash_rate,
    distributions_to_date,
    start_date,
    year_range_label,
    remaining_at_risk,
    avg_annual_rate,
    pct_returned,
    j41_numer,
    j41_denom,
    CASE
        WHEN j41_numer > 0 THEN CAST(j41_denom AS DOUBLE) / j41_numer
        ELSE NULL
    END AS elapsed_years,
    l31_formula,
    extracted_at
FROM {{ source('distributions', 'raw_statements') }}
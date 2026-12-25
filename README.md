# Real Estate Investor Distribution Pipeline

An end-to-end automated data pipeline for quarterly real estate investor account statements—built with **Python**, **DuckDB**, **dbt Core**, and **Windows Excel COM (`pywin32`)**.

## Problem
Managing quarterly investor distributions across 20+ real estate LLCs in legacy `.xls` workbooks requires manually updating external cell links, rolling quarter-over-quarter formulas forward, exporting individual investor PDFs, filing them into investor/year directories, and emailing each investor one consolidated package across all entities they hold. Manual updates are slow and prone to broken cross-workbook links.

## Architecture

```text
Legacy Excel (.xls / .xlsx)
   │
   ▼  src/extract_statements.py (Python + Excel COM)
DuckDB (raw_statements)
   │
   ▼  dbt Core (staging views -> mart tables + SQL reconciliation tests)
stg_statements -> fct_quarterly_distributions -> assert_rollforward_reconciles
   │
   ▼  src/roll_forward.py (Formula roll-forward + native PDF export)
Updated Workbooks + PDFs (<Investor>/<Year>/*.pdf)
   │
   ▼  src/build_email_drafts.py (Alias resolution + multi-entity consolidation)
1 Consolidated Email Draft per Investor (.eml / Gmail Drafts) + dispatch_log.csv
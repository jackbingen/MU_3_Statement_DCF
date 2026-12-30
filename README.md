# Micron (MU) 3-Statement Model and DCF

A linked income statement, balance sheet and cash flow forecast (FY2027-FY2033) with a DCF valuation in Bull, Base and Bear scenarios. Actuals cover FY2024-FY2026. Data as of December 30, 2026.

## How to run

    pip install -r requirements.txt
    python mu_model.py

This creates `MU_3_Statement_DCF.xlsx`, replacing any file with that name. Open it in Excel to calculate the formulas. Change cell B3 on the Assumptions tab to switch scenarios (1 Bull, 2 Base, 3 Bear).

## Results

| Scenario | Value per share | Mid-cycle gross margin |
|---|---|---|
| Bull | $1,697 | 65% |
| Base | $876 | 52% |
| Bear | $409 | 38% |

Share price used: $699.06 (December 30, 2026 close).

## Main assumptions

- WACC of 12.2%, using a beta of 1.6 (observed beta is about 2.46, which gives a base value of $665)
- Terminal growth of 3.0% in the base case
- Terminal value based on a mid-cycle margin, not the current peak margin
- Customer deposits are deducted like debt
- Forecasts are judgment calls, not company guidance or analyst consensus

## Sources

- [FY2024 results](https://www.sec.gov/Archives/edgar/data/723125/000072312524000023/a2024q4ex991-pressrelease.htm)
- [FY2025 and FY2026 results](https://www.sec.gov/Archives/edgar/data/723125/000072312526000018/a2026q4ex991-pressrelease.htm)
- [FQ1 2027 results](https://www.sec.gov/Archives/edgar/data/0000723125/000072312526000042/a2027q1ex991-pressrelease.htm)

This is not investment advice.

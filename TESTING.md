# Data Studio V6 acceptance
- R3: 20 independent synthetic structured tables, 92 native Excel assertions, 0 failures. R2 archive also 92 pass. Blank/header-only sheets skipped.
- Native UI inspection: sales trend/ranking, adaptive score distribution, region drill-through by actual click, dataset switch by click, Chinese rendering, actual report export.
- Independent checks: 37 Outdoor rows Mar–Jun revenue 12620.52, Central 11 rows 4313.85; School exported mean 80, both class means 80.
- Release: no imported datasets, 20 raw sheets empty; QA and generated report/detail data cleared, EN default, only Start and Studio visible. Original V5 preserved.
- Limits: Excel/CSV structured tabular data, up to 50,000 rows x 128 columns and 30 datasets. No automatic multi-table joins or complex cross-tab reshaping, no automatic interpretation of ratios/currencies. Header/type may require manual review. Native Mac Excel verified; Windows runtime not independently tested.
- Design: two-page navigation; automatic schema-driven count/sum/average/min/max, range/category filters, date/calendar popup, group breakdown, numeric distribution, drill-down export; categorical charts show top 6, chronological chart last 12 observed periods, report export retains all calculated groups.

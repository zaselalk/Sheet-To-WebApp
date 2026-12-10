# Phase 0 baseline benchmark

Converter: `backend/app/excel_engine.py` + `formula.py` · formula agreement sampled at first **2000** formula cells per file vs Excel cached values · worker timeout per file applies.

## Summary

- Files: 67 total · **63 parsed OK** · 4 errors · 0 timeouts
- Data rows parsed: 420,463
- Formula agreement: **69.1%** (7401/10713 scorable sampled cells match Excel; 0 empty-where-Excel-has-a-value, 3312 differing values, 373 unscorable (no Excel cached value), 267 unmapped)
- Golden header accuracy: 29/29 (100%)
- Golden sheet-inclusion accuracy: 5/5

## Per-file results

| File |_fmt_ | Time | Sheets | Rows | Calc cols | Enums | Formula match | Status |
|---|---:|---:|---:|---:|---:|---:|---|---|
| `01_adventureworks_sales.xlsx` | xlsx | 45.9s | 7 | 263,562 | 0 | 0 | 0/0 | ok |
| `02_auto_supply_chain_data.xlsx` | xlsx | 0.1s | 10 | 1,180 | 0 | 0 | 0/0 | ok |
| `03_catalog_marketing.xlsx` | xlsx | 0.18s | 1 | 1,000 | 0 | 0 | 0/0 | ok |
| `04_coupon_effectiveness.xlsx` | xlsx | 0.04s | 1 | 300 | 0 | 0 | 0/0 | ok |
| `05_drugstore_sales.xlsx` | xlsx | 0.01s | 1 | 50 | 0 | 0 | 0/0 | ok |
| `06_ecommercetransactions.xls` | xls | 0.0s | 0 | 0 | 0 | 0 | 0/0 | error (BadZipFile: File is not a zip file) |
| `07_flooddatamasterlistrev.xlsx` | xlsx | 50.17s | 3 | 4,254 | 30 | 0 | 333/2000 | ok |
| `08_house_sales.xlsx` | xlsx | 0.03s | 1 | 252 | 0 | 0 | 0/0 | ok |
| `09_inventory_data.xlsx` | xlsx | 1.95s | 2 | 34,222 | 0 | 0 | 0/0 | ok |
| `10_loan_classification.xlsx` | xlsx | 0.06s | 1 | 614 | 0 | 0 | 0/0 | ok |
| `11_overhead_costs.xlsx` | xlsx | 0.01s | 1 | 36 | 0 | 0 | 0/0 | ok |
| `12_procurement_analysis_sample.xlsx` | xlsx | 0.15s | 5 | 12 | 0 | 0 | 0/0 | ok |
| `13_questionnaire_data.xlsx` | xlsx | 0.05s | 2 | 60 | 3 | 0 | 30/90 | ok |
| `14_reliance_ns.xlsx` | xlsx | 0.08s | 1 | 250 | 0 | 0 | 0/0 | ok |
| `15_refunds.xlsx` | xlsx | 0.03s | 1 | 500 | 0 | 0 | 0/0 | ok |
| `16_sales_and_marketing_sample.xlsx` | xlsx | 0.49s | 10 | 74 | 0 | 0 | 0/0 | ok |
| `17_sample_superstore.xls` | xls | 0.0s | 0 | 0 | 0 | 0 | 0/0 | error (BadZipFile: File is not a zip file) |
| `18_smoking_drinking.xlsx` | xlsx | 0.63s | 1 | 8,761 | 0 | 0 | 0/0 | ok |
| `19_supermarkettransactions.xlsx` | xlsx | 2.93s | 1 | 14,059 | 0 | 0 | 0/0 | ok |
| `20_supplier_quality_analysis_sample.xlsx` | xlsx | 0.22s | 5 | 54 | 0 | 0 | 0/0 | ok |
| `21_supply_chain_logisitcs_problem.xlsx` | xlsx | 1.97s | 8 | 12,873 | 0 | 0 | 0/0 | ok |
| `22_toyrevenues.xlsx` | xlsx | 0.01s | 1 | 16 | 0 | 0 | 0/0 | ok |
| `23_world_bank_co2.xlsx` | xlsx | 9.47s | 9 | 47,020 | 0 | 0 | 0/0 | ok |
| `24_baseball_salaries_2011.xlsx` | xlsx | 0.08s | 1 | 843 | 0 | 0 | 0/0 | ok |
| `25_beverage_sales.xlsx` | xlsx | 0.02s | 2 | 42 | 3 | 0 | 4/4 | ok |
| `26_bicycle_inventory.xlsx` | xlsx | 0.08s | 1 | 24 | 3 | 0 | 54/71 | ok |
| `27_cell_phone_survey.xlsx` | xlsx | 0.08s | 3 | 154 | 7 | 0 | 54/72 | ok |
| `28_census_education_data.xlsx` | xlsx | 0.02s | 1 | 25 | 0 | 0 | 0/0 | ok |
| `29_china_trade_data.xlsx` | xlsx | 0.0s | 1 | 24 | 0 | 0 | 0/0 | ok |
| `30_colleges_and_universities.xlsx` | xlsx | 0.2s | 3 | 157 | 8 | 0 | 307/307 | ok |
| `31_computer_repair_times.xlsx` | xlsx | 0.18s | 3 | 337 | 6 | 0 | 202/260 | ok |
| `32_credit_risk_data_660_week_2.xlsx` | xlsx | 0.32s | 3 | 856 | 8 | 0 | 894/894 | ok |
| `33_eeo_employment_report.xlsx` | xlsx | 0.01s | 1 | 21 | 0 | 0 | 0/0 | ok |
| `34_energy_production_consumption.xlsx` | xlsx | 0.02s | 1 | 64 | 0 | 0 | 0/0 | ok |
| `35_firm_data_660_week_2.xlsx` | xlsx | 0.03s | 2 | 15 | 2 | 0 | 0/6 | ok |
| `36_gasoline_prices.xlsx` | xlsx | 0.82s | 2 | 1,114 | 3 | 0 | 1117/1666 | ok |
| `37_home_market_value.xlsx` | xlsx | 0.08s | 3 | 122 | 5 | 0 | 88/89 | ok |
| `38_monthly_product_sales.xlsx` | xlsx | 0.07s | 6 | 60 | 5 | 0 | 56/56 | ok |
| `39_outsourcing_decision_model_monte_carlo_simulation.xlsx` | xlsx | 0.15s | 1 | 98 | 8 | 0 | 247/592 | ok |
| `40_president_s_inn_guest_database_660_week_2.xlsx` | xlsx | 0.07s | 2 | 60 | 5 | 0 | 115/150 | ok |
| `41_purchase_orders.xlsx` | xlsx | 0.34s | 8 | 584 | 12 | 0 | 366/442 | ok |
| `42_sales_transactions.xlsx` | xlsx | 0.35s | 3 | 942 | 3 | 0 | 3/3 | ok |
| `43_sklenka_skis_linear_optimization.xlsx` | xlsx | 0.03s | 2 | 27 | 3 | 0 | 10/10 | ok |
| `44_store_and_regional_sales_database_660_week_2.xlsx` | xlsx | 0.09s | 2 | 104 | 1 | 0 | 96/96 | ok |
| `45_tablet_computer_sales.xlsx` | xlsx | 0.03s | 1 | 21 | 2 | 0 | 21/21 | ok |
| `46_freshman_college_data.xlsx` | xlsx | 0.07s | 2 | 60 | 0 | 0 | 0/0 | ok |
| `47_codense_employee_sheet.xlsx` | xlsx | 0.2s | 1 | 1,000 | 0 | 0 | 0/0 | ok |
| `48_codense_product_sheet_1.xlsx` | xlsx | 0.02s | 2 | 29 | 0 | 0 | 0/0 | ok |
| `49_codense_product_sheet_2.xlsx` | xlsx | 0.0s | 1 | 4 | 0 | 0 | 0/0 | ok |
| `50_codense_product_sheet_3.xlsx` | xlsx | 0.01s | 1 | 20 | 0 | 0 | 0/0 | ok |
| `51_codense_salary_sheet_1.xlsx` | xlsx | 0.0s | 1 | 21 | 0 | 0 | 0/0 | ok |
| `52_codense_sales_sheet_1.xlsx` | xlsx | 0.0s | 1 | 39 | 0 | 0 | 0/0 | ok |
| `53_codense_sales_sheet_2.xlsx` | xlsx | 0.23s | 1 | 1,000 | 0 | 0 | 0/0 | ok |
| `54_assignment_10.xlsx` | xlsx | 0.03s | 1 | 6 | 2 | 0 | 6/6 | ok |
| `55_assignment_13.xlsx` | xlsx | 0.05s | 1 | 14 | 2 | 0 | 28/28 | ok |
| `56_assignment_14_1.xlsx` | xlsx | 0.03s | 1 | 5 | 0 | 0 | 0/0 | ok |
| `57_assignment_16_17.xlsx` | xlsx | 0.25s | 7 | 45 | 9 | 0 | 72/72 | ok |
| `58_assignment_12.xlsx` | xlsx | 0.03s | 2 | 32 | 0 | 0 | 0/0 | ok |
| `59_macro_enabled_workbook1.xlsm` | xlsm | 0.0s | 1 | 7 | 0 | 0 | 0/0 | ok |
| `60_macros_project1.xlsm` | xlsm | 0.03s | 4 | 27 | 0 | 0 | 0/0 | ok |
| `61_nvidia_dcf.xlsx` | xlsx | 0.77s | 12 | 321 | 119 | 0 | 1298/1778 | ok |
| `62_goal_seek_example.xlsb` | xlsb | 0.0s | 0 | 0 | 0 | 0 | 0/0 | error (OSError: File contains no valid workbook part) |
| `63_personal_finance_tracker.ods` | ods | 0.0s | 0 | 0 | 0 | 0 | 0/0 | error (KeyError: "There is no item named '[Content_Types].xml' in the archive") |
| `64_01_sample_sales_data.xlsx` | xlsx | 0.05s | 1 | 390 | 0 | 0 | 0/0 | ok |
| `65_02_sales_data_laura.xlsx` | xlsx | 59.97s | 1 | 9,999 | 0 | 0 | 0/0 | ok |
| `66_10_project_tracker_template.xlsx` | xlsx | 0.27s | 5 | 61 | 26 | 5 | 0/373 | ok |
| `67_11_sales_data_dashboard.xlsx` | xlsx | 32.98s | 8 | 12,540 | 4 | 0 | 2000/2000 | ok |

## Slowest files

| File | Seconds | Rows |
|---|---:|---:|
| `65_02_sales_data_laura.xlsx` | 59.97 | 9,999 |
| `07_flooddatamasterlistrev.xlsx` | 50.17 | 4,254 |
| `01_adventureworks_sales.xlsx` | 45.9 | 263,562 |
| `67_11_sales_data_dashboard.xlsx` | 32.98 | 12,540 |
| `23_world_bank_co2.xlsx` | 9.47 | 47,020 |
| `19_supermarkettransactions.xlsx` | 2.93 | 14,059 |
| `21_supply_chain_logisitcs_problem.xlsx` | 1.97 | 12,873 |
| `09_inventory_data.xlsx` | 1.95 | 34,222 |

## Functions most associated with mismatches/empty results

| Function | Count |
|---|---:|
| VLOOKUP | 994 |
| IF | 182 |
| AVERAGE | 80 |
| SUM | 18 |
| MATCH | 3 |
| COUNTIF | 3 |

## Mismatch examples (first 5 per file, worst offenders)

- `07_flooddatamasterlistrev.xlsx` MasterTable!A2 `=A3+1` → ours `7` vs Excel `4214`
- `07_flooddatamasterlistrev.xlsx` MasterTable!C2 `=VLOOKUP(A2,[1]FloodArchive!$A$2:$N$6000,2,FALSE)` → ours `0` vs Excel `FL-2014-000163-COL`
- `13_questionnaire_data.xlsx` New Coding!B2 `=VLOOKUP(Original!B2,AgeLookup,2,TRUE)` → ours `0` vs Excel `Middle-aged`
- `13_questionnaire_data.xlsx` New Coding!G2 `=VLOOKUP(Original!G2,OpinionLookup,2,FALSE)` → ours `0` vs Excel `Strongly agree`
- `26_bicycle_inventory.xlsx` Data!J11 `=J10+I11` → ours `0.485057263659942` vs Excel `0.6965539587372174`
- `26_bicycle_inventory.xlsx` Data!J12 `=J11+I12` → ours `0.44309682746273926` vs Excel `0.7523761652575488`
- `27_cell_phone_survey.xlsx` Data!L5 `=SUM(K4:K5)` → ours `0.0` vs Excel `0.038461538461538464`
- `27_cell_phone_survey.xlsx` Data!L6 `=SUM(K4:K6)` → ours `0.0` vs Excel `0.19230769230769232`
- `31_computer_repair_times.xlsx` Histogram!D16 `=(D15+C16)` → ours `0.28400000000000003` vs Excel `0.28800000000000003`
- `31_computer_repair_times.xlsx` Histogram!D17 `=(D16+C17)` → ours `0.368` vs Excel `0.38`
- `35_firm_data_660_week_2.xlsx` 2-1!M2 `=VLOOKUP(K2,$A:$E,MATCH(L2,$A$4:$E$4,0),0)` → ours `0` vs Excel `15`
- `35_firm_data_660_week_2.xlsx` 2-1!O2 `=M2*N2` → ours `0` vs Excel `375`
- `36_gasoline_prices.xlsx` Data!H12 `=0.7*B11+0.3*H11` → ours `1.3815057536` vs Excel `1.3817813155999998`
- `36_gasoline_prices.xlsx` Data!H13 `=0.7*B12+0.3*H12` → ours `1.4033600574` vs Excel `1.4036343946799998`
- `37_home_market_value.xlsx` Data!H6 `=(H3*H4)+H5` → ours `23826559186395465155051673` vs Excel `137781`
- `39_outsourcing_decision_model_monte_carlo_simulation.xlsx` Model!H2 `=$B$6+$B$7*G2` → ours `50000` vs Excel `192375`
- `39_outsourcing_decision_model_monte_carlo_simulation.xlsx` Model!I2 `=G2*$B$10` → ours `0` vs Excel `199325`
- `40_president_s_inn_guest_database_660_week_2.xlsx` Data!N4 `=K4*L4-M4+J4` → ours `0` vs Excel `450`
- `40_president_s_inn_guest_database_660_week_2.xlsx` Data!M5 `=IF(L5>=7,K5*0.1,0)` → ours `0` vs Excel `11.25`
- `41_purchase_orders.xlsx` Data!Q14 `=COUNTIF($D$4:$D$97,P14)` → ours `0` vs Excel `14`
- `41_purchase_orders.xlsx` Data!R14 `=Q14/94` → ours `0.0` vs Excel `0.14893617021276595`
- `61_nvidia_dcf.xlsx` Working Capital!Q4 `=(Q17/90)*DCF!R$10` → ours `0.0` vs Excel `10516.43262855549`
- `61_nvidia_dcf.xlsx` Working Capital!R4 `=(R17/90)*DCF!S$10` → ours `0.0` vs Excel `11366.997623112531`

# WISE — developer guide

Flask irrigation-economics app: `app.py` (engine + routes), `data/app_data.json` (all model
parameters), `templates/index.html` (form + JS), `static/style.css`,
`wise_excel_export.py` (Download as Excel). Deployed on Render from `main`; `DEPLOY_CLOUD_RUN.md`
covers running it on Google Cloud Run (`Procfile`, `.python-version`).

## Source of truth
- `reference/System_upgrade_v6_1_2.xlsm` is the **model of record** (since 2026-12-07). If the
  app and the workbook disagree, the workbook wins.
  Code comments cite the cell each step mirrors, e.g. `# Results_calc!M3`.
- v6.1.2 moved INPUTS_UI Section 3 down two rows (crop D25 … custom cost D34) and derives
  "Irrigated?" (D23) from Current system.
- The same workbook is the template for `POST /export`. The app refuses to start if its SHA-256
  differs from `data/app_data.json` `source.sha256`.
- `tests/golden_cases.json` holds 30 Excel reference cases (v6.1.2). Expected values come from
  Excel; if a test fails, fix the code, not the expected value.
- Design decisions and workbook behaviour are documented in `DESIGN_NOTES.md`.

## Rules the code follows
1. `scripts/generate_data.py` (openpyxl, `data_only=True`) exports everything model-related
   into `data/app_data.json`, including `source` = workbook filename + SHA-256 (shown in the
   site footer). Nothing model-related is hard-coded in `app.py`.
2. `calculate_wise(inputs, data)` is a pure function (no globals, no I/O, no mutation).
3. `tests/test_golden.py`: every reference case within $1 on NPV, annual net savings and
   investment; decision, rank and recommended system exact; priority, rationale and data
   messages word for word.
4. The form uses the workbook's dropdowns and labels, supports the No Irrigation System path,
   custom upgrade cost, the required-field check, yield/price data-level messages and the
   gross-vs-net 20% warning.

## Calculation map (workbook → engine)
| Step | Workbook | Notes |
|---|---|---|
| Energy price | `INPUTS_UI!I16`, `INPUTS!AI2:AI9` | Elec ¢/kWh÷100 ÷ 0.9 motor eff; NG latest-year $/Mcf ÷ (302 kWh/Mcf × 0.27) |
| TDH | `INPUTS_UI!I17` | 0 well depth for Surface Water, else full depth; + psi × 2.31 |
| Baseline | `Results_calc!A2:I2` | applied = net ÷ current eff (0 for No Irrigation) |
| Upgrades | `Results_calc!A3:T5` | O&M is incremental vs baseline; revenue benefit only for No Irrigation |
| Reinvest/salvage | `Results_calc!X3:X5` | on gross cost (before incentive) |
| NPV | `Results_calc!M3:M5` | growing annuity on energy, flat annuity on O&M and revenue, minus (L + X) |
| Screens | `Results_calc!O:R`, `W` | eligible → water cap → NPV → Candidate |
| Rank / rec / status | `Results_calc!S`, `V2:V11` | |
| Priority / rationale | `RESULTS!D24`, `D26` | |
| Readiness | `INPUTS!AE52:AE81` | required-field checklist |
| Yield / price / cost msgs | `INPUTS!AE6:AE47` | |
| Gross-vs-net warning | `INPUTS!AE84:AE87` | 20% tolerance |

## Commands
- Setup: `python3 -m venv .venv && .venv/bin/pip install -r requirements-dev.txt`
- Regenerate data: `.venv/bin/python scripts/generate_data.py`
- Tests: `.venv/bin/python -m pytest tests -v`
- Run app: `.venv/bin/python app.py` → http://localhost:5000

## Conventions
- Small, logical commits. Changes go to `main` through a pull request; `main` deploys to Render (and to Cloud Run once connected).
- Re-run the tests after every engine change.

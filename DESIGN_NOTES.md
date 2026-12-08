# WISE — design notes

How the web app follows the workbook of record (`reference/System_upgrade_v6_1_2.xlsm`), and the
few places where the web form needs its own rule. The calculation is implemented from the
workbook formulas (Results_calc, RESULTS, INPUTS, INPUTS_UI), with the reference cases in
`tests/golden_cases.json` as the acceptance test.

## 1. Workbook behaviour the app reproduces
1. **Reinvestment and salvage use the gross cost** (`Results_calc!X3:X5` uses cost × acres), so
   the cost share does not reduce replacement purchases. Payback (`N`) uses the user-paid
   investment `L` only and ignores replacements.
2. **Escalation applies only to energy.** Energy savings are a growing annuity; O&M and crop
   revenue are level annuities.
3. **Priority when payback is not reached.** `RESULTS!D24` compares the payback text with a
   number. Excel treats text as larger, so a positive-NPV candidate with no payback inside the
   horizon gets **Medium**.
4. **Gross-vs-net check is strictly greater than 20%** (`INPUTS!AE87`). Exactly 20% gives no
   warning.

## 2. Changed in v6.1 (earlier versions behaved differently)
- **Rainfed water cap applies the supply cut:** `Results_calc!W` = planned water × (1 − reduction).
  In v6 the cap ignored the scenario.
- **Status when nothing is more efficient than the current system** (e.g. current Drip):
  "No eligible upgrade - the current system is already at least as efficient as every option"
  (`Results_calc!V3`).
- **Rainfed rationale** (`RESULTS!D26`) states the water the new system applies instead of
  "reduces applied water use by 0%". The rainfed result card shows the same.
- **Fallbacks:** an all-practice state yield (`INPUTS!AE14:AE18`) and a "National old" price
  (`INPUTS!AE31:AE35`) are used when nothing more specific exists.
- **"Irrigated?" follows Current system** (`INPUTS_UI!D23` in v6.1.2) and is no longer asked.

## 3. Web form rules
- **Irrigation source** uses the workbook list (Surface Water / Groundwater /
  Surface + Groundwater). Surface + Groundwater uses the full well depth (`INPUTS_UI!I17`).
  "Distance from surface water" is optional and not used in the calculations.
- **Planned irrigation water** (0–48 in list) is offered whenever the field is irrigated or the
  current system is No Irrigation System, so the No Irrigation path can always be completed.
- **Defaults:** operating pressure (40 psi) and pump efficiency (75%) come preselected, per the
  notes in `INPUTS!H25/H26`. Every other required field starts blank, as in Excel.
- **System age and pumping capacity** are collected but not used, as in the workbook
  (`INPUTS!AE56`). System age is greyed out when there is no current system.
- **Production cost** is display-only (`INPUTS!AE66`).
- **"Other (manual entry)" crop** has no NASS data, so it needs a custom yield and price.
- **Natural gas** uses the latest non-blank year in `NGP` for each state, matching
  `INPUTS_UI!I16`.
- **Counties** are validated against `FIPS`, reproducing the "RE-PICK" logic in `INPUTS_UI!E8`.

## 4. Data refresh
`scripts/generate_data.py` reads cached values (openpyxl `data_only=True`), so **save the
workbook in Excel before exporting**. The footer shows the workbook filename and the first 12
characters of its SHA-256, so it is always clear which workbook the site runs.

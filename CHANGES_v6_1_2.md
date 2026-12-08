# Web port of System_upgrade_v6_1_2.xlsm (2026-12-07)

The web app moves from the v6 workbook (`008eb0e5…`) to **v6.1.2**, the current model of record.

2026-12-08: the v6.1.2 file was re-saved without the saved Office add-in task panes (SHA
`f6f67fe1…` → `bd5f7d62…`). Every sheet, formula, value and macro is unchanged. The superseded v6
workbook was removed from `reference/`.

2026-12-08: only INPUTS_UI and RESULTS are visible, and the workbook opens on INPUTS_UI. The 20 data
and calculation sheets are hidden; right-click a tab → Unhide to see them. Nothing else changed
(SHA `bd5f7d62…` → `e142ef73…`). Web downloads show INPUTS_UI, RESULTS and "Web results".

## Model (app.py), from the v6.1 workbook
1. **Rainfed water cap applies the supply cut.** `Results_calc!W`: planned water × (1 − reduction). Rainfed results now change with the scenario.
2. **Status when nothing is more efficient** than the current system. `Results_calc!V3`: "No eligible upgrade - the current system is already at least as efficient as every option".
3. **Rationale wording.** `RESULTS!D26`:
   - a rainfed field: "Irrigating this rainfed field applies X in/ac/yr…";
   - payback beyond the horizon: "simple payback not reached within the analysis horizon".
4. **All-practice state yield fallback.** `INPUTS!AE14:AE18`, `AE90:AE93`: used when there is no county or state irrigated yield.
5. **"National old" price fallback.** `INPUTS!AE31:AE35`.
6. **"Irrigated?" follows Current system.** `INPUTS_UI!D23` in v6.1.2; it is no longer asked.

## Data (data/app_data.json), exported from v6.1.2 by scripts/generate_data.py
- **126 state irrigated yields added** (USDA IWMS 2018), e.g. Michigan corn 196 and Indiana corn 209. Michigan and Indiana farms no longer stop at "Expected yield".
- **196 all-practice state yields** (new section `yield_state_all`).
- **Sorghum prices:** 15 states plus the national price of $5.00/bu.
- **15 county-name fixes**, e.g. Doña Ana and La Paz.

**generate_data.py:**
- writes UTF-8;
- reads the NASS tables from row 1 and skips the header wherever it sits (in v6.1.2 the price tables' header rows were sorted into the data);
- exports `Yield_state_all`.

## Form (templates/index.html)
- **"Irrigated today?"** is shown automatically.
- **System age** is greyed out when there's no current system.
- **The rainfed result card** shows the water the new system applies, not "0% saved".
- **Methodology** describes the fallbacks and the export.

## New: Download as Excel (wise_excel_export.py, POST /export)
Asked for by the MSU Extension irrigation educators (Tyler Lark, Oct 12).
- **The file:** a copy of the v6.1.2 workbook with the farmer's 26 inputs filled in, as `.xlsx` with no macros.
- **On open:** Excel recalculates every result itself. The file opens on a "Web results" summary sheet.
- **Privacy:** nothing is stored on the server.

## Checks
- **`pytest tests`:** 345 passed. The 30 reference cases match on dollars, decisions and ranks, and word for word on priority, rationale and yield and price messages.
- **55 cases with Excel answers** (30 reference cases, 6 demo farms, 19 sensitivity runs) were run through the engine: **55/55 match**.
- **55 downloads** were posted with the values as text, as a browser sends them, and opened in Excel with macros off. **55/55** show the same recommendation, priority and NPVs.

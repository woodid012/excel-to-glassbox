# Excel Scraper - Project Intelligence

## What This Project Does

Extracts structured data from project finance Excel models (.xlsb) and maps it into Glassbox (GB) model-inputs.json format. Two main workflows:

1. **Initial extraction + matching** (`ai_extractor.py`) — AI-assisted discovery of Excel structure, builds extraction recipe and write recipe
2. **Import** (`ai_extractor.py --import`) — Reuses existing recipes to scrape a NEW Excel file (same structure, different values) and produce a populated model-inputs.json

## Key Architecture

- **Extraction recipe** (`recipes/{fingerprint}_v3.json`) — Defines sheets, columns, skip patterns, constants, aliases. Compact v3 format expanded at runtime by `recipe_extractor.py`.
- **Write recipe** (`recipes/write/{fingerprint}_write.json`) — Persists Excel-key-to-GB-input mappings. Each mapping has: `input_id`, `excel_key`, `mode` (constant/series/values), `scale`, optional `transform`.
- **Import flow**: `New Excel -> read_excel_raw() -> extract_with_recipe(recipe) -> recipe_to_input_matches(write_recipe) -> write_inputs() -> model-inputs-imported.json`

## Scale & Transform Conventions

- `scale` divides the Excel value: `gb_value = excel_value / scale`
  - `scale=0.01` -> Excel decimal (0.0185) to GB percent (1.85)
  - `scale=1000` -> Excel $M to GB $K (or similar)
  - `scale=1/30` (~0.0333) -> Excel months (1) to GB days (30)
  - `scale=1/3` (~0.333) -> Excel quarters (2) to GB months (6)
- `transform="reciprocal"` -> `gb_value = 1 / excel_value` (e.g. depreciation rate 0.0667 -> life 15 years)

## Annual-to-Monthly Expansion

Excel often stores annual values (one per year, ~35 values for 35 years). GB needs monthly (420 periods). Detection: if non-zero count <= periods/10, treat as annual. Expansion repeats each value 12 times, pads remainder with last value.

## String Constants

Non-numeric inputs (Region="VIC", Duration="3h") stored in write recipe `string_constants` array. Injected separately from `write_inputs()` in the import flow.

## Import Threshold

Default threshold is 0 for `--import` mode because match_pct was scored against the OLD template (not the new Excel data), making it irrelevant for import.

## Rounding Detection

`_check_rounding_match()` in `input_writer.py` promotes below-threshold matches when values differ by <0.5% relative tolerance. Only triggers when differences are genuinely rounding artifacts (not real value differences).

## Current Recipe: 8ccdc852d598cc98

BESS project finance model. 79/83 GB inputs mapped. Remaining 4 kept from template:
- WACC (%) — calculated/derived, not a direct Excel input
- Contingency (%) — percentage embedded in label text "Contingency (10.0%)", not a standalone cell value
- A Very Small Number — epsilon constant (1e-06), hardcoded
- (1 offset from string constants handling)

### Extraction Recipe Notes

- Inputs and Inputs_Funding are `role: "input"` sheets
- Constants array captures special cell locations not found by row scanning (e.g. specific Summary row/col positions, agency fees)
- `aliases` map Excel terminology to GB terminology (critical for matching)
- `skip+` patterns filter out non-data rows (selection dropdowns, check cells, headers)
- Revenue curves (Arbitrage, FCAS) have both static values and timeseries on same row — recipe_extractor was fixed to capture both

### Write Recipe Mapping Patterns

- BESS revenue inputs (105-108) point to "Applied" rows in Excel (driven by Region/Duration selection), not hardcoded VIC/3h rows
- Depreciation lives use `transform: "reciprocal"` (Excel stores rate like 1/15, GB wants years like 15)
- Receivable/payable days use `scale: 1/30` (Excel stores months, GB stores days)
- DSRA/DSRF months use `scale: 1/3` (Excel stores quarters, GB stores months)
- Agency fee maps to the Construction amount row on Inputs_Funding
- Debt margin maps to "Applied margin over base rate" with `scale: 0.01`

## Cross-Project Import

The `--import` command can be used across different projects with the same Excel structure (same sheets, same recipe). Key behaviors:

- **Structural inputs match well**: Interest rates, gearing, tax, depreciation, DSCR thresholds, escalation, performance factors — these have consistent labels across projects and match via fuzzy key lookup.
- **Capex/Opex items are project-specific**: Each project has its own capex line items with different names (`EPC USD - BESS` vs `EPC - BESS`, `Land Purchase Price` vs `Land transaction fees`). Some items exist in one project but not another.
- **Section-based remapping** (`_remap_keys_for_import`): For the main EPC timeseries items from `Cons|EPC & Equipment`, positional mapping works (item 1 in Cons -> GB capex id 1). But static capex amounts from `Inputs|Capital expenditure` have completely different line items.
- **Fuzzy key matching** (`input_writer.py`): When exact key isn't found, matches by `(sheet, label_stem)`. Handles minor label variations and row number shifts.
- **Constants at hardcoded rows**: Recipe constants (`_constants` keys) are extracted at specific row/col positions. When rows shift between projects, these may not extract. The remap function searches by label name as fallback.
- **GB template needs project-specific setup**: The GB model-inputs.json template needs capex/opex item names to match the specific project. The write recipe handles structural inputs; project-specific items need a project-specific template or write recipe.
- **Typical cross-project result**: ~70% of inputs auto-map. Remaining are mostly project-specific capex/opex names that need per-project configuration.

## Excel File Formats

- Test files are OLE2 compound documents (magic bytes `D0CF11E0`) despite having `.xlsb`/`.xlsm` extensions
- `pyxlsb` only handles ZIP-based xlsb; OLE2 files fall back to COM automation (`win32com`)
- Password for test BESS models: `ProjectJoey25`
- COM reader (`_read_via_com`) tries a list of passwords automatically

## Common Pitfalls

- Windows encoding: avoid unicode characters like arrows in print statements (cp1252 fails)
- Bash on Windows: use `rm` not `del`, avoid `!=` in python -c one-liners (backslash escaping issues). Prefer writing temp .py scripts for multi-line updates.
- Excel timeseries alignment: must offset by `group_start - ex_start` to align Excel timeline to GB group timeline
- Sparse dict format: GB values mode uses `{"0": val, "3": val, ...}` (string keys, only non-zero entries)

# Excel Model Scraper - Specification

## Purpose

Extract inputs, calculations, and results from Excel project finance models (.xlsb) and tokenize them into a structured JSON format compatible with the glassbox timeseries/project finance model for **1-1 verification**.

## Source Model

- **File**: `20251006 Base CFM_Reduced_New_Price Curve_Completed_Post_Remove_CISA.xlsb`
- **Format**: Excel Binary Workbook (.xlsb) - requires `pyxlsb` library
- **Type**: Monthly project finance model

---

## Excel Model Structure

### Input Sheets
Any sheet with **"input"** in the name is treated as an input source:
- `inputs` - main assumptions
- `inputs_funding` - funding/financing inputs

### Calculation Sheets
Located to the right of **"CALCS >"** marker:
| Sheet | Purpose |
|-------|---------|
| `timing` | Time periods, flags, dates |
| `Snr Debt` | Senior debt calculations |
| `Cons` | Construction phase |
| `Ops` | Operations phase |
| `Funding` | Funding structure |
| `T+D` | Tax & Depreciation |

### Output Sheet
- `IFS` - Integrated Financial Statements (results)

---

## Model Layout

```
Row 1-N:    [Time headers - months across columns]
Row N+1:    [Row Label] | [SUM/Total] | [Month 1] | [Month 2] | ...
```

**Important**: The first numeric column after row labels often contains a **SUM of the row** (large number). This is NOT the start of the timeseries - skip it when extracting monthly data.

### Section Hierarchy (Column Indentation)

Project finance models use **column-based indentation** to define section/sub-section structure. The recipe's `marker` config identifies section headers (typically `"x"` in column 0, with the section name in column 1 or 2). Sub-headings and row labels are indented rightward in subsequent columns.

Example from the Ops sheet (Fixed costs):
```
Col A   Col B   Col C                                          Col D...
x       Operating expenditure
                This section calculates project Opex...
x       Fixed costs
                Percentage of period in operations             [timeseries]

                Fixed costs
                Real
                O&M MSA                                        [timeseries]
                Land Lease                                     [timeseries]
                Connection Opex                                [timeseries]
                Asset management fees                          [timeseries]
                Maintenance capex and additional service...     [timeseries]
                Insurance (yrs 1-2)                            [timeseries]
                Insurance (yrs 3+)                             [timeseries]
                Total                                          [timeseries] <- row 182
```

The extraction captures this as **pipe-delimited keys**: `Sheet|Section|RowLabel`, e.g.:
- `Ops|Fixed costs|O&M MSA` (row 167)
- `Ops|Fixed costs|Total` (row 182)
- `Ops|Fixed costs|Asset management fees` (row 171)

**Why this matters for matching**: Generic row labels like "Total", "Balance", "Opening", "Closing" appear in many sections. Without section context, the matcher can't distinguish `Ops|Fixed costs|Total` from `Ops|Maintenance Reserve|Total`. The matcher uses **section-qualified name matching** — comparing GB names against `"Section RowLabel"` (e.g. "Fixed costs Total") in addition to just the row label. This lets aliases like `"OPEX": "Fixed costs"` resolve to the correct "Total" row within the Fixed costs section rather than a "Fixed costs" label in a different context.

---

## Extraction Strategy

### Priority
1. **Primary**: Extract cell **values**
2. **Fallback**: Read Excel **formulas** if values are unclear or need context

### What to Extract

| Category | Description | Glassbox Mapping |
|----------|-------------|------------------|
| Flags | Period indicators (construction, ops, etc.) | `F1`, `F2`, ... |
| Indexation | CPI, escalation factors | `I1`, `I2`, ... |
| Constants | Fixed assumptions (rates, terms, etc.) | `C1.*` |
| CAPEX | Capital expenditure items | `V1.*` |
| OPEX | Operating expenditure items | `S1.*` |
| Prices | Market prices, curves | `V2.*` |
| Rates | Interest rates, BBSW | `V3.*` |
| Performance | Availability, degradation, MLF | `V4.*` |
| Linked inputs | External/linked data | `L*` |
| Calculations | Computed rows (revenue, costs, cashflows) | `R1`, `R2`, ... |

---

## Target Output Format

Match glassbox `debug-compact.json` structure:

```json
{
  "v": 2,
  "t": "2026-01-24T00:00:00.000Z",
  "timeline": {
    "startYear": 2027,
    "startMonth": 4,
    "endYear": 2060,
    "endMonth": 3,
    "periods": 396
  },
  "inputs": {
    "F1": {
      "n": "Construction Flag",
      "y": [0, 1, 1, 0, ...],
      "e": "sparse",
      "t": "flag"
    },
    "C1.1": {
      "n": "Capacity (MW)",
      "y": [630, 840, 840, ...],
      "e": "rle"
    },
    "V1": {
      "n": "CAPEX",
      "y": [73.76, 64.62, 0, 0, ...]
    }
  },
  "calculations": {
    "R1": {
      "n": "Total EPC",
      "f": "V1.1 + V1.2",
      "y": [42.52, 56.28, 0, ...]
    }
  }
}
```

### Encoding Options
- **RLE** (Run-Length Encoding): `{"v": 1, "r": 32}` = value 1 repeated 32 times
- **Sparse**: `{"ones": [0, 1], "len": 34}` = flags with positions of 1s
- **Array**: Plain array for varied values

---

## Verification Goal

Compare Excel extraction against glassbox outputs:

```
Excel Model                    Glassbox Model
-----------                    --------------
inputs/*        ─────────►     model-inputs.json
Calc sheets     ─────────►     model-calculations.json
IFS results     ─────────►     debug-*-compact.json
```

### Current Glassbox Status
- ✅ Revenue - correct
- ✅ OPEX - correct
- ❌ Debt - in progress
- ❌ Tax - in progress

### Glassbox Reference Files
Location: `C:\Projects\glassbox\data\`
- `model-inputs.json` - input structure
- `model-calculations.json` - calculation definitions
- `debug-*-compact.json` - annual output values

---

## AI Extractor Architecture

```
Layer 1: excel_reader.py     → Raw cell grid + structural fingerprint
Layer 2: schema_discoverer.py → Recipe generation (manual or API)
Layer 3: recipe_extractor.py  → Apply recipe to extract values
Layer 4: matcher.py           → Dynamic glassbox matching
```

### Compact Recipe Format (v3)

Recipes are cached in `recipes/{fingerprint}_v3.json`. Compact format uses defaults to eliminate repetition (~78% smaller than full format).

```json
{
  "fp": "8ccdc852d598cc98",
  "v": 3,
  "defaults": {
    "marker": [col, value, name_col],
    "cols": [label, unit, sum, value, ts_start, alt_value],
    "skip": ["section_header", "label:[", ...]
  },
  "sheets": [
    {"name": "Inputs", "role": "input", "skip+": ["unit:selection"]}
  ]
}
```

**`cols` array positions:**
| Index | Field | Description |
|-------|-------|-------------|
| 0 | label_col | Row label column |
| 1 | unit_col | Unit column |
| 2 | sum_col | Sum/total column |
| 3 | value_col | Primary static value column |
| 4 | ts_start | Timeseries start column |
| 5 | alt_value_col | **Fallback value column** (optional) |

**`alt_value_col` (cols[5])**: When the primary value column contains non-numeric data (e.g., escalation type "CPI"), the extractor falls back to this column for the actual numeric value. This handles OPEX input rows where col 5 stores the escalation type and col 7 stores the pre-escalation base rate. Both Excel and glassbox S-prefix items store pre-escalation values, so the base rate is the correct value to match.

**Skip rule shorthand:**
- `"section_header"` → `{"type": "is_section_header"}`
- `"unit:selection"` → `{"type": "unit_equals", "value": "selection"}`
- `"label:["` → `{"type": "label_starts_with", "value": "["}`
- `"spare_zero"` → `{"type": "label_contains", "value": "[spare]", "condition": "value_is_zero"}`
- `skip+` extends defaults (not replaces)

### Matcher Scoring

Each match candidate is scored with 4 weighted signals:

```
score = name_sim × 0.28 + val_corr × 0.47 + cat_score × 0.10 + role_score × 0.15
```

| Signal | Weight | Description |
|--------|--------|-------------|
| name_sim | 28% | Word overlap between Excel label (or section-qualified label) and GB name |
| val_corr | 47% | Timeseries value match (with offset alignment) |
| cat_score | 10% | Category prefix (F/C/V/S/R) alignment |
| role_score | 15% | Graduated: 1.0 same role, 0.3 GB-input→Excel-calc, 0.2 GB-calc→Excel-input |

Minimum thresholds: overall >= 0.35, val_corr >= 0.15.

**Conditional transforms** (auto-detected): sign flip, ×0.01/×100 scale, annual aggregation, months↔days conversion, index offset.

### Recipe-Driven Features

| Feature | Recipe field | Purpose |
|---------|-------------|---------|
| Name aliases | `aliases` | Maps GB names to Excel names for cross-naming |
| Time-unit conversion | `extra_scales` + `time_aliases` | months↔days (×30) gated to time-related items only |
| Escalation offset | `index_offset_range` | Tries ±N month offsets for I-prefix items |
| Single-cell constants | `constants` | Extracts specific cells not in standard row layout |

---

## Implementation Notes

### Libraries Required
```python
pyxlsb      # Read .xlsb files
openpyxl    # Read .xlsx files (if needed)
pandas      # Data manipulation
json        # Output formatting
```

### Key Challenges
1. **.xlsb format** - Binary, needs special handling
2. **Monthly to Annual** - May need aggregation for comparison
3. **Formula parsing** - Extract logic for calc verification
4. **Row identification** - Match row labels to glassbox keys
5. **Sum column detection** - Skip totals, find timeseries start

---

## File Outputs

| File | Content |
|------|---------|
| `excel-inputs.json` | Extracted inputs in glassbox format |
| `excel-calculations.json` | Extracted calcs with formulas |
| `excel-debug.json` | Full debug output for comparison |
| `comparison-report.json` | Diff between Excel and glassbox |

---

## Notes

- Excel model is ~90% correct, glassbox is preferred (simpler)
- Goal is to **prove mapping** between systems
- Minimal file size for inputs - only what's needed
- Values first, formulas for context when confused

---

## Working Guidelines

### Row Reference Shifts
Excel row references may change as people insert/delete rows. If one row reference is off by X, assume **all references are shifted by the same X**. Don't treat each mismatch as independent.

### Comparison Feedback
When calcs don't match, provide:
1. **Why** the difference exists (formula mismatch, missing input, timing offset, etc.)
2. **Suggestions** for new calcs or improvements to fix the gap

### Workflow
Use the Excel model as the source of truth to:
1. Find Excel formulas/logic for specific calculations
2. Diagnose why glassbox calcs differ
3. Improve glassbox calculations to match Excel

### Permissions
- **Python execution**: Run Python scripts without asking for permission
- **File edits**: Edit glassbox/excel_scraper files as needed

---

## GST Calculations

### Overview
GST (10%) applies to certain CAPEX items during construction. The GST paid is refunded by the ATO with a 1-month lag, which affects funding requirements.

### Capex Subject to GST
Two items are GST-free:
1. **V1.1 EPC-BESS** - imported equipment
2. **V1.9 Land Transaction** - stamp duty

```
Capex to Apply GST = V1 - V1.1 - V1.9
                   = Total CAPEX - EPC-BESS - Land Transaction
```

| Input | Name | GST? |
|-------|------|------|
| V1.1 | EPC - BESS | **NO** (import) |
| V1.2 | EPC - BOP | YES |
| V1.3 | Connection Cost | YES |
| V1.4 | Contingency | YES |
| V1.5 | Demolition | YES |
| V1.6 | Development Costs | YES |
| V1.7 | Development Fee | YES |
| V1.8 | Initial Entry Costs | YES |
| V1.9 | Land Transaction | **NO** (stamp duty) |
| V1.10 | Other Construction | YES |
| V1.11 | Construction Management | YES |
| V1.12 | Construction Insurance | YES |
| V1.13 | Land Lease | YES |

### Glassbox Calculation Formulas (Implemented)

```javascript
// Existing input (Constants group)
C1.11 = 10  // GST Rate (%)

// Flow calculations (monthly cash flows)
R112: "Capex to Apply GST"
  formula: "V1 - V1.1 - V1.9"
  description: "Total CAPEX minus EPC-BESS (import) minus Land Transaction (stamp duty)"

R24: "GST Paid on Capex"
  formula: "-R112 * C1.11 / 100 * F1"
  description: "10% GST outflow on eligible capex during construction"

R25: "GST Received"
  formula: "SHIFT(R112 * C1.11 / 100 * F1, 1)"
  description: "GST refund received 1 month after payment"

// Stock calculations (cumulative for S&U)
R113: "Capex to Apply GST (Cum)"
  formula: "CUMSUM(R112 * F1)"
  description: "Cumulative GST-eligible capex"

R61: "GST Paid"
  formula: "R113 * C1.11 / 100"
  description: "10% GST on cumulative eligible capex"

R65: "GST Received"
  formula: "R61"
  description: "GST refund equals GST paid (cumulative)"
```

### Cash Flow Impact

| Period | GST Paid (Out) | GST Received (In) | Net |
|--------|----------------|-------------------|-----|
| Month 1 | -2.50M | 0 | -2.50M |
| Month 2 | -0.25M | +2.50M | +2.25M |
| Month 3 | -0.25M | +0.25M | 0 |
| ... | ... | ... | 0 |
| Last Month | 0 | +0.25M | +0.25M |

### IFS (Financial Statements) Presentation

- **GST paid**: Shows in Investing CF (negative)
- **GST received (applied to funding)**: Shows in Financing CF
- **GST received (not applied in funding)**: Shows in Operating CF (after construction)
- **GST account**: Balance sheet item tracking receivable/payable

---

## Depreciation & Amortization (D&A)

### Key Parameters
| Parameter | Excel | Glassbox |
|-----------|-------|----------|
| Depreciation Base | 137.38M (V1 total) | V1 (no contingency multiplier) |
| Depreciation Life | 15 years | C1.20 = 15 |
| Monthly Depreciation | 0.763M | 137.38 / 15 / 12 |

### Important Finding
V1 already includes contingency as a line item (V1.4 = 10.28M). Do NOT multiply V1 by (1 + C1.19/100) for depreciation - this would double-count contingency.

### Glassbox Formulas (Corrected)

```javascript
// D&A Group (groupId: 16)
R80: "Cumulative Capex"
  formula: "CUMSUM(V1)"  // NOT CUMSUM(R3) - R3 adds contingency twice
  description: "Cumulative Capex (depreciation base)"
  type: "stock"

R81: "Asset Value at COD"
  formula: "R80 * F2"
  description: "Captures total capex when operations start"
  type: "stock"

R82: "Monthly Depreciation"
  formula: "R81 / C1.20 / 12"
  description: "Straight-line over 15 years"
  type: "flow"

R83: "Accumulated Depreciation"
  formula: "CUMSUM(R82)"
  type: "stock"

R14: "Depreciation"
  formula: "-R82"
  description: "P&L expense (negative)"
```

### Verification
- Excel monthly depreciation: 0.763212 M
- Glassbox: 137.3782 / 15 / 12 = 0.763212 M ✓

### Depreciation Stop Logic
Depreciation stops when asset is fully depreciated:
```javascript
R82: "Monthly Depreciation"
  formula: "(R81 / C1.20 / 12) * (CUMSUM(F2) <= C1.20 * 12)"
  // CUMSUM(F2) counts operating months
  // Stops when operating months > depreciation life in months
```

---

## DSCR (Debt Service Coverage Ratio)

### Excel Values (Month 36 - first quarter end)
| Item | Value |
|------|-------|
| Quarterly CFADS | 3.25 M |
| Debt Service (Interest + Principal) | 2.32 M |
| Periodic DSCR | 1.40x |
| Target DSCR | 1.40x |
| Lockup DSCR | 1.15x |

### CFADS Components
```
CFADS = EBITDA - Tax - Maintenance Capex + Working Capital Adjustments
      ≈ EBITDA (simplified)
```

### Glassbox Formulas (Added)

```javascript
R114: "CFADS"
  formula: "R13 * F2"
  description: "EBITDA during operations (simplified)"

R115: "DSCR"
  formula: "R114 / MAX(R73, 0.0001)"
  description: "Monthly DSCR. View quarterly for comparison with Excel."
```

### Notes
- Excel uses **quarterly** DSCR (standard for project finance)
- Glassbox R115 is **monthly** - multiply by ~3 for quarterly equivalent
- Full CFADS includes working capital adjustments not yet modeled
- Target DSCR of 1.40x is used to "sculpt" principal repayments

---

## Debt Sizing

### Key Parameters
| Parameter | Excel Value | Glassbox Input |
|-----------|-------------|----------------|
| Senior Debt | 84.824871 M | (from construction debt R94) |
| Max Gearing | 65% | C1.15 |
| Contracted DSCR | 1.4x | C1.21 |
| Uncontracted DSCR | 1.9x | C1.22 |
| Interest Rate | 5% p.a. | C1.17 |
| Debt Tenor | 18 years | C1.23 |

### Glassbox Approach (No Regearing)
Glassbox uses construction debt (R94) directly as operations debt - no regearing step.

Excel's 84.82M is a post-regearing value. For comparison, we use this as input to verify the repayment logic matches.

**Future enhancement:** Add optional regearing to reduce debt to X% of DSCR-capacity at COD.

### DSCR-Sculpted Principal (Glassbox Implementation)
```javascript
R124: "Target DSCR (Blended)"
  formula: "F6 * C1.21 + (1 - F6) * F2 * C1.22"
  description: "1.4x during offtake (F6=1), 1.9x during merchant"

R125: "Max Debt Service (Quarterly)"
  formula: "R116 / MAX(R124, 0.0001) * R121"
  description: "CFADS / DSCR at quarter end"

R126: "Quarterly Interest"
  formula: "(R71 + SHIFT(R71, 1) + SHIFT(R71, 2)) * R121"
  description: "Rolling 3-month interest at quarter end"

R127: "Max Principal (DSCR)"
  formula: "MAX(0, R125 - R126)"
  description: "Max principal that maintains target DSCR"

R72: "Principal Repayment"
  formula: "MIN(R127, MAX(0, R70)) * F8"
  description: "DSCR-sculpted quarterly principal, capped by balance"
```

### Comparison Results (Q1-Q20)
| Metric | Excel | Glassbox | Diff |
|--------|-------|----------|------|
| Q1 Balance | 84.82M | 84.82M | 0% |
| Q10 Balance | 77.28M | 77.45M | 0.2% |
| Q20 Balance | 68.23M | 67.38M | 1.2% |
| Payoff Quarter | Q73 | Q54 | - |

The Glassbox implementation achieves close balance tracking (~1-2% within first 20 quarters). The faster payoff (Q54 vs Q73) is due to:
1. Glassbox uses full DSCR headroom for principal each quarter
2. Excel uses a "frozen" principal schedule (fixed at COD, doesn't adjust to actual CFADS)
3. Excel includes additional fees (~0.1M/quarter) in debt service

### Debt Sizing Solver
For initial debt sizing, use binary search:
```python
# solve_optimal_debt(capex, cfads_series, interest_rate, target_dscr, max_gearing, tenor_years)
# Returns maximum debt that:
# 1. Fully repays within tenor
# 2. Maintains DSCR >= target
# 3. Doesn't exceed max gearing * capex
```

See `debt_sizing.py` for implementation.

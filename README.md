# Excel Model Scraper

Extracts inputs, calculations, and results from Excel project finance models (.xlsb) and outputs in a format compatible with glassbox for 1-1 verification.

## Quick Start

```bash
# Run the scraper
python scraper.py

# Run comparison with glassbox
python compare.py
```

## Output Files

| File | Description |
|------|-------------|
| `output/excel-extract-full.json` | Complete extraction with all data |
| `output/excel-extract-compact.json` | Compact glassbox-compatible format |
| `output/excel-glassbox-mappings.json` | Suggested key mappings |
| `output/comparison-results.json` | Comparison with glassbox data |

## Project Structure

```
excel_scraper/
├── scraper.py          # Main extraction logic
├── compare.py          # Comparison with glassbox
├── SPEC.md             # Detailed specification
├── README.md           # This file
└── output/             # Generated outputs
```

## Data Format

### Excel Model Structure
- **Input sheets**: `Inputs`, `Inputs_Funding` (static values)
- **Calc sheets**: `Timing`, `Snr Debt`, `Cons`, `Ops`, `Funding`, `T+D`
- **Output sheet**: `IFS` (Integrated Financial Statements)
- **Data**: Monthly timeseries (420 periods, Jan 2026 - Dec 2060)

### Glassbox Format
- Annual data (34 years, Apr 2027 - Mar 2060)
- Inputs: `F*` (flags), `I*` (indexation), `C*` (constants), `V*` (capex), `S*` (opex)
- Calculations: `R*` with formulas and values

## Key Findings

1. **Timeline Offset**: Excel starts Jan 2026, Glassbox starts Apr 2027 (15-month offset)
2. **Granularity**: Excel is monthly, Glassbox is annual
3. **Values Match**: When aggregated to annual, revenue/opex values align within ~3%

## Dependencies

```
pyxlsb>=1.0.10
```

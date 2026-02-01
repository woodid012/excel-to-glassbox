"""
Prompt template for auto-recipe generation (Feature 1).

Generates a self-contained prompt block that the user pastes into Claude Code
to get a recipe JSON back. No API key needed.
"""

import json
from pathlib import Path

# Load the example recipe for reference
_EXAMPLE_RECIPE_PATH = Path(__file__).parent.parent / "recipes" / "8ccdc852d598cc98_v3.json"


RECIPE_SCHEMA_SPEC = """\
## Compact Recipe JSON Schema (v3)

The recipe tells the extractor how to read an Excel financial model.
Output valid JSON matching this exact structure:

```json
{
  "fp": "<fingerprint>",           // File fingerprint (provided below)
  "v": 3,                          // Always 3
  "conf": 0.90,                    // Your confidence 0-1
  "timeline": {
    "sheet": "<sheet name>",       // Sheet containing the timeline row
    "row": "<row label>",          // Label of the row with period dates
    "col": <int>,                  // Column where timeseries data starts
    "fmt": "excel_serial"          // Date format: "excel_serial", "year", or "date_string"
  },
  "defaults": {
    "marker": [<col>, "<value>", <name_col>],  // Section marker: [marker_col, marker_value, section_name_col]
    "cols": [<label>, <unit>, <sum>, <value>, <ts_start>, <alt_value>],
      // Column indices: [label_col, unit_col, sum_col, value_col, timeseries_start_col, alt_value_col]
    "skip": ["<rule1>", "<rule2>", ...]  // Default skip rules (applied to all sheets)
  },
  "sheets": [
    {
      "name": "<sheet name>",      // Exact Excel tab name
      "role": "<role>",            // One of: "input", "calculation", "output", "annual_output", "timing"
      "skip+": ["<rule>", ...],    // Additional skip rules (extends defaults, not replaces)
      // Optional overrides:
      "timeseries_start_col": <int>,  // Override default ts_start for this sheet
      "sum_col": <int>,              // Override default sum column
      "unit_col": <int>,             // Override default unit column
      "annual": [<header_row_start>, <header_row_end>, <year_min>, <year_max>]
        // For annual_output sheets: scan header rows for year numbers
    }
  ],
  "constants": [
    // Static values not on standard rows (found by specific cell address)
    {"sheet": "<name>", "row": <int>, "col": <int>, "name": "<label>", "unit": "<unit>"}
  ],
  "index_offset_range": <int>,     // Max +/- months to try for indexation items (0 if unsure)
  "extra_scales": [<number>, ...], // Additional scale factors to try (e.g. [30] for day/month conversion)
  "aliases": {
    // Map glassbox name fragments to Excel name fragments for matching
    "<GB name>": "<Excel name>"
  },
  "time_aliases": ["<alias key>", ...],  // Alias keys that represent time-unit conversions
  "categories": {
    // Category classification hints for matching
    "<code>": {"n": "<full name>", "kw": ["<keyword>", ...], "ukw": ["<unit keyword>", ...]}
    // Codes: F=Flags, I=Indexation, V=CAPEX, S=OPEX, P=Prices, D=Debt, T=Tax, C=Constants
  }
}
```

### Skip Rule Shorthand
- `"section_header"` — skip rows that are section headers (marker value in marker col)
- `"unit:<text>"` — skip rows where unit column equals "<text>"
- `"label:<text>"` — skip rows where label starts with "<text>"
- `"spare_zero"` — skip rows where label contains "[spare]" AND value is zero
- `"empty_label"` — skip rows with blank/empty labels

### Sheet Roles
- `"input"` — static input values (constants, assumptions)
- `"calculation"` — timeseries calculations (monthly data)
- `"output"` — key output timeseries (P&L, cashflow)
- `"annual_output"` — annual summary (has year headers instead of dates)
- `"timing"` — timeline/period sheet

### Common Patterns in Project Finance Models
- Section headers marked with 'x' in column 0, section name in column 2
- Labels in column 2, units in column 3, static values in column 5
- Timeseries data starting around column 9
- Unit "selection" = dropdown/skip; "[spare]" with zero = placeholder
- AFS/annual sheets have year numbers (2020-2060) in header rows
"""


def _load_example_recipe() -> str:
    """Load the example recipe JSON for reference."""
    if _EXAMPLE_RECIPE_PATH.exists():
        with open(_EXAMPLE_RECIPE_PATH) as f:
            return f.read()
    return "(No example recipe available)"


def build_recipe_prompt(grid_dump: str, fingerprint: str) -> str:
    """Build the full prompt block for recipe generation.

    Args:
        grid_dump: Text dump of the grid (from _build_grid_dump)
        fingerprint: The file's structural fingerprint

    Returns:
        Complete prompt string to paste into Claude Code
    """
    example_recipe = _load_example_recipe()

    prompt = f"""\
=== RECIPE GENERATION REQUEST ===

I need you to analyze this Excel financial model and generate an extraction recipe JSON.

{RECIPE_SCHEMA_SPEC}

## Example Recipe (for reference)

This is a working recipe for a similar project finance model:

```json
{example_recipe}
```

## Target Fingerprint

Generate the recipe for fingerprint: `{fingerprint}`

## Grid Data

Below is the structure of the Excel file — first rows of each sheet with cell values.
Analyze the layout to determine:
1. Where the timeline is (which sheet, which row label, which column starts timeseries)
2. Which sheets are inputs vs calculations vs outputs
3. Column layout (label, unit, value, timeseries start)
4. Section markers and skip rules
5. Any constants that need explicit cell references

{grid_dump}

## Instructions

1. Output ONLY valid JSON matching the schema above
2. Use fingerprint `{fingerprint}`
3. Set confidence based on how clear the structure is
4. Include skip rules for noise rows (dropdowns, descriptions, spare rows)
5. Add aliases if you notice common name mismatches between model labels and financial terms
6. Set categories with keywords that match this model's terminology

Output the recipe JSON now:
"""
    return prompt


def build_save_instructions(fingerprint: str) -> str:
    """Build instructions for saving the recipe."""
    return (
        f"\nSave the recipe JSON to: recipes/{fingerprint}_v3.json\n"
        f"Then run: python ai_extractor.py <model.xlsb>\n"
    )

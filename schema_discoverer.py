"""
Layer 2: AI Schema Discoverer
Analyzes Excel structure and generates extraction recipes.

Supports two modes:
  - Manual mode (default): Dumps grid data to a file for analysis via Claude Code,
    then reads back the generated recipe JSON.
  - API mode: Calls Claude API directly (requires ANTHROPIC_API_KEY).
"""

import json
import os
from datetime import datetime
from pathlib import Path

RECIPES_DIR = Path(__file__).parent / "recipes"
RECIPES_DIR.mkdir(exist_ok=True)

GRID_DUMP_DIR = Path(__file__).parent / "recipes"


def _build_grid_dump(grid: dict, feedback_examples: list[dict] | None = None) -> str:
    """Build a text representation of the grid for manual analysis."""
    parts = []

    parts.append(f"Filename: {grid['filename']}")
    parts.append(f"Number of sheets: {len(grid['sheets'])}\n")

    for sheet in grid["sheets"]:
        parts.append(f"\n{'='*60}")
        parts.append(f"SHEET: {sheet['name']} ({sheet['row_count']} rows x {sheet['col_count']} cols)")
        parts.append(f"{'='*60}")

        for sr in sheet.get("sample_rows", [])[:120]:
            cells_str = "  ".join(
                f"[c{c['col']}={json.dumps(c['val']) if isinstance(c['val'], str) else c['val']}]"
                for c in sr["cells"][:20]
            )
            parts.append(f"  Row {sr['row']}: {cells_str}")

    if feedback_examples:
        parts.append(f"\n\n{'='*60}")
        parts.append("FEEDBACK FROM PREVIOUS EXTRACTIONS")
        parts.append(f"{'='*60}")
        for fb in feedback_examples:
            parts.append(f"- Field: {fb.get('field', '?')}")
            parts.append(f"  Wrong: {fb.get('wrong_value', '?')}")
            parts.append(f"  Correct: {fb.get('correct_value', '?')}")
            parts.append(f"  Note: {fb.get('notes', '')}\n")

    return "\n".join(parts)


def dump_grid_for_analysis(grid: dict, fingerprint: str, feedback_examples: list[dict] | None = None) -> Path:
    """Dump grid data to a text file for manual analysis via Claude Code.

    Returns the path to the dump file.
    """
    dump_text = _build_grid_dump(grid, feedback_examples)
    dump_path = GRID_DUMP_DIR / f"grid_dump_{fingerprint}.txt"
    with open(dump_path, "w", encoding="utf-8") as f:
        f.write(dump_text)
    return dump_path


def discover_schema(grid: dict, fingerprint: str, feedback_examples: list[dict] | None = None, mode: str = "manual") -> dict:
    """Analyze Excel structure and generate extraction recipe.

    Args:
        grid: Output from read_excel_to_grid()
        fingerprint: Structural fingerprint of the file
        feedback_examples: Past corrections to include as context
        mode: "manual" (dump for Claude Code analysis) or "api" (call Claude API)

    Returns:
        Extraction recipe dict
    """
    if mode == "api":
        return _discover_via_api(grid, fingerprint, feedback_examples)
    else:
        return _discover_manual(grid, fingerprint, feedback_examples)


def generate_recipe_prompt(grid: dict, fingerprint: str) -> str:
    """Generate a self-contained prompt for recipe creation via Claude Code.

    Builds a grid dump and wraps it with the recipe schema spec and examples
    so the user can paste it directly into Claude Code.

    Args:
        grid: Output from read_excel_to_grid()
        fingerprint: Structural fingerprint of the file

    Returns:
        Complete prompt string
    """
    from prompts.recipe_prompt import build_recipe_prompt
    grid_dump = _build_grid_dump(grid)
    return build_recipe_prompt(grid_dump, fingerprint)


def _discover_manual(grid: dict, fingerprint: str, feedback_examples: list[dict] | None = None) -> dict:
    """Manual mode: generate recipe prompt and wait for recipe file."""
    # Generate and print the recipe prompt
    prompt = generate_recipe_prompt(grid, fingerprint)

    recipe_path = RECIPES_DIR / f"{fingerprint}.json"
    recipe_path_v3 = RECIPES_DIR / f"{fingerprint}_v3.json"

    print(f"\n{'='*60}")
    print(f"RECIPE GENERATION PROMPT")
    print(f"{'='*60}")
    print(prompt)
    print(f"{'='*60}")
    print(f"\nSave the recipe JSON to: {recipe_path_v3}")
    print(f"Or pipe it: python ai_extractor.py <model> --generate-recipe | clip")
    print(f"{'='*60}\n")

    # Check if recipe already exists
    for path in (recipe_path_v3, recipe_path):
        if path.exists():
            with open(path) as f:
                return json.load(f)

    raise FileNotFoundError(
        f"Recipe not found at {recipe_path_v3}. "
        f"Paste the prompt above into Claude Code, then save the output as the recipe JSON."
    )


def _discover_via_api(grid: dict, fingerprint: str, feedback_examples: list[dict] | None = None) -> dict:
    """API mode: call Claude API to generate recipe."""
    import anthropic

    client = anthropic.Anthropic()

    system_prompt = """You are an expert at analyzing Excel-based financial models, particularly project finance models for renewable energy projects.

Your task is to analyze the structure of an Excel workbook and generate an extraction "recipe" - a JSON configuration that describes how to extract data from this specific file layout.

Key things to identify:
1. **Timeline**: Which sheet has the timeline? What row label? What column does timeseries data start?
2. **Sheet roles**: Which sheets are inputs (static values), calculations (timeseries), outputs, or annual summaries?
3. **Column layout**: For each sheet, identify:
   - Label column (row names)
   - Unit column
   - Value column (for static inputs)
   - Sum/total column
   - Timeseries start column
4. **Section markers**: How are sections delineated? (e.g., 'x' in column 0)
5. **Skip rules**: What rows should be skipped? (headers, descriptions, spare rows, dropdowns)
6. **Categories**: How to classify inputs (Flags, Indexation, CAPEX, OPEX, Prices, Constants)

Common patterns in project finance models:
- Section headers marked with 'x' in column 0, section name in column 2
- Labels in column 2, units in column 3, static values in column 5
- Timeseries data starting around column 9
- Unit "selection" means dropdown/skip
- Labels starting with '[' are descriptions/notes
- '[spare]' with zero value = placeholder row
- 'This section' prefix = description text to skip
- Annual sheets (AFS) have year numbers in header row instead of dates"""

    user_prompt = _build_grid_dump(grid, feedback_examples)
    user_prompt = f"Analyze this Excel workbook structure and generate an extraction recipe.\n\n{user_prompt}"

    # Recipe JSON schema for tool_use
    recipe_schema = {
        "type": "object",
        "properties": {
            "file_fingerprint": {"type": "string"},
            "created_at": {"type": "string"},
            "confidence": {"type": "number"},
            "timeline": {
                "type": "object",
                "properties": {
                    "source_sheet": {"type": "string"},
                    "date_row_label": {"type": "string"},
                    "data_start_col": {"type": "integer"},
                    "date_format": {"type": "string", "enum": ["excel_serial", "year", "date_string"]},
                },
                "required": ["source_sheet", "date_row_label", "data_start_col", "date_format"],
            },
            "sheets": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "name": {"type": "string"},
                        "role": {"type": "string", "enum": ["input", "calculation", "output", "annual_output", "timing"]},
                        "section_marker": {
                            "type": "object",
                            "properties": {
                                "col": {"type": "integer"},
                                "value": {"type": "string"},
                                "name_col": {"type": "integer"},
                            },
                            "required": ["col", "value", "name_col"],
                        },
                        "label_col": {"type": "integer"},
                        "unit_col": {"type": "integer"},
                        "sum_col": {"type": "integer"},
                        "value_col": {"type": "integer"},
                        "timeseries_start_col": {"type": "integer"},
                        "skip_rules": {
                            "type": "array",
                            "items": {
                                "type": "object",
                                "properties": {
                                    "type": {"type": "string"},
                                    "value": {"type": "string"},
                                    "condition": {"type": "string"},
                                },
                                "required": ["type"],
                            },
                        },
                        "annual_year_detection": {
                            "type": "object",
                            "properties": {
                                "header_row_range": {"type": "array", "items": {"type": "integer"}},
                                "year_min": {"type": "integer"},
                                "year_max": {"type": "integer"},
                            },
                        },
                    },
                    "required": ["name", "role", "label_col", "timeseries_start_col", "skip_rules"],
                },
            },
            "categories": {
                "type": "object",
                "additionalProperties": {
                    "type": "object",
                    "properties": {
                        "name": {"type": "string"},
                        "detection": {"type": "string"},
                        "keywords": {"type": "array", "items": {"type": "string"}},
                        "unit_keywords": {"type": "array", "items": {"type": "string"}},
                    },
                    "required": ["name", "keywords"],
                },
            },
        },
        "required": ["file_fingerprint", "created_at", "confidence", "timeline", "sheets", "categories"],
    }

    response = client.messages.create(
        model="claude-sonnet-4-20250514",
        max_tokens=8192,
        system=system_prompt,
        messages=[{"role": "user", "content": user_prompt}],
        tools=[
            {
                "name": "generate_recipe",
                "description": "Generate the extraction recipe for this Excel file",
                "input_schema": recipe_schema,
            }
        ],
        tool_choice={"type": "tool", "name": "generate_recipe"},
    )

    for block in response.content:
        if block.type == "tool_use":
            recipe = block.input
            recipe["file_fingerprint"] = fingerprint
            recipe["created_at"] = datetime.now().isoformat()
            return recipe

    raise RuntimeError("Claude did not return a recipe via tool_use")


def load_cached_recipe(fingerprint: str) -> dict | None:
    """Load a cached recipe by fingerprint, preferring highest version."""
    for suffix in ("_v3", "_v2", ""):
        recipe_path = RECIPES_DIR / f"{fingerprint}{suffix}.json"
        if recipe_path.exists():
            with open(recipe_path) as f:
                return json.load(f)
    return None


def save_recipe(fingerprint: str, recipe: dict) -> Path:
    """Save a recipe to the cache."""
    recipe_path = RECIPES_DIR / f"{fingerprint}.json"
    with open(recipe_path, "w") as f:
        json.dump(recipe, f, indent=2)
    return recipe_path

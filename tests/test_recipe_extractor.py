"""Tests for recipe_extractor: skip rules, timeline extraction, and sheet extraction."""

import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent.parent))

from recipe_extractor import (
    _should_skip_row, _get_section_name, _make_unique_key,
    _extract_row_timeseries, _has_timeseries_data,
    _expand_compact_recipe, _categorize_input,
    _col_letter, _cell_ref, _range_ref,
)


# ---------------------------------------------------------------------------
# Skip rules
# ---------------------------------------------------------------------------

def _make_recipe(**overrides):
    base = {
        "label_col": 2,
        "unit_col": 3,
        "value_col": 5,
        "section_marker": {"col": 0, "value": "x", "name_col": 2},
        "skip_rules": [],
    }
    base.update(overrides)
    return base


def test_skip_section_header():
    recipe = _make_recipe(skip_rules=[{"type": "is_section_header"}])
    row = ["x", None, "Revenue", None, None, 100]
    assert _should_skip_row(row, recipe) is True


def test_skip_section_header_no_marker():
    recipe = _make_recipe(skip_rules=[{"type": "is_section_header"}])
    row = [None, None, "Revenue", None, None, 100]
    assert _should_skip_row(row, recipe) is False


def test_skip_unit_equals():
    recipe = _make_recipe(skip_rules=[{"type": "unit_equals", "value": "selection"}])
    row = [None, None, "Mode", "selection", None, None]
    assert _should_skip_row(row, recipe) is True


def test_skip_unit_equals_no_match():
    recipe = _make_recipe(skip_rules=[{"type": "unit_equals", "value": "selection"}])
    row = [None, None, "Price", "$/MWh", None, 42]
    assert _should_skip_row(row, recipe) is False


def test_skip_label_contains_with_condition():
    recipe = _make_recipe(skip_rules=[
        {"type": "label_contains", "value": "[spare]", "condition": "value_is_zero"}
    ])
    row = [None, None, "[spare] row", None, None, 0]
    assert _should_skip_row(row, recipe) is True


def test_skip_label_contains_nonzero_value():
    recipe = _make_recipe(skip_rules=[
        {"type": "label_contains", "value": "[spare]", "condition": "value_is_zero"}
    ])
    row = [None, None, "[spare] row", None, None, 42]
    assert _should_skip_row(row, recipe) is False


def test_skip_label_starts_with():
    recipe = _make_recipe(skip_rules=[{"type": "label_starts_with", "value": "["}])
    row = [None, None, "[Description text]", None, None, None]
    assert _should_skip_row(row, recipe) is True


def test_skip_no_numeric_value():
    recipe = _make_recipe(skip_rules=[{"type": "no_numeric_value"}])
    row = [None, None, "Label", None, None, "text"]
    assert _should_skip_row(row, recipe) is True

    row2 = [None, None, "Label", None, None, 42]
    assert _should_skip_row(row2, recipe) is False


def test_no_skip_when_no_rules():
    recipe = _make_recipe(skip_rules=[])
    row = ["x", None, "Revenue", None, None, 100]
    assert _should_skip_row(row, recipe) is False


# ---------------------------------------------------------------------------
# Section name detection
# ---------------------------------------------------------------------------

def test_get_section_name():
    recipe = _make_recipe()
    row = ["x", None, "Revenue Section", None, None, None]
    assert _get_section_name(row, recipe) == "Revenue Section"


def test_get_section_name_no_marker():
    recipe = _make_recipe()
    row = [None, None, "Revenue Section", None, None, 100]
    assert _get_section_name(row, recipe) is None


def test_get_section_name_no_section_marker_config():
    recipe = {"label_col": 2}
    assert _get_section_name([None, None, "X"], recipe) is None


# ---------------------------------------------------------------------------
# Unique key generation
# ---------------------------------------------------------------------------

def test_make_unique_key_first_use():
    seen = set()
    key = _make_unique_key("Sheet|Section|Label", seen, 10)
    assert key == "Sheet|Section|Label"
    assert "Sheet|Section|Label" in seen


def test_make_unique_key_duplicate():
    seen = {"Sheet|Section|Label"}
    key = _make_unique_key("Sheet|Section|Label", seen, 10)
    assert key == "Sheet|Section|Label|R11"


# ---------------------------------------------------------------------------
# Timeseries extraction helpers
# ---------------------------------------------------------------------------

def test_extract_row_timeseries():
    row = [None, None, "Label", "MW", None, 42, None, None, None, 10, 20, 30, 0]
    result = _extract_row_timeseries(row, 9, None)
    assert result == [10, 20, 30, 0]


def test_extract_row_timeseries_with_max_periods():
    row = [None, None, "L", "u", None, 0, None, None, None, 1, 2, 3, 4, 5]
    result = _extract_row_timeseries(row, 9, 3)
    assert result == [1, 2, 3]


def test_extract_row_timeseries_none_handling():
    row = [None, None, "L", "u", None, 0, None, None, None, None, 5, None]
    result = _extract_row_timeseries(row, 9, None)
    assert result == [0, 5, 0]


def test_has_timeseries_data_yes():
    assert _has_timeseries_data([0, 0, 5, 0]) is True


def test_has_timeseries_data_all_zeros():
    assert _has_timeseries_data([0, 0, 0]) is False


def test_has_timeseries_data_empty():
    assert _has_timeseries_data([]) is False


# ---------------------------------------------------------------------------
# Excel cell references
# ---------------------------------------------------------------------------

def test_col_letter():
    assert _col_letter(0) == "A"
    assert _col_letter(25) == "Z"
    assert _col_letter(26) == "AA"
    assert _col_letter(27) == "AB"


def test_cell_ref():
    assert _cell_ref("Inputs", 27, 5) == "Inputs!F28"


def test_range_ref():
    assert _range_ref("Ops", 54, 9, 430) == "Ops!J55:PO55"


# ---------------------------------------------------------------------------
# Compact recipe expansion
# ---------------------------------------------------------------------------

def test_expand_compact_recipe():
    compact = {
        "fp": "abc123",
        "v": 3,
        "conf": 0.97,
        "defaults": {
            "marker": [0, "x", 1],
            "cols": [2, 3, 4, 5, 9],
            "skip": ["section_header", "unit:selection"],
        },
        "timeline": {"sheet": "Timing", "row": "Period start", "col": 9, "fmt": "excel_serial"},
        "sheets": [
            {"name": "Inputs", "role": "input", "skip+": ["spare_zero"]},
        ],
        "categories": {
            "V": {"n": "CAPEX", "kw": ["capex", "epc"], "ukw": []},
        },
    }
    expanded = _expand_compact_recipe(compact)

    assert expanded["file_fingerprint"] == "abc123"
    assert expanded["confidence"] == 0.97
    assert len(expanded["sheets"]) == 1

    sheet = expanded["sheets"][0]
    assert sheet["name"] == "Inputs"
    assert sheet["role"] == "input"
    assert sheet["label_col"] == 2
    assert sheet["timeseries_start_col"] == 9
    assert len(sheet["skip_rules"]) == 3  # section_header, unit:selection, spare_zero

    assert "V" in expanded["categories"]
    assert expanded["categories"]["V"]["name"] == "CAPEX"
    assert "capex" in expanded["categories"]["V"]["keywords"]


def test_expand_already_full_recipe():
    full = {"sheets": [{"name": "X", "role": "input"}]}
    result = _expand_compact_recipe(full)
    assert result is full  # No transformation


# ---------------------------------------------------------------------------
# Category classification
# ---------------------------------------------------------------------------

def test_categorize_by_keyword():
    cats = {
        "V": {"name": "CAPEX", "keywords": ["capex", "epc"], "unit_keywords": []},
        "S": {"name": "OPEX", "keywords": ["opex", "insurance"], "unit_keywords": []},
    }
    assert _categorize_input("EPC contractor cost", "", cats) == "V"
    assert _categorize_input("Insurance premium", "", cats) == "S"
    assert _categorize_input("Random thing", "", cats) == "C"


def test_categorize_by_unit_keyword():
    cats = {
        "F": {"name": "Flags", "keywords": [], "unit_keywords": ["1,0"]},
    }
    assert _categorize_input("Construction flag", "1,0", cats) == "F"

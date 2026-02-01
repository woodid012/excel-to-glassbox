"""Tests for recipe_refiner: alias suggestions, constant suggestions, scale detection."""

import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent.parent))

from recipe_refiner import (
    generate_refinement,
    _suggest_aliases,
    _suggest_constants,
    _suggest_scales,
    _suggest_skip_rules,
)


# ---------------------------------------------------------------------------
# Alias suggestions
# ---------------------------------------------------------------------------

def _make_report(matches=None, unmatched_inputs=None, unmatched_calcs=None):
    """Helper to build a minimal report dict."""
    return {
        "summary": {
            "total_gb": 10,
            "matched": len(matches or []),
            "unmatched_gb": len(unmatched_inputs or []) + len(unmatched_calcs or []),
        },
        "matches": {
            "inputs": matches or [],
            "calculations": [],
        },
        "unmatched_gb": {
            "inputs": unmatched_inputs or [],
            "calculations": unmatched_calcs or [],
        },
    }


def test_suggest_aliases_finds_near_miss():
    """Matches with high value correlation but low name similarity should suggest aliases."""
    matches = [
        {
            "gb_key": "C1.13",
            "gb_name": "Receivable Days",
            "excel_key": "Inputs|WC|Debtors",
            "excel_name": "Debtors",
            "match_pct": 95.0,
            "status": "good",
            "name_sim": 0.0,
        },
    ]
    report = _make_report(matches=matches)
    recipe = {"aliases": {}}
    result = _suggest_aliases(report, recipe)
    assert result is not None
    assert result["count"] == 1
    assert "Receivable Days" in result["details"][0]
    assert "Debtors" in result["details"][0]


def test_suggest_aliases_skips_existing():
    """Already-aliased items should not be suggested again."""
    matches = [
        {
            "gb_key": "C1.13",
            "gb_name": "Receivable Days",
            "excel_key": "Inputs|WC|Debtors",
            "excel_name": "Debtors",
            "match_pct": 95.0,
            "status": "good",
            "name_sim": 0.0,
        },
    ]
    report = _make_report(matches=matches)
    recipe = {"aliases": {"Receivable Days": "Debtors"}}
    result = _suggest_aliases(report, recipe)
    assert result is None


def test_suggest_aliases_skips_high_name_sim():
    """Matches with high name similarity don't need aliases."""
    matches = [
        {
            "gb_key": "C1.1",
            "gb_name": "Capacity MW",
            "excel_key": "Inputs|Capacity|Capacity MW",
            "excel_name": "Capacity MW",
            "match_pct": 100.0,
            "status": "exact",
            "name_sim": 1.0,
        },
    ]
    report = _make_report(matches=matches)
    recipe = {"aliases": {}}
    result = _suggest_aliases(report, recipe)
    assert result is None


# ---------------------------------------------------------------------------
# Constant suggestions
# ---------------------------------------------------------------------------

def test_suggest_constants_finds_unmatched():
    """Unmatched constant inputs with a similar Excel row should be suggested."""
    unmatched = [
        {"key": "C1.12", "name": "WACC", "gb_role": "input", "input_mode": "constant"},
    ]
    report = _make_report(unmatched_inputs=unmatched)
    extraction = {
        "inputs": {
            "Inputs_Funding|Funding|WACC assumption": {
                "name": "WACC assumption",
                "type": "static",
                "value": 8.5,
                "unit": "%",
                "sheet": "Inputs_Funding",
                "cell_ref": "Inputs_Funding!F45",
            }
        },
        "calculations": {},
    }
    result = _suggest_constants(report, extraction)
    assert result is not None
    assert result["count"] == 1
    assert "WACC" in result["details"][0]


def test_suggest_constants_none_when_no_constants():
    """No suggestions when unmatched items are not constants."""
    unmatched = [
        {"key": "S1.1", "name": "O&M Cost", "gb_role": "input", "input_mode": "series"},
    ]
    report = _make_report(unmatched_inputs=unmatched)
    extraction = {"inputs": {}, "calculations": {}}
    result = _suggest_constants(report, extraction)
    assert result is None


# ---------------------------------------------------------------------------
# Scale suggestions
# ---------------------------------------------------------------------------

def test_suggest_scales_detects_recurring():
    """Recurring non-standard scales should be suggested."""
    matches = [
        {"gb_key": "S1", "excel_key": "a", "match_pct": 90, "scale": 365.0},
        {"gb_key": "S2", "excel_key": "b", "match_pct": 90, "scale": 365.0},
        {"gb_key": "S3", "excel_key": "c", "match_pct": 90, "scale": 365.0},
    ]
    report = _make_report(matches=matches)
    recipe = {"extra_scales": []}
    result = _suggest_scales(report, recipe)
    assert result is not None
    assert "365" in result["details"][0]


def test_suggest_scales_ignores_builtin():
    """Built-in scales (1.0, 0.01, 100) should not be suggested."""
    matches = [
        {"gb_key": "S1", "excel_key": "a", "match_pct": 90, "scale": 0.01},
        {"gb_key": "S2", "excel_key": "b", "match_pct": 90, "scale": 100.0},
    ]
    report = _make_report(matches=matches)
    recipe = {"extra_scales": []}
    result = _suggest_scales(report, recipe)
    assert result is None


def test_suggest_scales_ignores_existing():
    """Already-configured extra_scales should not be suggested."""
    matches = [
        {"gb_key": "S1", "excel_key": "a", "match_pct": 90, "scale": 30.0},
        {"gb_key": "S2", "excel_key": "b", "match_pct": 90, "scale": 30.0},
    ]
    report = _make_report(matches=matches)
    recipe = {"extra_scales": [30]}
    result = _suggest_scales(report, recipe)
    assert result is None


# ---------------------------------------------------------------------------
# Full refinement output
# ---------------------------------------------------------------------------

def test_generate_refinement_no_suggestions():
    """Clean report should produce 'looks good' message."""
    matches = [
        {
            "gb_key": "C1.1",
            "gb_name": "Capacity",
            "excel_key": "Inputs|Cap|Capacity",
            "excel_name": "Capacity",
            "match_pct": 100.0,
            "status": "exact",
            "name_sim": 1.0,
        },
    ]
    report = _make_report(matches=matches)
    recipe = {"aliases": {}, "extra_scales": []}
    extraction = {"inputs": {}, "calculations": {}}
    result = generate_refinement(report, recipe, extraction)
    assert "looks good" in result.lower()


def test_generate_refinement_with_suggestions():
    """Report with issues should produce numbered suggestions."""
    matches = [
        {
            "gb_key": "C1.13",
            "gb_name": "Receivable Days",
            "excel_key": "Inputs|WC|Debtors",
            "excel_name": "Debtors",
            "match_pct": 80.0,
            "status": "partial",
            "name_sim": 0.0,
        },
    ]
    report = _make_report(matches=matches)
    recipe = {"aliases": {}, "extra_scales": []}
    extraction = {"inputs": {}, "calculations": {}}
    result = generate_refinement(report, recipe, extraction)
    assert "REFINEMENT SUGGESTIONS" in result
    assert "[1]" in result

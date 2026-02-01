"""Tests for matcher.generate_review_prompt: mismatch review diagnostics."""

import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent.parent))

from matcher import generate_review_prompt


def _make_report(matches=None, unmatched_inputs=None, unmatched_calcs=None):
    """Helper to build a minimal report dict."""
    all_matches = matches or []
    all_unmatched_i = unmatched_inputs or []
    all_unmatched_c = unmatched_calcs or []
    mismatches = [m for m in all_matches if m.get("status") == "mismatch"]
    partials = [m for m in all_matches if m.get("status") == "partial"]
    return {
        "summary": {
            "total_gb": len(all_matches) + len(all_unmatched_i) + len(all_unmatched_c),
            "matched": len(all_matches),
            "mismatch": len(mismatches),
            "partial": len(partials),
            "unmatched_gb": len(all_unmatched_i) + len(all_unmatched_c),
        },
        "matches": {
            "inputs": all_matches,
            "calculations": [],
        },
        "unmatched_gb": {
            "inputs": all_unmatched_i,
            "calculations": all_unmatched_c,
        },
    }


# ---------------------------------------------------------------------------
# Review prompt output
# ---------------------------------------------------------------------------

def test_review_prompt_includes_mismatches():
    """Mismatched items should appear in the review."""
    matches = [
        {
            "gb_key": "C1.13",
            "gb_name": "Receivable Days",
            "excel_key": "Inputs|WC|Debtors",
            "excel_name": "Debtors",
            "match_pct": 30.0,
            "status": "mismatch",
            "name_sim": 0.0,
        },
    ]
    report = _make_report(matches=matches)
    result = generate_review_prompt(report)
    assert "Mismatches" in result
    assert "Receivable Days" in result
    assert "Debtors" in result


def test_review_prompt_includes_partials():
    """Partial matches should appear in the review."""
    matches = [
        {
            "gb_key": "S1.1",
            "gb_name": "O&M Cost",
            "excel_key": "Ops|Opex|O&M",
            "excel_name": "O&M",
            "match_pct": 75.0,
            "status": "partial",
        },
    ]
    report = _make_report(matches=matches)
    result = generate_review_prompt(report)
    assert "Partial" in result
    assert "O&M" in result


def test_review_prompt_includes_unmatched():
    """Unmatched GB items should be grouped by category."""
    unmatched = [
        {"key": "C1.12", "name": "WACC (%)", "gb_role": "input", "input_mode": "constant"},
        {"key": "C1.16", "name": "DSRA Months", "gb_role": "input", "input_mode": "constant"},
        {"key": "V1.3", "name": "EPC Cost", "gb_role": "input"},
    ]
    report = _make_report(unmatched_inputs=unmatched)
    result = generate_review_prompt(report)
    assert "Unmatched" in result
    assert "Constants" in result or "C" in result
    assert "CAPEX" in result or "V" in result


def test_review_prompt_near_misses():
    """Near-misses should appear when extraction is provided."""
    unmatched = [
        {"key": "C1.20", "name": "Ops Base Rate Spread", "gb_role": "input"},
    ]
    report = _make_report(unmatched_inputs=unmatched)
    extraction = {
        "inputs": {
            "Inputs_Funding|Rates|Base rate margin": {
                "name": "Base rate margin operations",
                "type": "static",
                "value": 5.0,
            }
        },
        "calculations": {},
    }
    result = generate_review_prompt(report, extraction)
    assert "Near-Miss" in result
    assert "Base rate" in result or "rate" in result.lower()


def test_review_prompt_empty_report():
    """Empty report should still produce valid output."""
    report = _make_report()
    result = generate_review_prompt(report)
    assert "MATCH REVIEW" in result
    assert "0 mismatches" in result


def test_review_prompt_includes_actions():
    """Should include actionable suggestions section."""
    matches = [
        {
            "gb_key": "C1.13",
            "gb_name": "Receivable Days",
            "excel_key": "Inputs|WC|Debtors",
            "excel_name": "Debtors",
            "match_pct": 30.0,
            "status": "mismatch",
            "name_sim": 0.0,
        },
    ]
    unmatched = [
        {"key": "C1.12", "name": "WACC", "gb_role": "input", "input_mode": "constant"},
    ]
    report = _make_report(matches=matches, unmatched_inputs=unmatched)
    result = generate_review_prompt(report)
    assert "Suggested Actions" in result
    assert "alias" in result.lower() or "constant" in result.lower()

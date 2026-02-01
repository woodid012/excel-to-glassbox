"""Tests for matcher: value correlation, static matching, category hints, scoring."""

import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent.parent))

from matcher import (
    _value_correlation, _static_value_match, _category_match,
    _check_type_preference, _classify_status, _sparse_correlation,
    _annual_aggregation,
)


# ---------------------------------------------------------------------------
# Value correlation — exact match
# ---------------------------------------------------------------------------

def test_value_correlation_identical():
    vals = [10, 20, 30, 40, 50]
    pct, flipped, scale, ann = _value_correlation(vals, vals)
    assert pct == 1.0
    assert flipped is False
    assert scale == 1.0
    assert ann is False


def test_value_correlation_with_offset():
    ex_vals = [0, 0, 0, 10, 20, 30]
    gb_vals = [10, 20, 30]
    pct, flipped, scale, ann = _value_correlation(ex_vals, gb_vals, offset=3)
    assert pct == 1.0


def test_value_correlation_sign_flip():
    ex_vals = [10, 20, 30]
    gb_vals = [-10, -20, -30]
    pct, flipped, scale, ann = _value_correlation(ex_vals, gb_vals)
    assert pct == 1.0
    assert flipped is True


def test_value_correlation_percentage_scale():
    ex_vals = [50, 75, 100]  # Excel: 50, 75, 100
    gb_vals = [0.50, 0.75, 1.00]  # GB: 0.50, 0.75, 1.00
    pct, flipped, scale, ann = _value_correlation(ex_vals, gb_vals)
    assert pct == 1.0
    # Scale applied to GB: gb * 100 = ex, so scale is 100.0
    assert abs(scale - 100.0) < 1e-6


def test_value_correlation_x100_scale():
    ex_vals = [0.5, 0.75, 1.0]
    gb_vals = [50, 75, 100]
    pct, flipped, scale, ann = _value_correlation(ex_vals, gb_vals)
    assert pct == 1.0
    # Scale applied to GB: gb * 0.01 = ex, so scale is 0.01
    assert abs(scale - 0.01) < 1e-6


def test_value_correlation_no_match():
    ex_vals = [10, 20, 30]
    gb_vals = [99, 88, 77]
    pct, _, _, _ = _value_correlation(ex_vals, gb_vals)
    assert pct < 0.5


def test_value_correlation_empty():
    pct, _, _, _ = _value_correlation([], [1, 2, 3])
    assert pct == 0.0


def test_value_correlation_single_vs_many():
    """Static value expanded to match timeseries."""
    ex_vals = [42]
    gb_vals = [42, 42, 42, 42]
    pct, _, _, _ = _value_correlation(ex_vals, gb_vals)
    assert pct == 1.0


def test_value_correlation_extra_scales():
    ex_vals = [30, 60, 90]
    gb_vals = [1, 2, 3]
    pct, flipped, scale, ann = _value_correlation(
        ex_vals, gb_vals, extra_scales=[30])
    assert pct == 1.0
    assert abs(scale - 30.0) < 1e-6


def test_value_correlation_all_zeros():
    ex_vals = [0, 0, 0]
    gb_vals = [0, 0, 0]
    pct, _, _, _ = _value_correlation(ex_vals, gb_vals)
    assert pct == 1.0


# ---------------------------------------------------------------------------
# Sparse correlation
# ---------------------------------------------------------------------------

def test_sparse_correlation_periodic():
    """Constant vs periodic: e.g. monthly value that only appears quarterly."""
    const_vals = [10] * 24
    sparse_vals = [0] * 24
    for i in range(0, 24, 3):
        sparse_vals[i] = 10
    candidates = [(False, 1.0)]
    pct, flipped, scale, ann = _sparse_correlation(const_vals, sparse_vals, candidates)
    assert pct > 0.5


def test_sparse_correlation_no_match():
    const_vals = [10] * 12
    sparse_vals = [99] * 12
    candidates = [(False, 1.0)]
    pct, _, _, _ = _sparse_correlation(const_vals, sparse_vals, candidates)
    assert pct == 0.0  # Values don't match constant


# ---------------------------------------------------------------------------
# Annual aggregation
# ---------------------------------------------------------------------------

def test_annual_aggregation_basic():
    """Monthly values that match when summed annually."""
    # Year 1: 10 per month = 120 annually
    # Year 2: 20 per month = 240 annually
    ex_vals = [10] * 12 + [20] * 12
    gb_vals = [10] * 12 + [20] * 12
    candidates = [(False, 1.0)]
    pct, _, _, is_annual = _annual_aggregation(ex_vals, gb_vals, 24, candidates)
    assert pct == 1.0
    assert is_annual is True


def test_annual_aggregation_different_distribution():
    """Same annual total but different monthly distribution."""
    ex_vals = [10] * 12 + [20] * 12  # uniform
    gb_vals = [0, 0, 120, 0, 0, 0, 0, 0, 0, 0, 0, 0,
               0, 0, 240, 0, 0, 0, 0, 0, 0, 0, 0, 0]  # lump sum in March
    candidates = [(False, 1.0)]
    pct, _, _, is_annual = _annual_aggregation(ex_vals, gb_vals, 24, candidates, tolerance=0.05)
    assert pct == 1.0


def test_annual_aggregation_too_short():
    pct, _, _, _ = _annual_aggregation([1]*10, [1]*10, 10, [(False, 1.0)])
    assert pct == 0.0


# ---------------------------------------------------------------------------
# Static value match
# ---------------------------------------------------------------------------

def test_static_value_match_exact():
    score, scale = _static_value_match(42.0, 42.0)
    assert score == 1.0
    assert scale == 1.0


def test_static_value_match_percentage():
    score, scale = _static_value_match(50.0, 0.50)
    assert score == 1.0
    # GB * 100 = Excel, so scale is 100.0
    assert abs(scale - 100.0) < 1e-6


def test_static_value_match_x100():
    score, scale = _static_value_match(0.50, 50.0)
    assert score == 1.0
    # GB * 0.01 = Excel, so scale is 0.01
    assert abs(scale - 0.01) < 1e-6


def test_static_value_match_sign_flip():
    score, scale = _static_value_match(42.0, -42.0)
    assert score == 1.0
    assert scale == -1.0


def test_static_value_match_no_match():
    score, _ = _static_value_match(42.0, 99.0)
    assert score == 0.0


def test_static_value_match_both_zero():
    score, scale = _static_value_match(0.0, 0.0)
    assert score == 1.0


def test_static_value_match_none():
    score, _ = _static_value_match(42.0, None)
    assert score == 0.0


# ---------------------------------------------------------------------------
# Category match
# ---------------------------------------------------------------------------

def test_category_match_capex():
    assert _category_match("V1.2", "Inputs|Capital|EPC cost") == 1.0


def test_category_match_opex():
    assert _category_match("S3", "Ops|Fixed cost|Insurance") == 1.0


def test_category_match_no_hint():
    assert _category_match("R15", "IFS|Revenue|Total") == 0.0


def test_category_match_flags():
    assert _category_match("F1", "Inputs|Timing|Construction flag") == 1.0


def test_category_match_index():
    assert _category_match("I2", "Inputs|Indexation|CPI annual") == 1.0


# ---------------------------------------------------------------------------
# Type preference
# ---------------------------------------------------------------------------

def test_type_preference_c_timeseries():
    assert _check_type_preference("C1", "timeseries") is False


def test_type_preference_c_static():
    assert _check_type_preference("C1", "static") is True


def test_type_preference_s_static():
    assert _check_type_preference("S1", "static") is False


def test_type_preference_s_timeseries():
    assert _check_type_preference("S1", "timeseries") is True


def test_type_preference_r_any():
    assert _check_type_preference("R1", "static") is True
    assert _check_type_preference("R1", "timeseries") is True


# ---------------------------------------------------------------------------
# Status classification
# ---------------------------------------------------------------------------

def test_classify_status_exact():
    assert _classify_status(1.0) == "exact"
    assert _classify_status(0.995) == "exact"


def test_classify_status_good():
    assert _classify_status(0.95) == "good"
    assert _classify_status(0.90) == "good"


def test_classify_status_partial():
    assert _classify_status(0.75) == "partial"
    assert _classify_status(0.50) == "partial"


def test_classify_status_mismatch():
    assert _classify_status(0.49) == "mismatch"
    assert _classify_status(0.0) == "mismatch"

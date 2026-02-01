"""Tests for shared utility functions."""

import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent.parent))

from utils import (
    clean_value, is_numeric, normalize, word_set,
    name_similarity, decode_rle, rle_encode, get_values,
)


# ---------------------------------------------------------------------------
# clean_value
# ---------------------------------------------------------------------------

def test_clean_value_none():
    assert clean_value(None) is None


def test_clean_value_int_float():
    assert clean_value(5.0) == 5
    assert isinstance(clean_value(5.0), int)


def test_clean_value_rounds():
    assert clean_value(3.14159265) == 3.141593


def test_clean_value_strips_string():
    assert clean_value("  hello  ") == "hello"


def test_clean_value_passthrough():
    assert clean_value(42) == 42
    assert clean_value(True) is True


# ---------------------------------------------------------------------------
# is_numeric
# ---------------------------------------------------------------------------

def test_is_numeric_int():
    assert is_numeric(42) is True


def test_is_numeric_float():
    assert is_numeric(3.14) is True


def test_is_numeric_bool():
    assert is_numeric(True) is False
    assert is_numeric(False) is False


def test_is_numeric_string():
    assert is_numeric("42") is False


def test_is_numeric_none():
    assert is_numeric(None) is False


# ---------------------------------------------------------------------------
# normalize / word_set / name_similarity
# ---------------------------------------------------------------------------

def test_normalize_basic():
    assert normalize("Hello, World!") == "hello world"


def test_normalize_special_chars():
    assert normalize("CPI - Annual (%)") == "cpi  annual"


def test_word_set_basic():
    assert word_set("Battery Capacity (MW)") == {"battery", "capacity", "mw"}


def test_name_similarity_identical():
    assert name_similarity("Battery Capacity", "Battery Capacity") == 1.0


def test_name_similarity_partial():
    sim = name_similarity("Battery Capacity (MW)", "Capacity MW")
    assert 0.5 <= sim <= 1.0


def test_name_similarity_no_overlap():
    assert name_similarity("Revenue", "DSCR Target") == 0.0


def test_name_similarity_empty():
    assert name_similarity("", "hello") == 0.0
    assert name_similarity("hello", "") == 0.0


# ---------------------------------------------------------------------------
# RLE round-trip
# ---------------------------------------------------------------------------

def test_rle_roundtrip_constant():
    values = [42] * 100
    encoded = rle_encode(values)
    assert isinstance(encoded, dict)
    assert encoded["v"] == 42
    assert encoded["r"] == 100
    decoded = decode_rle(encoded)
    assert decoded == values


def test_rle_roundtrip_mixed():
    values = [0, 0, 0, 5, 5, 5, 5, 5, 0, 0, 0, 3]
    encoded = rle_encode(values)
    decoded = decode_rle(encoded)
    assert decoded == values


def test_rle_short_passthrough():
    values = [1, 2]
    encoded = rle_encode(values)
    assert encoded == [1, 2]


def test_rle_empty():
    assert rle_encode([]) == []
    assert decode_rle([]) == []


def test_decode_rle_plain_list():
    assert decode_rle([1, 2, 3]) == [1, 2, 3]


def test_decode_rle_nested():
    data = {"y": [1, {"v": 0, "r": 3}, 2], "e": "rle"}
    assert decode_rle(data) == [1, 0, 0, 0, 2]


def test_decode_rle_ones_format():
    data = {"ones": [0, 3, 5], "len": 7}
    result = decode_rle(data)
    assert result == [1, 0, 0, 1, 0, 1, 0]


def test_rle_none_handling():
    values = [None, None, 5]
    encoded = rle_encode(values)
    decoded = decode_rle(encoded)
    assert decoded == [0, 0, 5]


# ---------------------------------------------------------------------------
# get_values
# ---------------------------------------------------------------------------

def test_get_values_from_values_key():
    assert get_values({"values": [1, 2, 3]}) == [1, 2, 3]


def test_get_values_from_rle():
    assert get_values({"y": [1, {"v": 0, "r": 3}], "e": "rle"}) == [1, 0, 0, 0]


def test_get_values_from_single_v():
    assert get_values({"v": 42}) == [42]


def test_get_values_from_value():
    assert get_values({"value": 99}) == [99]


def test_get_values_empty():
    assert get_values({}) == []

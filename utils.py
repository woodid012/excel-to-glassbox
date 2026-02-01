"""
Shared utilities for the Excel scraper pipeline.

Centralizes functions that were previously duplicated across
excel_reader.py, recipe_extractor.py, matcher.py, and input_writer.py.
"""

import re
from typing import Any


def clean_value(val: Any) -> Any:
    """Clean cell value for output: round floats, strip strings."""
    if val is None:
        return None
    if isinstance(val, float):
        if val == int(val):
            return int(val)
        return round(val, 6)
    if isinstance(val, str):
        return val.strip()
    return val


def is_numeric(val: Any) -> bool:
    """Check if value is numeric (int or float, not bool)."""
    return isinstance(val, (int, float)) and not isinstance(val, bool)


def normalize(s: str) -> str:
    """Normalize a name for comparison: lowercase, strip non-alphanumeric."""
    return re.sub(r'[^a-z0-9 ]', '', s.lower()).strip()


def word_set(s: str) -> set:
    """Split a normalized name into a set of words."""
    return set(normalize(s).split())


def name_similarity(a: str, b: str) -> float:
    """Word-overlap similarity between two names."""
    wa = word_set(a)
    wb = word_set(b)
    if not wa or not wb:
        return 0.0
    return len(wa & wb) / max(len(wa), len(wb))


def decode_rle(data: Any) -> list:
    """Decode RLE/sparse encoded data to flat list."""
    if isinstance(data, list):
        result = []
        for item in data:
            if isinstance(item, dict) and "v" in item and "r" in item:
                result.extend([item["v"]] * item["r"])
            else:
                result.append(item)
        return result
    elif isinstance(data, dict):
        if "y" in data and data.get("e") == "rle":
            return decode_rle(data["y"])
        if "v" in data and "r" in data and "e" in data:
            return [data["v"]] * data["r"]
        if "ones" in data:
            length = data.get("len", max(data["ones"]) + 1 if data["ones"] else 0)
            result = [0] * length
            for idx in data["ones"]:
                if idx < length:
                    result[idx] = 1
            return result
    return data if isinstance(data, list) else [data]


def rle_encode(values: list) -> list | dict:
    """Run-length encode for compact storage."""
    if not values:
        return []
    values = [v if v is not None else 0 for v in values]

    first = values[0]
    if all(v == first for v in values):
        if len(values) > 2:
            return {"v": first, "r": len(values), "e": "rle"}
        return values

    encoded = []
    current_val = values[0]
    count = 1
    for val in values[1:]:
        if val == current_val:
            count += 1
        else:
            if count > 2:
                encoded.append({"v": current_val, "r": count})
            else:
                encoded.extend([current_val] * count)
            current_val = val
            count = 1
    if count > 2:
        encoded.append({"v": current_val, "r": count})
    else:
        encoded.extend([current_val] * count)

    if len(encoded) >= len(values) * 0.7:
        return values
    return {"y": encoded, "e": "rle"}


def get_values(item: dict) -> list:
    """Extract flat value list from either extraction or glassbox item."""
    if "values" in item:
        return list(item["values"])
    if "y" in item:
        return decode_rle(item["y"])
    if "v" in item:
        return [item["v"]]
    if "value" in item:
        return [item["value"]]
    return []

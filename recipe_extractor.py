"""
Layer 3: Deterministic Extractor
Applies a cached recipe to extract structured data from an Excel file.
No LLM calls - fast, cheap, repeatable.
"""

from datetime import datetime, timedelta

from utils import clean_value, is_numeric, rle_encode


def _excel_date_to_str(serial: float) -> str:
    """Convert Excel serial date to YYYY-MM-DD string."""
    if serial and isinstance(serial, (int, float)) and serial > 0:
        try:
            return (datetime(1899, 12, 30) + timedelta(days=serial)).strftime('%Y-%m-%d')
        except Exception:
            pass
    return str(serial)


def _excel_date_to_period(serial: float) -> str | None:
    """Convert Excel serial date to YYYY-MM string."""
    if serial and isinstance(serial, (int, float)) and serial > 0:
        try:
            return (datetime(1899, 12, 30) + timedelta(days=serial)).strftime('%Y-%m')
        except Exception:
            pass
    return None


def _col_letter(col: int) -> str:
    """Convert 0-indexed column number to Excel column letter(s). 0=A, 25=Z, 26=AA."""
    result = ""
    c = col
    while True:
        result = chr(65 + c % 26) + result
        c = c // 26 - 1
        if c < 0:
            break
    return result


def _cell_ref(sheet: str, row: int, col: int) -> str:
    """Build an Excel cell reference like 'Inputs!F28' (1-indexed row)."""
    return f"{sheet}!{_col_letter(col)}{row + 1}"


def _range_ref(sheet: str, row: int, col_start: int, col_end: int) -> str:
    """Build an Excel range reference like 'Ops!J55:QP55' (1-indexed row)."""
    return f"{sheet}!{_col_letter(col_start)}{row + 1}:{_col_letter(col_end)}{row + 1}"


def _has_timeseries_data(values: list) -> bool:
    return any(v != 0 and v is not None for v in values if is_numeric(v))


def _extract_row_timeseries(row: list, ts_start: int, max_periods: int | None) -> list:
    """Extract numeric timeseries values from a row starting at ts_start."""
    ts_values = []
    for v in row[ts_start:]:
        if v is None:
            ts_values.append(0)
        elif is_numeric(v):
            ts_values.append(clean_value(v))
        else:
            ts_values.append(0)
    if max_periods:
        ts_values = ts_values[:max_periods]
    return ts_values


def _make_unique_key(base_key: str, seen_names: set, row_index: int) -> str:
    """Generate a unique key, appending row number if base_key is already used."""
    if base_key in seen_names:
        return f"{base_key}|R{row_index + 1}"
    seen_names.add(base_key)
    return base_key


def _should_skip_row(row: list, sheet_recipe: dict) -> bool:
    """Check if a row should be skipped based on recipe skip rules."""
    skip_rules = sheet_recipe.get("skip_rules", [])
    label_col = sheet_recipe.get("label_col", 2)
    unit_col = sheet_recipe.get("unit_col", 3)
    value_col = sheet_recipe.get("value_col", 5)
    section_marker = sheet_recipe.get("section_marker", {})

    label = row[label_col] if len(row) > label_col else None
    unit = row[unit_col] if len(row) > unit_col else None
    value = row[value_col] if len(row) > value_col else None

    for rule in skip_rules:
        rule_type = rule.get("type")
        rule_value = rule.get("value", "")
        condition = rule.get("condition", "")

        if rule_type == "is_section_header":
            marker_col = section_marker.get("col", 0)
            marker_val = section_marker.get("value", "x")
            if len(row) > marker_col and str(row[marker_col]).strip().lower() == str(marker_val).lower():
                return True

        elif rule_type == "unit_equals":
            if unit and str(unit).lower() == rule_value.lower():
                return True

        elif rule_type == "label_contains":
            if label and isinstance(label, str) and rule_value.lower() in label.lower():
                if condition == "value_is_zero":
                    if value == 0 or value is None:
                        return True
                else:
                    return True

        elif rule_type == "label_starts_with":
            if label and isinstance(label, str) and label.strip().startswith(rule_value):
                return True

        elif rule_type == "no_numeric_value":
            if not is_numeric(value):
                return True

        elif rule_type == "all_zeros":
            # This is checked later for timeseries
            pass

    return False


def _get_section_name(row: list, sheet_recipe: dict) -> str | None:
    """Check if row is a section header and return section name."""
    section_marker = sheet_recipe.get("section_marker")
    if not section_marker:
        return None

    marker_col = section_marker.get("col", 0)
    marker_val = section_marker.get("value", "x")
    name_col = section_marker.get("name_col", 2)

    if len(row) > marker_col and str(row[marker_col]).strip().lower() == str(marker_val).lower():
        if len(row) > name_col and row[name_col]:
            return str(row[name_col]).strip()
    return None


def _categorize_input(name: str, unit: str, categories: dict) -> str:
    """Categorize an input row using recipe category rules."""
    name_lower = name.lower()
    unit_lower = str(unit).lower() if unit else ""

    for cat_key, cat_def in categories.items():
        # Check unit keywords first (more specific)
        for uk in cat_def.get("unit_keywords", []):
            if uk.lower() in unit_lower:
                return cat_key

        # Check name keywords
        for kw in cat_def.get("keywords", []):
            if kw.lower() in name_lower:
                return cat_key

    return "C"  # Default to Constants


def extract_timeline(raw_sheets: dict, recipe: dict) -> tuple[dict, list]:
    """Extract timeline info using recipe instructions.

    Returns:
        (timeline_dict, period_dates_list)
    """
    tl_recipe = recipe.get("timeline", {})
    source_sheet = tl_recipe.get("source_sheet", "Timing")
    date_row_label = tl_recipe.get("date_row_label", "Period start")
    data_start_col = tl_recipe.get("data_start_col", 9)

    # Find the timing sheet
    sheet_data = None
    for sheet in raw_sheets["sheets"]:
        if sheet["name"] == source_sheet:
            sheet_data = sheet["rows"]
            break

    if not sheet_data:
        return {}, []

    # Find label_col from sheet recipes
    for sr in recipe.get("sheets", []):
        if sr["name"] == source_sheet:
            label_col_idx = sr.get("label_col", 2)
            break
    else:
        label_col_idx = 2

    period_dates = []
    for row in sheet_data:
        if len(row) > label_col_idx and row[label_col_idx] == date_row_label:
            dates = []
            for v in row[data_start_col:]:
                if v and isinstance(v, (int, float)):
                    dates.append(v)
                    pd = _excel_date_to_period(v)
                    if pd:
                        period_dates.append(pd)

            if dates:
                start_date = _excel_date_to_str(dates[0])
                end_date = _excel_date_to_str(dates[-1])
                timeline = {
                    "startYear": int(start_date[:4]),
                    "startMonth": int(start_date[5:7]),
                    "endYear": int(end_date[:4]),
                    "endMonth": int(end_date[5:7]),
                    "periods": len(dates),
                }
                return timeline, period_dates

    return {}, []


def extract_annual_timeline(sheet_rows: list, sheet_recipe: dict) -> dict:
    """Extract annual timeline from header rows."""
    ts_start = sheet_recipe.get("timeseries_start_col", 9)
    ann_detect = sheet_recipe.get("annual_year_detection", {})
    scan_range = ann_detect.get("header_row_range", [0, 15])
    year_min = ann_detect.get("year_min", 2020)
    year_max = ann_detect.get("year_max", 2100)

    for row in sheet_rows[scan_range[0]:scan_range[1]]:
        if len(row) <= ts_start:
            continue
        year_vals = []
        for v in row[ts_start:]:
            if v and isinstance(v, (int, float)) and year_min <= v <= year_max:
                year_vals.append(int(v))
            elif v is None or v == '':
                continue
            else:
                break

        if len(year_vals) >= 5:
            return {
                "startYear": year_vals[0],
                "endYear": year_vals[-1],
                "periods": len(year_vals),
                "granularity": "annual",
            }
    return {}


def _expand_compact_recipe(recipe: dict) -> dict:
    """Expand a compact (v3) recipe into the full format used by the extractor."""
    if "defaults" not in recipe:
        return recipe  # Already full format

    defaults = recipe["defaults"]
    marker = defaults.get("marker", [0, "x", 1])
    cols = defaults.get("cols", [2, 3, 4, 5, 9])
    base_skip = defaults.get("skip", [])

    def _expand_skip_rule(s: str) -> dict:
        if s == "section_header":
            return {"type": "is_section_header"}
        if s == "spare_zero":
            return {"type": "label_contains", "value": "[spare]", "condition": "value_is_zero"}
        if s.startswith("unit:"):
            return {"type": "unit_equals", "value": s[5:]}
        if s.startswith("label:"):
            return {"type": "label_starts_with", "value": s[6:]}
        return {"type": s}

    full_sheets = []
    for sh in recipe.get("sheets", []):
        skip_rules = [_expand_skip_rule(s) for s in base_skip]
        for extra in sh.get("skip+", []):
            skip_rules.append(_expand_skip_rule(extra))

        entry = {
            "name": sh["name"],
            "role": sh["role"],
            "section_marker": {"col": marker[0], "value": marker[1], "name_col": marker[2]},
            "label_col": cols[0],
            "unit_col": cols[1],
            "sum_col": cols[2],
            "value_col": cols[3],
            "timeseries_start_col": cols[4],
            "skip_rules": skip_rules,
        }
        if len(cols) > 5:
            entry["alt_value_col"] = cols[5]
        if "annual" in sh:
            a = sh["annual"]
            entry["annual_year_detection"] = {
                "header_row_range": [a[0], a[1]],
                "year_min": a[2],
                "year_max": a[3],
            }
        full_sheets.append(entry)

    full_cats = {}
    for k, v in recipe.get("categories", {}).items():
        full_cats[k] = {
            "name": v.get("n", k),
            "keywords": v.get("kw", []),
            "unit_keywords": v.get("ukw", []),
        }

    tl = recipe.get("timeline", {})
    return {
        "file_fingerprint": recipe.get("fp", ""),
        "confidence": recipe.get("conf", 0.9),
        "timeline": {
            "source_sheet": tl.get("sheet", ""),
            "date_row_label": tl.get("row", ""),
            "data_start_col": tl.get("col", 9),
            "date_format": tl.get("fmt", "excel_serial"),
        },
        "sheets": full_sheets,
        "categories": full_cats,
        "constants": recipe.get("constants", []),
        "glassbox_map": recipe.get("glassbox_map", {}),
    }


# ---------------------------------------------------------------------------
# Per-sheet extraction functions (split from the former monolithic
# extract_with_recipe loop)
# ---------------------------------------------------------------------------

def _extract_annual_sheet(sheet_name: str, sheet_rows: list,
                          sheet_recipe: dict) -> tuple[dict, dict]:
    """Extract annual output rows from a sheet.

    Returns:
        (annual_timeline, annual_outputs_dict)
    """
    label_col = sheet_recipe.get("label_col", 2)
    unit_col = sheet_recipe.get("unit_col", 3)
    sum_col = sheet_recipe.get("sum_col", 4)
    ts_start = sheet_recipe.get("timeseries_start_col", 9)

    annual_timeline = extract_annual_timeline(sheet_rows, sheet_recipe)
    ann_periods = annual_timeline.get("periods")

    current_section = "general"
    seen_names: set = set()
    annual_outputs: dict = {}

    for i, row in enumerate(sheet_rows):
        sec = _get_section_name(row, sheet_recipe)
        if sec:
            current_section = sec
            continue

        if _should_skip_row(row, sheet_recipe):
            continue

        label = row[label_col] if len(row) > label_col else None
        if not label or not isinstance(label, str):
            continue

        ts_values = _extract_row_timeseries(row, ts_start, ann_periods)
        if not _has_timeseries_data(ts_values):
            continue

        sum_val = row[sum_col] if len(row) > sum_col and is_numeric(row[sum_col]) else None
        base_key = f"{sheet_name}|{current_section}|{label.strip()}"
        key = _make_unique_key(base_key, seen_names, i)

        annual_outputs[key] = {
            "name": label.strip(),
            "unit": row[unit_col] if len(row) > unit_col else None,
            "sum": clean_value(sum_val),
            "values": ts_values,
            "row": i + 1,
            "type": "annual",
            "granularity": "annual",
            "is_output": True,
        }

    return annual_timeline, annual_outputs


def _extract_input_sheet(sheet_name: str, sheet_rows: list,
                         sheet_recipe: dict, num_periods: int) -> dict:
    """Extract input rows (static values and timeseries) from a sheet.

    Returns:
        inputs dict for this sheet
    """
    label_col = sheet_recipe.get("label_col", 2)
    unit_col = sheet_recipe.get("unit_col", 3)
    sum_col = sheet_recipe.get("sum_col", 4)
    value_col = sheet_recipe.get("value_col", 5)
    ts_start = sheet_recipe.get("timeseries_start_col", 9)
    alt_value_col = sheet_recipe.get("alt_value_col")

    current_section = "general"
    seen_names: set = set()
    inputs: dict = {}

    for i, row in enumerate(sheet_rows):
        sec = _get_section_name(row, sheet_recipe)
        if sec:
            current_section = sec
            continue

        if _should_skip_row(row, sheet_recipe):
            continue

        label = row[label_col] if len(row) > label_col else None
        if not label or not isinstance(label, str):
            continue

        # Try static input first
        value = row[value_col] if len(row) > value_col else None
        if not is_numeric(value) and alt_value_col is not None:
            alt_value = row[alt_value_col] if len(row) > alt_value_col else None
            if is_numeric(alt_value):
                value = alt_value

        if is_numeric(value):
            if '[spare]' in label.lower() and value == 0:
                continue

            base_key = f"{sheet_name}|{current_section}|{label.strip()}"
            key = _make_unique_key(base_key, seen_names, i)

            entry = {
                "name": label.strip(),
                "unit": row[unit_col] if len(row) > unit_col else None,
                "value": clean_value(value),
                "row": i + 1,
                "type": "static",
                "cell_ref": _cell_ref(sheet_name, i, value_col),
            }

            # Also capture timeseries if present alongside static value
            if len(row) > ts_start:
                ts_values = _extract_row_timeseries(row, ts_start, num_periods)
                if _has_timeseries_data(ts_values):
                    entry["values"] = ts_values
                    entry["alt_value"] = clean_value(value)
                    entry["type"] = "timeseries"
                    entry["cell_ref"] = _range_ref(sheet_name, i, ts_start, ts_start + len(ts_values) - 1)

            inputs[key] = entry
            continue

        # Also try timeseries for input sheets
        if len(row) > ts_start:
            ts_values = _extract_row_timeseries(row, ts_start, num_periods)
            if _has_timeseries_data(ts_values):
                sum_val = row[sum_col] if len(row) > sum_col and is_numeric(row[sum_col]) else None
                base_key = f"{sheet_name}|{current_section}|{label.strip()}"
                key = _make_unique_key(base_key, seen_names, i)

                inputs[key] = {
                    "name": label.strip(),
                    "unit": row[unit_col] if len(row) > unit_col else None,
                    "sum": clean_value(sum_val),
                    "values": ts_values,
                    "row": i + 1,
                    "type": "timeseries",
                    "cell_ref": _range_ref(sheet_name, i, ts_start, ts_start + len(ts_values) - 1),
                }

    return inputs


def _extract_calc_sheet(sheet_name: str, sheet_rows: list,
                        sheet_recipe: dict, num_periods: int,
                        role: str) -> dict:
    """Extract calculation/output timeseries rows from a sheet.

    Returns:
        calculations dict for this sheet
    """
    label_col = sheet_recipe.get("label_col", 2)
    unit_col = sheet_recipe.get("unit_col", 3)
    sum_col = sheet_recipe.get("sum_col", 4)
    ts_start = sheet_recipe.get("timeseries_start_col", 9)

    current_section = "general"
    seen_names: set = set()
    calculations: dict = {}

    for i, row in enumerate(sheet_rows):
        sec = _get_section_name(row, sheet_recipe)
        if sec:
            current_section = sec
            continue

        if _should_skip_row(row, sheet_recipe):
            continue

        label = row[label_col] if len(row) > label_col else None
        if not label or not isinstance(label, str):
            continue

        if len(row) <= ts_start:
            continue

        # Skip description rows
        if 'This section' in label or label.startswith('['):
            continue

        ts_values = _extract_row_timeseries(row, ts_start, num_periods)
        if not _has_timeseries_data(ts_values):
            continue

        sum_val = row[sum_col] if len(row) > sum_col and is_numeric(row[sum_col]) else None
        base_key = f"{sheet_name}|{current_section}|{label.strip()}"
        key = _make_unique_key(base_key, seen_names, i)

        row_data = {
            "name": label.strip(),
            "unit": row[unit_col] if len(row) > unit_col else None,
            "sum": clean_value(sum_val),
            "values": ts_values,
            "row": i + 1,
            "type": "timeseries",
            "cell_ref": _range_ref(sheet_name, i, ts_start, ts_start + len(ts_values) - 1),
        }

        if role == "output":
            row_data["is_output"] = True

        calculations[key] = row_data

    return calculations


def _extract_constants(recipe: dict, sheets_by_name: dict, inputs: dict):
    """Extract single-cell constants and add to inputs dict (mutates inputs)."""
    for const in recipe.get("constants", []):
        sheet_name_c = const["sheet"]
        if sheet_name_c not in sheets_by_name:
            continue
        row_idx = const["row"]
        col_idx = const["col"]
        rows_c = sheets_by_name[sheet_name_c]
        if row_idx < len(rows_c) and col_idx < len(rows_c[row_idx]):
            val = rows_c[row_idx][col_idx]
            if is_numeric(val):
                key = f"{sheet_name_c}|_constants|{const['name']}"
                inputs[key] = {
                    "name": const["name"],
                    "unit": const.get("unit"),
                    "value": clean_value(val),
                    "row": row_idx + 1,
                    "type": "static",
                    "cell_ref": _cell_ref(sheet_name_c, row_idx, col_idx),
                }


# ---------------------------------------------------------------------------
# Main extraction orchestrator
# ---------------------------------------------------------------------------

def extract_with_recipe(raw_data: dict, recipe: dict) -> dict:
    """Apply extraction recipe to get structured output.

    Args:
        raw_data: Output from read_excel_raw() - full sheet data
        recipe: Extraction recipe from schema_discoverer

    Returns:
        Structured data with inputs, calculations, timeline, and annual outputs
    """
    recipe = _expand_compact_recipe(recipe)
    sheets_by_name = {s["name"]: s["rows"] for s in raw_data["sheets"]}
    timeline, period_dates = extract_timeline(raw_data, recipe)
    num_periods = timeline.get("periods", 0)

    inputs = {}
    calculations = {}
    annual_outputs = {}
    annual_timeline = {}

    for sheet_recipe in recipe.get("sheets", []):
        sheet_name = sheet_recipe["name"]
        if sheet_name not in sheets_by_name:
            continue

        sheet_rows = sheets_by_name[sheet_name]
        role = sheet_recipe.get("role", "calculation")

        if role == "annual_output":
            annual_timeline, ann_out = _extract_annual_sheet(
                sheet_name, sheet_rows, sheet_recipe)
            annual_outputs.update(ann_out)
        elif role == "input":
            inputs.update(_extract_input_sheet(
                sheet_name, sheet_rows, sheet_recipe, num_periods))
        else:
            calculations.update(_extract_calc_sheet(
                sheet_name, sheet_rows, sheet_recipe, num_periods, role))

    _extract_constants(recipe, sheets_by_name, inputs)

    result = {
        "source": raw_data["filename"],
        "extracted_at": datetime.now().isoformat(),
        "timeline": timeline,
        "inputs": inputs,
        "calculations": calculations,
    }

    if annual_outputs:
        result["annual_timeline"] = annual_timeline
        result["annual_outputs"] = annual_outputs

    return result


def to_glassbox_format(data: dict, categories: dict) -> dict:
    """Convert extracted data to glassbox-compatible compact format.

    Args:
        data: Output from extract_with_recipe()
        categories: Category definitions from recipe
    """
    categorized = {k: [] for k in categories}
    categorized.setdefault("C", [])  # Ensure Constants exists

    for key, row_data in data.get("inputs", {}).items():
        name = row_data["name"]
        unit = row_data.get("unit", "")
        cat = _categorize_input(name, unit, categories)
        if cat not in categorized:
            cat = "C"
        categorized[cat].append((key, row_data))

    # Build input dict with IDs
    inputs_out = {}
    for cat, items in categorized.items():
        for i, (key, row_data) in enumerate(items, 1):
            cat_id = f"{cat}{i}"
            if row_data.get("type") == "static":
                inputs_out[cat_id] = {
                    "n": row_data["name"],
                    "v": row_data["value"],
                    "u": row_data.get("unit"),
                    "src": key,
                }
            else:
                inputs_out[cat_id] = {
                    "n": row_data["name"],
                    "y": rle_encode(row_data.get("values", [])),
                    "u": row_data.get("unit"),
                    "src": key,
                }

    # Calculations
    calcs_out = {}
    for i, (key, row_data) in enumerate(data.get("calculations", {}).items(), 1):
        cat_id = f"R{i}"
        calcs_out[cat_id] = {
            "n": row_data["name"],
            "y": rle_encode(row_data.get("values", [])),
            "sum": row_data.get("sum"),
            "src": key,
            "out": row_data.get("is_output", False),
        }

    result = {
        "v": 1,
        "t": datetime.now().isoformat(),
        "source": data.get("source", ""),
        "timeline": data.get("timeline", {}),
        "inputs": inputs_out,
        "calculations": calcs_out,
    }

    if data.get("annual_outputs"):
        annual_out = {}
        for i, (key, row_data) in enumerate(data["annual_outputs"].items(), 1):
            cat_id = f"A{i}"
            annual_out[cat_id] = {
                "n": row_data["name"],
                "y": rle_encode(row_data.get("values", [])),
                "sum": row_data.get("sum"),
                "src": key,
                "out": True,
            }
        result["annual_timeline"] = data.get("annual_timeline", {})
        result["annual_outputs"] = annual_out

    return result

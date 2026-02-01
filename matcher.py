"""
Dynamic Excel-to-Glassbox Matcher

Matches extraction output against glassbox debug exports using:
  1. Name similarity (word overlap)
  2. Value correlation (timeseries comparison with timeline offset)
  3. Structural hints (category prefix, unit similarity)

Optionally loads model-inputs.json (glassbox input definitions) to match
against input-level values (constants, base rates, sparse CAPEX) instead
of only expanded debug timeseries.

Caches matches for faster subsequent runs, re-validates on each run.
"""

import json
import re
from datetime import datetime
from pathlib import Path
from typing import Any

from utils import (
    normalize, word_set, name_similarity,
    decode_rle, get_values,
)

# ---------------------------------------------------------------------------
# Scoring weights — how each signal contributes to the overall match score
# ---------------------------------------------------------------------------
W_NAME = 0.28       # Name similarity
W_VALUE = 0.47      # Value correlation
W_CATEGORY = 0.10   # Category prefix alignment
W_ROLE = 0.15       # Input/calc role agreement

# Input-level matching (model-inputs.json) uses different weights
W_INPUT_NAME = 0.35
W_INPUT_VALUE = 0.65

# ---------------------------------------------------------------------------
# Thresholds
# ---------------------------------------------------------------------------
MIN_MATCH_SCORE = 0.35        # Minimum total score to accept a match
MIN_VALUE_CORRELATION = 0.15  # Minimum value correlation to accept
MIN_NAME_SIMILARITY = 0.40    # Minimum name similarity to consider a candidate
CACHE_INVALIDATION = 0.50     # Below this, invalidate a cached match
SEED_MIN_CORRELATION = 0.15   # Minimum correlation for write-recipe seeded matches

# Input-level matching thresholds
MIN_INPUT_NAME_SIM = 0.30
MIN_INPUT_SCORE = 0.35
MIN_INPUT_VALUE = 0.10

# ---------------------------------------------------------------------------
# Status classification thresholds (value correlation -> status label)
# ---------------------------------------------------------------------------
STATUS_EXACT = 0.99   # >= 99% = "exact"
STATUS_GOOD = 0.90    # >= 90% = "good"
STATUS_PARTIAL = 0.50 # >= 50% = "partial"
                       # < 50%  = "mismatch"

# Penalty multipliers
PENALTY_TYPE_MISMATCH = 0.5   # C-prefix matching timeseries, or S/V/L matching static
PENALTY_PERCENT_CAPEX = 0.7   # % unit Excel item matching V-prefix GB item

# ---------------------------------------------------------------------------
# Directories
# ---------------------------------------------------------------------------
MAPPINGS_DIR = Path(__file__).parent / "mappings"
MAPPINGS_DIR.mkdir(exist_ok=True)

TEMPLATES_DIR = Path(__file__).parent / "templates"


def _classify_status(val_corr: float) -> str:
    """Map a value correlation to a status label."""
    if val_corr >= STATUS_EXACT:
        return "exact"
    if val_corr >= STATUS_GOOD:
        return "good"
    if val_corr >= STATUS_PARTIAL:
        return "partial"
    return "mismatch"


def _sparse_correlation(ex_vals: list, gb_vals: list,
                         candidates: list) -> tuple[float, bool, float, bool]:
    """Compare a constant series against a sparse/periodic series.

    Checks if:
    1. One side is constant (all same non-zero value)
    2. The other side's non-zero values match that constant
    3. The non-zero values occur at regular intervals (periodic pattern)

    Returns (match_fraction, sign_flipped, scale, annual_agg) or (0, False, 1.0, False).
    """
    min_len = min(len(ex_vals), len(gb_vals))
    if min_len < 3:
        return 0.0, False, 1.0, False

    def _to_numeric(v):
        return v if isinstance(v, (int, float)) else 0

    def _check_sparse(const_vals, sparse_vals, negate=False, scale=1.0):
        """Check if sparse_vals' non-zeros match const_vals' constant value."""
        const_nz = [_to_numeric(v) for v in const_vals if abs(_to_numeric(v)) > 1e-4]
        sparse_nz_indices = [i for i in range(min_len)
                             if abs(_to_numeric(sparse_vals[i])) > 1e-4]

        if not const_nz or not sparse_nz_indices:
            return 0.0

        # Check constant side is actually constant
        ref = const_nz[0]
        if not all(abs(v - ref) < abs(ref) * 0.01 + 1e-6 for v in const_nz):
            return 0.0

        # Check sparse non-zero values match the constant
        matching_nz = 0
        for i in sparse_nz_indices:
            sv = _to_numeric(sparse_vals[i])
            if negate:
                sv = -sv
            sv *= scale
            if abs(ref) > 1e-4 and abs(sv - ref) / abs(ref) <= 0.02:
                matching_nz += 1

        if len(sparse_nz_indices) == 0:
            return 0.0

        nz_match_rate = matching_nz / len(sparse_nz_indices)
        if nz_match_rate < 0.8:
            return 0.0

        # Check periodicity of sparse occurrences
        if len(sparse_nz_indices) >= 3:
            gaps = [sparse_nz_indices[i+1] - sparse_nz_indices[i]
                    for i in range(len(sparse_nz_indices) - 1)]
            if gaps:
                common_gap = max(set(gaps), key=gaps.count)
                periodic_count = sum(1 for g in gaps if g == common_gap)
                periodicity = periodic_count / len(gaps)
            else:
                periodicity = 0
        else:
            periodicity = 0.5  # too few points to judge

        return nz_match_rate * 0.6 + periodicity * 0.4

    best = 0.0
    best_flip = False
    best_scale = 1.0

    for negate, scale in candidates:
        score1 = _check_sparse(ex_vals, gb_vals, negate=negate, scale=scale)
        score2 = _check_sparse(gb_vals, ex_vals, negate=negate, scale=1.0/scale if scale != 0 else 1.0)
        score = max(score1, score2)
        if score > best:
            best = score
            best_flip = negate
            best_scale = scale

    return best, best_flip, best_scale, False


def _annual_aggregation(ex_vals: list, gb_vals: list, min_len: int,
                         candidates: list,
                         tolerance: float = 0.01) -> tuple[float, bool, float, bool]:
    """Compare two timeseries by summing into 12-month buckets.

    Handles the case where both sides have the same annual total but distribute
    it differently across months (e.g. actual days-in-month vs uniform spread).
    """
    n_years = min_len // 12
    if n_years < 2:
        return 0.0, False, 1.0, False

    def _to_num(v):
        return v if isinstance(v, (int, float)) else 0

    ex_annual = [sum(_to_num(ex_vals[y * 12 + m]) for m in range(12))
                 for y in range(n_years)]
    gb_annual = [sum(_to_num(gb_vals[y * 12 + m]) for m in range(12))
                 for y in range(n_years)]

    best_count = 0
    best_flip = False
    best_scale = 1.0

    for negate, scale in candidates:
        matches = 0
        for i in range(n_years):
            ev = ex_annual[i]
            gv = -gb_annual[i] if negate else gb_annual[i]
            gv *= scale
            if abs(ev) < 1e-4 and abs(gv) < 1e-4:
                matches += 1
            elif abs(ev) > 1e-4 and abs(ev - gv) / abs(ev) <= tolerance:
                matches += 1
        if matches > best_count:
            best_count = matches
            best_flip = negate
            best_scale = scale

    return best_count / n_years, best_flip, best_scale, True


def _value_correlation(ex_vals: list, gb_vals: list, offset: int = 0,
                        tolerance: float = 0.01,
                        extra_scales: list | None = None) -> tuple[float, bool, float, bool]:
    """Compare two value series, returning (match_fraction, sign_flipped, scale, annual_agg).

    Tries sign-flip and percentage/decimal scaling (x100, x1/100), returns best.
    extra_scales: additional scale factors to try (e.g. [30] for months<->days).
    annual_agg is True when the match was achieved via annual aggregation fallback.
    """
    extra_scales = extra_scales or []
    if offset > 0 and len(ex_vals) > offset:
        ex_vals = ex_vals[offset:]

    # For static (single value) vs timeseries, expand the single value
    if len(ex_vals) == 1 and len(gb_vals) > 1:
        ex_vals = ex_vals * len(gb_vals)
    elif len(gb_vals) == 1 and len(ex_vals) > 1:
        gb_vals = gb_vals * len(ex_vals)

    min_len = min(len(ex_vals), len(gb_vals))
    if min_len == 0:
        return 0.0, False, 1.0, False

    def _count_matches(vals_a, vals_b, negate_b=False, scale_b=1.0):
        matches = 0
        for i in range(min_len):
            ev = vals_a[i] if isinstance(vals_a[i], (int, float)) else 0
            gv = vals_b[i] if isinstance(vals_b[i], (int, float)) else 0
            if negate_b:
                gv = -gv
            gv *= scale_b
            if abs(ev) < 1e-4 and abs(gv) < 1e-4:
                matches += 1
            elif abs(ev) > 1e-4 and abs(ev - gv) / abs(ev) <= tolerance:
                matches += 1
        return matches

    # Build candidate scale list: normal, sign-flip, percentage transforms
    candidates = [
        (False, 1.0),
        (True,  1.0),
        (False, 0.01),
        (True,  0.01),
        (False, 100.0),
        (True,  100.0),
    ]
    for extra in extra_scales:
        candidates.append((False, extra))
        candidates.append((True,  extra))
        inv = 1.0 / extra if extra != 0 else 1.0
        candidates.append((False, inv))
        candidates.append((True,  inv))

    best_count = 0
    best_flipped = False
    best_scale = 1.0

    for negate, scale in candidates:
        count = _count_matches(ex_vals, gb_vals, negate_b=negate, scale_b=scale)
        if count > best_count:
            best_count = count
            best_flipped = negate
            best_scale = scale

    best_pct = best_count / min_len

    # Sparse/periodic fallback
    if best_pct < 0.9:
        sparse_pct, s_flip, s_scale, _ = _sparse_correlation(ex_vals, gb_vals, candidates)
        if sparse_pct > best_pct:
            return sparse_pct, s_flip, s_scale, False

    # Annual aggregation fallback
    if best_pct < 0.95 and min_len >= 24:
        agg_pct, agg_flip, agg_scale, agg_flag = _annual_aggregation(
            ex_vals, gb_vals, min_len, candidates, tolerance=0.05
        )
        if agg_pct > best_pct:
            return agg_pct, agg_flip, agg_scale, agg_flag and agg_pct >= 0.9

    return best_pct, best_flipped, best_scale, False


def _category_match(gb_key: str, excel_key: str) -> float:
    """Check if glassbox key category aligns with excel sheet/section."""
    prefix = re.match(r'^([A-Z]+)', gb_key)
    if not prefix:
        return 0.0
    cat = prefix.group(1)
    ex_lower = excel_key.lower()

    hints = {
        "F": ["flag", "timing", "construction", "operations"],
        "C": ["capacity", "constant", "tax", "working capital", "depreciation"],
        "V": ["capex", "capital", "epc", "construction", "development", "market", "price",
               "interest rate", "performance", "maintenance"],
        "S": ["opex", "fixed cost", "o&m", "insurance", "lease"],
        "I": ["cpi", "index", "escalat", "inflation"],
        "R": [],
        "L": ["stock", "arb", "fcas", "bbsw", "availability"],
    }

    for kw in hints.get(cat, []):
        if kw in ex_lower:
            return 1.0
    return 0.0


def _load_gb_inputs(inputs_path: str | Path) -> dict:
    """Load model-inputs.json and parse inputGlass entries into matchable format.

    Returns dict with:
        - 'entries': list of parsed input items with comparable values
        - 'groups': dict of group id -> group info (for period counts)
        - 'config': timeline config
        - 'raw': the full original JSON (for write-back)
    """
    with open(inputs_path) as f:
        raw = json.load(f)

    groups = {}
    for g in raw.get("inputGlassGroups", []):
        groups[g["id"]] = g

    entries = []
    for item in raw.get("inputGlass", []):
        # Support both old format (mode) and new format (entryMode)
        mode = item.get("mode", "") or item.get("entryMode", "")
        entry = {
            "id": item["id"],
            "groupId": item.get("groupId"),
            "inputId": item.get("inputId", ""),
            "name": item.get("name", ""),
            "mode": mode,
            "unit": item.get("unit", ""),
            "raw": item,
        }

        if mode == "constant":
            entry["match_value"] = item.get("value")
            entry["match_type"] = "static"
        elif mode == "series":
            entry["match_value"] = item.get("value")
            entry["match_type"] = "static"
            entry["escalation"] = item.get("escalation")
            entry["timePeriod"] = item.get("timePeriod")
        elif mode == "values":
            sparse = item.get("values", {})
            group = groups.get(item.get("groupId"), {})
            periods = group.get("periods", 0)
            if sparse and isinstance(sparse, dict) and periods > 0:
                expanded = [0.0] * periods
                for k, v in sparse.items():
                    idx = int(k)
                    if idx < periods:
                        expanded[idx] = v
                entry["match_values"] = expanded
                entry["match_type"] = "timeseries"
            elif sparse and isinstance(sparse, dict):
                max_idx = max(int(k) for k in sparse) + 1
                expanded = [0.0] * max_idx
                for k, v in sparse.items():
                    expanded[int(k)] = v
                entry["match_values"] = expanded
                entry["match_type"] = "timeseries"
            else:
                if item.get("value") is not None:
                    entry["match_value"] = item.get("value")
                    entry["match_type"] = "static"
                else:
                    entry["match_values"] = []
                    entry["match_type"] = "timeseries"
            entry["total"] = item.get("total")
        else:
            entry["match_type"] = "unknown"

        entries.append(entry)

    return {
        "entries": entries,
        "groups": groups,
        "config": raw.get("config", {}),
        "raw": raw,
    }


def _build_debug_input_bridge(gb_debug: dict, model_inputs: dict) -> dict:
    """Map debug keys to model-input entries via exact name matching.

    Debug items have key like "C1.1" with field "n" = "Capacity (MW)".
    Model-inputs have "id": 100 with field "name" = "Capacity (MW)".

    Returns dict: debug_key -> {input_id, inputId, name, mode, unit, group_id}
    """
    mi_by_name: dict[str, list[dict]] = {}
    for item in model_inputs.get("inputGlass", []):
        key = item.get("name", "").lower().strip()
        if key:
            mi_by_name.setdefault(key, []).append(item)

    bridge = {}
    for section in ("inputs", "calculations"):
        for db_key, db_item in gb_debug.get(section, {}).items():
            db_name = db_item.get("n", "").lower().strip()
            if db_name in mi_by_name:
                mi_item = mi_by_name[db_name][0]
                mode = mi_item.get("mode", "") or mi_item.get("entryMode", "")
                bridge[db_key] = {
                    "input_id": mi_item["id"],
                    "inputId": mi_item.get("inputId", ""),
                    "name": mi_item.get("name", ""),
                    "mode": mode,
                    "unit": mi_item.get("unit", ""),
                    "group_id": mi_item.get("groupId"),
                }
    return bridge


def _static_value_match(excel_value: float, gb_value: float,
                         tolerance: float = 0.01) -> tuple[float, float]:
    """Compare two static values with scale/percentage transforms.

    Returns (match_score, scale_used).
    match_score is 1.0 for exact, 0.0 for no match.
    """
    if gb_value is None or excel_value is None:
        return 0.0, 1.0

    candidates = [1.0, 0.01, 100.0]

    for scale in candidates:
        scaled_gb = gb_value * scale
        if abs(excel_value) < 1e-8 and abs(scaled_gb) < 1e-8:
            return 1.0, scale
        if abs(excel_value) > 1e-8 and abs(excel_value - scaled_gb) / abs(excel_value) <= tolerance:
            return 1.0, scale
        if abs(excel_value) > 1e-8 and abs(excel_value + scaled_gb) / abs(excel_value) <= tolerance:
            return 1.0, -scale

    return 0.0, 1.0


def _check_type_preference(gb_key: str, ex_type: str) -> bool:
    """Return True if the GB key prefix is compatible with the Excel item type."""
    if gb_key.startswith("C") and ex_type == "timeseries":
        return False
    if gb_key[:1] in ("S", "V", "L") and ex_type == "static":
        return False
    return True


class GlassboxMatcher:
    def __init__(self, mappings_dir: str | Path | None = None):
        self.mappings_dir = Path(mappings_dir) if mappings_dir else MAPPINGS_DIR
        self.mappings_dir.mkdir(exist_ok=True)

    def _cache_path(self, fingerprint: str) -> Path:
        return self.mappings_dir / f"{fingerprint}_matches.json"

    def _load_cache(self, fingerprint: str) -> dict | None:
        path = self._cache_path(fingerprint)
        if path.exists():
            with open(path) as f:
                return json.load(f)
        return None

    def _save_cache(self, fingerprint: str, cache: dict):
        with open(self._cache_path(fingerprint), "w") as f:
            json.dump(cache, f, indent=2)

    # -------------------------------------------------------------------
    # Phase 1: Validate cached matches
    # -------------------------------------------------------------------
    def _validate_cached_matches(self, gb_all: dict, ex_all: dict,
                                  offset: int, extra_scales: list,
                                  cached_matches: dict) -> tuple[dict, list]:
        """Re-validate cached matches; drop those below threshold or with type mismatch.

        Returns (validated, invalidated_keys).
        """
        validated = {}
        invalidated = []
        for gb_key, match_info in cached_matches.items():
            excel_key = match_info.get("excel_key", "")
            if gb_key not in gb_all or excel_key not in ex_all:
                invalidated.append(gb_key)
                continue

            ex_type = ex_all[excel_key].get("type", "")
            if not _check_type_preference(gb_key, ex_type):
                invalidated.append(gb_key)
                continue

            corr, flipped, scale, ann_agg = _value_correlation(
                get_values(ex_all[excel_key]),
                get_values(gb_all[gb_key]),
                offset=offset,
                extra_scales=extra_scales
            )
            if corr >= CACHE_INVALIDATION:
                entry = {
                    "excel_key": excel_key,
                    "confidence": round(corr, 3),
                    "method": match_info.get("method", "cached"),
                    "sign_flipped": flipped,
                    "scale": scale,
                    "annual_agg": ann_agg,
                    "last_validated": datetime.now().isoformat(),
                }
                # Preserve flags from original match
                if match_info.get("time_match"):
                    entry["time_match"] = True
                if match_info.get("index_offset"):
                    entry["index_offset"] = match_info["index_offset"]
                validated[gb_key] = entry
            else:
                invalidated.append(gb_key)

        return validated, invalidated

    # -------------------------------------------------------------------
    # Phase 1b: Seed matches from write recipe
    # -------------------------------------------------------------------
    def _seed_from_write_recipe(self, gb: dict, gb_all: dict, ex_all: dict,
                                 offset: int, extra_scales: list,
                                 write_recipe: dict | None,
                                 model_inputs_json: dict | None,
                                 gb_inputs_path: str | None,
                                 validated: dict) -> tuple[int, dict]:
        """Seed pre-confirmed matches from write recipe via the debug-to-model-inputs bridge.

        Returns (seeded_count, debug_bridge).
        """
        seeded_count = 0
        debug_bridge = {}

        if write_recipe and model_inputs_json:
            debug_bridge = _build_debug_input_bridge(gb, model_inputs_json)

            wr_by_input_id = {}
            for m in write_recipe.get("mappings", []):
                wr_by_input_id[m["input_id"]] = m

            input_id_to_dbkey = {}
            for db_key, bridge_info in debug_bridge.items():
                input_id_to_dbkey.setdefault(bridge_info["input_id"], []).append(db_key)

            for input_id, wr_mapping in wr_by_input_id.items():
                excel_key = wr_mapping.get("excel_key", "")
                if not excel_key or excel_key not in ex_all:
                    continue

                db_keys = input_id_to_dbkey.get(input_id, [])
                for db_key in db_keys:
                    if db_key in validated or db_key not in gb_all:
                        continue

                    ex_type = ex_all[excel_key].get("type", "")
                    if not _check_type_preference(db_key, ex_type):
                        continue

                    corr, flipped, scale, ann_agg = _value_correlation(
                        get_values(ex_all[excel_key]),
                        get_values(gb_all[db_key]),
                        offset=offset,
                        extra_scales=extra_scales
                    )
                    if corr >= SEED_MIN_CORRELATION:
                        validated[db_key] = {
                            "excel_key": excel_key,
                            "confidence": round(corr, 3),
                            "method": "seeded",
                            "sign_flipped": flipped,
                            "scale": scale,
                            "annual_agg": ann_agg,
                        }
                        seeded_count += 1

            if seeded_count:
                print(f"  Seeded {seeded_count} matches from write recipe")

        elif write_recipe and not model_inputs_json and gb_inputs_path:
            with open(gb_inputs_path) as f:
                model_inputs_json = json.load(f)
            debug_bridge = _build_debug_input_bridge(gb, model_inputs_json)

        return seeded_count, debug_bridge

    # -------------------------------------------------------------------
    # Phase 2: Auto-match unmatched items
    # -------------------------------------------------------------------
    def _auto_match_unmatched(self, gb_all: dict, ex_all: dict,
                               gb_calcs: set, ex_calcs: set,
                               offset: int, validated: dict,
                               aliases: dict, extra_scales: list,
                               time_aliases_set: set,
                               index_offset_range: int) -> dict:
        """Score and match remaining unmatched GB items.

        Mutates `validated` by adding new matches.
        Returns index_offset_hits dict (gb_key -> best delta for I-prefix items).
        """
        unmatched_gb = [k for k in gb_all if k not in validated]
        index_offset_hits = {}

        for gb_key in unmatched_gb:
            gb_item = gb_all[gb_key]
            gb_name = gb_item.get("n", "")
            gb_vals = get_values(gb_item)

            best_score = 0.0
            best_excel_key = None
            best_detail = {}
            best_offset_delta = 0

            # Check if any alias applies
            alias_excel_name = None
            alias_is_time = False
            gb_name_lower = gb_name.lower()
            for alias_from, alias_to in aliases.items():
                if alias_from.lower() in gb_name_lower:
                    alias_excel_name = alias_to.lower()
                    alias_is_time = alias_from.lower() in time_aliases_set
                    break
                if alias_to.lower() in gb_name_lower:
                    alias_excel_name = alias_from.lower()
                    alias_is_time = alias_from.lower() in time_aliases_set
                    break

            item_scales = extra_scales if alias_is_time else []

            is_index_item = bool(re.match(r'^I', gb_key))
            offsets_to_try = [0]
            if is_index_item and index_offset_range > 0:
                offsets_to_try = list(range(-index_offset_range, index_offset_range + 1))

            for ex_key, ex_item in ex_all.items():
                ex_name = ex_item.get("name", "")

                name_sim = name_similarity(ex_name, gb_name)

                # Also try section-qualified name (e.g. "Fixed costs Total")
                # Key format: Sheet|Section|RowLabel[|R###]
                key_parts = ex_key.split("|")
                if len(key_parts) >= 3:
                    section_name = key_parts[1]
                    qualified_name = f"{section_name} {ex_name}"
                    name_sim = max(name_sim, name_similarity(qualified_name, gb_name))

                alias_matched = False
                if alias_excel_name:
                    alias_sim = name_similarity(ex_name.lower(), alias_excel_name)
                    # Also try alias against section-qualified name
                    if len(key_parts) >= 3:
                        alias_sim = max(alias_sim, name_similarity(
                            f"{key_parts[1]} {ex_name}".lower(), alias_excel_name))
                    if alias_sim >= 0.4:
                        alias_matched = True
                        name_sim = max(name_sim, min(alias_sim + 0.1, 1.0))
                    else:
                        name_sim = max(name_sim, alias_sim)
                if name_sim < MIN_NAME_SIMILARITY:
                    continue

                ex_vals = get_values(ex_item)

                for delta in offsets_to_try:
                    trial_offset = offset + delta
                    val_corr, flipped, scale, ann_agg = _value_correlation(
                        ex_vals, gb_vals, offset=trial_offset, extra_scales=item_scales)
                    cat_score = _category_match(gb_key, ex_key)

                    gb_is_calc = gb_key in gb_calcs
                    ex_is_calc = ex_key in ex_calcs
                    if gb_is_calc == ex_is_calc:
                        role_score = 1.0
                    elif ex_is_calc and not gb_is_calc:
                        role_score = 0.3
                    else:
                        role_score = 0.2

                    score = (name_sim * W_NAME + val_corr * W_VALUE
                             + cat_score * W_CATEGORY + role_score * W_ROLE)

                    # Penalize % unit Excel items for V-prefix (capex) GB items
                    ex_unit = str(ex_item.get("unit", "") or "").strip().lower()
                    if ex_unit == "%" and gb_key.startswith("V"):
                        score *= PENALTY_PERCENT_CAPEX

                    # F-prefix items are flags (0/1) — penalize non-flag Excel rows
                    if gb_key.startswith("F"):
                        ex_unique = set(v for v in ex_vals if isinstance(v, (int, float)) and v != 0)
                        is_flag_like = ex_unique <= {1, 1.0} or len(ex_unique) == 0
                        if not is_flag_like:
                            score *= 0.1  # heavy penalty for non-flag candidates

                    # Enforce type preferences
                    ex_type = ex_item.get("type", "")
                    if not _check_type_preference(gb_key, ex_type):
                        score *= PENALTY_TYPE_MISMATCH

                    if score > best_score:
                        best_score = score
                        best_excel_key = ex_key
                        best_offset_delta = delta
                        best_detail = {
                            "name_sim": round(name_sim, 3),
                            "val_corr": round(val_corr, 3),
                            "cat_score": round(cat_score, 3),
                            "sign_flipped": flipped,
                            "scale": scale,
                            "annual_agg": ann_agg,
                        }

            if (best_excel_key and best_score >= MIN_MATCH_SCORE
                    and best_detail.get("val_corr", 0) >= MIN_VALUE_CORRELATION):
                match_entry = {
                    "excel_key": best_excel_key,
                    "confidence": round(best_score, 3),
                    "method": "auto",
                    "time_match": alias_is_time,
                    "last_validated": datetime.now().isoformat(),
                    **best_detail,
                }
                if best_offset_delta != 0:
                    match_entry["index_offset"] = best_offset_delta
                validated[gb_key] = match_entry

                if is_index_item:
                    index_offset_hits[gb_key] = best_offset_delta

        return index_offset_hits

    # -------------------------------------------------------------------
    # Report building
    # -------------------------------------------------------------------
    def _build_report(self, validated: dict, gb_all: dict, ex_all: dict,
                       gb_calcs: set, offset: int, extra_scales: list,
                       debug_bridge: dict, index_offset_hits: dict,
                       seeded_count: int, invalidated: list,
                       gb_inputs_data, input_matches_detail: list,
                       time_aliases_set: set) -> dict:
        """Build the final match report from validated matches."""
        final_unmatched_gb = [k for k in gb_all if k not in validated]
        matched_excel_keys = {m["excel_key"] for m in validated.values()}
        final_unmatched_ex = [k for k in ex_all if k not in matched_excel_keys]

        # Detect consistent index offset pattern
        index_offset_detected = None
        if index_offset_hits:
            from collections import Counter
            offset_counts = Counter(index_offset_hits.values())
            most_common_delta, count = offset_counts.most_common(1)[0]
            if count >= max(1, len(index_offset_hits) * 0.5):
                index_offset_detected = most_common_delta

        # Classify matches
        details = []
        for gb_key, match_info in sorted(validated.items()):
            excel_key = match_info["excel_key"]
            ex_item = ex_all.get(excel_key, {})
            gb_item = gb_all.get(gb_key, {})

            item_offset = offset + match_info.get("index_offset", 0)
            classify_scales = extra_scales if match_info.get("time_match") else []
            val_corr, flipped, scale, ann_agg = _value_correlation(
                get_values(ex_item), get_values(gb_item), offset=item_offset,
                extra_scales=classify_scales
            )

            status = _classify_status(val_corr)

            ex_type_raw = ex_item.get("type", "")
            excel_type = "array" if ex_type_raw == "timeseries" else "constant" if ex_type_raw == "static" else ""

            detail = {
                "gb_key": gb_key,
                "gb_name": gb_item.get("n", ""),
                "excel_key": excel_key,
                "excel_name": ex_item.get("name", ""),
                "excel_type": excel_type,
                "cell_ref": ex_item.get("cell_ref", ""),
                "match_pct": round(val_corr * 100, 1),
                "status": status,
                "confidence": match_info["confidence"],
                "method": match_info["method"],
            }
            if flipped:
                detail["sign_flipped"] = True
            if scale != 1.0:
                detail["scale"] = round(scale, 6)
            if ann_agg:
                detail["annual_agg"] = True
            if match_info.get("time_match"):
                detail["time_match"] = True
            if match_info.get("index_offset"):
                detail["index_offset"] = match_info["index_offset"]
            details.append(detail)

        exact = sum(1 for d in details if d["status"] == "exact")
        good = sum(1 for d in details if d["status"] == "good")
        partial = sum(1 for d in details if d["status"] == "partial")
        mismatch = sum(1 for d in details if d["status"] == "mismatch")

        # Tag with role
        for d in details:
            d["gb_role"] = "calc" if re.match(r'^R', d["gb_key"]) else "input"

        # Enrich with model-inputs context
        if debug_bridge:
            for d in details:
                bridge_info = debug_bridge.get(d["gb_key"])
                if bridge_info:
                    d["inputId"] = bridge_info["inputId"]
                    d["input_mode"] = bridge_info["mode"]
                    if bridge_info["unit"]:
                        d["input_unit"] = bridge_info["unit"]
                    d["input_group_id"] = bridge_info["group_id"]

        input_matches = [d for d in details if d["gb_role"] == "input"]
        calc_matches = [d for d in details if d["gb_role"] == "calc"]

        # Unmatched GB items
        unmatched_gb_list = []
        for k in sorted(final_unmatched_gb):
            role = "calc" if re.match(r'^R', k) else "input"
            entry = {"key": k, "name": gb_all[k].get("n", ""), "gb_role": role}
            bridge_info = debug_bridge.get(k)
            if bridge_info:
                entry["inputId"] = bridge_info["inputId"]
                entry["input_mode"] = bridge_info["mode"]
            unmatched_gb_list.append(entry)

        # Index offset summary
        index_offset_summary = None
        if index_offset_hits:
            index_offset_summary = {
                "items": {k: v for k, v in sorted(index_offset_hits.items())},
                "detected_shift": index_offset_detected,
            }

        report = {
            "summary": {
                "total_gb": len(gb_all),
                "total_excel": len(ex_all),
                "matched": len(validated),
                "exact": exact,
                "good": good,
                "partial": partial,
                "mismatch": mismatch,
                "unmatched_gb": len(final_unmatched_gb),
                "unmatched_excel": len(final_unmatched_ex),
                "from_cache": sum(1 for m in validated.values() if m["method"] == "cached"),
                "seeded": seeded_count,
                "invalidated": len(invalidated),
                "input_matched": len(input_matches),
                "calc_matched": len(calc_matches),
            },
            "timeline_offset": offset,
            "index_offset": index_offset_summary,
            "matches": {"inputs": input_matches, "calculations": calc_matches},
            "unmatched_gb": {
                "inputs": [u for u in unmatched_gb_list if u["gb_role"] == "input"],
                "calculations": [u for u in unmatched_gb_list if u["gb_role"] == "calc"],
            },
        }

        # Add input-level matches
        if input_matches_detail:
            report["input_matches"] = input_matches_detail
            report["summary"]["input_level_matched"] = len(input_matches_detail)
            report["summary"]["input_level_exact"] = sum(
                1 for m in input_matches_detail if m["status"] == "exact")
            report["summary"]["input_level_good"] = sum(
                1 for m in input_matches_detail if m["status"] == "good")

        return report

    # -------------------------------------------------------------------
    # Main orchestrator
    # -------------------------------------------------------------------
    def match(self, extraction: dict, glassbox_path: str,
              fingerprint: str | None = None,
              aliases: dict | None = None,
              extra_scales: list | None = None,
              time_aliases: list | None = None,
              index_offset_range: int = 0,
              gb_inputs_path: str | None = None,
              write_recipe: dict | None = None,
              model_inputs_json: dict | None = None) -> dict:
        """Match extraction output against glassbox debug export.

        Args:
            extraction: Output from extract_with_recipe()
            glassbox_path: Path to glassbox debug JSON
            fingerprint: Excel fingerprint for caching (optional)
            aliases: Dict mapping GB name fragments to Excel name fragments
            extra_scales: Additional scale factors to try during value correlation
            time_aliases: Alias keys that represent time-unit conversions
            index_offset_range: Max +/- offset to try for I-prefix items
            gb_inputs_path: Path to model-inputs.json for input-level matching
            write_recipe: Write recipe dict for seeding pre-confirmed matches
            model_inputs_json: Loaded model-inputs.json dict

        Returns:
            Match report dict with summary, matches, and unmapped keys
        """
        aliases = aliases or {}
        extra_scales = extra_scales or []
        time_aliases_set = set(a.lower() for a in (time_aliases or []))

        with open(glassbox_path) as f:
            gb = json.load(f)

        # Merge all glassbox items
        gb_all = {}
        gb_inputs = set()
        gb_calcs = set()
        for section in ("inputs", "calculations"):
            for k, v in gb.get(section, {}).items():
                gb_all[k] = v
                prefix = re.match(r'^([A-Z])', k)
                if prefix and prefix.group(1) == "R":
                    gb_calcs.add(k)
                else:
                    gb_inputs.add(k)

        # Merge all excel items
        ex_all = {}
        ex_inputs = set()
        ex_calcs = set()
        for k, v in extraction.get("inputs", {}).items():
            ex_all[k] = v
            ex_inputs.add(k)
        for k, v in extraction.get("calculations", {}).items():
            ex_all[k] = v
            ex_calcs.add(k)

        # Timeline offset
        gb_tl = gb.get("timeline", {})
        ex_tl = extraction.get("timeline", {})
        offset = ((gb_tl.get("startYear", 2027) * 12 + gb_tl.get("startMonth", 4))
                  - (ex_tl.get("startYear", 2026) * 12 + ex_tl.get("startMonth", 1)))

        # Phase 1: Validate cache
        cached = self._load_cache(fingerprint) if fingerprint else None
        cached_matches = cached.get("matches", {}) if cached else {}
        validated, invalidated = self._validate_cached_matches(
            gb_all, ex_all, offset, extra_scales, cached_matches)

        # Phase 1b: Seed from write recipe
        seeded_count, debug_bridge = self._seed_from_write_recipe(
            gb, gb_all, ex_all, offset, extra_scales,
            write_recipe, model_inputs_json, gb_inputs_path, validated)

        # Phase 2: Auto-match unmatched
        index_offset_hits = self._auto_match_unmatched(
            gb_all, ex_all, gb_calcs, ex_calcs, offset, validated,
            aliases, extra_scales, time_aliases_set, index_offset_range)

        # Phase 3: Input-level matching
        gb_inputs_data = None
        input_matches_detail = []
        if gb_inputs_path:
            gb_inputs_data = _load_gb_inputs(gb_inputs_path)
            input_matches_detail = self._match_inputs(
                extraction, gb_inputs_data, aliases, extra_scales, offset)

        # Build report
        report = self._build_report(
            validated, gb_all, ex_all, gb_calcs, offset, extra_scales,
            debug_bridge, index_offset_hits, seeded_count, invalidated,
            gb_inputs_data, input_matches_detail, time_aliases_set)

        # Save cache
        if fingerprint:
            cache = {
                "created_at": datetime.now().isoformat(),
                "excel_fingerprint": fingerprint,
                "timeline_offset": offset,
                "matches": validated,
                "unmatched_gb": [k for k in gb_all if k not in validated],
            }
            self._save_cache(fingerprint, cache)

        return report

    def _match_inputs(self, extraction: dict, gb_inputs_data: dict,
                       aliases: dict, extra_scales: list,
                       timeline_offset: int) -> list:
        """Match Excel extraction items against model-inputs.json entries.

        For each inputGlass entry:
          - constant/series mode: compare single value against Excel static values
          - values mode: compare sparse-expanded timeseries against Excel timeseries

        Returns list of match detail dicts.
        """
        entries = gb_inputs_data["entries"]
        groups = gb_inputs_data["groups"]

        ex_all = {}
        for k, v in extraction.get("inputs", {}).items():
            ex_all[k] = v
        for k, v in extraction.get("calculations", {}).items():
            ex_all[k] = v

        results = []
        matched_excel_keys = set()

        for entry in entries:
            name = entry["name"]
            mode = entry["mode"]
            match_type = entry.get("match_type", "unknown")

            best_score = 0.0
            best_excel_key = None
            best_detail = {}

            alias_excel_name = None
            name_lower = name.lower()
            for alias_from, alias_to in aliases.items():
                if alias_from.lower() in name_lower:
                    alias_excel_name = alias_to.lower()
                    break

            for ex_key, ex_item in ex_all.items():
                ex_name = ex_item.get("name", "")
                name_sim = name_similarity(ex_name, name)

                if alias_excel_name:
                    alias_sim = name_similarity(ex_name.lower(), alias_excel_name)
                    if alias_sim >= 0.4:
                        name_sim = max(name_sim, min(alias_sim + 0.1, 1.0))
                    else:
                        name_sim = max(name_sim, alias_sim)

                if name_sim < MIN_INPUT_NAME_SIM:
                    continue

                val_score = 0.0
                scale = 1.0

                if match_type == "static":
                    gb_val = entry.get("match_value")
                    ex_val = None

                    if ex_item.get("type") == "static":
                        ex_val = ex_item.get("value")
                    elif "value" in ex_item:
                        ex_val = ex_item.get("value")

                    if ex_val is None and "alt_value" in ex_item:
                        ex_val = ex_item.get("alt_value")

                    if ex_val is None:
                        ex_vals = get_values(ex_item)
                        if ex_vals:
                            nz = [v for v in ex_vals if isinstance(v, (int, float)) and abs(v) > 1e-8]
                            if nz:
                                ex_val = nz[0]

                    if gb_val is not None and ex_val is not None:
                        val_score, scale = _static_value_match(
                            float(ex_val), float(gb_val))

                elif match_type == "timeseries":
                    gb_vals = entry.get("match_values", [])
                    ex_vals = get_values(ex_item)
                    if gb_vals and ex_vals:
                        group = groups.get(entry.get("groupId"), {})
                        group_start_year = group.get("startYear", 0)
                        group_start_month = group.get("startMonth", 0)

                        ex_tl = extraction.get("timeline", {})
                        ex_start = ex_tl.get("startYear", 0) * 12 + ex_tl.get("startMonth", 0)
                        gb_group_start = group_start_year * 12 + group_start_month

                        group_offset = gb_group_start - ex_start
                        if group_offset < 0:
                            group_offset = 0

                        val_score_raw, _, scale_raw, _ = _value_correlation(
                            ex_vals, gb_vals, offset=group_offset,
                            extra_scales=extra_scales)
                        val_score = val_score_raw
                        scale = scale_raw

                score = name_sim * W_INPUT_NAME + val_score * W_INPUT_VALUE
                if score > best_score:
                    best_score = score
                    best_excel_key = ex_key
                    best_detail = {
                        "name_sim": round(name_sim, 3),
                        "val_score": round(val_score, 3),
                        "scale": scale,
                    }

            if best_excel_key and best_score >= MIN_INPUT_SCORE and best_detail.get("val_score", 0) >= MIN_INPUT_VALUE:
                val_score = best_detail["val_score"]
                status = _classify_status(val_score)

                result = {
                    "input_id": entry["id"],
                    "input_name": name,
                    "inputId": entry.get("inputId", ""),
                    "mode": mode,
                    "group_id": entry.get("groupId"),
                    "excel_key": best_excel_key,
                    "excel_name": ex_all[best_excel_key].get("name", ""),
                    "match_pct": round(val_score * 100, 1),
                    "status": status,
                    "confidence": round(best_score, 3),
                    "method": "input_match",
                }
                if best_detail.get("scale", 1.0) != 1.0:
                    result["scale"] = round(best_detail["scale"], 6)
                results.append(result)
                matched_excel_keys.add(best_excel_key)

        return results

    def match_specific_inputs(self, extraction: dict, gb_inputs_data: dict,
                               input_ids: list[int],
                               aliases: dict | None = None,
                               extra_scales: list | None = None,
                               timeline_offset: int = 0) -> list:
        """Match only a subset of inputGlass entries (by ID).

        Useful for incremental matching when new inputs are added.
        """
        id_set = set(input_ids)
        filtered_data = {
            "entries": [e for e in gb_inputs_data["entries"] if e["id"] in id_set],
            "groups": gb_inputs_data["groups"],
            "config": gb_inputs_data.get("config", {}),
            "raw": gb_inputs_data.get("raw", {}),
        }
        return self._match_inputs(
            extraction, filtered_data,
            aliases or {}, extra_scales or [], timeline_offset
        )


def find_latest_glassbox_debug(prefer_monthly: bool = True) -> str | None:
    """Find the latest glassbox debug file."""
    import glob

    data_dir = "C:/Projects/glassbox/data"
    if prefer_monthly:
        files = glob.glob(f"{data_dir}/debug-*-monthly-compact.json")
        if files:
            return max(files, key=lambda f: Path(f).stat().st_mtime)

    files = glob.glob(f"{data_dir}/debug-*-compact.json")
    if files:
        return max(files, key=lambda f: Path(f).stat().st_mtime)

    return None


def _flat_matches(report: dict) -> list:
    """Get flat list of all matches regardless of grouping format."""
    m = report["matches"]
    if isinstance(m, list):
        return m
    return m.get("inputs", []) + m.get("calculations", [])


def _flat_unmatched(report: dict) -> list:
    """Get flat list of all unmatched GB items regardless of grouping format."""
    u = report["unmatched_gb"]
    if isinstance(u, list):
        return u
    return u.get("inputs", []) + u.get("calculations", [])


def generate_html_report(report: dict, output_path: str | Path = "output/match-report.html"):
    """Generate a standalone HTML match report from the report data."""
    output_path = Path(output_path)
    output_path.parent.mkdir(exist_ok=True)

    # Flatten matches
    matches_section = report.get("matches", {})
    if isinstance(matches_section, dict):
        flat_matches = matches_section.get("inputs", []) + matches_section.get("calculations", [])
    else:
        flat_matches = matches_section

    for m in flat_matches:
        excel_key = m.get("excel_key", "")
        m["excel_tab"] = excel_key.split("|")[0] if "|" in excel_key else ""

    unmatched = _flat_unmatched(report)

    html_data = {
        "summary": report["summary"],
        "timeline_offset": report.get("timeline_offset", 0),
        "index_offset": report.get("index_offset"),
        "matches": flat_matches,
        "unmatched_gb": unmatched,
    }

    data_json = json.dumps(html_data, indent=2, default=str)

    # Load external template
    template_path = TEMPLATES_DIR / "match-report.html"
    with open(template_path, "r", encoding="utf-8") as f:
        html = f.read()
    html = html.replace("__DATA_JSON__", data_json)

    with open(output_path, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"HTML report saved: {output_path}")


def print_report(report: dict):
    """Print a human-readable match report."""
    s = report["summary"]
    print(f"\n{'='*65}")
    print("EXCEL <-> GLASSBOX MATCH REPORT")
    print(f"{'='*65}")
    print(f"Glassbox: {s['total_gb']} items  |  Excel: {s['total_excel']} items")
    print(f"Timeline offset: {report['timeline_offset']} months")
    print(f"\nMatched: {s['matched']}/{s['total_gb']} glassbox items")
    print(f"  Inputs:  {s.get('input_matched', '?')}")
    print(f"  Calcs:   {s.get('calc_matched', '?')}")
    print(f"  Exact (>=99%): {s['exact']}")
    print(f"  Good  (>=90%): {s['good']}")
    print(f"  Partial (>=50%): {s['partial']}")
    print(f"  Mismatch (<50%): {s['mismatch']}")
    if s.get("from_cache"):
        print(f"  From cache: {s['from_cache']}  (invalidated: {s['invalidated']})")
    print(f"  Unmatched GB: {s['unmatched_gb']}")

    idx_info = report.get("index_offset")
    if idx_info:
        items = idx_info.get("items", {})
        detected = idx_info.get("detected_shift")
        if items:
            print(f"\nIndex offset detection ({len(items)} I-items):")
            for k, delta in items.items():
                print(f"  {k}: {'+' if delta >= 0 else ''}{delta} months")
            if detected is not None and detected != 0:
                print(f"  >> Consistent shift detected: {'+' if detected >= 0 else ''}{detected} months")
            elif detected == 0:
                print(f"  >> No shift detected (aligned with global offset)")

    all_matches = _flat_matches(report)

    for role_label, role_val in [("INPUTS (C/V/S/L/F)", "input"), ("CALCULATIONS (R)", "calc")]:
        role_items = [d for d in all_matches if d.get("gb_role") == role_val]
        if not role_items:
            continue
        print(f"\n{'-'*65}")
        print(f"  {role_label}")
        print(f"{'-'*65}")
        for status_label, status_val in [("EXACT", "exact"), ("GOOD", "good"),
                                          ("PARTIAL", "partial"), ("MISMATCH", "mismatch")]:
            items = [d for d in role_items if d["status"] == status_val]
            if items:
                print(f"\n  {status_label}:")
                for d in items:
                    badges = ""
                    if d.get("sign_flipped"):
                        badges += " +/-"
                    if d.get("scale") and d["scale"] != 1.0:
                        sc = d["scale"]
                        if abs(sc - round(sc)) < 1e-6:
                            badges += f" x{int(round(sc))}"
                        elif abs(sc - 1/30) < 1e-6:
                            badges += " x1/30"
                        else:
                            badges += f" x{sc}"
                    if d.get("annual_agg"):
                        badges += " Syr"
                    if d.get("index_offset"):
                        io = d["index_offset"]
                        badges += f" idx{'+' if io >= 0 else ''}{io}"
                    print(f"    {d['gb_key']:8} {d['match_pct']:5.1f}%  "
                          f"{d['excel_name'][:40]:40} = {d['gb_name']}{badges}")

    all_unmatched = _flat_unmatched(report)
    if all_unmatched:
        for role_label, role_val in [("UNMATCHED INPUTS", "input"), ("UNMATCHED CALCS", "calc")]:
            items = [u for u in all_unmatched if u.get("gb_role") == role_val]
            if items:
                print(f"\n{role_label} ({len(items)}):")
                for item in items:
                    print(f"  {item['key']:8} {item['name']}")

    input_level = report.get("input_matches", [])
    if input_level:
        il_summary = report["summary"]
        print(f"\n{'='*65}")
        print("INPUT-LEVEL MATCHES (from model-inputs.json)")
        print(f"{'='*65}")
        print(f"Matched: {il_summary.get('input_level_matched', 0)} inputs")
        print(f"  Exact: {il_summary.get('input_level_exact', 0)}")
        print(f"  Good:  {il_summary.get('input_level_good', 0)}")

        for status_label, status_val in [("EXACT", "exact"), ("GOOD", "good"),
                                          ("PARTIAL", "partial"), ("MISMATCH", "mismatch")]:
            items = [d for d in input_level if d["status"] == status_val]
            if items:
                print(f"\n  {status_label}:")
                for d in items:
                    scale_note = ""
                    if d.get("scale") and d["scale"] != 1.0:
                        scale_note = f" x{d['scale']}"
                    print(f"    [{d['mode']:8}] {d['match_pct']:5.1f}%  "
                          f"{d['excel_name'][:35]:35} = {d['input_name']}{scale_note}")


def generate_review_prompt(report: dict, extraction: dict | None = None) -> str:
    """Generate a structured diagnostic of match problems for pasting into Claude Code.

    Groups problems into:
    - Mismatches (match_pct < 50): likely wrong Excel row matched
    - Partial matches (50-89%): something dragging the score down
    - Unmatched GB items: grouped by category
    - Near-misses: for unmatched items, the closest Excel candidate

    Args:
        report: Match report from GlassboxMatcher.match()
        extraction: Optional full extraction for near-miss detection

    Returns:
        Formatted review prompt string
    """
    summary = report.get("summary", {})
    all_matches = _flat_matches(report)
    all_unmatched = _flat_unmatched(report)

    mismatches = [m for m in all_matches if m.get("status") == "mismatch"]
    partials = [m for m in all_matches if m.get("status") == "partial"]

    lines = [
        f"MATCH REVIEW — {len(mismatches)} mismatches, {len(partials)} partial, "
        f"{len(all_unmatched)} unmatched",
        f"(Total: {summary.get('matched', 0)} matched / {summary.get('total_gb', 0)} GB items)",
        "",
    ]

    # --- Mismatches ---
    if mismatches:
        lines.append("## Mismatches (likely wrong Excel row matched)")
        lines.append("")
        for m in sorted(mismatches, key=lambda x: x.get("match_pct", 0)):
            gb_name = m.get("gb_name", "?")
            gb_key = m.get("gb_key", "?")
            excel_name = m.get("excel_name", "?")
            nsim = m.get("name_sim", name_similarity(gb_name, excel_name))
            mpct = m.get("match_pct", 0)
            lines.append(
                f'  GB "{gb_name}" ({gb_key}) -> Excel "{excel_name}" | '
                f"name_sim={nsim:.2f} match={mpct:.0f}%"
            )
            if nsim < 0.3:
                lines.append(f'    -> Suggestion: Add alias "{gb_name}" -> "<correct Excel name>"')
        lines.append("")

    # --- Partial matches ---
    if partials:
        lines.append("## Partial Matches (50-89% — check what's dragging score down)")
        lines.append("")
        for m in sorted(partials, key=lambda x: x.get("match_pct", 0)):
            gb_name = m.get("gb_name", "?")
            gb_key = m.get("gb_key", "?")
            excel_name = m.get("excel_name", "?")
            mpct = m.get("match_pct", 0)
            badges = []
            if m.get("sign_flipped"):
                badges.append("+/-")
            if m.get("scale") and m["scale"] != 1.0:
                badges.append(f"x{m['scale']}")
            if m.get("annual_agg"):
                badges.append("annual_agg")
            badge_str = f" [{', '.join(badges)}]" if badges else ""
            lines.append(
                f'  GB "{gb_name}" ({gb_key}) -> Excel "{excel_name}" | '
                f"match={mpct:.0f}%{badge_str}"
            )
        lines.append("")

    # --- Unmatched GB items by category ---
    if all_unmatched:
        # Group by category prefix
        by_category: dict[str, list] = {}
        for u in all_unmatched:
            key = u.get("key", "?")
            prefix_match = re.match(r'^([A-Z]+)', key)
            cat = prefix_match.group(1) if prefix_match else "?"
            by_category.setdefault(cat, []).append(u)

        cat_names = {
            "C": "Constants", "S": "OPEX", "V": "CAPEX", "F": "Flags",
            "I": "Indexation", "R": "Calculations", "L": "Market/Lookup",
            "P": "Prices", "D": "Debt", "T": "Tax",
        }

        lines.append("## Unmatched GB Items (by category)")
        lines.append("")
        for cat in sorted(by_category.keys()):
            items = by_category[cat]
            cat_label = cat_names.get(cat, cat)
            lines.append(f"  ### {cat_label} ({cat}) — {len(items)} unmatched")
            for u in items:
                mode = u.get("input_mode", "")
                mode_tag = f" [{mode}]" if mode else ""
                lines.append(f'    "{u.get("name", "?")}" ({u.get("key", "?")}){mode_tag}')
            lines.append("")

    # --- Near-misses ---
    if all_unmatched and extraction:
        ex_all = {}
        for k, v in extraction.get("inputs", {}).items():
            ex_all[k] = v
        for k, v in extraction.get("calculations", {}).items():
            ex_all[k] = v

        near_misses = []
        for u in all_unmatched:
            gb_name = u.get("name", "")
            if not gb_name:
                continue
            best_sim = 0.0
            best_excel = ""
            for ex_key, ex_item in ex_all.items():
                ex_name = ex_item.get("name", "")
                sim = name_similarity(gb_name, ex_name)
                if sim > best_sim:
                    best_sim = sim
                    best_excel = ex_name
            if 0.3 <= best_sim < 1.0:
                near_misses.append({
                    "gb_name": gb_name,
                    "gb_key": u.get("key", "?"),
                    "excel_name": best_excel,
                    "sim": round(best_sim, 2),
                })

        if near_misses:
            near_misses.sort(key=lambda x: -x["sim"])
            lines.append("## Near-Misses (unmatched GB items with close Excel candidates)")
            lines.append("")
            for nm in near_misses[:20]:
                lines.append(
                    f'  "{nm["gb_name"]}" ({nm["gb_key"]}) — '
                    f'closest: "{nm["excel_name"]}" sim={nm["sim"]}'
                )
                if nm["sim"] >= 0.4:
                    lines.append(f'    -> Suggestion: Add alias "{nm["gb_name"]}" -> "{nm["excel_name"]}"')
            lines.append("")

    # --- Actionable summary ---
    lines.append("## Suggested Actions")
    lines.append("")
    if mismatches:
        lines.append(f"  1. Review {len(mismatches)} mismatches — add aliases or fix recipe")
    if partials:
        lines.append(f"  2. Review {len(partials)} partial matches — check scale/sign/offset issues")
    constant_unmatched = [u for u in all_unmatched if u.get("input_mode") == "constant"]
    if constant_unmatched:
        lines.append(f"  3. Add {len(constant_unmatched)} missing constants to recipe")
    lines.append("")
    lines.append("Paste this diagnostic into Claude Code to get specific recipe fixes.")

    return "\n".join(lines)


def main():
    """CLI entry point."""
    import argparse

    parser = argparse.ArgumentParser(description="Match Excel extraction against Glassbox")
    parser.add_argument("extraction", nargs="?", default="output/ai-extract-full.json",
                        help="Path to extraction JSON")
    parser.add_argument("glassbox", nargs="?", default=None,
                        help="Path to glassbox debug JSON (auto-detects latest if omitted)")
    parser.add_argument("--fingerprint", "-f", default=None,
                        help="Excel fingerprint for caching")
    parser.add_argument("--recipe", "-r", default=None,
                        help="Path to recipe JSON (for name aliases)")
    parser.add_argument("--output", "-o", default="output/match-report.json",
                        help="Output path for match report")
    parser.add_argument("--inputs", "-i", default=None,
                        help="Path to model-inputs.json for input-level matching")

    args = parser.parse_args()

    print(f"Loading extraction: {args.extraction}")
    with open(args.extraction) as f:
        extraction = json.load(f)

    gb_path = args.glassbox or find_latest_glassbox_debug()
    if not gb_path:
        print("ERROR: No glassbox debug file found. Specify path explicitly.")
        return
    print(f"Loading glassbox:  {gb_path}")

    recipe_data = None
    if args.recipe:
        with open(args.recipe) as f:
            recipe_data = json.load(f)
        print(f"Loaded recipe from {args.recipe}")
    else:
        fp = args.fingerprint or extraction.get("fingerprint", "")
        recipes_dir = Path(__file__).parent / "recipes"
        recipe_path = None
        if fp:
            recipe_path = recipes_dir / f"{fp}_v3.json"
        if not recipe_path or not recipe_path.exists():
            v3_files = list(recipes_dir.glob("*_v3.json"))
            if v3_files:
                recipe_path = v3_files[0]
        if recipe_path and recipe_path.exists():
            with open(recipe_path) as f:
                recipe_data = json.load(f)
            print(f"Loaded recipe from {recipe_path}")

    aliases = recipe_data.get("aliases", {}) if recipe_data else {}
    extra_scales = recipe_data.get("extra_scales", []) if recipe_data else []
    time_aliases = recipe_data.get("time_aliases", []) if recipe_data else []
    index_offset_range = recipe_data.get("index_offset_range", 0) if recipe_data else 0
    if aliases:
        print(f"  {len(aliases)} aliases, {len(extra_scales)} extra scales, {len(time_aliases)} time aliases")
    if index_offset_range:
        print(f"  Index offset range: +/-{index_offset_range} months")

    gb_inputs_path = args.inputs
    if gb_inputs_path:
        print(f"Loading inputs:    {gb_inputs_path}")

    matcher = GlassboxMatcher()
    report = matcher.match(extraction, gb_path, fingerprint=args.fingerprint,
                           aliases=aliases, extra_scales=extra_scales,
                           time_aliases=time_aliases,
                           index_offset_range=index_offset_range,
                           gb_inputs_path=gb_inputs_path)

    print_report(report)

    output_path = Path(args.output)
    output_path.parent.mkdir(exist_ok=True)
    with open(output_path, "w") as f:
        json.dump(report, f, indent=2)
    print(f"\nReport saved: {output_path}")

    html_path = output_path.with_suffix(".html")
    generate_html_report(report, html_path)


if __name__ == "__main__":
    main()

"""
Write Recipe Manager

Manages per-project write recipes that persist the Excel→Glassbox input
mapping so you don't re-match from scratch every run.

When model-inputs.json changes (new inputs/groups), the recipe detects the
diff and only new entries need re-matching — existing confirmed mappings
are preserved.

Recipes are stored in recipes/write/{fingerprint}_write.json.
"""

import hashlib
import json
from datetime import datetime
from pathlib import Path
from typing import Any

WRITE_RECIPE_DIR = Path(__file__).parent / "recipes" / "write"
WRITE_RECIPE_DIR.mkdir(parents=True, exist_ok=True)


def _recipe_path(fingerprint: str) -> Path:
    return WRITE_RECIPE_DIR / f"{fingerprint}_write.json"


def load_write_recipe(fingerprint: str) -> dict | None:
    """Load a cached write recipe for the given fingerprint, or None."""
    path = _recipe_path(fingerprint)
    if path.exists():
        with open(path) as f:
            return json.load(f)
    return None


def save_write_recipe(fingerprint: str, recipe: dict) -> Path:
    """Save write recipe to disk. Returns the path."""
    recipe["updated_at"] = datetime.now().isoformat()
    path = _recipe_path(fingerprint)
    with open(path, "w") as f:
        json.dump(recipe, f, indent=2)
    return path


def snapshot_inputs(model_inputs: dict) -> dict:
    """Create a snapshot of the current inputGlass structure for change detection.

    Returns dict with input_ids, group_ids, and a hash of the structure.
    """
    input_ids = []
    id_name_pairs = []
    for item in model_inputs.get("inputGlass", []):
        input_ids.append(item["id"])
        id_name_pairs.append(f"{item['id']}:{item.get('name', '')}")

    group_ids = [g["id"] for g in model_inputs.get("inputGlassGroups", [])]

    content = "|".join(sorted(id_name_pairs))
    hash_val = hashlib.sha256(content.encode()).hexdigest()[:16]

    return {
        "input_ids": sorted(input_ids),
        "group_ids": sorted(group_ids),
        "hash": hash_val,
    }


def diff_inputs(recipe: dict, current_model_inputs: dict) -> dict:
    """Compare recipe's snapshot vs current model-inputs.json.

    Returns {added: [...], removed: [...], unchanged: [...]} where each
    entry is an input_id (int).
    """
    old_snapshot = recipe.get("inputs_snapshot", {})
    old_ids = set(old_snapshot.get("input_ids", []))

    current_ids = set()
    for item in current_model_inputs.get("inputGlass", []):
        current_ids.add(item["id"])

    added = sorted(current_ids - old_ids)
    removed = sorted(old_ids - current_ids)
    unchanged = sorted(current_ids & old_ids)

    return {
        "added": added,
        "removed": removed,
        "unchanged": unchanged,
    }


def merge_new_matches(recipe: dict, new_matches: list) -> dict:
    """Update recipe with newly matched entries, preserving existing confirmed mappings.

    new_matches: list of match dicts from matcher (same format as input_matches).
    Returns the updated recipe.
    """
    # Index existing mappings by input_id
    existing = {}
    for m in recipe.get("mappings", []):
        existing[m["input_id"]] = m

    # Add/update with new matches
    for match in new_matches:
        input_id = match["input_id"]
        if input_id in existing and existing[input_id].get("confirmed"):
            # Don't overwrite confirmed mappings
            continue
        existing[input_id] = {
            "input_id": match["input_id"],
            "input_name": match.get("input_name", ""),
            "inputId": match.get("inputId", ""),
            "mode": match.get("mode", ""),
            "group_id": match.get("group_id"),
            "excel_key": match.get("excel_key", ""),
            "scale": match.get("scale", 1.0),
            "status": match.get("status", ""),
            "match_pct": match.get("match_pct", 0.0),
            "confirmed": False,
        }

    recipe["mappings"] = list(existing.values())
    return recipe


def build_write_recipe(fingerprint: str, source_model: str,
                       model_inputs: dict, input_matches: list,
                       unmapped_ids: list[int] | None = None) -> dict:
    """Build a new write recipe from scratch.

    Args:
        fingerprint: Excel file fingerprint.
        source_model: Name of the source Excel file.
        model_inputs: The full model-inputs.json dict.
        input_matches: List of match dicts from matcher._match_inputs().
        unmapped_ids: Optional list of input IDs that had no match.

    Returns a recipe dict ready for save_write_recipe().
    """
    # Build name lookup
    name_lookup = {}
    for item in model_inputs.get("inputGlass", []):
        name_lookup[item["id"]] = item.get("name", "")

    mappings = []
    matched_ids = set()
    for match in input_matches:
        input_id = match["input_id"]
        matched_ids.add(input_id)
        mappings.append({
            "input_id": input_id,
            "input_name": match.get("input_name", ""),
            "inputId": match.get("inputId", ""),
            "mode": match.get("mode", ""),
            "group_id": match.get("group_id"),
            "excel_key": match.get("excel_key", ""),
            "scale": match.get("scale", 1.0),
            "status": match.get("status", ""),
            "match_pct": match.get("match_pct", 0.0),
            "confirmed": False,
        })

    unmapped = []
    if unmapped_ids:
        for uid in unmapped_ids:
            unmapped.append({
                "input_id": uid,
                "input_name": name_lookup.get(uid, ""),
                "reason": "no match found",
            })

    now = datetime.now().isoformat()
    return {
        "fingerprint": fingerprint,
        "created_at": now,
        "updated_at": now,
        "source_model": source_model,
        "inputs_snapshot": snapshot_inputs(model_inputs),
        "mappings": mappings,
        "unmapped": unmapped,
    }


def recipe_to_input_matches(recipe: dict, threshold: float = 0.0) -> list:
    """Convert a write recipe's mappings back to input_matches format
    suitable for input_writer.write_inputs().

    Args:
        threshold: Minimum match_pct to include (0.0 = all).
    """
    results = []
    for m in recipe.get("mappings", []):
        if m.get("match_pct", 0) < threshold:
            continue
        entry = {
            "input_id": m["input_id"],
            "input_name": m.get("input_name", ""),
            "inputId": m.get("inputId", ""),
            "mode": m.get("mode", ""),
            "group_id": m.get("group_id"),
            "excel_key": m.get("excel_key", ""),
            "match_pct": m.get("match_pct", 0.0),
            "status": m.get("status", ""),
            "scale": m.get("scale", 1.0),
            "method": "write_recipe",
        }
        if m.get("transform"):
            entry["transform"] = m["transform"]
        results.append(entry)
    return results

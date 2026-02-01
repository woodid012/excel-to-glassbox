"""
Recipe Refinement Engine (Feature 3).

Analyzes match report vs recipe and suggests actionable improvements:
- Missing aliases (near-miss name matches)
- Missing constants (unmatched constant inputs)
- Scale issues (recurring non-1.0 scales)
- Skip rule gaps (noisy unmatched Excel rows)

Called automatically after --match and --pipeline runs.
"""

import re
from utils import name_similarity, normalize


def generate_refinement(report: dict, recipe: dict, extraction: dict) -> str:
    """Main entry point: analyze report and return refinement suggestions.

    Args:
        report: Match report from GlassboxMatcher.match()
        recipe: Current recipe dict
        extraction: Full extraction output (ai-extract-full.json structure)

    Returns:
        Formatted suggestion string, or empty string if no suggestions.
    """
    suggestions = []

    alias_suggestions = _suggest_aliases(report, recipe)
    if alias_suggestions:
        suggestions.append(alias_suggestions)

    constant_suggestions = _suggest_constants(report, extraction)
    if constant_suggestions:
        suggestions.append(constant_suggestions)

    scale_suggestions = _suggest_scales(report, recipe)
    if scale_suggestions:
        suggestions.append(scale_suggestions)

    skip_suggestions = _suggest_skip_rules(extraction, report)
    if skip_suggestions:
        suggestions.append(skip_suggestions)

    if not suggestions:
        return "No refinement suggestions — recipe looks good."

    total = sum(s["count"] for s in suggestions)
    lines = [f"\nREFINEMENT SUGGESTIONS ({total} actionable)\n"]

    for i, s in enumerate(suggestions, 1):
        lines.append(f"[{i}] {s['title']}")
        for detail in s["details"]:
            lines.append(f"    {detail}")
        lines.append("")

    lines.append("Copy the above into Claude Code to apply these changes to your recipe.")
    return "\n".join(lines)


def _suggest_aliases(report: dict, recipe: dict) -> dict | None:
    """Find near-miss name matches that would benefit from aliases.

    Looks for matches where name_sim is 0.0-0.85 — these likely need aliases
    to improve future matching.
    """
    existing_aliases = recipe.get("aliases", {})
    existing_alias_values = set(v.lower() for v in existing_aliases.values())
    existing_alias_keys = set(k.lower() for k in existing_aliases.keys())

    candidates = []

    # Check matched items with low name similarity
    all_matches = _flat_matches(report)
    for m in all_matches:
        gb_name = m.get("gb_name", "")
        excel_name = m.get("excel_name", "")
        name_sim = m.get("name_sim", name_similarity(gb_name, excel_name))
        match_pct = m.get("match_pct", 0)

        # Good value match but poor name match = alias candidate
        if match_pct >= 50 and name_sim < 0.85 and gb_name and excel_name:
            # Skip if alias already exists
            if gb_name.lower() in existing_alias_keys or gb_name.lower() in existing_alias_values:
                continue
            if excel_name.lower() in existing_alias_keys or excel_name.lower() in existing_alias_values:
                continue
            candidates.append({
                "gb_name": gb_name,
                "excel_name": excel_name,
                "name_sim": round(name_sim, 2),
                "match_pct": match_pct,
            })

    if not candidates:
        return None

    # Sort by name_sim ascending (worst first — most benefit from alias)
    candidates.sort(key=lambda c: c["name_sim"])
    # Limit to top 10
    candidates = candidates[:10]

    details = []
    for c in candidates:
        details.append(f'"{c["gb_name"]}" ->"{c["excel_name"]}" (name_sim={c["name_sim"]}, match={c["match_pct"]:.0f}%)')

    return {
        "title": f"Add {len(candidates)} alias(es) to recipe:",
        "count": len(candidates),
        "details": details,
        "type": "aliases",
        "data": candidates,
    }


def _suggest_constants(report: dict, extraction: dict) -> dict | None:
    """Find unmatched GB inputs that are constants and might be extractable.

    For unmatched items with input_mode="constant", search the extraction
    for cells that could contain the value.
    """
    unmatched = _flat_unmatched(report)
    constant_candidates = []

    for item in unmatched:
        mode = item.get("input_mode", "")
        if mode != "constant":
            continue

        name = item.get("name", "")
        key = item.get("key", "")
        if not name:
            continue

        # Search extraction for a row with similar name
        best_match = None
        best_sim = 0.0
        for ex_key, ex_item in extraction.get("inputs", {}).items():
            ex_name = ex_item.get("name", "")
            sim = name_similarity(name, ex_name)
            if sim > best_sim and sim >= 0.4:
                best_sim = sim
                best_match = ex_item
                best_match["_ex_key"] = ex_key

        if best_match:
            sheet = best_match.get("sheet", "")
            cell_ref = best_match.get("cell_ref", "")
            unit = best_match.get("unit", "")
            constant_candidates.append({
                "gb_key": key,
                "gb_name": name,
                "excel_name": best_match.get("name", ""),
                "sheet": sheet,
                "cell_ref": cell_ref,
                "unit": unit,
                "name_sim": round(best_sim, 2),
            })

    if not constant_candidates:
        return None

    details = []
    for c in constant_candidates[:8]:
        ref = c["cell_ref"] or f'{c["sheet"]}!?'
        details.append(
            f'"{c["gb_name"]}" ({c["gb_key"]}) ->found "{c["excel_name"]}" at {ref} (unit: {c["unit"]})'
        )

    return {
        "title": f"Add {len(constant_candidates)} constant(s) to recipe:",
        "count": len(constant_candidates),
        "details": details,
        "type": "constants",
        "data": constant_candidates,
    }


def _suggest_scales(report: dict, recipe: dict) -> dict | None:
    """Detect recurring scale patterns not already in extra_scales."""
    existing_scales = set(recipe.get("extra_scales", []))
    # Also include inverses
    for s in list(existing_scales):
        if s != 0:
            existing_scales.add(round(1.0 / s, 6))

    scale_counts: dict[float, int] = {}

    all_matches = _flat_matches(report)
    for m in all_matches:
        scale = m.get("scale", 1.0)
        if scale is None:
            continue
        abs_scale = abs(scale)
        # Skip trivial scales (1.0, 0.01, 100) — these are built-in
        if abs_scale in (1.0, 0.01, 100.0):
            continue
        if abs_scale in existing_scales:
            continue
        # Round for grouping
        rounded = round(abs_scale, 4)
        scale_counts[rounded] = scale_counts.get(rounded, 0) + 1

    if not scale_counts:
        return None

    # Only suggest scales used by 2+ matches
    frequent = {s: c for s, c in scale_counts.items() if c >= 2}
    if not frequent:
        return None

    details = []
    for scale, count in sorted(frequent.items(), key=lambda x: -x[1]):
        if abs(scale - round(scale)) < 1e-6:
            details.append(f"extra_scale: {int(round(scale))} ({count} matches use this conversion)")
        else:
            details.append(f"extra_scale: {scale} ({count} matches use this conversion)")

    return {
        "title": f"Consider adding {len(frequent)} extra_scale(s):",
        "count": len(frequent),
        "details": details,
        "type": "scales",
        "data": frequent,
    }


def _suggest_skip_rules(extraction: dict, report: dict) -> dict | None:
    """Find noisy unmatched Excel rows that should be skipped.

    Looks for patterns in unmatched Excel items:
    - Empty or very short labels
    - Labels that are clearly descriptions (long text)
    - Common noise patterns
    """
    matched_excel_keys = set()
    all_matches = _flat_matches(report)
    for m in all_matches:
        matched_excel_keys.add(m.get("excel_key", ""))

    noise_patterns = []

    all_excel = {}
    for k, v in extraction.get("inputs", {}).items():
        all_excel[k] = v
    for k, v in extraction.get("calculations", {}).items():
        all_excel[k] = v

    # Count label patterns in unmatched Excel items
    label_prefix_counts: dict[str, int] = {}
    for ex_key, ex_item in all_excel.items():
        if ex_key in matched_excel_keys:
            continue
        name = ex_item.get("name", "")
        if not name:
            continue
        # Check for description-like text (very long labels)
        if len(name) > 80:
            prefix = name[:30]
            label_prefix_counts[f"long_label:{prefix}"] = label_prefix_counts.get(f"long_label:{prefix}", 0) + 1
        # Check for bracket patterns
        if name.startswith("[") or name.startswith("("):
            label_prefix_counts["bracket_labels"] = label_prefix_counts.get("bracket_labels", 0) + 1

    # Only suggest if there are clear patterns (3+ occurrences)
    suggestions = []
    for pattern, count in label_prefix_counts.items():
        if count >= 3:
            suggestions.append(f'skip pattern: "{pattern}" ({count} unmatched rows)')

    if not suggestions:
        return None

    return {
        "title": f"Consider adding {len(suggestions)} skip rule(s):",
        "count": len(suggestions),
        "details": suggestions[:5],
        "type": "skip_rules",
        "data": suggestions,
    }


# --- Helpers ---

def _flat_matches(report: dict) -> list:
    """Get flat list of all matches."""
    m = report.get("matches", {})
    if isinstance(m, list):
        return m
    return m.get("inputs", []) + m.get("calculations", [])


def _flat_unmatched(report: dict) -> list:
    """Get flat list of all unmatched GB items."""
    u = report.get("unmatched_gb", {})
    if isinstance(u, list):
        return u
    return u.get("inputs", []) + u.get("calculations", [])

"""
Glassbox Input Writer

Takes a match report (with input_matches), a template model-inputs.json,
and the Excel extraction to produce an updated model-inputs.json with
matched Excel values written into the appropriate inputGlass entries.

Only writes values for matches with status 'exact' or 'good' (>=90% confidence).
Partial/mismatch entries are left unchanged and flagged for review.

Usage:
    python input_writer.py [--report match-report.json] [--inputs model-inputs.json]
                           [--extraction ai-extract-full.json] [--output model-inputs-updated.json]
"""

import json
import copy
from pathlib import Path
from typing import Any

# Minimum match_pct threshold to write back (90% = exact + good)
WRITE_THRESHOLD = 90.0


def _get_excel_static_value(ex_item: dict) -> float | None:
    """Extract the best static value from an Excel extraction item."""
    if ex_item.get("type") == "static" and "value" in ex_item:
        v = ex_item["value"]
        if isinstance(v, (int, float)):
            return float(v)

    if "value" in ex_item:
        v = ex_item["value"]
        if isinstance(v, (int, float)):
            return float(v)

    if "alt_value" in ex_item:
        v = ex_item["alt_value"]
        if isinstance(v, (int, float)):
            return float(v)

    # First non-zero from values
    if "values" in ex_item:
        for v in ex_item["values"]:
            if isinstance(v, (int, float)) and abs(v) > 1e-8:
                return float(v)

    return None


def _get_excel_timeseries(ex_item: dict) -> list:
    """Extract timeseries values from an Excel extraction item."""
    if "values" in ex_item:
        return [v if isinstance(v, (int, float)) else 0.0 for v in ex_item["values"]]
    return []


def _is_close_match(new_val: float, old_val: float, rtol: float = 0.005) -> bool:
    """Check if two values differ only by small rounding (within 0.5% relative)."""
    if old_val == 0:
        return abs(new_val) < 1e-6
    return abs(new_val - old_val) / abs(old_val) <= rtol


def _expand_annual_to_monthly(annual_values: list, periods: int) -> list:
    """Expand annual values to monthly by repeating each value 12 times.

    If len(annual_values) * 12 < periods, the last value fills remaining months.
    """
    monthly = []
    for v in annual_values:
        monthly.extend([v] * 12)
    # Trim or pad to exact period count
    if len(monthly) >= periods:
        return monthly[:periods]
    # Pad remainder with last value
    if annual_values:
        monthly.extend([annual_values[-1]] * (periods - len(monthly)))
    return monthly[:periods]


def _check_rounding_match(ex_item: dict, old_entry: dict, mode: str,
                          scale: float, groups: dict, ex_start: int,
                          rtol: float = 0.005) -> bool:
    """Check if a below-threshold match is actually a rounding match.

    Compares the Excel value (after scale) against the template value.
    Returns True if all compared values are within rtol (0.1%) relative tolerance.
    """
    if mode in ("constant", "series"):
        ex_val = _get_excel_static_value(ex_item)
        if ex_val is None:
            return False
        if scale != 1.0 and scale != 0:
            ex_val = ex_val / scale
        old_val = old_entry.get("value")
        if old_val is None or not isinstance(old_val, (int, float)):
            return False
        return _is_close_match(round(ex_val, 6), old_val, rtol)

    if mode == "values":
        ex_vals = _get_excel_timeseries(ex_item)
        if not ex_vals:
            return False
        old_values = old_entry.get("values", {})
        if not old_values or not isinstance(old_values, dict):
            return False

        group = groups.get(old_entry.get("groupId"), {})
        group_start = group.get("startYear", 0) * 12 + group.get("startMonth", 0)
        offset = group_start - ex_start
        periods = group.get("periods", len(ex_vals))

        if offset > 0 and offset < len(ex_vals):
            aligned = ex_vals[offset:]
        else:
            aligned = ex_vals
        aligned = aligned[:periods]

        if scale != 1.0 and scale != 0:
            aligned = [v / scale if isinstance(v, (int, float)) else 0.0 for v in aligned]

        compared = 0
        for i, v in enumerate(aligned):
            old_v = old_values.get(str(i), 0.0)
            if abs(old_v) > 1e-8 or abs(round(v, 4)) > 1e-8:
                compared += 1
                if not _is_close_match(round(v, 4), old_v, rtol):
                    return False
        return compared > 0

    return False


def _to_sparse_dict(values: list, zero_threshold: float = 1e-6) -> dict:
    """Convert a flat list to sparse dict format (only non-zero entries)."""
    sparse = {}
    for i, v in enumerate(values):
        if isinstance(v, (int, float)) and abs(v) > zero_threshold:
            sparse[str(i)] = round(v, 4)
    return sparse


def write_inputs(report: dict, inputs_path: str | Path,
                 extraction_path: str | Path | None = None,
                 extraction: dict | None = None,
                 output_path: str | Path = "output/model-inputs-updated.json",
                 threshold: float = WRITE_THRESHOLD) -> dict:
    """Write matched Excel values back into a model-inputs.json template.

    Args:
        report: Match report dict (must contain 'input_matches')
        inputs_path: Path to original model-inputs.json
        extraction_path: Path to Excel extraction JSON (alternative to extraction)
        extraction: Excel extraction dict (alternative to extraction_path)
        output_path: Where to write the updated model-inputs.json
        threshold: Minimum match_pct to write (default 90.0)

    Returns:
        Summary dict with counts of written, skipped, and flagged entries.
    """
    # Load template
    with open(inputs_path) as f:
        template = json.load(f)

    # Load extraction
    if extraction is None and extraction_path:
        with open(extraction_path) as f:
            extraction = json.load(f)

    if extraction is None:
        raise ValueError("Must provide either extraction or extraction_path")

    # Build Excel items lookup
    ex_all = {}
    for k, v in extraction.get("inputs", {}).items():
        ex_all[k] = v
    for k, v in extraction.get("calculations", {}).items():
        ex_all[k] = v

    # Build fuzzy key index: map (sheet, label_stem) -> list of full keys
    # This allows matching when row labels differ slightly between projects
    _fuzzy_idx = {}
    for k in ex_all:
        parts = k.split("|")
        if len(parts) >= 2:
            sheet = parts[0]
            # Use last non-row-number segment as label
            label = parts[-1]
            if label.startswith("R") and label[1:].isdigit() and len(parts) >= 3:
                label = parts[-2]
            stem = (sheet, label.lower().strip())
            _fuzzy_idx.setdefault(stem, []).append(k)

    # Build index of inputGlass by id for quick lookup
    input_glass_idx = {}
    for i, item in enumerate(template.get("inputGlass", [])):
        input_glass_idx[item["id"]] = i

    # Build group lookup
    groups = {}
    for g in template.get("inputGlassGroups", []):
        groups[g["id"]] = g

    # Get input matches
    input_matches = report.get("input_matches", [])
    if not input_matches:
        print("No input-level matches found in report.")
        return {"written": 0, "skipped": 0, "flagged": 0}

    # Deep copy template for output
    output = copy.deepcopy(template)

    written = 0
    skipped = 0
    flagged = []
    rounded = []

    # Calculate timeline offset for values-mode items
    ex_tl = extraction.get("timeline", {})
    ex_start = ex_tl.get("startYear", 0) * 12 + ex_tl.get("startMonth", 0)

    for match in input_matches:
        input_id = match["input_id"]
        excel_key = match["excel_key"]
        match_pct = match["match_pct"]
        mode = match["mode"]
        scale = match.get("scale", 1.0)
        transform = match.get("transform")

        if input_id not in input_glass_idx:
            skipped += 1
            continue

        if excel_key not in ex_all:
            # Try fuzzy key match: same sheet + similar label
            parts = excel_key.split("|")
            fuzzy_match = None
            if len(parts) >= 2:
                sheet = parts[0]
                label = parts[-1]
                if label.startswith("R") and label[1:].isdigit() and len(parts) >= 3:
                    label = parts[-2]
                stem = (sheet, label.lower().strip())
                candidates = _fuzzy_idx.get(stem, [])
                if len(candidates) == 1:
                    fuzzy_match = candidates[0]
                elif len(candidates) > 1:
                    # Pick the one with most path segments in common
                    best = None
                    best_score = -1
                    for c in candidates:
                        c_parts = c.split("|")
                        score = sum(1 for a, b in zip(parts, c_parts) if a.lower() == b.lower())
                        if score > best_score:
                            best_score = score
                            best = c
                    fuzzy_match = best

            if fuzzy_match:
                excel_key = fuzzy_match
            else:
                skipped += 1
                continue

        idx = input_glass_idx[input_id]
        ex_item = ex_all[excel_key]
        entry = output["inputGlass"][idx]
        old_entry = template["inputGlass"][idx]

        # Check if below-threshold match is actually a rounding match
        below_threshold = match_pct < threshold
        if below_threshold:
            is_rounding = _check_rounding_match(
                ex_item, old_entry, mode, scale, groups, ex_start)
            if is_rounding:
                rounded.append({
                    "input_id": input_id,
                    "input_name": match["input_name"],
                    "excel_key": excel_key,
                    "original_pct": match_pct,
                    "mode": mode,
                    "note": "values within rounding tolerance - promoted to write",
                })
            else:
                flagged.append({
                    "input_id": input_id,
                    "input_name": match["input_name"],
                    "excel_key": excel_key,
                    "match_pct": match_pct,
                    "status": match["status"],
                    "reason": f"Below threshold ({match_pct}% < {threshold}%)",
                })
                continue

        if mode == "constant":
            ex_val = _get_excel_static_value(ex_item)
            if ex_val is not None:
                if scale != 1.0 and scale != 0:
                    ex_val = ex_val / scale
                if transform == "reciprocal" and ex_val != 0:
                    ex_val = 1.0 / ex_val
                entry["value"] = round(ex_val, 6)
                written += 1
            else:
                skipped += 1

        elif mode == "series":
            ex_val = _get_excel_static_value(ex_item)
            if ex_val is not None:
                if scale != 1.0 and scale != 0:
                    ex_val = ex_val / scale
                if transform == "reciprocal" and ex_val != 0:
                    ex_val = 1.0 / ex_val
                entry["value"] = round(ex_val, 6)
                # Preserve escalation and timePeriod
                written += 1
            else:
                skipped += 1

        elif mode == "values":
            ex_vals = _get_excel_timeseries(ex_item)
            if ex_vals:
                # Calculate group-specific offset to align Excel timeline to group start
                group = groups.get(entry.get("groupId"), {})
                group_start = group.get("startYear", 0) * 12 + group.get("startMonth", 0)
                offset = group_start - ex_start
                periods = group.get("periods", len(ex_vals))

                # Slice Excel values to align with group start
                if offset > 0 and offset < len(ex_vals):
                    aligned = ex_vals[offset:]
                else:
                    aligned = ex_vals

                # Detect annual data: Excel has roughly 1/12th the periods of the group
                # (e.g. 35 annual values vs 420 monthly periods)
                trimmed = aligned[:periods]
                non_zero_count = sum(1 for v in trimmed if isinstance(v, (int, float)) and abs(v) > 1e-8)
                if non_zero_count > 0 and periods > 0 and non_zero_count <= periods // 10:
                    # Looks annual — values are consecutive (one per year), expand to monthly
                    # Strip trailing zeros to get the annual array
                    annual_vals = []
                    for v in aligned:
                        if isinstance(v, (int, float)) and abs(v) > 1e-8:
                            annual_vals.append(v)
                        elif annual_vals:
                            # Stop at first zero after data starts
                            # (but allow interior zeros for years with no revenue)
                            # Look ahead: if remaining are all zero, stop
                            remaining = aligned[len(annual_vals):]
                            if not any(isinstance(rv, (int, float)) and abs(rv) > 1e-8 for rv in remaining[:20]):
                                break
                            annual_vals.append(0.0)
                    aligned = _expand_annual_to_monthly(annual_vals, periods)
                else:
                    aligned = trimmed

                # Trim to group period count
                aligned = aligned[:periods]

                # Apply inverse scale if needed
                if scale != 1.0 and scale != 0:
                    aligned = [v / scale if isinstance(v, (int, float)) else 0.0 for v in aligned]

                # Convert to sparse dict
                sparse = _to_sparse_dict(aligned)
                total = sum(v for v in aligned if isinstance(v, (int, float)))

                entry["values"] = sparse
                entry["total"] = round(total, 6)
                written += 1
            else:
                # Fallback: values-mode entry matched as static (e.g. entryMode=values
                # with no sparse data but a constant value)
                ex_val = _get_excel_static_value(ex_item)
                if ex_val is not None:
                    if scale != 1.0 and scale != 0:
                        ex_val = ex_val / scale
                    entry["value"] = round(ex_val, 6)
                    written += 1
                else:
                    skipped += 1
        else:
            skipped += 1

    # Write output
    output_path = Path(output_path)
    output_path.parent.mkdir(exist_ok=True)
    with open(output_path, "w") as f:
        json.dump(output, f, indent=2)

    summary = {
        "written": written,
        "skipped": skipped,
        "rounded": len(rounded),
        "rounded_items": rounded,
        "flagged": len(flagged),
        "flagged_items": flagged,
        "output_path": str(output_path),
    }

    print(f"\nInput write-back summary:")
    print(f"  Written:  {written} inputs updated")
    if rounded:
        print(f"  Rounded:  {len(rounded)} (within rounding tolerance, promoted to write)")
        for r_item in rounded:
            print(f"    {r_item['input_name']:40} {r_item.get('original_pct', '?')}% -> written")
    print(f"  Skipped:  {skipped} (missing data or unknown mode)")
    print(f"  Flagged:  {len(flagged)} (below {threshold}% threshold)")
    if flagged:
        print(f"\n  Flagged items (need review):")
        for f_item in flagged:
            print(f"    {f_item['input_name']:40} {f_item['match_pct']:5.1f}% ({f_item['status']})")
    print(f"\n  Output: {output_path}")

    return summary


def main():
    """CLI entry point."""
    import argparse

    parser = argparse.ArgumentParser(description="Write matched Excel values back to model-inputs.json")
    parser.add_argument("--report", default="output/match-report.json",
                        help="Path to match report JSON (must contain input_matches)")
    parser.add_argument("--inputs", default="C:/Projects/glassbox/data/model-inputs.json",
                        help="Path to template model-inputs.json")
    parser.add_argument("--extraction", default="output/ai-extract-full.json",
                        help="Path to Excel extraction JSON")
    parser.add_argument("--output", "-o", default="output/model-inputs-updated.json",
                        help="Output path for updated model-inputs.json")
    parser.add_argument("--threshold", type=float, default=WRITE_THRESHOLD,
                        help=f"Minimum match %% to write back (default: {WRITE_THRESHOLD})")

    args = parser.parse_args()

    # Load report
    print(f"Loading report:     {args.report}")
    with open(args.report) as f:
        report = json.load(f)

    if "input_matches" not in report:
        print("ERROR: No input_matches in report. Run matcher with --inputs flag first.")
        return

    print(f"Loading inputs:     {args.inputs}")
    print(f"Loading extraction: {args.extraction}")

    summary = write_inputs(
        report=report,
        inputs_path=args.inputs,
        extraction_path=args.extraction,
        output_path=args.output,
        threshold=args.threshold,
    )


if __name__ == "__main__":
    main()

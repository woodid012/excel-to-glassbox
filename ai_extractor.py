"""
AI-Powered Excel Extractor - Main Orchestrator

Ties together the 3-layer system:
  Layer 1: Excel Reader (deterministic)
  Layer 2: AI Schema Discoverer (Claude Code or API)
  Layer 3: Deterministic Extractor (apply recipe)

Usage:
    # Step 1: Dump grid for analysis (no API key needed)
    python ai_extractor.py model.xlsb --dump-grid

    # Step 2: After creating recipe JSON, run extraction
    python ai_extractor.py model.xlsb

    # Or with API key:
    python ai_extractor.py model.xlsb --mode api --rediscover
"""

import json
import sys
from datetime import datetime
from pathlib import Path

from dotenv import load_dotenv
load_dotenv()

from excel_reader import read_excel_to_grid, read_excel_raw, compute_fingerprint
from schema_discoverer import discover_schema, load_cached_recipe, save_recipe, dump_grid_for_analysis, generate_recipe_prompt
from recipe_extractor import extract_with_recipe, to_glassbox_format


def extract(filepath: str, force_rediscover: bool = False, mode: str = "manual") -> tuple[dict, dict]:
    """Main extraction pipeline.

    Args:
        filepath: Path to Excel file (.xlsb or .xlsx)
        force_rediscover: If True, ignore cached recipe and re-run discovery
        mode: "manual" or "api"

    Returns:
        (extracted_data, recipe) tuple
    """
    filepath = str(filepath)

    # Layer 1: Read Excel grid (sample for analysis)
    print(f"Reading: {Path(filepath).name}")
    grid = read_excel_to_grid(filepath)
    print(f"  Sheets: {len(grid['sheets'])}")
    for s in grid["sheets"]:
        print(f"    {s['name']}: {s['row_count']} rows x {s['col_count']} cols ({len(s['sample_rows'])} sampled)")

    # Compute fingerprint
    fingerprint = compute_fingerprint(grid)
    print(f"  Fingerprint: {fingerprint}")

    # Layer 2: Get or discover recipe
    recipe = None
    if not force_rediscover:
        recipe = load_cached_recipe(fingerprint)
        if recipe:
            print(f"  Using cached recipe (created {recipe.get('created_at', '?')[:10]})")

    if not recipe:
        print(f"  Discovering schema ({mode} mode)...")
        recipe = discover_schema(grid, fingerprint, mode=mode)
        recipe_path = save_recipe(fingerprint, recipe)
        print(f"  Recipe saved: {recipe_path}")
        print(f"  Confidence: {recipe.get('confidence', '?')}")

    # Layer 3: Read full data and extract using recipe
    print(f"\nExtracting data...")
    raw_data = read_excel_raw(filepath)
    result = extract_with_recipe(raw_data, recipe)

    # Summarize
    static_inputs = sum(1 for v in result.get("inputs", {}).values() if v.get("type") == "static")
    ts_inputs = sum(1 for v in result.get("inputs", {}).values() if v.get("type") == "timeseries")
    outputs = sum(1 for v in result.get("calculations", {}).values() if v.get("is_output"))
    annual_count = len(result.get("annual_outputs", {}))

    print(f"\n{'='*50}")
    print(f"EXTRACTION SUMMARY")
    print(f"{'='*50}")
    tl = result.get("timeline", {})
    if tl:
        print(f"Timeline: {tl.get('startYear')}-{tl.get('startMonth', 0):02d} to "
              f"{tl.get('endYear')}-{tl.get('endMonth', 0):02d} "
              f"({tl.get('periods', 0)} periods)")
    print(f"Inputs:   {static_inputs} static + {ts_inputs} timeseries = {len(result.get('inputs', {}))} total")
    print(f"Calcs:    {len(result.get('calculations', {})) - outputs} calculations + {outputs} outputs")
    if annual_count:
        atl = result.get("annual_timeline", {})
        print(f"Annual:   {annual_count} rows ({atl.get('startYear', '?')}-{atl.get('endYear', '?')})")

    # Confidence check
    confidence = recipe.get("confidence", 1.0)
    if confidence < 0.8:
        print(f"\nWARNING: Low confidence ({confidence:.0%}) - review extraction carefully")

    return result, recipe


def dump_grid(filepath: str) -> tuple[str, str]:
    """Dump grid data for manual analysis. Returns (fingerprint, dump_path)."""
    filepath = str(filepath)

    print(f"Reading: {Path(filepath).name}")
    grid = read_excel_to_grid(filepath)
    print(f"  Sheets: {len(grid['sheets'])}")
    for s in grid["sheets"]:
        print(f"    {s['name']}: {s['row_count']} rows x {s['col_count']} cols ({len(s['sample_rows'])} sampled)")

    fingerprint = compute_fingerprint(grid)
    print(f"  Fingerprint: {fingerprint}")

    dump_path = dump_grid_for_analysis(grid, fingerprint)

    print(f"\nGrid dumped to: {dump_path}")
    print(f"\nNext steps:")
    print(f"  1. Analyze the grid dump (e.g., paste into Claude Code)")
    print(f"  2. Generate recipe JSON and save to: recipes/{fingerprint}.json")
    print(f"  3. Run: python ai_extractor.py {Path(filepath).name}")

    return fingerprint, str(dump_path)


def main():
    """CLI entry point."""
    import argparse

    parser = argparse.ArgumentParser(description="AI-Powered Excel Extractor")
    parser.add_argument("filepath", nargs="?",
                        default="20251006 Base CFM_Reduced_New_Price Curve_Completed_Post_Remove_CISA.xlsb",
                        help="Path to Excel file")
    parser.add_argument("--dump-grid", action="store_true",
                        help="Just dump grid data for manual analysis (no extraction)")
    parser.add_argument("--rediscover", action="store_true",
                        help="Force re-discovery (ignore cached recipe)")
    parser.add_argument("--mode", choices=["manual", "api"], default="manual",
                        help="Discovery mode: manual (default) or api (needs ANTHROPIC_API_KEY)")
    parser.add_argument("--output", "-o", default=None,
                        help="Output directory (default: output/)")
    parser.add_argument("--format", choices=["full", "compact", "both"], default="both",
                        help="Output format (default: both)")
    parser.add_argument("--match", action="store_true",
                        help="Match extraction against latest glassbox debug output")
    parser.add_argument("--glassbox", default=None,
                        help="Path to glassbox debug JSON (used with --match)")
    parser.add_argument("--pipeline", action="store_true",
                        help="Full pipeline: scrape → match → write model-inputs")
    parser.add_argument("--inputs-template", default="C:/Projects/glassbox/data/model-inputs.json",
                        help="Path to Glassbox model-inputs.json (used with --pipeline)")
    parser.add_argument("--write-threshold", type=float, default=90.0,
                        help="Minimum match %% to write back (used with --pipeline, default: 90.0)")
    parser.add_argument("--generate-recipe", action="store_true",
                        help="Print a structured prompt for recipe generation (paste into Claude Code)")
    parser.add_argument("--save-recipe", action="store_true",
                        help="Read recipe JSON from stdin and save to recipes/<fingerprint>_v3.json")
    parser.add_argument("--review-mismatches", action="store_true",
                        help="Load match report and print diagnostic for pasting into Claude Code")
    parser.add_argument("--import", dest="import_file", default=None,
                        help="Path to a new Excel file to populate model-inputs from (reuses existing recipe)")
    parser.add_argument("--recipe-from", default="8ccdc852d598cc98",
                        help="Fingerprint of recipe to reuse for --import (default: 8ccdc852d598cc98)")

    args = parser.parse_args()

    # Dump grid mode - just output the grid data and exit
    if args.dump_grid:
        dump_grid(args.filepath)
        return

    # Generate recipe prompt mode
    if args.generate_recipe:
        grid = read_excel_to_grid(args.filepath)
        fingerprint = compute_fingerprint(grid)
        prompt = generate_recipe_prompt(grid, fingerprint)
        print(prompt)
        print(f"\n# Save the recipe to: recipes/{fingerprint}_v3.json")
        return

    # Save recipe from stdin
    if args.save_recipe:
        grid = read_excel_to_grid(args.filepath)
        fingerprint = compute_fingerprint(grid)
        print(f"Reading recipe JSON from stdin for fingerprint {fingerprint}...")
        recipe_json = sys.stdin.read().strip()
        # Extract JSON from markdown code blocks if present
        if "```json" in recipe_json:
            start = recipe_json.index("```json") + 7
            end = recipe_json.index("```", start)
            recipe_json = recipe_json[start:end].strip()
        elif "```" in recipe_json:
            start = recipe_json.index("```") + 3
            end = recipe_json.index("```", start)
            recipe_json = recipe_json[start:end].strip()
        recipe = json.loads(recipe_json)
        recipe_path = Path("recipes") / f"{fingerprint}_v3.json"
        recipe_path.parent.mkdir(exist_ok=True)
        with open(recipe_path, "w") as f:
            json.dump(recipe, f, indent=2)
        print(f"Recipe saved: {recipe_path}")
        return

    # Review mismatches mode
    if args.review_mismatches:
        from matcher import generate_review_prompt
        output_dir = Path(args.output) if args.output else Path("output")
        report_path = output_dir / "match-report.json"
        if not report_path.exists():
            print(f"ERROR: No match report found at {report_path}")
            print("Run --match first to generate a match report.")
            return
        with open(report_path) as f:
            report = json.load(f)
        # Try to load extraction for near-miss detection
        extraction = None
        extract_path = output_dir / "ai-extract-full.json"
        if extract_path.exists():
            with open(extract_path) as f:
                extraction = json.load(f)
        prompt = generate_review_prompt(report, extraction)
        print(prompt)
        return

    # Import mode: populate model-inputs from a new Excel file using existing recipe
    if args.import_file:
        output_dir = Path(args.output) if args.output else Path("output")
        output_dir.mkdir(exist_ok=True)
        run_import(
            new_excel_path=args.import_file,
            source_fingerprint=args.recipe_from,
            inputs_template=args.inputs_template,
            output_dir=output_dir,
            write_threshold=args.write_threshold,
        )
        return

    output_dir = Path(args.output) if args.output else Path("output")
    output_dir.mkdir(exist_ok=True)

    result, recipe = extract(args.filepath, force_rediscover=args.rediscover, mode=args.mode)

    # Save full output
    if args.format in ("full", "both"):
        full_path = output_dir / "ai-extract-full.json"
        with open(full_path, "w") as f:
            json.dump(result, f, indent=2, default=str)
        print(f"\nSaved: {full_path} ({full_path.stat().st_size / 1024:.1f} KB)")

    # Save compact glassbox format
    if args.format in ("compact", "both"):
        categories = recipe.get("categories", {})
        compact = to_glassbox_format(result, categories)
        compact_path = output_dir / "ai-extract-compact.json"
        with open(compact_path, "w") as f:
            json.dump(compact, f, indent=2, default=str)
        print(f"Saved: {compact_path} ({compact_path.stat().st_size / 1024:.1f} KB)")

    # Match against glassbox
    if args.match:
        from matcher import GlassboxMatcher, find_latest_glassbox_debug, print_report, generate_html_report
        from write_recipe import load_write_recipe

        gb_path = args.glassbox or find_latest_glassbox_debug()
        if not gb_path:
            print("\nERROR: No glassbox debug file found. Use --glassbox to specify path.")
        else:
            print(f"\nMatching against: {gb_path}")
            matcher = GlassboxMatcher()
            fingerprint = compute_fingerprint(read_excel_to_grid(args.filepath))
            aliases = recipe.get("aliases", {})
            extra_scales = recipe.get("extra_scales", [])
            time_aliases = recipe.get("time_aliases", [])
            index_offset_range = recipe.get("index_offset_range", 0)

            # Load write recipe and model-inputs.json for seeding & enrichment
            wr = load_write_recipe(fingerprint)
            model_inputs = None
            inputs_path = Path(args.inputs_template)
            if inputs_path.exists():
                with open(inputs_path) as f:
                    model_inputs = json.load(f)
                if wr:
                    print(f"  Write recipe: {len(wr.get('mappings', []))} mappings loaded for seeding")
                if model_inputs:
                    print(f"  Model-inputs: {len(model_inputs.get('inputGlass', []))} entries for enrichment")

            report = matcher.match(result, gb_path, fingerprint=fingerprint,
                                   aliases=aliases, extra_scales=extra_scales,
                                   time_aliases=time_aliases,
                                   index_offset_range=index_offset_range,
                                   write_recipe=wr,
                                   model_inputs_json=model_inputs)
            print_report(report)

            report_path = output_dir / "match-report.json"
            with open(report_path, "w") as f:
                json.dump(report, f, indent=2)
            print(f"\nMatch report saved: {report_path}")

            html_path = output_dir / "match-report.html"
            generate_html_report(report, html_path)

            # Feature 3: Auto-refinement suggestions after match
            from recipe_refiner import generate_refinement
            refinement = generate_refinement(report, recipe, result)
            if refinement:
                print(refinement)

    # Pipeline mode: scrape → match → write
    if args.pipeline:
        run_pipeline(result, recipe, args.filepath, output_dir,
                     args.inputs_template, args.write_threshold)


def run_pipeline(result: dict, recipe: dict, filepath: str,
                 output_dir: Path, inputs_template: str,
                 write_threshold: float):
    """Run full scrape → match → write pipeline with write recipe caching."""
    from matcher import GlassboxMatcher, _load_gb_inputs
    from input_writer import write_inputs
    from write_recipe import (
        load_write_recipe, save_write_recipe, snapshot_inputs,
        diff_inputs, merge_new_matches, build_write_recipe,
        recipe_to_input_matches,
    )
    from excel_reader import read_excel_to_grid, compute_fingerprint

    print(f"\n{'='*50}")
    print("PIPELINE: Match & Write")
    print(f"{'='*50}")

    # Compute fingerprint
    grid = read_excel_to_grid(filepath)
    fingerprint = compute_fingerprint(grid)

    # Load model-inputs.json
    inputs_path = Path(inputs_template)
    if not inputs_path.exists():
        print(f"ERROR: model-inputs.json not found: {inputs_path}")
        return
    with open(inputs_path) as f:
        model_inputs = json.load(f)
    print(f"Loaded model-inputs: {inputs_path}")

    gb_inputs_data = _load_gb_inputs(inputs_path)
    total_inputs = len(gb_inputs_data["entries"])
    print(f"  {total_inputs} inputGlass entries")

    # Recipe aliases
    aliases = recipe.get("aliases", {})
    extra_scales = recipe.get("extra_scales", [])

    # Calculate timeline offset
    ex_tl = result.get("timeline", {})
    config = model_inputs.get("config", {})
    ex_start = ex_tl.get("startYear", 0) * 12 + ex_tl.get("startMonth", 0)
    gb_start = config.get("startYear", 0) * 12 + config.get("startMonth", 0)
    timeline_offset = gb_start - ex_start

    matcher = GlassboxMatcher()

    # Check for existing write recipe
    write_rec = load_write_recipe(fingerprint)

    if write_rec:
        print(f"\nFound existing write recipe (updated {write_rec.get('updated_at', '?')[:10]})")
        existing_mappings = len(write_rec.get("mappings", []))
        print(f"  {existing_mappings} existing mappings")

        # Diff against current model-inputs.json
        changes = diff_inputs(write_rec, model_inputs)
        added = changes["added"]
        removed = changes["removed"]
        unchanged = changes["unchanged"]

        print(f"  Diff: {len(added)} added, {len(removed)} removed, {len(unchanged)} unchanged")

        if added:
            print(f"\n  Matching {len(added)} new inputs...")
            new_matches = matcher.match_specific_inputs(
                result, gb_inputs_data, added,
                aliases=aliases, extra_scales=extra_scales,
                timeline_offset=timeline_offset,
            )
            print(f"  Matched {len(new_matches)} of {len(added)} new inputs")
            write_rec = merge_new_matches(write_rec, new_matches)

            # Update unmapped list
            matched_new_ids = {m["input_id"] for m in new_matches}
            unmapped_new = [uid for uid in added if uid not in matched_new_ids]
            # Build name lookup
            name_lookup = {}
            for item in model_inputs.get("inputGlass", []):
                name_lookup[item["id"]] = item.get("name", "")
            existing_unmapped = write_rec.get("unmapped", [])
            for uid in unmapped_new:
                existing_unmapped.append({
                    "input_id": uid,
                    "input_name": name_lookup.get(uid, ""),
                    "reason": "no match found",
                })
            write_rec["unmapped"] = existing_unmapped

        if removed:
            # Remove mappings for deleted inputs
            removed_set = set(removed)
            write_rec["mappings"] = [
                m for m in write_rec.get("mappings", [])
                if m["input_id"] not in removed_set
            ]
            write_rec["unmapped"] = [
                u for u in write_rec.get("unmapped", [])
                if u["input_id"] not in removed_set
            ]

        # Update snapshot
        write_rec["inputs_snapshot"] = snapshot_inputs(model_inputs)

    else:
        print(f"\nNo write recipe found — running full input matching...")
        input_matches = matcher._match_inputs(
            result, gb_inputs_data, aliases, extra_scales, timeline_offset
        )
        print(f"  Matched {len(input_matches)} of {total_inputs} inputs")

        # Determine unmapped
        matched_ids = {m["input_id"] for m in input_matches}
        all_ids = {e["id"] for e in gb_inputs_data["entries"]}
        unmapped_ids = sorted(all_ids - matched_ids)

        write_rec = build_write_recipe(
            fingerprint=fingerprint,
            source_model=Path(filepath).name,
            model_inputs=model_inputs,
            input_matches=input_matches,
            unmapped_ids=unmapped_ids,
        )

    # Save write recipe
    recipe_path = save_write_recipe(fingerprint, write_rec)
    print(f"\nWrite recipe saved: {recipe_path}")

    # Print summary
    mappings = write_rec.get("mappings", [])
    unmapped = write_rec.get("unmapped", [])
    exact = sum(1 for m in mappings if m.get("status") == "exact")
    good = sum(1 for m in mappings if m.get("status") == "good")
    partial = sum(1 for m in mappings if m.get("status") == "partial")
    mismatch = sum(1 for m in mappings if m.get("status") == "mismatch")
    confirmed = sum(1 for m in mappings if m.get("confirmed"))

    print(f"\nWrite recipe summary:")
    print(f"  Total mappings: {len(mappings)}")
    print(f"    Exact:     {exact}")
    print(f"    Good:      {good}")
    print(f"    Partial:   {partial}")
    print(f"    Mismatch:  {mismatch}")
    print(f"    Confirmed: {confirmed}")
    print(f"  Unmapped:    {len(unmapped)}")

    # Convert recipe mappings to input_matches format and run writer
    input_matches_for_writer = recipe_to_input_matches(write_rec)
    if not input_matches_for_writer:
        print("\nNo mappings above threshold — skipping write.")
        return

    report_for_writer = {"input_matches": input_matches_for_writer}
    output_path = output_dir / "model-inputs-updated.json"

    write_summary = write_inputs(
        report=report_for_writer,
        inputs_path=inputs_template,
        extraction=result,
        output_path=output_path,
        threshold=write_threshold,
    )

    # Feature 3: Auto-refinement suggestions after pipeline
    from recipe_refiner import generate_refinement
    from schema_discoverer import load_cached_recipe as _load_recipe
    recipe_for_refine = _load_recipe(fingerprint)
    if recipe_for_refine:
        report_for_refine = {
            "summary": {
                "matched": len(mappings),
                "total_gb": len(mappings) + len(unmapped),
            },
            "matches": {"inputs": [], "calculations": []},
            "unmatched_gb": {"inputs": [], "calculations": []},
        }
        # Build minimal report from write recipe data
        for m in mappings:
            report_for_refine["matches"]["inputs"].append({
                "gb_key": str(m.get("input_id", "")),
                "gb_name": m.get("input_name", ""),
                "excel_key": m.get("excel_key", ""),
                "excel_name": m.get("excel_name", ""),
                "match_pct": m.get("match_pct", 0),
                "status": m.get("status", ""),
            })
        for u in unmapped:
            report_for_refine["unmatched_gb"]["inputs"].append({
                "key": str(u.get("input_id", "")),
                "name": u.get("input_name", ""),
                "input_mode": u.get("reason", ""),
            })
        refinement = generate_refinement(report_for_refine, recipe_for_refine, result)
        if refinement:
            print(refinement)

    print(f"\nPipeline complete.")


def _remap_keys_for_import(input_matches: list, extraction: dict, model_inputs: dict) -> list:
    """Remap write recipe excel_keys for cross-project compatibility.

    When importing a different project (same Excel structure, different item names),
    capex/opex line items won't match by name. This function:
    1. Groups GB inputs by their groupId
    2. Groups Excel extraction items by sheet/section
    3. Remaps by section position for values-mode items in capex/opex groups
    4. Searches by label for constants that aren't found at hardcoded positions
    """
    # Build extraction key index
    ex_all = {}
    for k, v in extraction.get("inputs", {}).items():
        ex_all[k] = v
    for k, v in extraction.get("calculations", {}).items():
        ex_all[k] = v

    # Build GB group lookup
    groups = {}
    for g in model_inputs.get("inputGlassGroups", []):
        groups[g["id"]] = g
    gb_by_id = {}
    for item in model_inputs.get("inputGlass", []):
        gb_by_id[item["id"]] = item

    # Section patterns for positional remapping:
    # GB group -> Excel section prefix patterns
    section_map = {
        1: {  # CAPEX
            "sections": ["Cons|EPC & Equipment", "Inputs|Capital expenditure"],
            "mode": "values",
        },
        2: {  # OPEX
            "sections": ["Inputs|Fixed costs"],
            "mode": "series",
        },
        8: {  # Maintenance
            "sections": ["Inputs|Maintenance capex"],
            "mode": "constant",
        },
    }

    # Collect extraction items by section
    section_items = {}
    for key, item in ex_all.items():
        for section_prefix in ["Cons|EPC & Equipment", "Inputs|Capital expenditure",
                               "Inputs|Fixed costs", "Inputs|Maintenance capex",
                               "Inputs|Uncontracted revenue", "Inputs|Interest rates"]:
            if key.startswith(section_prefix + "|"):
                section_items.setdefault(section_prefix, []).append((key, item))
                break

    # For capex: get the main timeseries items from Cons (not sub-rows)
    def _get_section_main_items(prefix):
        """Get main items from a section (exclude R-numbered sub-rows and section totals)."""
        items = section_items.get(prefix, [])
        main = []
        for key, item in items:
            parts = key.split("|")
            last = parts[-1]
            # Skip row-indexed sub-items (e.g. |R45, |R52)
            if last.startswith("R") and last[1:].isdigit():
                continue
            # Skip totals and section headers
            if last.lower() in ("total", "total|r61", "total|r74"):
                continue
            main.append((key, item))
        return main

    remapped = 0
    updated_matches = []

    for match in input_matches:
        input_id = match["input_id"]
        excel_key = match["excel_key"]

        # Check if key already exists in extraction
        if excel_key in ex_all:
            updated_matches.append(match)
            continue

        gb_item = gb_by_id.get(input_id, {})
        group_id = gb_item.get("groupId")

        # Try section-based remapping for capex group
        if group_id == 1 and match["mode"] == "values":
            # Get capex items from Cons sheet by position
            cons_items = _get_section_main_items("Cons|EPC & Equipment")
            input_items = _get_section_main_items("Inputs|Capital expenditure")

            # Find this input's position within its group
            group_inputs = [m for m in input_matches
                           if gb_by_id.get(m["input_id"], {}).get("groupId") == 1
                           and m["mode"] == "values"]
            pos = next((i for i, m in enumerate(group_inputs) if m["input_id"] == input_id), -1)

            # Map by position from Cons sheet (primary capex timeseries source)
            if 0 <= pos < len(cons_items):
                new_key = cons_items[pos][0]
                new_match = dict(match)
                new_match["excel_key"] = new_key
                updated_matches.append(new_match)
                remapped += 1
                continue

        # Try section-based remapping for opex group
        if group_id == 2 and match["mode"] in ("series", "constant"):
            opex_items = _get_section_main_items("Inputs|Fixed costs")
            group_inputs = [m for m in input_matches
                           if gb_by_id.get(m["input_id"], {}).get("groupId") == 2]
            pos = next((i for i, m in enumerate(group_inputs) if m["input_id"] == input_id), -1)

            if 0 <= pos < len(opex_items):
                new_key = opex_items[pos][0]
                new_match = dict(match)
                new_match["excel_key"] = new_key
                updated_matches.append(new_match)
                remapped += 1
                continue

        # Try label search for constants
        if "_constants" in excel_key:
            # Extract the label from the key
            label = excel_key.split("|")[-1].lower().strip()
            # Search all extraction keys for this label
            for ek in ex_all:
                if ek.lower().endswith(label):
                    new_match = dict(match)
                    new_match["excel_key"] = ek
                    updated_matches.append(new_match)
                    remapped += 1
                    break
            else:
                updated_matches.append(match)
            continue

        # No remap found, keep original
        updated_matches.append(match)

    if remapped:
        print(f"  Remapped {remapped} keys for cross-project compatibility")

    return updated_matches


def run_import(new_excel_path: str, source_fingerprint: str,
               inputs_template: str, output_dir: Path,
               write_threshold: float):
    """Populate model-inputs.json from a new Excel file using an existing recipe.

    Reuses the extraction recipe and write recipe from a previous run to
    scrape a new Excel file (same structure, different values) and produce
    a populated model-inputs.json ready for Glassbox.
    """
    from input_writer import write_inputs
    from write_recipe import load_write_recipe, recipe_to_input_matches

    print(f"\n{'='*50}")
    print("IMPORT: Populate model-inputs from new Excel")
    print(f"{'='*50}")

    # 1. Load source extraction recipe
    recipe = load_cached_recipe(source_fingerprint)
    if not recipe:
        print(f"ERROR: No extraction recipe found for fingerprint {source_fingerprint}")
        print(f"  Run a full extraction first, or specify --recipe-from <fingerprint>")
        return
    print(f"Extraction recipe: {source_fingerprint} (created {recipe.get('created_at', '?')[:10]})")

    # 2. Load write recipe
    write_rec = load_write_recipe(source_fingerprint)
    if not write_rec:
        print(f"ERROR: No write recipe found for fingerprint {source_fingerprint}")
        print(f"  Run --pipeline first to generate one.")
        return
    mappings = write_rec.get("mappings", [])
    print(f"Write recipe: {len(mappings)} mappings")

    # 3. Load model-inputs template
    inputs_path = Path(inputs_template)
    if not inputs_path.exists():
        print(f"ERROR: model-inputs.json not found: {inputs_path}")
        return
    with open(inputs_path) as f:
        model_inputs = json.load(f)
    print(f"Template: {inputs_path} ({len(model_inputs.get('inputGlass', []))} entries)")

    # 4. Read new Excel and extract using recipe
    new_path = str(new_excel_path)
    print(f"\nReading new Excel: {Path(new_path).name}")
    raw_data = read_excel_raw(new_path)
    result = extract_with_recipe(raw_data, recipe)

    tl = result.get("timeline", {})
    print(f"  Timeline: {tl.get('startYear')}-{tl.get('startMonth', 0):02d} to "
          f"{tl.get('endYear')}-{tl.get('endMonth', 0):02d} ({tl.get('periods', 0)} periods)")
    print(f"  Inputs extracted: {len(result.get('inputs', {}))}")
    print(f"  Calculations extracted: {len(result.get('calculations', {}))}")

    # 5. Convert write recipe mappings to input_matches format
    input_matches = recipe_to_input_matches(write_rec)
    if not input_matches:
        print("\nNo mappings in write recipe — nothing to import.")
        return

    # 5b. Remap keys for cross-project compatibility
    # When importing a different project (same structure, different names),
    # capex/opex items won't match by name. Remap by section + position.
    input_matches = _remap_keys_for_import(input_matches, result, model_inputs)
    print(f"\n  Mappings to apply: {len(input_matches)}")

    # 6. Write populated model-inputs
    # For import, use threshold=0 by default: we trust the write recipe mappings.
    # The match_pct was scored against the old template, not the new Excel data.
    # User can still override with --write-threshold if they want filtering.
    effective_threshold = write_threshold if write_threshold != 90.0 else 0.0

    report_for_writer = {"input_matches": input_matches}
    output_path = output_dir / "model-inputs-imported.json"

    write_summary = write_inputs(
        report=report_for_writer,
        inputs_path=inputs_template,
        extraction=result,
        output_path=output_path,
        threshold=effective_threshold,
    )

    # 6b. Inject string constants from write recipe (e.g. Region, Duration)
    string_constants = write_rec.get("string_constants", [])
    if string_constants:
        with open(output_path) as f:
            output_data = json.load(f)
        existing_ids = {e["id"] for e in output_data.get("inputGlass", [])}
        added = 0
        for sc in string_constants:
            if sc["input_id"] not in existing_ids:
                output_data["inputGlass"].append({
                    "id": sc["input_id"],
                    "name": sc["name"],
                    "value": sc["value"],
                    "mode": sc.get("mode", "constant"),
                    "groupId": sc.get("groupId", 100),
                })
                added += 1
            else:
                # Update existing entry
                for e in output_data["inputGlass"]:
                    if e["id"] == sc["input_id"]:
                        e["value"] = sc["value"]
                        break
                added += 1
        with open(output_path, "w") as f:
            json.dump(output_data, f, indent=2)
        if added:
            sc_summary = ", ".join(f"{sc['name']}={sc['value']}" for sc in string_constants)
            print(f"\n  String constants: {added} written ({sc_summary})")

    # 7. Update output config timeline to match new Excel
    if tl:
        with open(output_path) as f:
            output_data = json.load(f)
        config = output_data.get("config", {})
        old_start = f"{config.get('startYear', '?')}-{config.get('startMonth', '?'):02d}" if isinstance(config.get('startMonth'), int) else "?"
        config["startYear"] = tl["startYear"]
        config["startMonth"] = tl["startMonth"]
        config["endYear"] = tl["endYear"]
        config["endMonth"] = tl["endMonth"]
        new_start = f"{tl['startYear']}-{tl['startMonth']:02d}"
        output_data["config"] = config
        with open(output_path, "w") as f:
            json.dump(output_data, f, indent=2)
        print(f"\n  Config timeline updated: {old_start} -> {new_start}")

    # 8. Save import report
    written = write_summary.get("written", 0)
    skipped = write_summary.get("skipped", 0)
    flagged = write_summary.get("flagged", 0)
    rounded = write_summary.get("rounded", 0)
    total_template = len(model_inputs.get("inputGlass", []))
    kept_from_template = total_template - written

    import_report = {
        "source_excel": Path(new_path).name,
        "source_fingerprint": source_fingerprint,
        "imported_at": datetime.now().isoformat(),
        "timeline": tl,
        "summary": {
            "total_template_inputs": total_template,
            "written_from_excel": written,
            "string_constants": len(string_constants),
            "rounded_promoted": rounded,
            "kept_from_template": kept_from_template,
            "skipped": skipped,
            "flagged_below_threshold": flagged,
        },
        "string_constants": [
            {"id": sc["input_id"], "name": sc["name"], "value": sc["value"]}
            for sc in string_constants
        ],
        "rounded_items": write_summary.get("rounded_items", []),
        "flagged_items": write_summary.get("flagged_items", []),
        "output_path": str(output_path),
    }

    report_path = output_dir / "import-report.json"
    with open(report_path, "w") as f:
        json.dump(import_report, f, indent=2)

    print(f"\n{'='*50}")
    print(f"IMPORT SUMMARY")
    print(f"{'='*50}")
    print(f"  Written from Excel:     {written} ({rounded} promoted from rounding)")
    print(f"  Kept from template:     {kept_from_template}")
    print(f"  Skipped (no data):      {skipped}")
    print(f"  Flagged (<{write_threshold}%):    {flagged}")
    print(f"\n  Output: {output_path}")
    print(f"  Report: {report_path}")


if __name__ == "__main__":
    main()

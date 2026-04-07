#!/usr/bin/env python3
"""
DSO Digital Presence Audit — Live Research Script
For dimensions flagged UNVERIFIABLE in the batch results, this script
runs real-time Messages API calls WITH web search to fill the gaps.

Typical use case: D4 Market Voice (patient reviews, Glassdoor ratings)
and D1 Discoverability (local map pack, platform profiles) for organisations
where Claude's training knowledge was insufficient.

Usage:
    export ANTHROPIC_API_KEY=sk-ant-...

    # Research all UNVERIFIABLE dimensions:
    python live_research.py

    # Research a specific organisation:
    python live_research.py DSO-019

    # Research a specific dimension for all orgs:
    python live_research.py --dimension D4

Output:
    live_research_results.json  — updated scores for flagged dimensions
    Optionally updates dso_audit_database.xlsx if --update-spreadsheet flag used
"""

import json
import os
import sys
import time
import anthropic
from openpyxl import load_workbook

RESEARCH_SYSTEM_PROMPT = """You are a forensic digital presence analyst. Use web search to research the organisation and score the specific dimension requested.

Return ONLY valid JSON in this format:
{
  "org_id": "string",
  "org_name": "string",
  "dimension": "D1" through "D5",
  "score": number (use decimals, e.g. 6.5),
  "rationale": "2-3 sentences with specific evidence found via web search, citing sources",
  "sources_checked": ["list of URLs or platforms searched"],
  "confidence": "HIGH" / "MEDIUM" / "LOW"
}"""

DIMENSION_PROMPTS = {
    "D1": """Research {org_name}'s digital discoverability as a {segment}.

For DSO: Check local map pack presence for their key markets, Google Business Profile completeness, Healthgrades/Zocdoc profiles, brand search results, location page indexation.
For Dental Technology: Check Google search for brand and category terms, LinkedIn presence and activity, dental trade press visibility, conference listings.

Search for: "{org_name} dental" and "{org_name} Google Business Profile" and "{org_name} Healthgrades" (for DSO).

Score D1 Discoverability 1-10 using the rubric. Return JSON only.""",

    "D2": """Research {org_name}'s digital credibility signals as a {segment}.

For DSO: Check for clinician profiles with credentials, accreditations, content recency, institutional recognition.
For Dental Technology: Search for FDA clearances, peer-reviewed publications, named KOL endorsements, clinical outcomes data, regulatory approvals.

Search for: "{org_name} FDA clearance" and "{org_name} clinical study" and "{org_name} peer reviewed".

Score D2 Credibility Signal 1-10. Return JSON only.""",

    "D3": """Research {org_name}'s digital identity coherence as a {segment}.

Check: Consistency of branding across website, social media, Google listings, LinkedIn. For DSOs check acquisition integration. For DenTech check product portfolio coherence.

Search for: "{org_name}" across multiple channels, check social media accounts, look for any sub-brand confusion.

Score D3 Identity Coherence 1-10. Return JSON only.""",

    "D4": """Research {org_name}'s market voice — what third parties say about them.

For DSO: Search Glassdoor rating and employee count, Google Reviews average, Healthgrades rating, any press coverage tone, BBB complaints or regulatory actions.
For Dental Technology: Search dental trade press mentions (Dental Economics, Dentistry Today, DrBicuspid), clinician peer commentary, analyst coverage, any regulatory issues.

Specific searches: "{org_name} Glassdoor" and "{org_name} Google reviews" and "{org_name} dental news 2025".

Score D4 Market Voice 1-10. Return JSON only.""",

    "D5": """Research {org_name}'s competitive digital position.

Identify their 3-5 direct competitors and compare digital presence. For DSOs compare local digital strength in overlapping markets. For DenTech compare in the same solution category.

Search for competitors and compare: brand awareness, review profiles, trade press presence.

Score D5 Competitive Delta 1-10 relative to named competitors. Return JSON only.""",
}


def find_unverifiable_dimensions(spreadsheet_path):
    """Scan spreadsheet for UNVERIFIABLE flags and return list of (org_id, org_name, segment, dimension)."""
    targets = []
    try:
        wb = load_workbook(spreadsheet_path)
        ws = wb["Scores"]

        # Column indices (1-based): D1 rat=22, D2=23, D3=24, D4=25, D5=26
        rat_cols = {"D1": 22, "D2": 23, "D3": 24, "D4": 25, "D5": 26}
        score_cols = {"D1": 6, "D2": 7, "D3": 8, "D4": 9, "D5": 10}

        for row in ws.iter_rows(min_row=3, values_only=True):
            if not row[0]:  # empty row
                continue
            org_id = row[0]
            org_name = row[2] or ""
            segment = row[1] or ""

            for dim, col_idx in rat_cols.items():
                rationale = str(row[col_idx - 1] or "")
                if "UNVERIFIABLE" in rationale.upper():
                    targets.append({
                        "org_id": org_id,
                        "org_name": org_name,
                        "segment": segment,
                        "dimension": dim,
                        "current_score": row[score_cols[dim] - 1],
                    })

    except FileNotFoundError:
        print(f"Spreadsheet not found: {spreadsheet_path}")

    return targets


def research_dimension(client, org_id, org_name, segment, dimension):
    """Run a live web search research call for a single dimension."""
    prompt_template = DIMENSION_PROMPTS.get(dimension, DIMENSION_PROMPTS["D4"])
    prompt = prompt_template.format(org_name=org_name, segment=segment)

    try:
        response = client.messages.create(
            model="claude-sonnet-4-6",
            max_tokens=1500,
            system=RESEARCH_SYSTEM_PROMPT,
            tools=[{
                "type": "web_search_20250305",
                "name": "web_search",
                "max_uses": 4,
            }],
            messages=[{"role": "user", "content": prompt}]
        )

        # Extract text response
        text = ""
        for block in response.content:
            if hasattr(block, "text"):
                text += block.text

        text = text.strip()
        if text.startswith("```"):
            text = text.split("\n", 1)[-1]
            text = text.rsplit("```", 1)[0].strip()

        result = json.loads(text)
        result["org_id"] = org_id
        result["org_name"] = org_name
        result["segment"] = segment
        return result

    except Exception as e:
        return {
            "org_id": org_id,
            "org_name": org_name,
            "segment": segment,
            "dimension": dimension,
            "score": None,
            "rationale": f"Research failed: {str(e)}",
            "error": str(e),
        }


def update_spreadsheet(spreadsheet_path, live_results):
    """Update specific cells in the spreadsheet with live research results."""
    wb = load_workbook(spreadsheet_path)
    ws = wb["Scores"]

    score_cols = {"D1": 6, "D2": 7, "D3": 8, "D4": 9, "D5": 10}
    rat_cols = {"D1": 22, "D2": 23, "D3": 24, "D4": 25, "D5": 26}

    # Build org_id -> row mapping
    org_rows = {}
    for row_idx, row in enumerate(ws.iter_rows(min_row=3, values_only=True), start=3):
        if row[0]:
            org_rows[row[0]] = row_idx

    updated = 0
    for result in live_results:
        if result.get("error"):
            continue
        org_id = result.get("org_id")
        dimension = result.get("dimension")
        score = result.get("score")
        rationale = result.get("rationale", "")
        sources = result.get("sources_checked", [])

        if org_id not in org_rows or not score:
            continue

        row_idx = org_rows[org_id]
        score_col = score_cols.get(dimension)
        rat_col = rat_cols.get(dimension)

        if score_col:
            ws.cell(row=row_idx, column=score_col).value = score
        if rat_col:
            sources_note = f" | Sources: {', '.join(sources[:3])}" if sources else ""
            ws.cell(row=row_idx, column=rat_col).value = f"[LIVE RESEARCH] {rationale}{sources_note}"

        updated += 1

    wb.save(spreadsheet_path)
    print(f"Updated {updated} cells in {spreadsheet_path}")


def main():
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        raise ValueError("Set ANTHROPIC_API_KEY environment variable.")

    client = anthropic.Anthropic(api_key=api_key)
    spreadsheet_path = "dso_audit_database.xlsx"
    results_path = "live_research_results.json"

    # Parse arguments
    target_org = None
    target_dim = None
    update_sheet = "--update-spreadsheet" in sys.argv

    for arg in sys.argv[1:]:
        if arg.startswith("DSO-") or arg.startswith("DT-"):
            target_org = arg
        elif arg.startswith("D") and arg[1:].isdigit():
            target_dim = arg
        elif arg == "--update-spreadsheet":
            continue

    # Find targets
    if target_org:
        # Manual entry for a specific org
        targets = [{
            "org_id": target_org,
            "org_name": target_org,
            "segment": "DSO" if target_org.startswith("DSO") else "Dental Technology",
            "dimension": target_dim or "D4",
        }]
    else:
        targets = find_unverifiable_dimensions(spreadsheet_path)
        if target_dim:
            targets = [t for t in targets if t["dimension"] == target_dim]

    if not targets:
        print("No UNVERIFIABLE dimensions found in spreadsheet (or spreadsheet not found).")
        print("Run poll_and_parse.py first, then run this script.")
        return

    print(f"Found {len(targets)} dimensions to research live.")
    print("Note: Each call uses web search ($0.01/search). Estimated cost: "
          f"~${len(targets) * 0.04:.2f} at 4 searches per call.\n")

    # Load existing results if any
    existing = {}
    if os.path.exists(results_path):
        with open(results_path) as f:
            existing = json.load(f)

    results = list(existing.values()) if existing else []

    for i, target in enumerate(targets, start=1):
        org_id = target["org_id"]
        org_name = target["org_name"]
        segment = target["segment"]
        dimension = target["dimension"]

        key = f"{org_id}_{dimension}"
        if key in existing:
            print(f"  [{i}/{len(targets)}] SKIP {org_id} {dimension} (already researched)")
            continue

        print(f"  [{i}/{len(targets)}] Researching {org_name} — {dimension}...", end="", flush=True)
        result = research_dimension(client, org_id, org_name, segment, dimension)
        results.append(result)

        score = result.get("score", "ERROR")
        confidence = result.get("confidence", "")
        print(f" Score: {score} ({confidence})")

        # Save incrementally
        existing[key] = result
        with open(results_path, "w") as f:
            json.dump(existing, f, indent=2)

        # Rate limiting — be gentle
        if i < len(targets):
            time.sleep(1)

    # Update spreadsheet if requested
    if update_sheet:
        print(f"\nUpdating spreadsheet with {len(results)} live results...")
        update_spreadsheet(spreadsheet_path, results)

    print(f"\nResults saved to {results_path}")
    print("Run with --update-spreadsheet to write scores back to dso_audit_database.xlsx")


if __name__ == "__main__":
    main()

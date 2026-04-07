#!/usr/bin/env python3
"""
DSO Digital Presence Audit — Poll & Parse Results
Checks batch status, retrieves results when complete, and writes all scores
into the database spreadsheet.

Usage:
    export ANTHROPIC_API_KEY=sk-ant-...
    python poll_and_parse.py

    # Or pass a specific batch ID:
    python poll_and_parse.py msgbatch_XXXXXXX

Output:
    dso_audit_database.xlsx — updated with all 164 organisation scores
"""

import json
import os
import sys
import time
import anthropic
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ─────────────────────────────────────────────────────────────────────────────
# FRAMEWORK WEIGHT MATRICES (from Rubric v1.1)
# ─────────────────────────────────────────────────────────────────────────────
F1_WEIGHTS = {"d1": 0.25, "d2": 0.20, "d3": 0.10, "d4": 0.35, "d5": 0.10}
F2_WEIGHTS = {"d1": 0.15, "d2": 0.40, "d3": 0.15, "d4": 0.20, "d5": 0.10}
F3_WEIGHTS = {"d1": 0.10, "d2": 0.25, "d3": 0.20, "d4": 0.20, "d5": 0.25}

MI_BANDS = [
    (3.0, float("inf"), "Severe Mismatch"),
    (1.5, 3.0, "Moderate Mismatch"),
    (-1.5, 1.5, "Acceptable"),
    (float("-inf"), -1.5, "Positive Signal"),
]

PRESENCE_TIERS = [
    (7.5, float("inf"), "Sector Leader"),
    (5.5, 7.5, "Competitive"),
    (3.5, 5.5, "Underperforming"),
    (float("-inf"), 3.5, "Liability"),
]


def calc_framework(scores, weights):
    return sum(scores[k] * weights[k] for k in weights)


def mi_band(mi):
    for lo, hi, label in MI_BANDS:
        if lo <= mi < hi:
            return label
    return "Acceptable"


def presence_tier(ops):
    for lo, hi, label in PRESENCE_TIERS:
        if lo < ops <= hi:
            return label
    return "Liability"


# ─────────────────────────────────────────────────────────────────────────────
# SPREADSHEET SETUP
# ─────────────────────────────────────────────────────────────────────────────
COLUMNS = [
    ("ID", 8),
    ("Segment", 14),
    ("Organisation", 32),
    ("Tier", 10),
    ("Audit Date", 12),
    ("D1 Discoverability", 10),
    ("D2 Credibility Signal", 10),
    ("D3 Identity Coherence", 10),
    ("D4 Market Voice", 10),
    ("D5 Competitive Delta", 10),
    ("F1 Patient & Talent", 12),
    ("F2 Clinical Credibility", 12),
    ("F3 Investor & PE", 12),
    ("OPS", 8),
    ("Self-Presentation", 14),
    ("Market Perception", 14),
    ("MI", 8),
    ("MI Band", 20),
    ("Presence Tier", 18),
    ("Priority Gap", 24),
    ("Contested Flag", 20),
    ("D1 Rationale", 55),
    ("D2 Rationale", 55),
    ("D3 Rationale", 55),
    ("D4 Rationale", 55),
    ("D5 Rationale", 55),
    ("Scoring Notes", 55),
]

C_DARK = "1A1A2E"
C_MID = "2D4A6E"
C_GOLD = "C9A84C"
C_LIGHT = "D9E8F5"
C_CALC = "EAF4FF"
C_WHITE = "FFFFFF"
C_SCORED = "D4EDDA"
C_WARN = "FFF3CD"

thin = Side(style="thin", color="BBBBBB")
border = Border(left=thin, right=thin, top=thin, bottom=thin)


def hdr_style(cell, bg=C_DARK, fg=C_WHITE, bold=True):
    cell.font = Font(name="Arial", bold=bold, color=fg, size=9)
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = border


def data_style(cell, bg=C_WHITE, center=False, bold=False, size=9):
    cell.font = Font(name="Arial", size=size, bold=bold)
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(
        horizontal="center" if center else "left",
        vertical="top",
        wrap_text=True
    )
    cell.border = border


def build_empty_workbook(path):
    """Create the spreadsheet shell with headers."""
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "Scores"
    ws.freeze_panes = "C3"

    # Group header row
    groups = [
        (1, 5, "IDENTIFICATION", C_DARK),
        (6, 10, "DIMENSION SCORES (1–10)", C_MID),
        (11, 13, "FRAMEWORK SCORES", C_MID),
        (14, 20, "CALCULATED OUTPUTS", C_GOLD),
        (21, 21, "STATUS", C_MID),
        (22, 27, "RATIONALE", C_DARK),
    ]
    for start, end, label, color in groups:
        ws.merge_cells(start_row=1, start_column=start, end_row=1, end_column=end)
        cell = ws.cell(row=1, column=start, value=label)
        fg = "1A1A2E" if color == C_GOLD else C_WHITE
        hdr_style(cell, bg=color, fg=fg)

    # Column headers
    ws.row_dimensions[1].height = 20
    ws.row_dimensions[2].height = 38
    for i, (label, width) in enumerate(COLUMNS, start=1):
        ws.column_dimensions[get_column_letter(i)].width = width
        cell = ws.cell(row=2, column=i, value=label)
        hdr_style(cell, bg=C_MID)

    # Rubric Reference sheet
    ws2 = wb.create_sheet("Rubric Reference")
    ref = [
        ("FRAMEWORK WEIGHTS", ""),
        ("", "F1 Patient & Talent  |  F2 Clinical Credibility  |  F3 Investor & PE"),
        ("D1 Discoverability", "F1: 25%  |  F2: 15%  |  F3: 10%"),
        ("D2 Credibility Signal", "F1: 20%  |  F2: 40%  |  F3: 25%"),
        ("D3 Identity Coherence", "F1: 10%  |  F2: 15%  |  F3: 20%"),
        ("D4 Market Voice", "F1: 35%  |  F2: 20%  |  F3: 20%"),
        ("D5 Competitive Delta", "F1: 10%  |  F2: 10%  |  F3: 25%"),
        ("", ""),
        ("FORMULAS", ""),
        ("F1", "(D1 x 0.25)+(D2 x 0.20)+(D3 x 0.10)+(D4 x 0.35)+(D5 x 0.10)"),
        ("F2", "(D1 x 0.15)+(D2 x 0.40)+(D3 x 0.15)+(D4 x 0.20)+(D5 x 0.10)"),
        ("F3", "(D1 x 0.10)+(D2 x 0.25)+(D3 x 0.20)+(D4 x 0.20)+(D5 x 0.25)"),
        ("OPS", "(F1+F2+F3) / 3"),
        ("MI", "avg(D1,D2,D3) minus D4"),
        ("", ""),
        ("MI BANDS", ""),
        ("Severe Mismatch", "MI > +3.0"),
        ("Moderate Mismatch", "MI +1.5 to +3.0"),
        ("Acceptable", "MI -1.5 to +1.5"),
        ("Positive Signal", "MI < -1.5"),
        ("", ""),
        ("PRESENCE TIERS", ""),
        ("Sector Leader", "OPS > 7.5"),
        ("Competitive", "OPS 5.5 to 7.5"),
        ("Underperforming", "OPS 3.5 to 5.5"),
        ("Liability", "OPS < 3.5"),
        ("", ""),
        ("SCORING SCALE", ""),
        ("9-10 Dominant", "Best-in-class. Named evidence required."),
        ("7-8 Strong", "Clear competence, minor gaps. Net asset."),
        ("5-6 Present", "Exists but inconsistently. Gaps visible."),
        ("3-4 Weak", "Materially underperforming. Documented liability."),
        ("1-2 Absent", "Missing or actively harmful. Named evidence required."),
    ]
    ws2.column_dimensions["A"].width = 22
    ws2.column_dimensions["B"].width = 65
    for i, (a, b) in enumerate(ref, start=1):
        is_section = a and not b
        ca = ws2.cell(row=i, column=1, value=a)
        cb = ws2.cell(row=i, column=2, value=b)
        ws2.row_dimensions[i].height = 16
        for cell in (ca, cb):
            cell.font = Font(name="Arial", bold=is_section, size=10,
                             color=C_GOLD if is_section else "1A1A2E")
            cell.fill = PatternFill("solid", fgColor=C_DARK if is_section else C_WHITE)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            cell.border = border

    wb.save(path)
    print(f"Workbook shell created: {path}")


def write_result_row(ws, row_num, result):
    """Write a parsed result dict to a spreadsheet row."""
    scores = {k: result[k] for k in ("d1", "d2", "d3", "d4", "d5")}
    f1 = calc_framework(scores, F1_WEIGHTS)
    f2 = calc_framework(scores, F2_WEIGHTS)
    f3 = calc_framework(scores, F3_WEIGHTS)
    ops = (f1 + f2 + f3) / 3
    sp = (scores["d1"] + scores["d2"] + scores["d3"]) / 3
    mp = scores["d4"]
    mi = sp - mp

    is_contested = bool(result.get("contested_flag", "").strip())
    row_bg = C_WARN if is_contested else (C_LIGHT if row_num % 2 == 1 else C_WHITE)

    values = [
        result.get("org_id", ""),
        result.get("segment", ""),
        result.get("org_name", ""),
        result.get("tier", ""),
        "Apr-26",
        scores["d1"],
        scores["d2"],
        scores["d3"],
        scores["d4"],
        scores["d5"],
        round(f1, 3),
        round(f2, 3),
        round(f3, 3),
        round(ops, 3),
        round(sp, 3),
        round(mp, 3),
        round(mi, 3),
        mi_band(mi),
        presence_tier(ops),
        result.get("priority_gap", ""),
        result.get("contested_flag", ""),
        result.get("d1_rationale", ""),
        result.get("d2_rationale", ""),
        result.get("d3_rationale", ""),
        result.get("d4_rationale", ""),
        result.get("d5_rationale", ""),
        result.get("scoring_notes", ""),
    ]

    ws.row_dimensions[row_num].height = 70

    for col_idx, value in enumerate(values, start=1):
        cell = ws.cell(row=row_num, column=col_idx, value=value)
        is_score = col_idx in (6, 7, 8, 9, 10)
        is_calc = col_idx in (11, 12, 13, 14, 15, 16, 17, 18, 19)
        bg = C_CALC if is_calc else row_bg

        data_style(cell, bg=bg, center=(is_score or is_calc))

        if is_score or col_idx == 14:
            cell.number_format = "0.0"
        if col_idx in (11, 12, 13, 15, 16, 17):
            cell.number_format = "0.00"


# ─────────────────────────────────────────────────────────────────────────────
# MAIN POLL + PARSE LOGIC
# ─────────────────────────────────────────────────────────────────────────────
def get_batch_id():
    if len(sys.argv) > 1:
        return sys.argv[1]
    try:
        with open("batch_id.txt") as f:
            return f.read().strip()
    except FileNotFoundError:
        raise ValueError("No batch_id.txt found. Pass batch ID as argument or run run_batch.py first.")


def poll_until_complete(client, batch_id, poll_interval=30):
    print(f"Polling batch {batch_id}...")
    while True:
        batch = client.messages.batches.retrieve(batch_id)
        status = batch.processing_status
        counts = batch.request_counts

        print(f"  Status: {status} | "
              f"Processing: {counts.processing} | "
              f"Succeeded: {counts.succeeded} | "
              f"Errored: {counts.errored} | "
              f"Cancelled: {counts.canceled}")

        if status == "ended":
            print(f"\nBatch complete.")
            print(f"  Succeeded: {counts.succeeded}")
            print(f"  Errored:   {counts.errored}")
            print(f"  Cancelled: {counts.canceled}")
            print(f"  Expired:   {counts.expired}")
            return batch

        print(f"  Waiting {poll_interval}s...")
        time.sleep(poll_interval)


def parse_results(client, batch_id):
    """Stream results and parse JSON from each successful response."""
    parsed = {}
    errors = []

    for result in client.messages.batches.results(batch_id):
        cid = result.custom_id

        if result.result.type == "succeeded":
            message = result.result.message
            # Extract text content
            text = ""
            for block in message.content:
                if hasattr(block, "text"):
                    text += block.text

            # Clean and parse JSON
            text = text.strip()
            # Strip markdown fences if present
            if text.startswith("```"):
                text = text.split("\n", 1)[-1]
                text = text.rsplit("```", 1)[0].strip()

            try:
                data = json.loads(text)
                # Ensure numeric scores
                for key in ("d1", "d2", "d3", "d4", "d5"):
                    data[key] = float(data.get(key, 5.0))
                parsed[cid] = data
            except json.JSONDecodeError as e:
                errors.append({"id": cid, "error": f"JSON parse error: {e}", "raw": text[:200]})

        elif result.result.type == "errored":
            errors.append({
                "id": cid,
                "error": str(result.result.error),
                "raw": ""
            })

    return parsed, errors


def write_to_spreadsheet(parsed_results, errors, output_path):
    """Write all results to the spreadsheet."""
    if not os.path.exists(output_path):
        build_empty_workbook(output_path)

    wb = load_workbook(output_path)
    ws = wb["Scores"]

    # Clear existing data rows (keep headers rows 1-2)
    for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
        for cell in row:
            cell.value = None

    # Sort results: DSO first (by ID number), then DenTech
    dso_results = {k: v for k, v in parsed_results.items() if k.startswith("DSO")}
    dt_results = {k: v for k, v in parsed_results.items() if k.startswith("DT")}

    def sort_key(item):
        parts = item[0].split("-")
        return (parts[0], int(parts[1]) if parts[1].isdigit() else 999)

    sorted_results = (
        sorted(dso_results.items(), key=sort_key) +
        sorted(dt_results.items(), key=sort_key)
    )

    current_row = 3
    for org_id, result in sorted_results:
        result["org_id"] = org_id
        write_result_row(ws, current_row, result)
        current_row += 1

    # Write error rows if any
    if errors:
        for err in errors:
            ws.cell(row=current_row, column=1, value=err["id"])
            ws.cell(row=current_row, column=21, value=f"PARSE ERROR: {err['error'][:100]}")
            ws.cell(row=current_row, column=27, value=err.get("raw", "")[:200])
            current_row += 1

    wb.save(output_path)
    print(f"\nSpreadsheet written: {output_path}")
    print(f"  Organisations scored: {len(sorted_results)}")
    print(f"  Errors logged:        {len(errors)}")


def main():
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        raise ValueError("Set ANTHROPIC_API_KEY environment variable.")

    client = anthropic.Anthropic(api_key=api_key)
    batch_id = get_batch_id()

    # Poll until complete
    batch = poll_until_complete(client, batch_id, poll_interval=30)

    # Parse results
    print("\nRetrieving and parsing results...")
    parsed, errors = parse_results(client, batch_id)
    print(f"Parsed: {len(parsed)} results | Errors: {len(errors)}")

    if errors:
        print("\nErrors:")
        for e in errors:
            print(f"  {e['id']}: {e['error']}")

    # Write to spreadsheet
    output_path = "dso_audit_database.xlsx"
    write_to_spreadsheet(parsed, errors, output_path)

    # Save error log
    if errors:
        with open("batch_errors.json", "w") as f:
            json.dump(errors, f, indent=2)
        print(f"Error details saved to batch_errors.json")

    print("\nDone. Review dso_audit_database.xlsx.")


if __name__ == "__main__":
    main()

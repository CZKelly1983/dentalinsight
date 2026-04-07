# DSO Digital Presence Audit — Batch Scoring System

Scores all 164 organisations (90 DSO + 74 Dental Technology) via the
Anthropic Message Batches API. Results write directly into the database
spreadsheet.

---

## Prerequisites

1. An Anthropic API key (separate from claude.ai — get one at console.anthropic.com)
2. Python 3.8+
3. Install dependencies:

```bash
pip install -r requirements.txt
```

---

## Step 1 — Submit the batch

```bash
export ANTHROPIC_API_KEY=sk-ant-YOUR_KEY_HERE
python run_batch.py
```

This submits 164 requests simultaneously. You'll see:
```
Submitting batch: 164 organisations...
Success!
Batch ID:  msgbatch_XXXXXXXXXXXXXXXX
Status:    in_progress
Expires:   2026-04-09T...
Saved to batch_id.txt
```

**Cost estimate:** ~164 requests × ~1,500 tokens average = ~246K tokens input
at $3/MTok (Sonnet 4.6) × 50% batch discount = ~$0.37 total.
Plus ~164 × ~600 tokens output = ~$0.15. Total: ~$0.50 for all 164 orgs.

---

## Step 2 — Wait and retrieve results

Batches typically complete within 1 hour. Poll and parse:

```bash
python poll_and_parse.py
```

This polls every 30 seconds until complete, then:
- Parses all 164 JSON responses
- Calculates F1/F2/F3/OPS/MI from dimension scores
- Writes everything into `dso_audit_database.xlsx`

---

## Step 3 — Fill gaps with live research (optional)

The batch runs without web search (not supported in async batch mode).
Dimensions where Claude's training knowledge was insufficient are flagged
UNVERIFIABLE in the rationale column.

To research those with live web search:

```bash
# Research all UNVERIFIABLE dimensions:
python live_research.py --update-spreadsheet

# Research a specific organisation:
python live_research.py DSO-019 --update-spreadsheet

# Research a specific dimension across all orgs:
python live_research.py --dimension D4 --update-spreadsheet
```

**D4 Market Voice** is most likely to need live research (review ratings,
Glassdoor scores change over time). D1 for smaller orgs may also benefit.

Live research uses web search at $0.01/search, ~4 searches per dimension.
Budget: ~$0.04 per dimension researched.

---

## Output files

| File | Description |
|------|-------------|
| `batch_id.txt` | Batch ID — keep this until results retrieved |
| `dso_audit_database.xlsx` | Main database with all scores |
| `live_research_results.json` | Results from live research runs |
| `batch_errors.json` | Any parse errors from batch (if any) |

---

## Spreadsheet structure

**Scores sheet** (main data):
- Columns A–E: Identification (ID, Segment, Organisation, Tier, Date)
- Columns F–J: Dimension scores D1–D5
- Columns K–M: Framework scores F1/F2/F3 (calculated)
- Columns N–S: OPS, MI, MI Band, Presence Tier, Priority Gap
- Columns T–U: Contested Flag, Status
- Columns V–AB: Rationale for each dimension + Scoring Notes

**Rubric Reference sheet**: Framework weights, formulas, MI bands, Presence Tiers, scoring scale.

---

## Important notes

1. **Batch API vs live API**: Batch is async, 50% cheaper, no web search.
   Live API has web search but costs 2× and runs sequentially.

2. **Score quality**: Batch scores reflect Claude's training knowledge to
   April 2026. For fast-moving metrics (review ratings, Glassdoor scores,
   recent press), use live_research.py to update.

3. **Contested cases**: Any score where two dimensions are within 0.5 points
   for Priority Gap gets flagged CONTESTED. Review these manually before
   using for commercial conversations.

4. **Re-running**: You can re-run run_batch.py at any time to re-score
   everything. Each run creates a new batch. Results overwrite the spreadsheet.

---

## Troubleshooting

**"No batch_id.txt found"**: Run run_batch.py first, or pass the batch ID directly:
```bash
python poll_and_parse.py msgbatch_XXXXXXXXXXXXXXXX
```

**Parse errors in batch_errors.json**: The model returned non-JSON output.
Re-run live_research.py for those specific orgs.

**Rate limits**: The Batch API has high throughput limits. 164 requests
should not hit limits at normal API tiers.

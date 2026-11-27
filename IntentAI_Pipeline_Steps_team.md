# IntentAI — Pipeline Steps Reference

**Reference file:** `mock_intent.xlsx` — 10-sheet Clinical Implementation Grid (open this alongside this doc)
**Pipeline output:** `mock_xml.xml` — XSD-validated XML with field-level confidence and provenance

---

## Step 1 — Ingest & Preprocess

> **Excel ref:** Open `mock_intent.xlsx` — notice it has 10 sheets. Step 1 reads all of them and produces one `raw_sections[]` entry per sheet.

| | |
|---|---|
| **LLM call** | No |
| **What it does** | Detects file type via magic bytes (not extension). Runs SHA-256 dedup check. Reads Excel with openpyxl two-pass: Pass 1 captures formula strings for cross-ref detection, Pass 2 captures computed values. For PDF: sends to OCR. |
| **Input** | Raw document file (Excel / PDF / Word) |
| **Output** | `raw_sections[]` — one entry per sheet with headers + sample rows + counts. File metadata (client, carrier, date, sha256, file type). |

**Sample output — `step1_ingest.json`:**
```json
{
  "output": {
    "format": "xlsx",
    "client_name": "Meridian Global Services dba MGS",
    "carrier_id": "72X4",
    "effective_date": "1/1/25",
    "status": "ingested",
    "sheets": [
      { "sheet": "Client Signature", "row_count": 15, "col_count": 7 },
      { "sheet": "Drug Selection",   "row_count": 64, "col_count": 6 },
      { "sheet": "Drug List - CAP",  "row_count": 32, "col_count": 4 }
    ]
  }
}
```

---

## Step 2a — Section Classifier

> **Excel ref:** Open `mock_intent.xlsx` — look at the sheet tabs. Step 2a classifies each tab as a type. `Client Signature` is admin (skipped). `Drug List - CAP` and `Drug Selection` are `decision_grid` (processed). Sheet name + first 5 data rows are all that's sent to the LLM.

| | |
|---|---|
| **LLM call** | Yes — one call per sheet, < 200 tokens |
| **What it does** | Sends sheet name + header row + 5 sample data rows to the LLM. LLM classifies the sheet type. Administrative sheets (`metadata` type) are skipped — no further processing. |
| **Input** | Sheet name + 5-row sample per sheet |
| **Output** | `classifications[]` — per sheet: `{sheet, type, confidence, rationale}` |
| **Sheet types** | `decision_grid` · `selection_table` · `lookup_reference` · `metadata` · `addendum` · `unknown` |

**Sample output — `step2_Drug_List_CAP_characterize.json`:**
```json
{
  "classification": {
    "type": "decision_grid",
    "confidence": "HIGH",
    "rationale": "Sheet organises drug categories with corresponding internal codes and decision-related columns."
  }
}
```

**All 10 sheets classified from `mock_intent.xlsx`:**
```
Client Signature          → metadata        [HIGH]   skipped
Drug Selection            → decision_grid   [HIGH]
HCR-ACA                   → decision_grid   [MEDIUM]
CDH Preventative Meds     → decision_grid   [HIGH]
Drug List - CAP           → decision_grid   [HIGH]
Formulary                 → selection_table [MEDIUM]
Refill Too Soon           → selection_table [MEDIUM]
Health and Safety         → decision_grid   [HIGH]
Emerg Benefits            → decision_grid   [MEDIUM]
BAC Addendum              → addendum        [HIGH]   skipped
```

---

## Step 2b — Column Role Profiling (Hybrid Library)

> **Excel ref:** Open `mock_intent.xlsx`, go to `Drug List - CAP`. The 4 column headers are `Categories`, `Standard DL# Internal Use`, `Yes/No`, `Note to IPM`. Step 2b assigns each a role — `reference`, `id`, `decision`, `freetext` — so downstream steps know which column is the field name and which is the client's answer. If all 4 headers are already in the Global Column Role Library (warm run), zero LLM calls are made.

| | |
|---|---|
| **LLM call** | Conditional — 0 calls if all columns are in the library; one batch call per sheet for unknown columns only |
| **What it does** | Looks up every column header in the Global Column Role Library. Known columns → role from library, zero LLM. Unknown columns → single LLM gap-discovery call returning role + value patterns. Results written back to library as provisional entries. |
| **Input** | Column headers + 8 sample rows + currently-known column list |
| **Output** | `column_profile[]` per sheet — per column: `{name, role, format, source}`. Updated library entries. |
| **Column roles** | `reference` (row label / field name) · `decision` (client's answer) · `freetext` (notes) · `id` (internal code) |

**Sample — column profile output for `Drug List - CAP`:**
```json
[
  { "name": "Categories",              "role": "reference", "format": "text",    "source": "global_library" },
  { "name": "Standard DL# Internal",  "role": "id",        "format": "numeric", "source": "global_library" },
  { "name": "Yes/No",                  "role": "decision",  "format": "enum",    "source": "global_library" },
  { "name": "Note to IPM ...",         "role": "freetext",  "format": "text",    "source": "global_library" }
]
```

**Library lookup stats — warm run (all 4 columns already known):**
```json
{
  "columns_resolved_from_library": 4,
  "columns_needing_gap_discovery": 0,
  "llm_calls_avoided": 4,
  "llm_calls_made": 0
}
```

**Global Column Role Library key format — `{sheet_type}|{column_name}`:**
```json
{
  "decision_grid|Categories":      { "role": "reference", "format": "text",  "provisional": false },
  "decision_grid|Client Decision": { "role": "decision",  "format": "enum",  "provisional": true  }
}
```

**Per-Client Value Pattern Library — `{sheet_type}|{column_name}` → patterns:**
```json
{
  "decision_grid|Client Decision": {
    "patterns": [
      { "regex": "^$",      "normalise_to": "EMPTY" },
      { "regex": "^30/90$", "normalise_to": "30/90", "provisional": true }
    ]
  }
}
```
> Each pattern is a regex. If a cell value matches → resolved by Python, zero LLM. Patterns grow after every run.

---

## Step 2c — Bulk Normalisation

> **Excel ref:** Open `mock_intent.xlsx`, go to `Drug List - CAP`, look at the `Yes/No` column. Most cells are blank or contain `Yes`/`No`. Step 2c runs through every cell in every `decision` column and maps it to a canonical token. Cells that don't match any known pattern become `ANOMALY` and are queued for Step 4.

| | |
|---|---|
| **LLM call** | No — pure Python |
| **What it does** | Applies value patterns from Step 2b to every row. Per decision-column cell: tries per-client library regex first, then built-in decision map (`yes`→`YES`, `include`→`INCLUDE` etc.), then inline shortcuts (checkbox, carry-forward, date). No match → `ANOMALY` → anomaly queue. |
| **Input** | All rows from `raw_sections[]` + `column_profiles` + `value_patterns.json` |
| **Output** | `normalised_sections[]` — all rows with normalised values. `anomalies[]` — `{sheet, row_idx, col_name, raw_value, exception_type}` |

**Normalisation precedence (no LLM at any layer):**
```
1. Inline shortcuts  →  ☐ = UNCHECKED  |  ✓ = CHECKED  |  "same as prev" = CARRY_FORWARD  |  "1/1/25" = DATE:1/1/25
2. Per-client regex  →  value_patterns.json fullmatch (client-specific shorthand)
3. Built-in map      →  yes/no/include/exclude/x/suppress/soft block/hard block etc.
4. No match + non-empty  →  ANOMALY → anomaly queue → Step 4
```

**Sample — Step 2c scans every row × every decision column (`Drug List - CAP`, 4 rows shown):**

> The scanner iterates: for each sheet → for each row → for each cell whose column role = `decision`. `reference` and `id` columns are passed through unchanged. Only `decision` cells go through normalisation.

```
Sheet: Drug List - CAP
Columns: Categories[reference]  |  Standard DL# Internal[id]  |  Yes/No[decision]  |  Note to IPM[freetext]

Row 2:  "Non-Sedating Antihistamines" | 247159 | ""          → Layer 1: no shortcut
                                                               Layer 2: regex ^$ matches → normalise_to: EMPTY
                                                               Result → YES/NO cell = EMPTY  ✓ resolved

Row 3:  "Anti-neoplastic Agents"      | 200701 | "Yes"       → Layer 1: no shortcut
                                                               Layer 2: no regex match
                                                               Layer 3: built-in map "yes" → YES
                                                               Result → YES/NO cell = YES  ✓ resolved

Row 4:  "Injectable Anti-neoplastic"  | 201179 | "same as prev" → Layer 1: inline shortcut match
                                                               Result → YES/NO cell = CARRY_FORWARD  ✓ resolved

Row 5:  "Antiobesity Agents"          | 200701 | "Carrier: 72X4" → Layer 1: no shortcut
                                                                    Layer 2: no regex match
                                                                    Layer 3: no map match
                                                                    Result → ANOMALY → anomaly queue ✗
```

**Output arrays after Step 2c:**

`normalised_sections[]` — all rows, all columns, decision cells replaced with canonical tokens:
```json
[
  { "sheet": "Drug List - CAP", "row_idx": 2, "cells": { "Categories": "Non-Sedating Antihistamines", "Standard DL# Internal": 247159, "Yes/No": "EMPTY",         "Note to IPM": "" } },
  { "sheet": "Drug List - CAP", "row_idx": 3, "cells": { "Categories": "Anti-neoplastic Agents",      "Standard DL# Internal": 200701, "Yes/No": "YES",           "Note to IPM": "" } },
  { "sheet": "Drug List - CAP", "row_idx": 4, "cells": { "Categories": "Injectable Anti-neoplastic",  "Standard DL# Internal": 201179, "Yes/No": "CARRY_FORWARD", "Note to IPM": "" } }
]
```

`anomalies[]` — only the cells that failed all 3 layers:
```json
[
  { "sheet": "Drug List - CAP", "row_idx": 5, "col_name": "Yes/No", "raw_value": "Carrier: 72X4", "exception_type": "ANOMALY" }
]
```

> Step 3 will consume `normalised_sections[]` to build named fields. Step 4 will consume `anomalies[]` to attempt resolution.

**Anomaly count from `mock_intent.xlsx`:** 188 cells across all sheets failed all 3 layers → queued for Step 4.

---

## Step 3 — Field Extraction

> **Excel ref:** Open `mock_intent.xlsx`, go to `Drug List - CAP`. Row 2: `Categories` = `Non-Sedating Antihistamines`, `Yes/No` = (blank → normalised to `NO`). Step 3 primary path reads: `reference` column value → field name (`nonsedating_antihistamines`), `decision` column value → extracted value (`NO`). That's the entire extraction logic for this sheet — no LLM needed.

| | |
|---|---|
| **LLM call** | Primary path: No. Fallback path: Yes — one call per chunk |
| **What it does** | **Primary path:** Sheets with a `reference` + `decision` column pair — Python maps reference column → field name (snake_case), decision column → value, freetext column → note. Confidence assigned by token type. **Fallback path:** Sheets with no reference+decision pair (e.g. `Formulary`) — full normalised rows sent to LLM with XSD field list + client glossary. |
| **Input** | `normalised_sections[]` + `column_profiles` + (fallback only) `client_glossary.yaml` + XSD field list |
| **Output** | `extracted_fields[]` — per field: `{field, value, confidence, score, note, sheet, source_ref, extraction_method}` |

**Confidence assignment — primary path, no LLM:**
```
HIGH  0.95  → value is a known token (YES, NO, INCLUDE, EXCLUDE, SELECTED ...)
HIGH  0.90  → INCLUDE_WITH_CODE:xxx or DATE:xxx
MEDIUM 0.70 → CARRY_FORWARD
ANOMALY 0.0 → anything else → anomaly queue
```

**Sample output — `step3_Drug_List_CAP_extract.json` (3 of 28 fields):**
```json
{
  "input":  { "extraction_method": "column_profile_mapping", "sheet": "Drug List - CAP" },
  "output": {
    "field_count": 28,
    "fields": [
      { "field": "nonsedating_antihistamines",           "value": "NO", "confidence": "HIGH", "score": 0.95, "source_ref": "Non-Sedating Antihistamines" },
      { "field": "antineoplastic_agents_cancer_drugs_all","value": "NO", "confidence": "HIGH", "score": 0.95, "source_ref": "Anti-neoplastic Agents (Cancer Drugs, All)" },
      { "field": "injectable_antineoplastic_agents",      "value": "NO", "confidence": "HIGH", "score": 0.95, "source_ref": "Injectable Anti-neoplastic Agents" }
    ]
  }
}
```

---

## Step 4 — Exception Triage (3-Tier)

> **Excel ref:** Open `mock_intent.xlsx`, go to `Drug Selection`. Column `Current Set-up` has values like `"30 Day Supply Retail and Mail"` — not a known token, becomes `ANOMALY` in Step 2c. Step 4 tries to resolve it through 3 tiers before sending it to a human.

| | |
|---|---|
| **LLM call** | T1: No · T2: No · T3: Yes — one call per unique unresolved pattern (not per row) |
| **What it does** | Processes the anomaly queue in three tiers. **T1 — CARRY_FORWARD rule:** regex detects "same as prev" / "as above" / carry-forward and copies the last known value. **T2 — Cross-reference resolver:** detects "see Coverage tab" / "refer to Schedule 1" and looks up the referenced sheet. **T3 — LLM:** groups remaining anomalies by unique `(sheet, col_name, raw_value)` pattern. One LLM call per pattern — resolution propagated to all matching rows. Resolved patterns written back to `value_patterns.json`. |
| **Input** | `anomaly_queue[]` + `normalised_sections` + `column_profiles` |
| **Output** | `triage_results[]` per anomaly. `exceptions[]` — UNRESOLVABLE items → HITL queue. Updated `value_patterns.json`. |

**Sample — T3 resolved (pattern written back to library for future runs):**
```json
{
  "sheet":            "Drug Selection",
  "col_name":         "Current Set-up",
  "raw_dec_value":    "30 Day Supply Retail and Mail",
  "resolved_value":   "30/90",
  "final_resolution": "RESOLVED_AUTO",
  "triage_notes": {
    "tier1_result": "NO_MATCH",
    "tier2_result": "XREF_NOT_FOUND",
    "tier3_result": "RESOLVED",
    "tier3_confidence": "HIGH"
  }
}
```

**Sample — UNRESOLVABLE (sent to human reviewer in Step 6):**
```json
{
  "sheet":            "Drug Selection",
  "col_name":         "PBM Recommendation",
  "raw_value":        "Carrier:  72X4",
  "final_resolution": "UNRESOLVABLE",
  "triage_notes": {
    "tier3_result":     "UNRESOLVABLE",
    "tier3_rationale":  "Value 'Carrier: 72X4' does not align with expected enum format — no mapping inferred.",
    "tier3_confidence": "LOW"
  }
}
```

**Triage summary from `mock_intent.xlsx` (188 anomalies):**
```
Tier 1 resolved   →    0
Tier 2 resolved   →    0
Tier 3 resolved   →   89   (LLM calls << 89 — grouped by unique pattern)
HITL queue        →   99
Auto-resolution   →  47%
```

---

## Step 5 — XML Build & Validate

> **Excel ref:** The 28 fields extracted from `Drug List - CAP` in Step 3 become 28 `<Field>` elements in the output XML. Each carries the `confidence` and `confidence_score` from Step 3. Open `mock_xml.xml` to see the exact structure produced from `mock_intent.xlsx`.

| | |
|---|---|
| **LLM call** | No |
| **What it does** | Maps `extracted_fields[]` to XML elements. Each field → `<Field>` element inside `<Section>` grouped by sheet. `confidence` and `confidence_score` attributes on every element. Type coercion (dates, numbers, enums) applied. XSD validation inline — violations logged as exceptions, not passed silently. |
| **Input** | `extracted_fields[]` + XSD schema |
| **Output** | Validated XML document. `exception_annotations[]` for any schema violations. |

**Sample output — `step4_output.xml` (4 of 28 fields from `Drug List - CAP`):**
```xml
<ClinicalImplementationGrid client="Meridian Global Services dba MGS" carrier="72X4"
                             effective="1/1/25" source="mock_intent.xlsx">
  <Section name="Drug List - CAP">
    <Field name="nonsedating_antihistamines"            confidence="HIGH" confidence_score="0.95">NO</Field>
    <Field name="antineoplastic_agents_cancer_drugs_all" confidence="HIGH" confidence_score="0.95">NO</Field>
    <Field name="injectable_antineoplastic_agents"       confidence="HIGH" confidence_score="0.95">NO</Field>
    <Field name="antiobesity_agents_inc_appetite_suppressants" confidence="HIGH" confidence_score="0.95">NO</Field>
    <!-- ... 24 more fields ... -->
  </Section>
</ClinicalImplementationGrid>
```

---

## Step 6 — HITL Review & Feedback

> **Excel ref:** The 99 unresolvable items from `mock_intent.xlsx` (Step 4 output) land in the reviewer queue. A reviewer opens the UI, sees the raw cell value from the Excel alongside the AI's attempted resolution, and either approves or corrects it. That correction is written back to the pattern library — so the same value is handled automatically on the next run.

| | |
|---|---|
| **LLM call** | No |
| **What it does** | Unresolvable exceptions are queued for human review. Reviewer UI shows: AI value, confidence, source sheet + row + raw cell text, full T1/T2/T3 triage history. Reviewer approves (one-click) or overrides (inline edit). Pipeline resumes after review. **Feedback loop:** corrections written to `value_patterns.json` (regex for next run) and `few_shot_examples.jsonl` (LLM prompt enrichment). |
| **Input** | `exceptions[]` — UNRESOLVABLE items from Step 4 |
| **Output** | `reviewer_decisions[]` — per item: `{field, action, corrected_value, reviewer_id, timestamp}`. Updated pattern library. |

**Sample — HITL review queue entry (what the reviewer sees):**
```json
{
  "sheet":     "Drug Selection",
  "col_name":  "Client Decision",
  "raw_value": "Effective Date:  1/1/25   |   Open Enrollment: NA",
  "triage_notes": {
    "tier3_result":     "UNRESOLVABLE",
    "tier3_rationale":  "Value contains date metadata, not a decision value.",
    "tier3_confidence": "LOW"
  },
  "reviewer_action": "pending"
}
```

**HITL summary from `mock_intent.xlsx`:**
```json
{
  "hitl_exceptions": 99,
  "triage_summary": { "total_triaged": 191, "auto_resolved": 89, "unresolvable": 99 },
  "status": "reviewed"
}
```



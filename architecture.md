# ModelSDK — Consolidated Architecture & Development Plan

*Living document. Updated through brainstorming before any code is written.*

---

## 1. Overview

ModelSDK breaks down a financial model (Google Sheets or .xlsx) into its structural skeleton (formula patterns, dependencies, logical groups), and flags structural anomalies — formula inconsistencies, broken column offsets, missing roll-forward components, uncovered SUMIF ranges.

The tool should give the analyst an LLM with full context for the logic of the financial model, its structural skeleton and a data view of selected (mostly output) sheets. A satisfactory result would be an LLM which can spot balance sheet imbalances, suggest approaches and point to specific row/block level changes in updates/restructuring/creation, create reports on data in the budget and compare to other (accounting/new inputs/investor reports) sources.

The tool's output takes three forms depending on the use case:
- **Findings list:** A short, actionable list of structural anomalies for the analyst to investigate before delivering a model to a client. No noise — only things that look structurally unusual.
- **Comparison report:** A verified, structured diff between the model and an external data source (client pipeline inputs, accounting exports, investor reports). Pre-computed deltas that eliminate LLM hallucination on numbers.
- **Context payload:** A pre-computed structural + data snapshot that feeds an LLM session. The LLM receives full model context (formula logic, dependency graph, cell values) without re-parsing the file on every upload. Token cost drops from 10,000-50,000 per session to 3,000-5,000 per interaction.

Excel support exists primarily for testing and for client-delivered files; the team's daily work is in Google Sheets.

---

## 2. The Language & Interface Decision

### The core tension

The tool has two audiences with conflicting needs:

1. **The builder (you):** Needs to iterate fast, debug formula regex, extend rules. Python is the natural choice — you know it, openpyxl is mature, the LLM integration is trivial.

2. **The users (your colleagues):** Non-coders working in Google Sheets in a browser. A CLI is a dead end for them. They need a GUI where they can see findings overlaid on their model, tag logical groups visually, and ask the LLM questions without leaving their workflow.

### Google Sheets as the primary target

Excel (.xlsx) is for testing and for clients who deliver Excel files. But the team's daily work is in Google Sheets. This has architectural implications:

- **Google Sheets API** returns formula strings per cell (via `spreadsheets.get` with `valueRenderOption=FORMULA`). The formula syntax differs from Excel in some ways (e.g., `ARRAYFORMULA` vs Ctrl+Shift+Enter, semicolons vs commas as separators in some locales) but the structural patterns — relative/absolute refs, cross-sheet references, IF-based scenario switches — are the same.
- **The parser must abstract over both syntaxes.** The template extraction algorithm operates on parsed references, not raw formula strings. The raw-string-to-parsed-reference step is where Excel and Sheets diverge; everything downstream is identical.
- **Auth and access:** Google Sheets API requires OAuth or a service account. This adds a setup step but also enables a tighter integration — the tool can read the sheet directly instead of requiring a file download.

### The two-phase language strategy

**Phase 1 (build + validate): Python CLI.**
Get the parser and rules working against xlsx test fixtures. Validate against historical bugs. This is the hard algorithmic work — formula regex, offset detection, logical group computation. Python + openpyxl is the fastest path to a working prototype. The CLI is the developer interface; colleagues don't touch it yet.

**Phase 2 (ship to team): Web interface.**
Once the parser and rules are validated, build a web frontend. Two options:

**Option A — Python backend + lightweight web UI:**
- FastAPI or Flask serves the parser/rules as an API
- Simple HTML/JS frontend (or even Streamlit/Gradio) for the GUI
- Colleagues interact via browser
- You maintain one language (Python)
- Tradeoff: Streamlit/Gradio UIs are functional but not polished. FastAPI + custom frontend means you're writing JS anyway.

**Option B — TypeScript full-stack:**
- Port the parser logic to TypeScript (SheetJS for xlsx, Google Sheets API client for Sheets)
- Next.js or similar for the web UI
- Single language for frontend + backend
- Tradeoff: porting the parser is real work, and SheetJS formula extraction is less mature than openpyxl. But you get a proper web app with proper UI components.

**Option C — Python backend + TypeScript frontend (hybrid):**
- Keep the parser and rules in Python (FastAPI API)
- Build the web UI in TypeScript/React
- The frontend calls the Python API, displays findings, lets analysts tag groups
- Tradeoff: two languages to maintain, but each language does what it's best at.

**Decision for now:** Start with Python CLI (Phase 1). Defer the web UI decision until the parser is validated. The JSON artifact is the contract between backend and frontend — as long as the parser outputs clean JSON, the frontend technology is a separate decision that doesn't block development.

### Security considerations for the web interface

The web UI introduces attack surface that the CLI doesn't have:

| Concern | CLI (local) | Web UI (hosted) |
|---------|-------------|-----------------|
| Model data exposure | Files stay on the analyst's machine | Model data flows through a server — must be your own infrastructure, not a public SaaS |
| Google Sheets OAuth | N/A (manual download) | OAuth tokens stored server-side. Must handle token refresh, revocation, and scope minimization (read-only access to Sheets) |
| LLM API keys | Stored in local env vars | Stored server-side. Must not be exposed to the frontend |
| Multi-user access | Single user | Need auth if multiple analysts share one instance. Could be simple (shared password) or proper (SSO via company Google Workspace) |
| Client confidentiality | No network exposure | Self-hosted only. Client financial data must never leave the company network |

**The non-negotiable:** Self-hosted, internal network only. No cloud deployment. No third-party hosting. The models contain confidential client financials.

This is a decision to revisit continuously — the security cost of a web UI is real but manageable if the deployment stays internal.

---

## 3. Architecture

### The Three Layers

```
INPUT                    LAYER 1              LAYER 2              OUTPUT
                         (Parser)             (Anomaly Detector)
.xlsx file ──────────►  Structural    ──────► Findings     ──────► Terminal report
                         JSON artifact         JSON list            (human-readable)
                              │                     │
                              │                     ▼
                              │               LAYER 3 (optional)
                              │               (LLM Interpreter)
                              └──────────────► Context payload ──► Claude API ──► Explanation
```

**Layer 1 — Parser (pure Python, deterministic, <5s)**
Reads xlsx. Extracts every formula. Abstracts them into templates. Builds a dependency graph. Detects sections, roll-forwards, scenario switches, cross-sheet references. Outputs a JSON artifact.

**Layer 2 — Anomaly Detector (pure Python, <1s)**
Consumes the parser's JSON. Runs 5 hand-coded heuristic rules. Produces a list of findings. Each finding points to a specific location and says what looks structurally unusual. Zero LLM cost.

**Layer 3 — LLM Interpreter (on-demand, thin)**
Takes the parser JSON + findings + a user question. Sends a focused subset to Claude API. Returns a plain-language explanation. Token cost: ~3000-5000 per interaction instead of 10,000-50,000 for a full file upload.

### Key Design Principles

1. **No LLM in the critical path.** Parse + check runs without any API calls. The LLM is optional, additive, and only fires when a human asks.
2. **Findings, not pass/fail.** The tool surfaces things that look unusual. The human decides if they're bugs. There is no score, no coverage metric, no report card.
3. **Rules are motivated by real bugs.** Every rule exists because a specific historical bug would have been caught by it. No speculative rules.
4. **Deterministic output.** Same xlsx → same JSON → same findings. Always.

---

## 4. Parser Design (Layer 1)

### What the parser extracts

For every row with formulas in every sheet:

| Field | Description | Example |
|-------|-------------|---------|
| `label` | The text label in column A-D | "Increase" |
| `parent_label` | Bold parent row text (display/LLM context only, not used for grouping) | "Deferred Revenue - Donations" |
| `logical_group` | Auto-detected: rows referencing the same source data | All rows referencing RI!row53 |
| `formula_template` | Formula with relative col refs replaced by `{col}` | `=RI!{col+11}53*(1+Inputs!$J$159)` |
| `references` | List of cell/range references with relative/absolute classification | `[{sheet: "RI", row: 53, col_pattern: "relative", offset: 11}]` |
| `has_scenario_switch` | Whether the formula contains a conditional on the scenario selector | `true` / `false` |
| `scenario_selector` | The absolute cell ref used in scenario IF conditions (auto-detected) | `$D$2` |
| `col_range` | First and last column with formulas | `G:BN` |
| `formula_consistent` | Whether the template is identical across all columns | `true` / `false` |
| `consistency_breaks` | Columns where the template changes (if inconsistent) | `[col_AE: "actuals/budget boundary"]` |

### Formula Template Extraction Algorithm

```
Input:  formula string + column index where formula lives
Output: template string + reference metadata

Steps:
1. Parse all cell references using regex (individual refs + range refs)
   - Individual: Sheet!ColRow or Sheet!$Col$Row
   - Range: Sheet!Col1Row1:Col2Row2
2. For each reference:
   a. If column is absolute ($-prefixed): keep as-is in template
   b. If column is relative: compute offset from formula's own column
      Replace with {col+offset} or {col} if offset=0
3. For range references: treat as a single unit
   =SUM(G674:G677) → =SUM({col}674:{col}677)  (not two separate refs)
4. Consistency check:
   Extract templates for col N and col N+1
   If templates differ → record a consistency_break at col N
```

### Section Detection & Logical Groups

**Visual sections are dropped as a first-class concept.** The v1 approach of inferring sections from bold labels and indentation was brittle and produced 59 sections where 12 were expected. Instead:

**Logical groups are the primary grouping mechanism.** A logical group = "all rows that reference the same source data." Computed automatically from the dependency graph:

- All rows referencing `Revenue_Inputs!row53` → one logical group
- All rows referencing `Inputs!$J$159` → another logical group
- A row can belong to multiple logical groups

This is cheap, deterministic, and directly maps to the bug classes we care about (Rule 1 and Rule 3 operate on logical groups).

**Analyst-defined groups (the feedback loop).** Automatic grouping misses cases where rows are logically related but don't share a source reference — e.g., "these 5 rows are all part of the donations logic" even if they reference different RI rows.

The mechanism:

1. The tool presents its auto-detected logical groups
2. The analyst can define custom groups: "rows 674-677 + row 732 = Donations group"
3. Custom groups are stored alongside the model metadata (in `~/.modelsdk/models/{name}/groups.json`)
4. Rules 1 and 3 run on both auto-detected and analyst-defined groups
5. Over time, analyst-defined groups reveal patterns that can be codified into new auto-detection heuristics — the manual input trains the parser

In a web UI, this becomes a drag-and-drop interface: the analyst sees a list of rows, drags related ones into named groups. In the CLI phase, it's a JSON file that the analyst edits (acceptable for you during development, not acceptable for colleagues — another reason the web UI matters).

**What's kept from visual sections:** The parser still records label text and hierarchy (which row labels are bold, which are indented under which parent). This metadata is useful for display and for the LLM context, but it's not used for anomaly detection.

### Scenario Selector Auto-Detection

Don't hardcode `$D$2`. Instead:

1. Scan all formulas for `IF(` conditions
2. Extract the absolute cell references used as the condition test
3. Count frequency: any absolute ref appearing in IF conditions across 10+ rows is likely a scenario selector
4. Store in model metadata: `scenario_selectors: ["$D$2"]` (or multiple if the model has separate revenue/cost selectors)

### Row Identity

Rows are identified by a composite key: `(sheet_name, label_text, parent_label)`. Row numbers are stored for display but never used as the primary identity key. This is essential for version diffing — row numbers shift constantly when rows are inserted.

When two rows have the same composite key (e.g., two "Increase" rows under different parents), disambiguate with formula template signature.

### Parser Output Schema

Using Python dataclasses for type safety. The JSON serialization is automatic via `dataclasses.asdict()`.

```python
@dataclass
class Reference:
    sheet: str
    row: int
    col_pattern: str        # "relative" | "absolute"
    offset: int | None      # only for relative refs
    is_range: bool
    range_end_row: int | None

@dataclass
class RowInfo:
    row_number: int
    label: str
    parent_label: str | None       # bold parent row text, for display/LLM context only
    logical_groups: list[str]      # e.g., ["RI:53", "Inputs:159"]
    formula_template: str
    references: list[Reference]
    has_scenario_switch: bool
    col_range: tuple[int, int]
    formula_consistent: bool
    consistency_breaks: list[int]

@dataclass
class SheetStructure:
    name: str
    rows: dict[int, RowInfo]

@dataclass
class ModelStructure:
    model_id: str
    sheets: dict[str, SheetStructure]
    scenario_selectors: list[str]
    period_count: int
    col_mapping: dict[int, str]     # col index → date header
    logical_groups: dict[str, list[tuple[str, int]]]  # group_key → [(sheet, row)]
    analyst_groups: dict[str, list[tuple[str, int]]]   # loaded from groups.json if exists
```

### Incremental Parsing with Cache (Architectural Requirement)

The parser must support two modes:

1. **Full parse:** `parse(source) -> ModelStructure` — reads everything, builds from scratch. Used on first parse and when no cache exists.

2. **Incremental parse:** `parse_incremental(source, cached_structure) -> ModelStructure` — fetches current state, diffs formula strings against the cache, and only re-processes changed/new/deleted rows. Unchanged rows keep their cached templates, references, and group membership.

**Cache invalidation is formula-string-based.** If the raw formula at `(sheet, row, col)` matches the cached version, skip that row. If it differs, re-extract template, rebuild references, update logical group membership. New rows get full-parsed. Deleted rows get removed from the structure.

**Batch, not push.** The analyst works in Google Sheets, edits freely, then triggers a check when ready (button click in web UI, or CLI command). The tool fetches the current state, diffs against the cache, re-parses only what changed. No real-time streaming, no webhook subscriptions, no push-on-every-keystroke. This matches the actual workflow: edit a batch of formulas → check → review findings → edit more.

**Why this matters:** A 1000-row model takes ~5s to full-parse. If only 50 rows changed, incremental parse takes <1s. Over a debugging session with 10 check cycles, that's 50s saved — and more importantly, the latency feels instant instead of sluggish.

Full parse calls `parse_row()` in a loop internally. The incremental path calls it for just the changed rows. Same code, different scope.

---

## 5. Anomaly Rules (Layer 2)

Each rule is a standalone function: `def check_X(structure: ModelStructure) -> list[Finding]`

```python
@dataclass
class Finding:
    rule: str
    sheet: str
    row: int
    col: int | None         # None if row-level finding
    expected: str
    actual: str
    severity: str           # "high" | "medium" | "low"
    message: str
```

### Rule 1: Formula Template Inconsistency

**Operates on:** logical groups (not visual sections).

For each logical group (rows sharing a source reference), compare formula templates. Flag when one row uses a different structural pattern than its siblings.

**Would catch:** PF row 675 (no scenario switch) vs row 732 (has scenario switch) — both reference RI!row53. BS33 (custom formula) vs BS32/BS34 (direct PF references).

### Rule 2: Column Reference Monotonicity

For each row, verify that relative column references increment by exactly 1 as you move right. Flag any jump ≠ 1.

**Would catch:** All 67+ offset bugs found across GoodBag versions (2029-30 extension, 2031 extension).

### Rule 3: Scenario Switch Coverage

For each auto-detected scenario selector, find all rows that use it. Then find all rows that reference the same source data *without* using it. Flag the gap.

**Would catch:** PF row 675 referencing RI!R53 without scenario switching while row 732 references the same data with switching.

### Rule 4: Roll-Forward Completeness

Detect roll-forward patterns (Opening + movements = Closing). Verify the Closing formula sums all movement rows between Opening and Closing.

**Would catch:** PF row 802 (closing balance missing conversion row 801).

### Rule 5: SUMIF/SUMPRODUCT Range Coverage

For each SUMIF/SUMPRODUCT formula, extract the range. Find all rows with matching criteria values. Flag when data rows exist outside the range.

**Would catch:** PF rows 370-371 where SUMIF range didn't cover rows 353-355 added for new integrations.

### Future Rules (add only when motivated by a real bug)

- Rule 6: Forward reference beyond model boundary (row 715)
- Rule 7: Cross-statement double-count detection (Almacena R&D)
- Rule 8: BS check row validation (Assets = E&L)

### Baseline & Ignore Mechanism

Some structural irregularities are intentional (actuals/budget boundary, BS check row). Without an ignore mechanism, the tool produces the same false positives every run and analysts learn to ignore it.

#### Storage

```
~/.modelsdk/models/{model_name}/ignore.json
```

#### Granularity: Three Levels

**Level 1 — Row-level ignore (permanent):**
"This row is always structurally different and that's intentional."

```json
{
  "rule": "monotonicity",
  "sheet": "Pro Forma",
  "row_identity": {"label": "Actual/Budget Switch", "section": "Revenue"},
  "reason": "Intentional actuals/budget boundary",
  "added_by": "analyst_name",
  "added_at": "2025-04-06"
}
```

Persists across versions. The row is identified by composite key (label + section), not row number, so it survives row insertions. This is for permanent structural features of the model.

**Level 2 — Finding-level ignore (version-scoped):**
"I've reviewed this specific finding in this version and it's fine."

```json
{
  "rule": "template_consistency",
  "sheet": "Pro Forma",
  "row_identity": {"label": "Increase", "section": "Deferred Revenue - Donations"},
  "version": "goodbag_v1.15",
  "reason": "Known issue, will fix in v1.16",
  "added_by": "analyst_name",
  "added_at": "2025-04-06"
}
```

Scoped to a specific model version. When a new version is parsed, this ignore **does not carry over** automatically. Instead, if the finding reappears in the new version, it's surfaced with a note: "This was ignored in v1.15 — still relevant? [re-ignore / investigate]". This prevents old ignores from hiding new bugs.

**Level 3 — Rule-level disable (model-scoped):**
"Don't run this rule at all on this model."

```json
{
  "rule": "scenario_coverage",
  "model": "ahaplay",
  "reason": "AhaPlay has no scenario switching"
}
```

For models where an entire rule category is irrelevant.

#### The re-surfacing mechanism

This is the key design choice: **version-scoped ignores expire on new versions.** When the analyst runs `modelsdk check` on a new model version:

1. Run all rules, produce all findings
2. Match findings against permanent ignores (Level 1) → suppress
3. Match findings against version-scoped ignores (Level 2) from the *previous* version → don't suppress, but annotate: "Previously ignored in v1.15: {reason}. Re-ignore? [y/n]"
4. New findings (not in any ignore list) are shown normally

This forces a conscious re-evaluation. The analyst can quickly re-ignore known issues, but they can't sleepwalk past a new bug that happens to look like an old exception.

In the CLI, re-ignoring is a prompt. In a future web UI, it's a button next to each finding.

---

## 6. Version Diffing

### Row Matching Strategy

Rows are matched across versions by their composite identity key: `(sheet_name, label_text, section_label)`. Not by row number.

### What the diff reports

- **New rows:** present in v2, no match in v1
- **Deleted rows:** present in v1, no match in v2
- **Changed templates:** same identity key, different formula_template
- **Changed references:** same identity key, different cross-sheet reference set
- **Period extension:** model grew from N to M columns
- **New/changed consistency breaks:** a row that was consistent is now inconsistent (or vice versa)

### Diff output format

Same as findings: a list of changes with location, before/after, and a human-readable message. The diff is additive to the anomaly check — `modelsdk check` runs rules on the current version, `modelsdk diff` compares two versions.

---

## 7. CLI Design

```bash
# Core commands
modelsdk parse model.xlsx                    # Output structural JSON to stdout
modelsdk parse model.xlsx -o structure.json  # Save to file + store in history
modelsdk check model.xlsx                    # Parse + run rules, print findings
modelsdk compare model.xlsx inputs.xlsx      # Compare model values vs external input
modelsdk diff old.xlsx new.xlsx              # Structural diff between versions
modelsdk history goodbag                     # List stored versions and finding counts

# Compare options
modelsdk compare model.xlsx inputs.xlsx --sheet "Revenue_Inputs"
modelsdk compare model.xlsx inputs.xlsx --full              # Show all rows, not just deltas
modelsdk compare model.xlsx inputs.xlsx --ask "Which customers had price increases?"

# LLM commands (Phase 5)
modelsdk explain model.xlsx "why does the BS break in pessimistic"

# Options
--format json|table                         # Output format (default: table)
--verbose                                   # Show all details, not just summary
--show-ignored                              # Include suppressed findings
--rules rule1,rule2                         # Run only specific rules
--ignore-file path/to/ignore.json           # Custom ignore file
```

### Default terminal output (table format)

```
ModelSDK — goodbag_v1.15.xlsx — 3 findings

 SEV  │ RULE          │ LOCATION                    │ MESSAGE
──────┼───────────────┼─────────────────────────────┼──────────────────────────────────
 HIGH │ monotonicity  │ Pro Forma!row675 col AE     │ Column offset jumps by 3 (expected 1)
 HIGH │ scenario      │ Pro Forma!row675            │ References RI!row53 without scenario
      │               │                             │ switch; row 732 switches on same data
 MED  │ roll-forward  │ Pro Forma!row802            │ Closing formula missing row 801
                                                      (conversion) from sum

1 finding suppressed (use --show-ignored)
```

This must fit on one screen. If there are >10 findings, group by rule and show counts. `--verbose` expands all.

### Storage

```
~/.modelsdk/
  models/
    goodbag/
      versions/
        2025-04-06T14:30:00.json    # Parser output
        2025-04-06T14:30:00_findings.json
      ignore.json                   # Permanent + version-scoped ignores
      groups.json                   # Analyst-defined logical groups
    ahaplay/
      ...
```

No database. JSON files on disk. Model name is derived from filename or specified with `--name`.

---

## 8. LLM Integration (Layer 3)

### The Context-Provider Pattern

Instead of uploading the full xlsx to Claude (10,000-50,000 tokens for parsing + analysis), send only pre-computed structural metadata:

1. Parser extracts structural JSON (done once, cached)
2. Anomaly detector produces findings (done once, cached)
3. User asks a question: "why does the BS break in pessimistic"
4. The `explain` command traces the question to relevant rows:
   - "BS" → filter to Balance Sheet rows + rows that reference the BS
   - "break" → focus on findings + consistency breaks
   - "pessimistic" → focus on scenario switch coverage
5. Send only the relevant subgraph (maybe 20-50 rows worth of metadata) + findings + the question to Claude API
6. Token cost: ~3000-5000 per interaction

### Context Selection Logic

The full structural JSON for a 1000-row model is too large to send. The `explain` command must select a relevant subset:

1. Parse the user's question for sheet names, row references, keywords ("BS", "cash flow", "scenario")
2. Find matching rows in the structure
3. Trace one level of dependencies (what do these rows reference? what references them?)
4. Include any findings touching these rows
5. Serialize this subgraph as the context payload

This is the hardest part of Phase 5 and should not be underestimated.

---

## 9. Risks & Mitigations

| Risk | Likelihood | Impact | Mitigation |
|------|-----------|--------|------------|
| Logical group auto-detection misses domain-specific groupings | Medium | High | Analyst-defined groups fill the gap. Auto-detection improves over time from manual input patterns. |
| Formula regex doesn't handle edge cases (nested functions, array formulas, structured references) | Medium | High | Start with the 4 test models. Build a formula test suite with every formula pattern found in GoodBag, AhaPlay, Almacena, Cupffee. |
| Google Sheets formula syntax divergence breaks the parser | Medium | High | Normalize at the parsing stage: a `sheets_normalizer.py` that converts Sheets formula quirks (`;` separators, `ARRAYFORMULA`, locale differences) to the canonical format before template extraction. |
| Row identity breaks across versions (label changes, section reorganization) | Medium | Medium | Use composite key with fuzzy matching. Accept that some diffs will show "deleted + added" instead of "changed." |
| False positive rate too high → analysts ignore the tool | Medium | Critical | Three-level ignore mechanism from day 1. Version-scoped re-surfacing forces re-evaluation. Target: <20% false positive rate. |
| Web UI adds security surface (OAuth, client data exposure) | Medium | High | Self-hosted only, internal network, read-only Sheets scope, no cloud deployment. Continuous security tradeoff discussion before building. |
| openpyxl can't read certain xlsx features (tables, dynamic arrays, LAMBDA) | Low | Medium | Document unsupported features. Models in scope don't use these. xlsx is for testing anyway. |
| LLM context selection misses relevant rows | Medium | Low | Layer 3 is additive. If wrong, analyst falls back to direct file upload — same as today. |
| Web UI delays core tool development | Medium | Medium | Web UI is Phase 7, after the parser and rules are validated. The JSON artifact is the contract — frontend tech is a separate decision. |

---

## 10. Development Plan

### Phase 0: Project Scaffolding (1 day)

Set up the repository structure, CI, and Cursor rules. No feature code.

```
modelsdk/
├── .cursor/
│   └── rules/
│       ├── core.mdc              # Always-apply: Python style, architecture
│       ├── parser.mdc            # Glob: src/parser/** — formula handling patterns
│       ├── rules.mdc             # Glob: src/rules/** — anomaly rule conventions
│       └── testing.mdc           # Glob: tests/** — test conventions
├── src/
│   └── modelsdk/
│       ├── __init__.py
│       ├── cli.py                # Click/Typer entry points
│       ├── parser/
│       │   ├── __init__.py
│       │   ├── extractor.py      # Formula extraction from xlsx (and Sheets API in Phase 6)
│       │   ├── normalizer.py     # Sheets→canonical formula normalization
│       │   ├── templates.py      # Formula template abstraction
│       │   ├── dependencies.py   # Dependency graph construction
│       │   ├── groups.py          # Logical group detection from dependency graph
│       │   └── scenarios.py      # Scenario selector auto-detection
│       ├── rules/
│       │   ├── __init__.py
│       │   ├── base.py           # Finding dataclass, rule registry
│       │   ├── monotonicity.py
│       │   ├── template_consistency.py
│       │   ├── scenario_coverage.py
│       │   ├── roll_forward.py
│       │   └── sumif_range.py
│       ├── differ.py             # Version diffing
│       ├── compare.py            # Model vs external input comparison
│       ├── values.py             # Cell value extraction (cached xlsx values / Sheets API)
│       ├── storage.py            # ~/.modelsdk/ management
│       ├── explain.py            # LLM context selection + API call
│       └── models.py             # Dataclasses (ModelStructure, RowInfo, etc.)
├── tests/
│   ├── fixtures/                 # Small xlsx files with known formulas
│   │   ├── goodbag_sample.xlsx
│   │   ├── ahaplay_sample.xlsx
│   │   └── offset_bugs.xlsx      # Synthetic file with known offset errors
│   ├── expected/                 # Expected JSON outputs for fixtures
│   ├── test_extractor.py
│   ├── test_templates.py
│   ├── test_dependencies.py
│   ├── test_groups.py
│   ├── test_rules.py
│   └── test_differ.py
├── pyproject.toml
├── README.md
└── .github/
    └── workflows/
        └── ci.yml                # pytest + mypy on push
```

### Phase 1: Parser (2 weeks)

Build Layer 1. The parser is the foundation — everything else depends on it.

**Sub-phases (each is an independent agent task):**
1. Formula extraction: read xlsx, get raw formula strings per cell
2. Template abstraction: regex-based col ref replacement, offset calculation
3. Dependency graph: which cells reference which, cross-sheet mapping
4. Logical group detection: auto-detect groups from shared source references in the dependency graph
5. Scenario detection: auto-detect scenario selectors from IF patterns
6. Integration: wire everything into `parse(filepath) -> ModelStructure`

**Validation:** Parse all 4 client models. Output must be deterministic. Runtime <5s.

### Phase 1.5: Value Extraction & Model Comparison (1 week)

**Priority item.** This addresses the most frequent daily pain point: comparing a model's current state against new client inputs without LLM hallucination.

**Why this comes before anomaly rules:** You do input comparison multiple times per week. Anomaly detection happens on version releases. Build what you use daily first.

**What gets built:**

**1. Value extractor (`values.py`).** openpyxl requires a separate load to get cached values vs formulas — the `data_only` flag controls this. The parser already loads with `data_only=False` for formulas; the comparison module loads again with `data_only=True` for values. Both use `read_only=True` to minimize memory.

```python
# Dual load: formulas for structural parser, values for comparison
wb_formulas = load_workbook("model.xlsx", data_only=False, read_only=True)
wb_values   = load_workbook("model.xlsx", data_only=True, read_only=True)
```

**Gotcha:** `data_only=True` returns `None` if the file wasn't last saved by Excel. Client-provided files are fine. Programmatically generated test fixtures need hardcoded expected values instead. For Google Sheets (Phase 6), this problem vanishes — the API returns computed values directly.

Output structure:

```python
@dataclass
class SheetValues:
    name: str
    labels: dict[int, str]                              # row → label text
    values: dict[int, dict[int, float | str | None]]    # row → {col → value}
    period_headers: dict[int, str]                       # col → date/period header
```

**2. External input loader.** Client input files are raw data (no formulas). Standard openpyxl value read into a `SheetValues` structure. The loader identifies label columns and data columns from the sheet layout.

**3. Row matching.** Match model rows to input rows by label text. Normalize labels first (lowercase, strip whitespace/punctuation). Exact match via dict lookup. Fuzzy fallback using `difflib.SequenceMatcher` with a 0.8 threshold for labels that don't exact-match. If needed later, `rapidfuzz` for a faster implementation.

```python
def match_rows(
    model_labels: dict[int, str],
    input_labels: dict[int, str],
    threshold: float = 0.8
) -> MatchResult:
    """Returns matched pairs, unmatched model rows (removed), unmatched input rows (new)."""
```

**4. Structured diff engine (`compare.py`).**

```python
@dataclass
class PeriodDelta:
    model_value: float | None
    input_value: float | None
    absolute_delta: float | None
    pct_delta: float | None         # None if model_value is 0

@dataclass
class RowDelta:
    label: str
    row_number_model: int | None
    row_number_input: int | None
    status: str                     # "unchanged" | "changed" | "new" | "removed"
    periods: dict[str, PeriodDelta]

@dataclass
class ComparisonResult:
    model_sheet: str
    input_file: str
    rows: list[RowDelta]
    summary: dict[str, int]         # {"changed": 3, "new": 2, "removed": 1, "unchanged": 18}
    match_quality: float            # fraction of exact matches (diagnostic)
```

Percentage delta edge cases: model=0 and input≠0 → report as "NEW"; model≠0 and input=0 → -100%; both zero → unchanged.

**5. Two output paths.**

**ASCII table (CLI default)** via `rich` library. Shows delta rows only by default, `--full` for everything:

```
modelsdk compare model.xlsx inputs.xlsx --sheet "Revenue_Inputs"

Pipeline Comparison — 22 rows matched (20 exact, 2 fuzzy) · 1 removed · 2 new

 STATUS  │ LABEL              │ Q1-26 model │ Q1-26 input │  DELTA │ Q2-26 model │ Q2-26 input │  DELTA
─────────┼────────────────────┼─────────────┼─────────────┼────────┼─────────────┼─────────────┼────────
 CHANGED │ Migros - Units     │       1,200 │       1,350 │   +150 │       1,200 │       1,400 │   +200
 REMOVED │ Denner - Units     │         800 │           — │      — │         800 │           — │      —
 NEW     │ Aldi - Units       │           — │         500 │      — │           — │         600 │      —
```

**LLM context payload** via `--ask` flag. Serializes `ComparisonResult` to compact JSON, sends to Claude with the analyst's question. The LLM reasons over verified, pre-computed deltas — never touches raw xlsx data.

```bash
modelsdk compare model.xlsx inputs.xlsx --sheet "Revenue_Inputs" \
    --ask "Which customers had the biggest volume changes?"
```

**Validation:** Compare GoodBag Revenue_Inputs against a known input update. Every delta must match manual calculation. Zero tolerance for wrong numbers.

**Cursor agent approach:** Two agents in parallel:
- Agent A: Value extractor + dual-read strategy (`values.py`) + external input loader
- Agent B: Row matching + diff engine + output formatting (`compare.py`, ASCII table, JSON serializer)

### Phase 2: Anomaly Rules (1 week)

Build Layer 2. Each rule is independent.

**Sub-phases (all parallelizable):**
1. Rule 1: Template Inconsistency (operates on logical groups)
2. Rule 2: Column Monotonicity
3. Rule 3: Scenario Switch Coverage
4. Rule 4: Roll-Forward Completeness
5. Rule 5: SUMIF Range Coverage

**Validation:** Run against all historical GoodBag versions. Every bug from the Appendix must appear as a finding. False positive rate <20%.

### Phase 3: CLI & Storage (3-5 days)

Wire up Click/Typer commands. Implement `~/.modelsdk/` storage. Build the table formatter for terminal output. Add ignore mechanism.

### Phase 4: Version Differ (3-5 days)

Row matching by composite identity key. Change detection. Diff output formatting.

### Phase 5: LLM Integration (1 week)

Context selection logic. Claude API wrapper. The `explain` command. This is your primary use case during active editing — get it right.

### Phase 6: Google Sheets Support (1-2 weeks)

Add a Sheets-native input path alongside xlsx:

1. **Sheets formula reader:** Google Sheets API client that fetches formula strings per cell (using `valueRenderOption=FORMULA`). OAuth setup with read-only scope.
2. **Formula normalizer:** Convert Sheets formula syntax to the canonical format the template extractor expects (handle `;` vs `,` separators, `ARRAYFORMULA`, Sheets-specific functions).
3. **Unified parser entry point:** `parse(source)` accepts either a file path (xlsx) or a Sheets URL/ID. Downstream processing is identical.

After this phase, the tool works against the team's actual daily models, not just test fixtures.

### Phase 7: Web UI (2-3 weeks — decision point before starting)

This is where colleagues start using the tool. The web UI provides:

1. **Findings dashboard:** View findings per model, filter by rule/severity
2. **Group editor:** Drag-and-drop interface for analyst-defined logical groups
3. **Ignore management:** One-click ignore/re-ignore with reason tracking
4. **LLM chat:** Ask questions about the model with pre-computed context (the biggest use case during active editing)
5. **Model history:** Browse stored versions and diffs

**Technology decision is deferred until this phase.** The JSON artifact is the contract — backend (Python) is settled, frontend tech is open.

### Phase 8: Team Rollout

Documentation. Onboarding session. Deployed on internal infrastructure. "Open the dashboard, connect your Sheet, review findings before sending any model to a client."

---

## 11. CI/CD & Distribution

### CI (from Phase 0)

GitHub Actions on every push:
- `pytest` — all tests pass
- `mypy --strict` — type checking
- `ruff` — linting

### CD

**Phases 1-5 (CLI only — you as sole user):**
```bash
git clone <repo-url>
cd modelsdk
pip install -e .
```
Updates via `git pull && pip install -e .`

**Phase 6+ (Google Sheets integration):**
Same as above, plus OAuth credential setup for the Sheets API. Document the one-time setup.

**Phase 7+ (Web UI — team-facing):**
Self-hosted on internal infrastructure. Docker Compose (Python API + web frontend + reverse proxy) is the likely deployment unit. No external cloud. No public URLs. Client data stays on the company network.

### Versioning

Semantic versioning. Tag releases in git. The `modelsdk --version` command prints the version. Parser output includes the modelsdk version that produced it (for compatibility checks when loading stored versions).

---

## 12. Decisions Made

| Question | Decision | Rationale |
|----------|----------|-----------|
| Visual sections as grouping mechanism? | **No.** Dropped as a first-class concept. Logical groups (reference-based) are primary. Label hierarchy kept as metadata only. | v1 section detection was brittle and produced noise. Logical groups map directly to the bug classes. |
| Analyst-defined groups? | **Yes.** Manual group definitions stored per model, used alongside auto-detected groups. Feed back into parser heuristic improvements over time. | Captures domain knowledge the parser can't infer. Web UI makes this usable for non-coders. |
| Parser output human-readable? | **No.** JSON is an admin/debug artifact. Colleagues interact with findings and the web UI, not raw JSON. | Optimizing JSON for human readability adds formatting complexity with no user benefit. |
| Google Sheets support? | **Yes, as the primary target (Phase 2+).** Excel for testing and client files. Sheets API for the team's daily models. | The team works in Sheets. Excel is the exception, not the norm. |
| Integration with monthly-slides? | **No, not for v2.** Shared parser is a v3 concern if both tools prove their value independently. | Coupling tools before they're individually validated creates fragile dependencies. |

## 13. Open Questions — Resolved

### Q1: Web UI timing and technology

**Decision:** Web UI starts at Phase 7, after parser + rules are validated (end of Phase 2) and Sheets integration works (end of Phase 6). Technology: **hybrid (Python FastAPI backend + lightweight frontend).** Not Streamlit (UX ceiling too low for drag-and-drop group editing). Not full TS port (wastes validated Python parser work). Frontend tech to be decided at start of Phase 7 — could be React, could be htmx + Jinja if complexity stays low.

**Architectural implication for Phase 1:** Design `parse()`, `check()`, `diff()` as library functions returning data structures. The CLI is one thin consumer. A future FastAPI server is another. Don't bake CLI concerns (stdout formatting, prompts) into the core logic.

### Q2: Incremental parsing during active editing

**Decision:** Batch model, not push-on-change. The analyst edits freely in Sheets, then triggers a check when ready. The parser diffs against the cached structure and only re-processes changed rows. No webhooks, no real-time streaming, no push-on-every-keystroke.

**Architectural implication:** `parse_incremental(source, cached_structure) -> ModelStructure` exists from Phase 1. Cache invalidation is formula-string-based — compare raw formula at each (sheet, row, col) against the cache, skip unchanged rows. Over a debugging session with multiple check cycles, this keeps latency under 1s instead of 5s.

### Q3: Google Sheets formula syntax divergence

**Decision:** Normalize at the parsing stage. A `normalize_formula(formula_string, source_format) -> canonical_formula` function runs before template extraction.

What it handles:
- `;` → `,` separator replacement (locale-dependent)
- `ARRAYFORMULA(X)` → flag as array formula, extract X
- `IMPORTRANGE` → flag as external reference (special handling needed)
- `QUERY`, `FILTER`, `SORT` → flag as unsupported (too dynamic to template)
- Most financial model formulas (SUM, IF, SUMIF, VLOOKUP, basic arithmetic) are identical between Excel and Sheets — the normalizer is thin

### Q4: Ignore mechanism UX in CLI

**Decision:** Add `modelsdk re-ignore <model_name>` batch command. Shows previous version's ignores in a table, asks "Re-apply all N ignores? [y/n/select]". The `select` option allows cherry-picking. In the web UI, this becomes a "Review previous ignores" panel on first check of a new version.

### Q5: Logical group naming

**Decision:** Add aliases. Stored in `groups.json` alongside custom groups:

```json
{
  "aliases": {
    "RI:53": "Donations base revenue",
    "Inputs:159": "Price escalation rate"
  },
  "custom_groups": { ... }
}
```

Finding output reads "Donations base revenue (RI:53)" instead of just the mechanical key. Aliases auto-suggested when analyst defines a custom group that overlaps with an auto-detected group. Implement alongside group editor in Phase 7 web UI. For CLI phase, aliases are manually edited in `groups.json`.

---

## 14. Remaining Open Items (Not Blocking Development)

These don't need answers before coding starts. Revisit at the phase boundary indicated.

1. **Frontend framework for web UI** — React vs htmx vs something else. Decide at start of Phase 7. Depends on how complex the group editor and LLM chat interface need to be.

2. **Google Sheets add-on vs standalone web app** — The add-on runs inside Sheets (sidebar), which is closer to the analyst's workflow. The standalone web app is simpler to build and deploy. Decide during Phase 6 based on how the Sheets integration feels in practice.

3. **Multi-model dashboard** — Should the web UI show all models (GoodBag, AhaPlay, Almacena, Cupffee) in one view, or is it always one model at a time? Decide during Phase 7 based on actual usage patterns.

4. **Naming** — "ModelSDK" is a working title. Rename before team rollout (Phase 8). Candidates TBD.
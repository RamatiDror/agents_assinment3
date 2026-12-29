---
name: four-levels-he-deck
description: Create a complete technical Hebrew PowerPoint presentation (20-24 slides) explaining the four LangChain, LangGraph, and Deep Agents abstraction levels, using a consistent Course Assistant scenario, runnable/syntax-checked Python code, verified sources, RTL/LTR layout rules, deterministic validation, and bounded repair.
---

# Four Abstraction Levels Hebrew Technical Deck (`four-levels-he-deck`)

## When to Use

Use this skill whenever the user asks to design, generate, validate, or repair a **complete multi-slide educational Hebrew presentation (20-24 slides)** teaching the four abstraction levels from the course:

1. **Building Blocks** (`ChatOpenAI`, messages, `@tool`, `bind_tools`, `with_structured_output`)
2. **Orchestration** (`StateGraph`, `TypedDict` state, reducers, nodes, conditional edges, `ToolNode`, checkpointing)
3. **Agent** (`create_agent`, built-in model/tools loop, checkpointer memory, `response_format`, `Middleware`)
4. **Agent Harness** (`create_deep_agent`, planning todos, `FilesystemBackend`, progressive-disclosure `Skills`, optional sub-agent delegation)

Do **not** use the legacy single-slide `fleet-slide` pattern. This skill governs a full multi-slide deck produced via structured JSON specs and the `build_deck` tool.

## Supporting Reference Files

Resolve these relative paths against the directory containing this `SKILL.md` (virtual root `/skills/four-levels-he-deck/`):

- `references/course_api_facts.md` — Verified API signatures, Course Assistant running scenario (`COURSE_DATA`, `AI101`, `DB201`, `ZZ999`), and key engineering distinctions from Labs 1-4 and Lecture 5.
- `references/slide_schema_contract.md` — Exact `DeckSpec` JSON schema contract, field requirements for all 8 slide layout templates, and the 22-slide pedagogical blueprint (`S01`-`S22`).
- `references/deck_spec.schema.json` (when present) — Exported Pydantic JSON Schema matching `src/schema.py`.

## End-to-End Workflow

Follow these four steps in strict order:

### Step 1: Read Inputs and Grounding References
1. Read `/brief.json` to inspect target audience, goals, shared scenario, target slide count (`22`, allowed range `20-24`), language (`he`), and allowed source IDs.
2. Read `/sources.json` to obtain the authoritative list of `source_id` entries (`S1`-`S13`). Never invent URLs or cite source IDs absent from `/sources.json`.
3. Read `/skills/four-levels-he-deck/references/course_api_facts.md` and `/skills/four-levels-he-deck/references/slide_schema_contract.md` before writing any outline JSON.

### Step 2: Author and Self-Check `/outlines/outline_v{N}.json`
Generate a complete, valid JSON file at `/outlines/outline_v0.json` (or `outline_v1.json` / `outline_v2.json` during repair rounds).
To avoid truncation and verify every slide immediately, author the outline **incrementally in small batches of 3-4 slides**:
1. Call `init_outline(spec_path="/outlines/outline_v0.json", deck_title=..., deck_subtitle=..., scenario_name=...)`.
2. Call `upsert_slides(spec_path="/outlines/outline_v0.json", slides=[...])` in 6-7 sequential batches (`S01-S03`, `S04-S06`, `S07-S09`, `S10-S12`, `S13-S15`, `S16-S18`, `S19-S22`), fixing any immediate schema or speaker-note word-count warnings before moving on.

Adhere strictly to every rule below:

- **Slide count and IDs:** Produce **22 slides** (strictly within `20-24`) with unique IDs `S01` through `S22`.
- **Mandatory four-level coverage:** Dedicate **at least 3 substantive content slides** (`is_substantive_level_slide: true`) to each of the four abstraction levels (section divider slides do NOT count):
  1. `level_role: "mechanism_api"` — Core mechanism, APIs, data/control flow, and who executes actions.
  2. `level_role: "code_input"` — Concrete Python code example using the shared Course Assistant scenario, with explicit `depends_on`, `sample_input`, `expected_output`, `output_type` (`"measured_local"` vs `"illustrative_llm"`), and `runnable_local` flag.
  3. `level_role: "output_limitation_usecase"` — Expected output, what boilerplate is saved, what remains the developer's responsibility, concrete limitation, and suitable use case.
- **Consistent running scenario:** Use the **Course Assistant** (`COURSE_DATA` with `AI101` -> `AI Engineering`/`Python`, `DB201` -> `Databases`/`SQL`, missing `ZZ999` -> `{"error": "Unknown course"}`, `course_lookup`, `LookupState`, `CourseReport`) across all four levels. At Level 4 (`create_deep_agent`), extend the same scenario to reading `/catalog.md` and generating a study guide (`/study_guide.md`).
- **Balanced engineering perspective:** Always explain both what a higher level saves and what stays the developer's responsibility (permissions, validation, evidence, step/cost limits). Never frame moving to a higher abstraction level as a guarantee of quality or mandatory for every system.
- **Mandatory framing and closing slides:** Include cover (`S01`), learning objectives & scenario (`S02`), 4-level architecture diagram (`S03`), 4-level comparison table (`S16`), practical selection guide & anti-patterns (`S17`), generator & `SKILL.md` architecture (`S18`), automated pipeline diagram (`S19`), deterministic validation & deliberate failure cases (`S20`), summary (`S21`), and verified sources & attribution (`S22`).
- **Code integrity:** Every Python snippet must be syntactically valid (`ast.parse`). Clearly distinguish locally executed output (`"measured_local"`) from illustrative LLM output (`"illustrative_llm"`). Mark pure local examples (such as Level 1 `course_lookup` assertions and Level 2 local `StateGraph` `LookupState`) with `runnable_local: true` so the deterministic validator executes and verifies them without paid LLM calls.
- **Speaker notes:** Every content slide (`S02`-`S22`) must include concise **Hebrew speaker notes of 20-60 words** explaining the code, limitation, or transition from the previous level. A bare list of URLs is never acceptable as speaker notes.
- **Sources and zero placeholders:** Every slide must include non-empty `source_ids` drawn exclusively from `/sources.json`. Zero `TODO`, `TBD`, `FIXME`, `placeholder`, `lorem ipsum`, or `<insert...>` markers are allowed anywhere in the final JSON.

### Step 3: Invoke `build_deck(spec_path, output_name)`
Call the custom `build_deck` tool using this strict contract:

- `spec_path`: Workspace virtual path to the saved outline JSON, e.g. `"/outlines/outline_v0.json"`.
- `output_name`: **Bare `.pptx` filename only**, e.g. `"four_levels_v0.pptx"` (increment to `v1`, `v2` on repair rounds so prior versions are preserved alongside their spec snapshots).
- **Security constraint:** Never pass absolute host paths, drive letters, directory separators (`/` or `\`), or `..` inside `output_name`. `build_deck` enforces path containment itself and will reject any escape attempt with `PATH_SECURITY_ERROR`.
- **Verification rule:** Never declare success merely because you called `write_file` or `build_deck`. Inspect the returned dictionary and confirm `status == "ok"`, `reopen_verified == True`, and `slide_count` equals the outline slide count.

### Step 4: Deterministic Validation and Bounded Repair (Max 2 Rounds)
After initial generation (`v0`), the deterministic host validator evaluates coverage, completeness, AST/local code execution, PPTX reopen parity, bounds, non-overlap, and RTL/LTR XML properties:

- **Maximum repair rounds:** At most **2 automatic repair rounds** (`v1` and `v2`) after `v0`.
- **Targeted edits:** When given a deterministic failure report, copy the previous outline using `copy_outline("/outlines/outline_v{N}.json", "/outlines/outline_v{N+1}.json")`, fix ONLY the failing slides via `upsert_slides`, and rebuild with `build_deck(..., output_name="four_levels_v{N+1}.pptx")`.
- **No manual PPTX patching:** Content or layout fixes must always flow through the outline JSON, this `SKILL.md`, or `slide_kit_rtl.py`, followed by a full deterministic rebuild.
- **Honest termination:** Model feedback (`verdict=True`) does NOT prove file integrity or correct Hebrew rendering. If deterministic failures remain when the repair or call budget is exhausted, report an explicit failure status listing every unresolved defect.

## Hebrew RTL, Python LTR, Layout & Density Rules

- **Hebrew text (RTL):** All Hebrew titles, subtitles, bullets, cards, tables, and notes are rendered right-aligned with OpenXML `a:pPr rtl="1" algn="r"` using `Segoe UI` (titles `24-28pt`, subtitles `13-15pt`, body `>= 12.5pt`, footer `>= 9pt`).
- **Python code (LTR):** All code blocks are rendered left-aligned with OpenXML `a:pPr rtl="0" algn="l"` in monospace `Consolas` (`>= 10.5pt`) inside a dark code panel.
- **Mixed Hebrew/English clarity:** Keep inline English API names short and avoid placing bare parentheses or punctuation at awkward RTL boundaries; prefer structured labels or separate cards when mixing long English identifiers with Hebrew prose.
- **Density limits (trim content before shrinking font):**
  - Slide title: max `54` characters (1 line).
  - Slide subtitle: max `90` characters (1 line).
  - Explanation / outcome bullets: max `4` bullets per zone/card, max `18` words per bullet. Never write a wall-of-text paragraph slide.
  - Code block: max `14` lines, max `56` characters per line so indentation stays intact without wrapping or clipping.
  - Comparison table: concise cell values (`<= 9` words per cell) across 5 columns so rows stay crisp and readable after PDF export.
- **Template variety:** Use at least the core layout families defined in `references/slide_schema_contract.md`: `cover`, `explanation`, `architecture`, `code_example`, `outcome_limitation`, `comparison_table`, `process_diagram`, `summary`, and `sources`.

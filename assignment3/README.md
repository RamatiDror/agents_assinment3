# Assignment 3 — Hebrew Educational Presentation Generator via Deep Agent & Skill

A documented, verified, and reproducible **Deep Agent + Agent Skill** system that generates a complete **22-slide Hebrew PowerPoint presentation** (`deliverables/four_levels_presentation.pptx`) and matching **22-page PDF** (`deliverables/four_levels_presentation.pdf`) teaching the four LangChain, LangGraph, and Deep Agents abstraction levels from the course:

1. **Level 1 — Building Blocks** (`ChatOpenAI`, messages, `@tool`, `bind_tools`, structured output)
2. **Level 2 — Orchestration** (`StateGraph`, `TypedDict` state, reducers, nodes, conditional edges, `ToolNode`, checkpointing)
3. **Level 3 — Agent** (`create_agent`, built-in model-tool loop, `InMemorySaver`, `response_format`, `Middleware`)
4. **Level 4 — Agent Harness** (`create_deep_agent`, built-in planning todos, `FilesystemBackend`, progressive-disclosure `Skills`, sub-agent delegation)

All four levels share a single consistent running scenario — a **Course Assistant** backed by a local course catalog (`AI101` → `AI Engineering` / `Python`, `DB201` → `Databases` / `SQL`, `ZZ999` → `{"error": "Unknown course"}`), extended at Level 4 to reading `/catalog.md` and writing `/study_guide.md`.

> **Attribution & License:** This project extends the Lab 4 single-slide pattern (`4_lab4.ipynb`, `slide_kit.py`, `fleet-slide/SKILL.md`) from `ed-donner/agents@f940128bf4bd671159a85ff9cdecb18faebbe300` (MIT License) and draws on Course Lecture 5 by Dr. Paul Avrahami. See [`ATTRIBUTION.md`](ATTRIBUTION.md) for the full license text and explicit separation of original, adapted, and newly authored files.

---

## 1. Environment & Pinned Dependencies

- **Python:** `3.12.10` (`assignment3/.venv`, Jupyter kernel `assignment3-venv`)
- **Pinned Lockfile:** [`requirements-lock.txt`](requirements-lock.txt) (149 locked packages, UTF-8)
- **Core Packages:**
  - `langchain==1.7.1`, `langgraph==1.3.6`, `langchain-openai==1.8.11`, `deepagents==0.7.58`
  - `pydantic==2.14.4`, `python-pptx==1.0.2`, `python-dotenv==1.2.5`, `PyYAML==6.0.5`
  - `pywin32==312`, `PyMuPDF==1.28.2`, `pytest==9.2.0`, `ipykernel==7.4.0`, `nbconvert==7.18.0`
- **Default LLM Provider & Model:** OpenRouter (`https://openrouter.ai/api/v1`) with `nvidia/nemotron-3.5-super-vl:free` (also compatible with direct OpenAI models via `.env`)
- **PDF Export & Rendering:** Microsoft PowerPoint COM automation (`SaveAs ppSaveAsPDF = 32` via `pywin32`) + `pymupdf` PNG rendering (`src/export_pdf.py`)

### Installation (Windows PowerShell)

```powershell
cd assignment3
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\python.exe -m pip install -r requirements-lock.txt
.\.venv\Scripts\python.exe -m ipykernel install --user --name assignment3-venv --display-name "Python 3.12 (Assignment 3)"
```

---

## 2. Environment Variables (`.env`)

Copy [`.env.example`](.env.example) to `.env` inside `assignment3/` and insert a local API key **only if you want to run live LLM generation** (zero API key is needed for offline rebuild, tests, or notebook inspection):

```powershell
Copy-Item .env.example .env
```

Key variables (all read by `src/config.py`; `.env` is excluded by `.gitignore` and never committed):

| Variable | Purpose | Default |
| :--- | :--- | :--- |
| `OPENROUTER_API_KEY` (or `Open_Router_Key` / `OPENAI_API_KEY`) | API key for live Deep Agent runs only | *(none — local `.env` only)* |
| `OPENAI_BASE_URL` | OpenAI-compatible API endpoint | `https://openrouter.ai/api/v1` |
| `LLM_MODEL` | Model identifier for Deep Agent runs | `nvidia/nemotron-3.5-super-vl:free` |
| `LANGSMITH_TRACING` / `LANGSMITH_API_KEY` | Optional LangSmith tracing (local trace always recorded) | `false` / empty |
| `MAX_REPAIR_ROUNDS` | Hard cap on automatic repair rounds after `v0` | `2` |
| `MAX_MODEL_CALLS_PER_ROUND` / `MAX_TOTAL_MODEL_CALLS` | Hard model-call budgets | `25` / `50` |
| `MAX_WALL_CLOCK_SECONDS` | Hard wall-clock timeout for pipeline | `900` |

---

## 3. Two Separate Execution Modes

Graders and reviewers can verify the entire submission **without paying for LLM API calls or providing an API key**.

### Mode A — Zero-LLM Offline Rebuild & Full Deterministic Verification (Recommended for Grading)

Rebuilds the complete 22-slide PPTX directly from `deliverables/final_outline.json`, reopens the saved file, executes all local `runnable_local=True` Python snippets (`S05`, `S08`) in isolated subprocesses with no API keys, and verifies all deterministic checks:

```powershell
cd assignment3

# 1. Offline rebuild + deterministic validation (0 LLM calls, exit code 0 on pass)
.\.venv\Scripts\python.exe scripts/rebuild_local.py `
  --spec deliverables/final_outline.json `
  --out workspace/outputs/offline_verify.pptx

# 2. Full automated test suite (49 tests: setup, Skill, schema, security, 9 templates, validator, 3 failure demos, code snippets, PDF parity)
.\.venv\Scripts\python.exe -m pytest tests/ -v

# 3. Deliberate failure demonstration script (regenerates deliberate_failures_report.json/.md)
.\.venv\Scripts\python.exe scripts/run_failure_demos.py

# 4. Execute the entire documentation notebook end-to-end (0 LLM calls by default)
.\.venv\Scripts\python.exe -m jupyter nbconvert --to notebook --execute --inplace assignment_03.ipynb
```

### Mode B — Full Live Deep Agent Generation & Bounded Repair (Requires API Key in `.env`)

Runs the live `create_deep_agent` pipeline (`FilesystemBackend(virtual_mode=True)`, `skills=["/skills/"]`, sandboxed outline tools + `@tool build_deck`, deterministic validator, `<= 2` bounded repair rounds, and sanitized trace logging):

```powershell
cd assignment3
.\.venv\Scripts\python.exe scripts/run_full_agent.py
```

*(In `assignment_03.ipynb`, live LLM cells are explicitly guarded by `RUN_LIVE_LLM=1` and `RUN_LIVE_GENERATION=1` so default notebook runs consume 0 API quota.)*

### Optional — Re-export PDF & Render Slide PNGs (Windows with Microsoft PowerPoint)

```powershell
cd assignment3
.\.venv\Scripts\python.exe src/export_pdf.py `
  --pptx deliverables/four_levels_presentation.pptx `
  --pdf deliverables/four_levels_presentation.pdf `
  --render-dir deliverables/renders
```

The exported 22-page PDF (`deliverables/four_levels_presentation.pdf`) is already committed and verified against `four_levels_presentation.pptx` (`22 pages == 22 slides`), so reviewers on Linux/macOS do not need PowerPoint installed to inspect the rendered deck.

---

## 4. System Architecture & Verification Highlights

- **Real Agent Skill (`workspace/skills/four-levels-he-deck/SKILL.md`):** Valid YAML frontmatter (`name`, `description`), progressive disclosure references (`references/course_api_facts.md`, `references/slide_schema_contract.md`, `references/deck_spec.schema.json`), operational workflow, `build_deck` contract, RTL/LTR typography rules, and `<= 2` repair rules. Verified live in `deliverables/reports/execution_trace.json` (`read_file` on `/skills/four-levels-he-deck/SKILL.md`).
- **Multi-Slide Hebrew RTL / Python LTR Builder (`src/slide_kit_rtl.py`, `src/tools.py`):** Replaces the upstream single-slide `build_slide` overwrite pattern with 9 distinct templates (`cover`, `explanation`, `architecture`, `code_example`, `outcome_limitation`, `comparison_table`, `process_diagram`, `summary`, `sources`), building ONE `Presentation`, applying OpenXML `rtl="1"` + `<a:cs typeface="Segoe UI"/>` + split `he-IL`/`en-US` Bidi runs for Hebrew prose and `rtl="0"` / `algn="l"` / `Consolas` for Python code, writing 20–60 word Hebrew speaker notes, saving once, and reopening the saved `.pptx` to verify slide count, titles, and notes.
- **Independent Path Containment (`src/security.py`):** Enforced inside Python tools independently of `FilesystemBackend(virtual_mode=True)` — rejects `..`, absolute paths, Windows drive letters, UNC paths, symlink escapes, and non-`.pptx` filenames (`output_name` must be a bare `.pptx` filename).
- **Deterministic Acceptance Gate (`src/validator.py`):** Authoritative gate across 5 categories (`coverage`, `completeness`, `file_integrity`, `layout_rtl`, `skill_evidence`) — model feedback (`verdict=True`) alone is never treated as proof of PPTX validity or Hebrew RTL rendering.
- **Bounded Repair & Sanitized Trace (`src/orchestrator.py`, `src/trace_logger.py`):** Executed initial Round 0 (`14` slides, `11` errors) → Repair Round 1 (`21` slides, `2` errors) → Repair Round 2 (`22` slides, **`0` errors, `0` warnings**, `SUCCESS`) in `28` generator model calls (`0` evaluator LLM calls) within the `<= 2` repair limit, with API keys and home paths scrubbed (`<USER_HOME>`).
- **Three Deliberate Failure Demos (`scripts/run_failure_demos.py`):**
  1. Missing abstraction level (`level_3_agent` omitted) → caught by `coverage` (`MISSING_REQUIRED_LEVEL`, `MISSING_LEVEL_ROLES`, `SLIDE_COUNT_OUT_OF_RANGE`, `INCONSISTENT_SCENARIO`) and remediated.
  2. Path escape attempts (`../outside_escape.pptx`, absolute drive path, `../../secret_outside.json`) → blocked with `PATH_SECURITY_ERROR` and zero files written.
  3. Layout/RTL/font violation on Slide `S04` (out-of-bounds shape, `rtl="0"`, `6.0pt` font) → caught by `layout_rtl` (`SHAPE_OUT_OF_BOUNDS`, `HEBREW_MISSING_RTL`, `HEBREW_WRONG_ALIGNMENT`, `FONT_BELOW_MINIMUM`) and remediated.
- **Zero Manual PowerPoint Edits:** Every visual fix discovered during the 22-slide rendered PNG inspection (mixed Hebrew/English Bidi spacing, code header clipping on `S05`/`S08`, RTL rendering of Hebrew `expected_output` and `S19` step tags, and cover/source table alignment) was implemented strictly in `src/slide_kit_rtl.py`, rebuilt offline, re-validated, re-exported, and visually re-verified across all 22 slides. See [`changes.md`](changes.md).

---

## 5. Repository Structure

```text
assignment3/
├── assignment_03.ipynb                      # End-to-end documented execution notebook (0 LLM calls by default)
├── README.md                                # This guide
├── ATTRIBUTION.md                           # Upstream MIT License & original/adapted/new file breakdown
├── changes.md                               # Transparent engineering & visual-review iteration log
├── .env.example                             # Sanitized environment template (no real secrets)
├── .gitignore                               # Excludes .env, .venv, caches, and local PNG renders
├── requirements-lock.txt                    # Full locked Python 3.12.10 dependency list
├── src/
│   ├── config.py                            # Env loading, model config, hard run/repair guardrails
│   ├── schema.py                            # Pydantic v2 models for BriefSpec, SourceRegistry, DeckSpec
│   ├── security.py                          # Independent path containment for spec_path & output_name
│   ├── slide_kit_rtl.py                     # 9-template Hebrew RTL / Python LTR builder + reopen verifier
│   ├── tools.py                             # Sandboxed @tool build_deck, init_outline, upsert_slides, copy_outline
│   ├── validator.py                         # 5-category deterministic acceptance gate + local code runner
│   ├── trace_logger.py                      # AgentMiddleware trace recorder with secret/path scrubbing
│   ├── orchestrator.py                      # Staged Deep Agent pipeline with <= 2 bounded repair rounds
│   └── export_pdf.py                        # Microsoft PowerPoint COM PDF export + PyMuPDF PNG renderer
├── scripts/
│   ├── run_full_agent.py                    # Live Deep Agent generation CLI
│   ├── rebuild_local.py                     # Zero-LLM offline PPTX rebuild & deterministic validation CLI
│   └── run_failure_demos.py                 # 3 deliberate failure demos + JSON/Markdown report generator
├── workspace/
│   ├── brief.json                           # Structured assignment brief (Course Assistant AI101/DB201)
│   ├── sources.json                         # 13 verified course/docs sources (HTTP 200 on 2026-12-28)
│   ├── outlines/                            # Versioned specs (outline_v0.json, outline_v1.json, outline_v2.json)
│   ├── outputs/                             # Versioned PPTX outputs + spec snapshots (no overwrites)
│   └── skills/four-levels-he-deck/
│       ├── SKILL.md                         # Real Agent Skill with YAML frontmatter & operational rules
│       └── references/                      # course_api_facts.md, slide_schema_contract.md, deck_spec.schema.json
├── deliverables/
│   ├── final_outline.json                   # Final validated 22-slide JSON specification
│   ├── four_levels_presentation.pptx        # Final verified 22-slide Hebrew PowerPoint deck
│   ├── four_levels_presentation.pdf         # Final 22-page PDF exported via PowerPoint COM (exact parity)
│   └── reports/
│       ├── environment_snapshot.json        # Sanitized Python, package, model, and export tool versions
│       ├── phase_b_skill_read_proof.json    # Live backend Skill discovery proof
│       ├── execution_trace.json / .md       # Sanitized chronological trace proving SKILL.md -> outline -> build_deck
│       ├── round_0/1/2_report.json / .md    # Per-round validation progression & repair diffs
│       ├── final_validation_report.json/.md # Final 5-category deterministic report (0 errors, 0 warnings)
│       └── deliberate_failures_report.json/.md # Evidence for all 3 deliberate failure cases & remediations
└── tests/
    ├── test_phase_a_setup.py
    ├── test_phase_b_skill.py
    ├── test_phase_c_schema.py
    ├── test_security.py
    ├── test_builder_rtl.py
    ├── test_validator_and_failures.py
    ├── test_code_snippets.py
    └── test_pdf_export.py
```

---

## 6. Known Limitations

- **PowerPoint COM PDF export is Windows-specific:** `src/export_pdf.py` uses `win32com.client` (`Microsoft PowerPoint`) for native Hebrew OpenXML/RTL fidelity. Reviewers on macOS/Linux can run all offline rebuilds, deterministic checks, `pytest`, and notebook cells (which verify the already-exported `deliverables/four_levels_presentation.pdf` via `pymupdf` without needing PowerPoint).
- **Free-tier OpenRouter daily quota & latency:** `nvidia/nemotron-3.5-super-vl:free` on OpenRouter enforces free-tier rate limits and daily request caps (~50 requests/day). To operate reliably within this budget, `src/config.py` caps hidden reasoning tokens (`reasoning.max_tokens=300`), paces consecutive requests (`2.0s`), and stages slide creation via incremental sandboxed tools (`upsert_slides`). Any OpenAI-compatible model (e.g., `gpt-5.4-mini`) can be substituted in `.env` without changing pipeline code.
- **Illustrative vs. locally runnable snippets:** Slides `S05` (Level 1 `course_lookup`) and `S08` (Level 2 `StateGraph`) are marked `runnable_local=True` (`measured_local`) and executed live in isolated subprocesses during every validation run. Slides `S11` (Level 3 `create_agent`) and `S14` (Level 4 `create_deep_agent`) require an LLM call at runtime and are explicitly labeled `illustrative_llm` (`runnable_local=False`) while still passing Python AST syntax validation.
- **Deterministic checks vs. visual inspection:** Geometry and OpenXML checks (`src/validator.py`) cannot replace visual inspection for subtle Bidi shaping or text clipping; therefore visual review of rendered PDF pages remains an explicit step documented in [`changes.md`](changes.md).

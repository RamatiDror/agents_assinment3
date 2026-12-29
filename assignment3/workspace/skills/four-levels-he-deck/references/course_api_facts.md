# Verified Course API Facts & Running Scenario Reference

> **Provenance:** Pre-collected verified facts from `ed-donner/agents@f940128b` (`1_lab1.ipynb`–`4_lab4.ipynb`, `slide_kit.py`, `fleet-slide/SKILL.md`, MIT License), Dr. Paul Avrahami's Lecture 5 (`הרצאה מספר 5.pptx`, 16.12.2026), and official LangChain/LangGraph/Deep Agents docs verified on `2026-12-28`.
> **Runtime Verified Stack:** Python `3.12.10`, `langchain 1.7.1`, `langgraph 1.3.6`, `langchain-openai 1.8.11`, `deepagents 0.7.58`, `pydantic 2.14.4`, `python-pptx 1.0.2`.

---

## Shared Running Scenario: עוזר קורס (Course Assistant)

Use **the exact same catalog, course codes, and function/state names** across all 4 abstraction levels:

```python
COURSE_DATA = {
    "AI101": {"name": "AI Engineering", "prerequisite": "Python"},
    "DB201": {"name": "Databases", "prerequisite": "SQL"},
}
```
- Known inputs: `"AI101"` → `{"name": "AI Engineering", "prerequisite": "Python"}`; `"DB201"` → `{"name": "Databases", "prerequisite": "SQL"}` (case-normalized via `code.upper()`).
- Missing input: `"ZZ999"` → `{"error": "Unknown course"}` (explicit catalog error — never hallucinate a prerequisite).
- Extension at Level 4 (`create_deep_agent`): extend the same Course Assistant scenario to read local catalog/syllabus files (`/catalog.md`) via `FilesystemBackend(virtual_mode=True)`, follow a Skill, and write a structured study guide (`/study_guide.md`).

---

## Level 1 — אבני בניין (Building Blocks) `[S1, S13]`

- **Core APIs:** `ChatOpenAI`, `HumanMessage`, `SystemMessage`, `AIMessage`, `ToolMessage`, `@tool`, `llm.bind_tools([...])`, `llm.with_structured_output(PydanticModel)`.
- **Key Mechanism:**
  - `llm.invoke(messages)` returns an `AIMessage` object (not just a raw string).
  - `llm.bind_tools([course_lookup])` exposes the tool schema to the model; the model **only proposes** actions inside `response.tool_calls` (`[{"name": "course_lookup", "args": {"code": "AI101"}, "id": "call_..."}]`).
  - **The model never executes Python functions itself.** The developer's Python code invokes `course_lookup.invoke(call["args"])` and appends a `ToolMessage(content=json.dumps(result), tool_call_id=call["id"])` paired with the prior `AIMessage`, then calls `llm_with_tools.invoke(messages)` again.
  - `@tool` wraps a typed Python function with a docstring (used by the model to decide when to call it). It can and should be unit-tested locally without any LLM call.
  - `with_structured_output(CourseReport)` enforces a Pydantic schema, NOT factual accuracy.
- **What is saved:** Direct unified chat/tool/schema abstraction across OpenAI-compatible providers (including OpenRouter via `base_url`).
- **Developer responsibility:** Writing the tool loop, handling multi-turn retries, managing conversation history/memory, validating inputs/outputs, and handling errors.
- **Limitations:** No built-in loop, no state persistence between calls, manual orchestration grows messy quickly for multi-step workflows.
- **Suitable use cases:** Single-step classification/extraction, deterministic pipelines with one LLM call, unit-testing prompts/tools directly.

---

## Level 2 — תזמור (Orchestration with `StateGraph`) `[S2, S9, S13]`

- **Core APIs:** `StateGraph`, `START`, `END`, `TypedDict`, `Annotated[..., add_messages]`, `add_node`, `add_edge`, `add_conditional_edges`, `ToolNode`, `tools_condition`, `InMemorySaver` / `SqliteSaver`, `graph.invoke(state, config)`, `recursion_limit`, `GraphRecursionError`, `get_state`, `get_state_history`.
- **Key Mechanism:**
  - `State` (`TypedDict`) is the shared contract between nodes; each node returns only a **partial dict update**.
  - **Reducers** (such as `add_messages` or `operator.add`) define how concurrent or sequential updates merge into a field (appending/updating by message ID instead of overwriting).
  - **Local graph without LLM:** `LookupState` with `lookup` → conditional `route` → `format_answer` or `unknown` → `END` runs 100% deterministically and locally!
  - **Tool loop graph:** `START → model → (tools_condition) → tools (ToolNode) → model` until no `tool_calls` remain (`→ END`).
  - **Checkpointing:** `InMemorySaver` / `SqliteSaver` persist graph snapshots keyed by `thread_id` (isolating separate conversations; `thread_id` is NOT an authorization layer!).
  - **Step budget:** `{"recursion_limit": 10}` raises `GraphRecursionError` to prevent infinite loops (note: step budget ≠ monetary budget).
- **What is saved (vs Level 1):** Explicit state merging, reusable tool-execution node (`ToolNode`), declarative conditional branching, built-in checkpointing/replay.
- **Developer responsibility:** Defining state schema, wiring nodes/edges/routing, bounding steps, validating tool arguments and business rules, managing persistence/auth.
- **Limitations:** More boilerplate code to wire standard agent loops when a simple assistant is all you need; `TypedDict` does not validate types at runtime.
- **Suitable use cases:** Multi-stage workflows with explicit branching, auditability, human approval gates, parallel fan-out/join, or strict deterministic routing.

---

## Level 3 — סוכן (`create_agent`) `[S3, S10, S13]`

- **Core APIs:** `from langchain.agents import create_agent`, `from langchain.agents.middleware import wrap_tool_call, before_model, AgentMiddleware, ModelCallLimitMiddleware, HumanInTheLoopMiddleware`, `checkpointer=InMemorySaver()`, `response_format=CourseReport` (`result["structured_response"]`).
- **Key Mechanism:**
  - `create_agent(model=llm, tools=[course_lookup], system_prompt=..., checkpointer=..., middleware=[...])` returns a **ready-to-run compiled LangGraph graph** implementing the `model ↔ tools` loop automatically (no manual `StateGraph`/`compile()` needed).
  - `response_format=CourseReport` runs tools first and then populates `result["structured_response"]` as a typed Pydantic object.
  - **Middleware** injects cross-cutting behavior without rewriting the graph:
    - Node hooks (`@before_model`, `@after_model`) appear as nodes in the graph.
    - Call wrappers (`@wrap_tool_call`, `@wrap_model_call`) intercept tool/model calls inside existing nodes.
    - Built-in guardrails: `ModelCallLimitMiddleware(run_limit=8)` caps model calls per invocation; `HumanInTheLoopMiddleware(interrupt_on=...)` pauses before sensitive tools for `approve` / `edit` / `reject`.
- **What is saved (vs Level 2):** Eliminates manual `StateGraph` + `ToolNode` + `tools_condition` boilerplate for standard tool-calling agents.
- **Developer responsibility:** Tool correctness and sandboxing, prompt clarity, call/cost limits, verifying factual accuracy (schema ≠ truth), testing every middleware hook.
- **Limitations:** Less fine-grained control over custom multi-branch graphs than raw `StateGraph`; middleware wrappers are not always visible in structural graph diagrams; no built-in workspace filesystem or long-horizon planning harness.
- **Suitable use cases:** Interactive tool-using assistants, chatbots with memory/structured output, agents needing logging/PII/HITL/call-limit middleware.

---

## Level 4 — מסגרת עבודה לסוכן (`create_deep_agent`) `[S4, S5, S6, S7, S8, S13]`

- **Core APIs:** `from deepagents import create_deep_agent`, `from deepagents.backends import FilesystemBackend` (`StateBackend`, `StoreBackend`), `skills=["/skills/"]`, `subagents=[...]`, `tools=[...]`, `middleware=[...]`.
- **Key Mechanism:**
  - Wraps the agent loop in an opinionated **agent harness** built for long-horizon, artifact-producing tasks:
    1. **Planning:** built-in todo/planning tool (`write_todos`) so the agent decomposes complex work.
    2. **Filesystem Backends:** built-in file tools (`ls`, `read_file`, `write_file`, `edit_file`, `glob`, `grep`) backed by:
       - `StateBackend` (ephemeral in thread state),
       - `FilesystemBackend(root_dir=..., virtual_mode=True)` (real files on disk mounted virtually at `/`),
       - `StoreBackend` (shared cross-thread LangGraph Store).
    3. **Skills (`SKILL.md`):** YAML frontmatter (`name`, `description`) loaded for discovery; full markdown instructions and `references/` read on demand via `read_file` (**Progressive Disclosure**).
    4. **Sub-agents:** optional focused delegation (`subagents=[{name, description, system_prompt, tools, skills}]`) with isolated context when specialization helps.
- **What is saved (vs Level 3):** Built-in planning, file workspace tools, progressive-disclosure Skills loading, and sub-agent orchestration out of the box.
- **Developer responsibility:**
  - **Critical security boundary:** `FilesystemBackend(virtual_mode=True)` sandboxes the agent's built-in file tools, **NOT custom `@tool` Python functions!** Custom tools like `build_deck` MUST enforce path containment themselves (reject absolute paths, `..`, and verify resolved containment).
  - Deterministic verification of generated artifacts (reopening files, checking schemas/layout — never trusting model self-reports or `verdict=True` alone).
  - Bounding repair loops, model calls, and runtime budgets.
- **Limitations:** Higher latency, token cost, and non-determinism; overkill for quick Q&A or simple deterministic workflows. Moving to a higher abstraction level is **NOT a guarantee of quality** and **NOT mandatory** for every system.
- **Suitable use cases:** Multi-step research, structured report/study-guide/presentation generation, artifact workflows requiring reusable domain playbooks (`SKILL.md`).

---

## Upstream Starter Code Comparison (`4_lab4.ipynb` → Assignment 3 Extension) `[S4, S5, S6]`

- **Original `slide_kit.py` (`build_slide`):** Creates a fresh `Presentation()` and calls `prs.save(outfile)` on every invocation — calling it repeatedly with the same filename overwrites the previous slide!
- **Original `fleet-slide/SKILL.md`:** Explicitly restricts output to a single recommendation slide ("never a full deck").
- **Assignment 3 Structural Extension:**
  - Replace single-slide `build_slide` with a validated multi-slide `build_deck(spec_path, output_name)` tool that builds ONE `Presentation`, adds all slides across 8 Hebrew-RTL/Python-LTR templates, saves once to a versioned file, snapshots its spec, enforces path containment, and reopens the `.pptx` to verify integrity.
  - Replace `fleet-slide/SKILL.md` with `four-levels-he-deck/SKILL.md` governing the full 20–24 slide workflow, RTL/LTR layout rules, source citations, speaker notes, and bounded repair (≤ 2 rounds).

---

## Compact Code Formatting Reference (`<= 18 lines`, `<= 82 chars/line`)

Keep every slide's Python snippet concise (10–18 lines, max ~80 characters per line) so indentation renders cleanly in `Consolas 10pt` without wrapping or vertical clipping:

- **Level 2 local `StateGraph` (`S08`, `runnable_local=True`) compact style (16 lines):**
  ```python
  from typing_extensions import TypedDict
  from langgraph.graph import StateGraph, START, END
  COURSE_DATA = {"AI101": {"name": "AI Engineering", "prerequisite": "Python"}}
  class LookupState(TypedDict):
      code: str
      facts: dict
      answer: str
  def lookup(s: LookupState) -> dict:
      return {"facts": COURSE_DATA.get(s["code"], {})}
  def ok(s: LookupState) -> dict:
      return {"answer": f"{s['facts']['name']}: {s['facts']['prerequisite']}"}
  g = StateGraph(LookupState)
  g.add_node("lookup", lookup); g.add_node("ok", ok)
  g.add_node("miss", lambda s: {"answer": "Unknown course"})
  g.add_edge(START, "lookup"); g.add_edge("ok", END); g.add_edge("miss", END)
  g.add_conditional_edges("lookup", lambda s: "ok" if s["facts"] else "miss")
  print(g.compile().invoke({"code": "AI101", "facts": {}, "answer": ""})["answer"])
  ```
- **Level 3 (`S11`) API rule:** `@wrap_tool_call` decorates a middleware wrapper `def trace_tool(req, handler):` (NEVER `course_lookup`), passed inside `middleware=[trace_tool, ModelCallLimitMiddleware(run_limit=8)]`.
- **Level 4 (`S14`) API rule:** `create_deep_agent` takes singular `backend=FilesystemBackend(root_dir=str(ws), virtual_mode=True)` (NEVER `backends=[...]` and NEVER `root_dir="/"`).

# Slide Schema Contract & 22-Slide Blueprint (`four-levels-he-deck`)

This reference defines the exact JSON structure expected by `src/schema.py` (`DeckSpec`) and rendered by `src/slide_kit_rtl.py` via `@tool build_deck(spec_path, output_name)`.

---

## 1. Top-Level `DeckSpec` JSON Object

```json
{
  "deck_title": "ארבע רמות ההפשטה בבניית סוכני AI",
  "deck_subtitle": "מ־ChatOpenAI ו־StateGraph ועד create_agent ו־Deep Agents — בתרחיש עוזר קורס אחד",
  "language": "he",
  "scenario_name": "עוזר קורס לקטלוג מקומי (AI101 / DB201)",
  "slides": [ ]
}
```

### Required Top-Level Fields
- `deck_title` (`str`): Hebrew deck title.
- `deck_subtitle` (`str`): Hebrew deck subtitle.
- `language` (`"he"`): Must be `"he"`.
- `scenario_name` (`str`): Running scenario label.
- `slides` (`list[SlideSpec]`): **20 to 24 slides** (target: **22**), ordered `S01` through `S22`.

---

## 2. `SlideSpec` Field Contract

Every item in `slides` must include:

| Field | Type | Required | Description & Constraints |
| :--- | :--- | :---: | :--- |
| `id` | `str` | Yes | Unique slide ID (`"S01"` .. `"S22"`). |
| `title` | `str` | Yes | Concise Hebrew title (`<= 54` chars). |
| `subtitle` | `str` | Yes | One-line Hebrew takeaway (`<= 90` chars). |
| `level_or_topic` | enum | Yes | One of: `"intro"`, `"architecture"`, `"level_1_building_blocks"`, `"level_2_orchestration"`, `"level_3_agent"`, `"level_4_deep_agent"`, `"comparison"`, `"process"`, `"closing"`. |
| `is_substantive_level_slide` | `bool` | Yes | `true` ONLY for the 3+ substantive content slides of each abstraction level (`S04`-`S15`); `false` for cover/intro/comparison/process/closing or divider slides. |
| `level_role` | enum | Yes | One of: `"mechanism_api"`, `"code_input"`, `"output_limitation_usecase"`, `"other"`. Every abstraction level MUST have all three substantive roles. |
| `slide_type` | enum | Yes | One of: `"cover"`, `"explanation"`, `"architecture"`, `"code_example"`, `"outcome_limitation"`, `"comparison_table"`, `"process_diagram"`, `"summary"`, `"sources"`. |
| `bullets` | `list[str]` | Opt | Concise Hebrew bullets (`<= 4` items, `<= 18` words each). Required for `cover`, `explanation`, `summary`, or supporting commentary. |
| `cards` | `list[CardItem]` | Opt | 2-4 structured RTL cards: `{"heading": str, "body": list[str], "badge": str (opt)}`. Used in `explanation`, `summary`. |
| `code_block` | `CodeExampleBlock` | Cond | **Required** when `slide_type == "code_example"` or `level_role == "code_input"`. |
| `outcome_block` | `OutcomeLimitationBlock` | Cond | **Required** when `slide_type == "outcome_limitation"` or `level_role == "output_limitation_usecase"`. |
| `table_block` | `TableBlock` | Cond | **Required** when `slide_type == "comparison_table"` or `slide_type == "sources"`. |
| `diagram_block` | `DiagramBlock` | Cond | **Required** when `slide_type == "architecture"` or `slide_type == "process_diagram"`. |
| `speaker_notes` | `str` | Yes | Hebrew speaker notes. For every content slide (`S02`-`S22`): **20-60 words** explaining code, limitations, or transition from the previous level (never bare URLs). |
| `source_ids` | `list[str]` | Yes | Non-empty list of valid IDs from `/sources.json` (e.g. `["S1", "S13"]`). |

---

## 3. Specialized Block Contracts

### `CodeExampleBlock` (for `code_example` slides)
```json
{
  "code": "from langchain_core.tools import tool\n...",
  "depends_on": "COURSE_DATA catalog defined above; no LLM required for local check",
  "sample_input": "course_lookup.invoke({'code': 'ai101'})",
  "expected_output": "{'name': 'AI Engineering', 'prerequisite': 'Python'}",
  "output_type": "measured_local",
  "runnable_local": true,
  "explanation_points": [
    "הדקורטור @tool מייצר סכימת קלט מטיפוס code: str.",
    "קורס לא קיים מחזיר שגיאת קטלוג מפורשת ללא המצאה.",
    "ניתן לבדוק את הלוגיקה העסקית מקומית לפני חיבור מודל."
  ]
}
```
- `code`: Valid Python (`ast.parse`), `<= 14` lines, `<= 56` chars/line.
- `output_type`: Strictly `"measured_local"` (verified by running locally) or `"illustrative_llm"` (representative model output).
- `runnable_local`: `true` ONLY when `code` runs standalone in Python without network/API calls and prints or asserts the verified result.

### `OutcomeLimitationBlock` (for `outcome_limitation` slides)
```json
{
  "expected_result": "קריאה ראשונה מחזירה AIMessage עם tool_calls; לאחר הזרקת ToolMessage המודל מנסח תשובה בעברית.",
  "what_is_saved": "ממשק אחיד לקריאות מודל, סכימות כלים ופלט מובנה בין ספקים.",
  "developer_responsibility": "כתיבת לולאת הכלים, ניהול היסטוריית שיחה, טיפול בשגיאות ואימות עובדות.",
  "limitation": "אין זיכרון מובנה או לולאה אוטומטית; תהליך מרובה שלבים מסתבך מהר.",
  "best_use_case": "סיווג, חילוץ פלט מובנה, או צעד מודל בודד בצינור קוד דטרמיניסטי."
}
```

### `TableBlock` (for `comparison_table` and `sources` slides)
```json
{
  "headers": ["רמה", "API מרכזי", "מה נחסך", "אחריות המפתח", "מתי לבחור"],
  "rows": [
    ["אבני בניין", "ChatOpenAI / @tool", "חיבור אחיד למודל וכלים", "לולאה, מצב ושגיאות", "קריאה בודדת או חילוץ מובנה"]
  ]
}
```
- Keep `<= 5` columns and concise values (`<= 9` words per cell).

### `DiagramBlock` (for `architecture` and `process_diagram` slides)
```json
{
  "direction": "vertical_stack",
  "nodes": [
    {"label": "רמה 4: מסגרת עבודה", "api": "create_deep_agent", "detail": "תכנון, FilesystemBackend, Skills, האצלה"},
    {"label": "רמה 3: סוכן", "api": "create_agent", "detail": "לולאת כלים מוכנה, זיכרון, Middleware"}
  ],
  "callout": "מעבר לרמה גבוהה חוסך קוד תשתית, אך אינו מבטיח איכות ואינו חובה בכל מערכת."
}
```
- `direction`: `"vertical_stack"` (for `architecture`) or `"horizontal_flow"` (for `process_diagram`).
- `nodes`: `4` to `6` concise nodes.

---

## 4. Target 22-Slide Blueprint (`S01`–`S22`)

| ID | `level_or_topic` | `is_substantive_level_slide` | `level_role` | `slide_type` | Pedagogical Focus |
| :-: | :--- | :-: | :--- | :--- | :--- |
| `S01` | `intro` | `false` | `other` | `cover` | Title cover slide (Hebrew RTL, navy/teal theme) |
| `S02` | `intro` | `false` | `other` | `explanation` | Learning goals + Course Assistant scenario (`COURSE_DATA`: `AI101`, `DB201`, `ZZ999`) |
| `S03` | `architecture` | `false` | `other` | `architecture` | 4-layer architecture stack + Control vs Convenience trade-off |
| `S04` | `level_1_building_blocks` | `true` | `mechanism_api` | `explanation` | Level 1 mechanism: `ChatOpenAI`, messages, `@tool`, `bind_tools` (who proposes vs executes) |
| `S05` | `level_1_building_blocks` | `true` | `code_input` | `code_example` | Level 1 code (`runnable_local: true`, `measured_local`): `course_lookup` local check + `bind_tools` flow |
| `S06` | `level_1_building_blocks` | `true` | `output_limitation_usecase` | `outcome_limitation` | Level 1 expected result, saved vs developer responsibility, limitation & use case |
| `S07` | `level_2_orchestration` | `true` | `mechanism_api` | `explanation` | Level 2 mechanism: `StateGraph`, `TypedDict`, `add_messages`, nodes, conditional edges, `ToolNode` |
| `S08` | `level_2_orchestration` | `true` | `code_input` | `code_example` | Level 2 code (`runnable_local: true`, `measured_local`): `LookupState` local conditional graph (`AI101`/`ZZ999`) |
| `S09` | `level_2_orchestration` | `true` | `output_limitation_usecase` | `outcome_limitation` | Level 2 expected result (`recursion_limit`), saved vs developer responsibility, limitation & use case |
| `S10` | `level_3_agent` | `true` | `mechanism_api` | `explanation` | Level 3 mechanism: `create_agent`, built-in tool loop, `checkpointer`, `response_format`, `Middleware` |
| `S11` | `level_3_agent` | `true` | `code_input` | `code_example` | Level 3 code (`runnable_local: false`, `illustrative_llm`): Course Assistant with `create_agent` + `@wrap_tool_call` + `InMemorySaver` |
| `S12` | `level_3_agent` | `true` | `output_limitation_usecase` | `outcome_limitation` | Level 3 expected result, saved vs developer responsibility, limitation & use case |
| `S13` | `level_4_deep_agent` | `true` | `mechanism_api` | `explanation` | Level 4 mechanism: `create_deep_agent`, planning todos, `FilesystemBackend(virtual_mode=True)`, `Skills`, sub-agents |
| `S14` | `level_4_deep_agent` | `true` | `code_input` | `code_example` | Level 4 code (`runnable_local: false`, `illustrative_llm`): extending Course Assistant to generate `/study_guide.md` via `FilesystemBackend` & `skills` |
| `S15` | `level_4_deep_agent` | `true` | `output_limitation_usecase` | `outcome_limitation` | Level 4 expected result (real disk files), saved vs developer responsibility (custom tool sandboxing!), limitation & use case |
| `S16` | `comparison` | `false` | `other` | `comparison_table` | 4-level side-by-side comparison table (API, saved, developer responsibility, limitation, when to choose) |
| `S17` | `comparison` | `false` | `other` | `explanation` | Practical selection guide & anti-patterns (why higher abstraction is NOT a guarantee of quality) |
| `S18` | `process` | `false` | `other` | `explanation` | How this deck was built: extending `slide_kit.py` & `fleet-slide` into `four-levels-he-deck/SKILL.md` & `build_deck` |
| `S19` | `process` | `false` | `other` | `process_diagram` | Automated generation pipeline: `brief` -> `Deep Agent + Skill` -> `outline.json` -> `build_deck` -> checks -> repair (<=2) |
| `S20` | `process` | `false` | `other` | `outcome_limitation` | Deterministic acceptance checks, path containment, 3 deliberate failure cases, and why model `verdict=True` alone is insufficient |
| `S21` | `closing` | `false` | `other` | `summary` | Key engineering takeaways across all four abstraction levels |
| `S22` | `closing` | `false` | `other` | `sources` | Verified sources table (`S1`-`S13`), MIT attribution (`ed-donner/agents@f940128b`), Lecture 5 credit, verification date |

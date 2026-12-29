# Round 0 Report (initial_generation)

## Changes From Previous Round

```json
{
  "compared": false,
  "note": "Initial round or unreadable JSON; no previous valid outline to diff."
}
```

# Deterministic Validation Report — FAILED

- **Spec:** `C:\Users\Dror\Documents\תואר\שנה ג'\סמסטר א\Agents architecture\מטלה 3\assignment3\workspace\outlines\outline_v0.json`
- **PPTX:** `C:\Users\Dror\Documents\תואר\שנה ג'\סמסטר א\Agents architecture\מטלה 3\assignment3\workspace\outputs\four_levels_v0.pptx`
- **Slides:** `14`
- **Errors:** `11` | **Warnings:** `0`

## Category Summary

| Category | Status | Errors | Warnings |
| :--- | :---: | :---: | :---: |
| `coverage` | FAIL | 10 | 0 |
| `completeness` | PASS | 0 | 0 |
| `file_integrity` | FAIL | 1 | 0 |
| `layout_rtl` | PASS | 0 | 0 |
| `skill_evidence` | PASS | 0 | 0 |

## Local Runnable Code Checks (Zero-LLM)

- Slide `S08`: **PASS** (rc=0) — stdout: `AI Engineering: Python`

## Issues Detected

- **(ERROR)** `coverage/SLIDE_COUNT_OUT_OF_RANGE` Deck has 14 slides; required range is 20-24.
- **(ERROR)** `coverage/MISSING_REQUIRED_LEVEL` Required abstraction level 'level_1_building_blocks' has 0 substantive content slides.
- **(ERROR)** `coverage/MISSING_LEVEL_ROLES` Level 'level_1_building_blocks' is missing required slide role(s): ['mechanism_api', 'code_input', 'output_limitation_usecase'].
- **(ERROR)** `coverage/INSUFFICIENT_LEVEL_SLIDES` Level 'level_2_orchestration' has 2 substantive slide(s); at least 3 are required.
- **(ERROR)** `coverage/MISSING_LEVEL_ROLES` Level 'level_2_orchestration' is missing required slide role(s): ['mechanism_api'].
- **(ERROR)** `coverage/MISSING_REQUIRED_SLIDE_TYPE` Missing cover slide.
- **(ERROR)** `coverage/MISSING_REQUIRED_SLIDE_TYPE` Missing architecture diagram slide.
- **(ERROR)** `coverage/MISSING_REQUIRED_SLIDE_TYPE` Missing sources slide.
- **(ERROR)** `coverage/MISSING_OBJECTIVES_SLIDE` Missing learning objectives / scenario explanation slide (level_or_topic='intro', slide_type='explanation').
- **(ERROR)** `coverage/INCONSISTENT_SCENARIO` Shared Course Assistant scenario (AI101/DB201/course_lookup/study_guide) missing in levels: ['level_1_building_blocks'].
- **(ERROR)** `file_integrity/PPTX_NOT_FOUND` Expected PPTX file does not exist: C:\Users\Dror\Documents\תואר\שנה ג'\סמסטר א\Agents architecture\מטלה 3\assignment3\workspace\outputs\four_levels_v0.pptx

> Authoritative deterministic check report. Model feedback (verdict=True) alone does not prove valid PPTX structure, code syntax, or Hebrew RTL rendering.

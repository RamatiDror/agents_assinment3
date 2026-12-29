# Round 1 Report (repair_round_1)

## Changes From Previous Round

```json
{
  "compared": true,
  "prev_slide_count": 14,
  "curr_slide_count": 21,
  "slides_added": [
    "S01",
    "S02",
    "S03",
    "S04",
    "S05",
    "S06",
    "S07"
  ],
  "slides_removed": [],
  "slides_modified_count": 0,
  "slides_modified": []
}
```

# Deterministic Validation Report — FAILED

- **Spec:** `C:\Users\Dror\Documents\תואר\שנה ג'\סמסטר א\Agents architecture\מטלה 3\assignment3\workspace\outlines\outline_v1.json`
- **PPTX:** `C:\Users\Dror\Documents\תואר\שנה ג'\סמסטר א\Agents architecture\מטלה 3\assignment3\workspace\outputs\four_levels_v1.pptx`
- **Slides:** `21`
- **Errors:** `2` | **Warnings:** `0`

## Category Summary

| Category | Status | Errors | Warnings |
| :--- | :---: | :---: | :---: |
| `coverage` | FAIL | 1 | 0 |
| `completeness` | PASS | 0 | 0 |
| `file_integrity` | FAIL | 1 | 0 |
| `layout_rtl` | PASS | 0 | 0 |
| `skill_evidence` | PASS | 0 | 0 |

## Local Runnable Code Checks (Zero-LLM)

- Slide `S05`: **PASS** (rc=0) — stdout: `{'name': 'AI Engineering', 'prerequisite': 'Python'} | {'error': 'Unknown course'}`
- Slide `S08`: **PASS** (rc=0) — stdout: `AI Engineering: Python`

## Issues Detected

- **(ERROR)** `coverage/MISSING_REQUIRED_SLIDE_TYPE` Missing sources slide.
- **(ERROR)** `file_integrity/PPTX_NOT_FOUND` Expected PPTX file does not exist: C:\Users\Dror\Documents\תואר\שנה ג'\סמסטר א\Agents architecture\מטלה 3\assignment3\workspace\outputs\four_levels_v1.pptx

> Authoritative deterministic check report. Model feedback (verdict=True) alone does not prove valid PPTX structure, code syntax, or Hebrew RTL rendering.

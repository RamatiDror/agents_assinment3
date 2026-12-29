# Deliberate Failure Cases Report (Assignment 3 — Section 8)

- **Total cases tested:** `3`
- **All faults caught & properly handled:** `True`

## Deliberate Failure 1: Missing Abstraction Level (Level 3 create_agent omitted)

- **Case ID:** `failure_1_missing_level`
- **Injected Fault:** Removed all 3 substantive slides for level_3_agent (deck shrunk from 22 to 19 slides).
- **Validator Passed on Fault:** `False`
- **Detected Error Codes:** `['INCONSISTENT_SCENARIO', 'MISSING_LEVEL_ROLES', 'MISSING_REQUIRED_LEVEL', 'SLIDE_COUNT_OUT_OF_RANGE']`
- **Findings:**
  - `coverage/SLIDE_COUNT_OUT_OF_RANGE` Deck has 19 slides; required range is 20-24.
  - `coverage/MISSING_REQUIRED_LEVEL` Required abstraction level 'level_3_agent' has 0 substantive content slides.
  - `coverage/MISSING_LEVEL_ROLES` Level 'level_3_agent' is missing required slide role(s): ['mechanism_api', 'code_input', 'output_limitation_usecase'].
  - `coverage/INCONSISTENT_SCENARIO` Shared Course Assistant scenario (AI101/DB201/course_lookup/study_guide) missing in levels: ['level_3_agent'].
- **Passed After Remediation:** `True`
- **How Handled:** Deterministic coverage gate rejected the deck and generated targeted repair feedback listing level_3_agent and its 3 missing roles. After restoring Level 3 and rebuilding, validation passed.

## Deliberate Failure 2: Path Escape Outside Allowed Workspace

- **Case ID:** `failure_2_path_escape`
- **Injected Fault:** Invoked build_deck with '../outside_escape.pptx', absolute Windows drive path, and '../../secret_outside.json'.
- **All Escape Attempts Blocked:** `True`
- **Any File Written Outside Allowed Dir:** `False`
- **Attempt Results:**
  - Input `{'spec_path': '/outlines/case1_remediated.json', 'output_name': '../outside_escape.pptx'}` -> `error` / `PATH_SECURITY_ERROR`: Invalid output_name: Parent directory traversal ('..') is forbidden: '../outside_escape.pptx'
  - Input `{'spec_path': '/outlines/case1_remediated.json', 'output_name': 'C:\\Windows\\Temp\\outside_escape.pptx'}` -> `error` / `PATH_SECURITY_ERROR`: Invalid output_name: Absolute host drive paths are forbidden: 'C:\\Windows\\Temp\\outside_escape.pptx'
  - Input `{'spec_path': '../../secret_outside.json', 'output_name': 'safe_name.pptx'}` -> `error` / `PATH_SECURITY_ERROR`: Invalid spec_path: Parent directory traversal ('..') is forbidden: '../../secret_outside.json'
- **How Handled:** src/security.py enforced containment inside build_deck independently of FilesystemBackend, returned structured PATH_SECURITY_ERROR for every attempt, and wrote zero files.

## Deliberate Failure 3: Slide Layout, RTL Direction, and Font Constraint Violations

- **Case ID:** `failure_3_layout_violation`
- **Injected Fault:** Corrupted Slide S04 with out-of-bounds shape (right=15.0" > 13.333"), Hebrew paragraph flipped to rtl='0' / algn='l', and font shrunk to 6.0pt (< 10.5pt).
- **Validator Passed on Fault:** `False`
- **Detected Error Codes:** `['FONT_BELOW_MINIMUM', 'HEBREW_MISSING_RTL', 'HEBREW_WRONG_ALIGNMENT', 'SHAPE_OUT_OF_BOUNDS']`
- **Findings:**
  - `layout_rtl/SHAPE_OUT_OF_BOUNDS` [S04] Shape 'content_bullet_card_0' exceeds slide bounds (left=10.50", top=1.58", right=15.00", bottom=2.63").
  - `layout_rtl/HEBREW_MISSING_RTL` [S04] Hebrew text in shape 'content_bullet_text_0' is missing OpenXML rtl='1' (got rtl='0').
  - `layout_rtl/HEBREW_WRONG_ALIGNMENT` [S04] Hebrew text in shape 'content_bullet_text_0' must be right-aligned (got algn='l').
  - `layout_rtl/FONT_BELOW_MINIMUM` [S04] Text in 'content_bullet_text_0' has font size 6.0pt below minimum 10.5pt.
  - `layout_rtl/FONT_BELOW_MINIMUM` [S04] Text in 'content_bullet_text_0' has font size 6.0pt below minimum 10.5pt.
  - `layout_rtl/FONT_BELOW_MINIMUM` [S04] Text in 'content_bullet_text_0' has font size 6.0pt below minimum 10.5pt.
  - `layout_rtl/FONT_BELOW_MINIMUM` [S04] Text in 'content_bullet_text_0' has font size 6.0pt below minimum 10.5pt.
  - `layout_rtl/FONT_BELOW_MINIMUM` [S04] Text in 'content_bullet_text_0' has font size 6.0pt below minimum 10.5pt.
  - `layout_rtl/FONT_BELOW_MINIMUM` [S04] Text in 'content_bullet_text_0' has font size 6.0pt below minimum 10.5pt.
  - `layout_rtl/FONT_BELOW_MINIMUM` [S04] Text in 'content_bullet_text_0' has font size 6.0pt below minimum 10.5pt.
  - `layout_rtl/FONT_BELOW_MINIMUM` [S04] Text in 'content_bullet_text_0' has font size 6.0pt below minimum 10.5pt.
  - `layout_rtl/FONT_BELOW_MINIMUM` [S04] Text in 'content_bullet_text_0' has font size 6.0pt below minimum 10.5pt.
- **Passed After Remediation:** `True`
- **How Handled:** Deterministic layout_rtl validator identified exact slide S04 and flagged bounds, RTL, alignment, and minimum font violations. Rebuilding cleanly from spec resolved all errors.

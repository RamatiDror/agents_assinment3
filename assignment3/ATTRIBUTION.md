# Attribution & License Notice

## Upstream Course Code Reference
This project extends the Deep Agent + Skill presentation pattern from the course repository:
- Repository: `https://github.com/ed-donner/agents`
- Pinned Commit: `f940128bf4bd671159a85ff9cdecb18faebbe300`
- Referenced Files:
  - `4_langchain_langgraph/1_lab1.ipynb`
  - `4_langchain_langgraph/2_lab2.ipynb`
  - `4_langchain_langgraph/3_lab3.ipynb`
  - `4_langchain_langgraph/4_lab4.ipynb`
  - `4_langchain_langgraph/slide_kit.py`
  - `4_langchain_langgraph/sandbox/skills/fleet-slide/SKILL.md`

### Distinction Between Original Code, Adaptations, and New Code
1. **Original upstream code (not overwritten):** `slide_kit.py` (single-slide `build_slide` helper and Navy/Teal visual palette inspiration) and `fleet-slide/SKILL.md` in `ed-donner/agents`.
2. **Adapted components:** `src/slide_kit_rtl.py` extends the `python-pptx` textbox/shape helper pattern and palette inspiration from `slide_kit.py` into a multi-slide Hebrew RTL + Python LTR presentation builder with 9 templates, speaker notes, and reopen verification.
3. **New original code:** `workspace/skills/four-levels-he-deck/SKILL.md` and `references/`, `src/schema.py`, `src/security.py`, `src/tools.py`, `src/validator.py`, `src/trace_logger.py`, `src/orchestrator.py`, `src/export_pdf.py`, `scripts/*`, `tests/*`, and `assignment_03.ipynb`.

## Course Lecture Reference
Pedagogical explanations, running Course Assistant scenario (`AI101` / `DB201`), and abstraction-level framing draw on:
- Dr. Paul Avrahami — *AI Systems: Architecture & Engineering*, Lecture 5 (`הרצאה מספר 5.pptx`, 16.12.2026).

## Upstream License (MIT License)

```text
MIT License

Copyright (c) 2025 Ed Donner

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

# Design Decisions

This document records the *why* behind key implementation choices in the skill. Useful context when revisiting or extending parsing rules.

---

## Why `python-docx` instead of `pandoc`?

Pandoc merges adjacent bold/non-bold runs and drops the exact boundaries of inline bold emphasis. `python-docx` exposes the per-run `.bold` flag, which is the single most critical piece of data this skill depends on for both block classification and bold preservation in output slides.

---

## Why ~600 characters as the split threshold?

Empirically determined from testing at 14pt Calibri on a 16:9 slide with a title area of ~1.3 inches at the top. At 600 characters the body text fills the slide comfortably without overflowing. Tighter content (short quotes, short verses) stays on one slide; longer passages split cleanly.

---

## Why split at sentence boundaries rather than word boundaries?

Splitting mid-sentence breaks the meaning and readability of a verse or quote. The period-followed-by-space (or period-followed-by-digit for in-line verse numbers like `.15For he saith...`) is the most reliable sentence boundary in these documents.

---

## Why black & white with no colour accents?

These are church study / meeting documents intended to be projected or printed. Colour introduces complexity (projector colour balance, printing costs, accessibility). Bold weight alone is sufficient to distinguish emphasis. The design intentionally prioritises clarity and neutrality.

---

## Why split parser and generator into two separate scripts?

1. **Debuggability** — the JSON output of the parser can be inspected independently before slide generation, making it easy to isolate parse errors vs. render errors.
2. **Separation of concerns** — `python-docx` is the right tool for reading Word XML; PptxGenJS is the right tool for building PowerPoint. Mixing them would require either a Python PPTX library (less capable for rich text) or running Node.js inline from Python.
3. **Reusability** — the JSON format is a clean intermediate representation that could drive other output formats in the future (e.g. PDF, HTML study sheets).

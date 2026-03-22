# sermon-doc-to-pptx — Claude Skill

A [Claude skill](https://docs.claude.ai) that converts structured church study / sermon quote documents (`.docx`) into clean, readable PowerPoint presentations.

---

## What It Does

Given a `.docx` file containing **Bible verse references** and **William Branham sermon quotes**, this skill produces a polished `.pptx` with:

- A title slide
- One slide per content block (Bible verse or sermon quote)
- Section header / divider slides for standalone bold text
- Automatic multi-slide splitting for long content (~600 char threshold), with `continued →` indicators
- Exact preservation of **bold formatting**, document order, and all original text
- Clean **black & white** design — no colour accents, no decorative shapes

---

## Supported Input Patterns

### Bible Verse Blocks
Bold opening matching a Bible book name + chapter reference:
```
Matthew 16:15 He saith unto them...
Romans 8:30 Moreover whom he did predestinate...
```

### Sermon Quote Blocks
Bold opening matching `YY-MMDD - Sermon Title`:
```
60-1206 - The Smyrnaean Church Age
63-1129 - The Super Sign
```

### Section Headers
Standalone bold paragraphs used as divider slides:
```
The True Church of God
```

---

## Skill File

| File | Purpose |
|------|---------|
| [`SKILL.md`](./SKILL.md) | The Claude skill definition — contains all parsing rules, design specs, and implementation workflow |

---

## How It Works (High-Level)

```
.docx  →  [Python parser: python-docx]  →  blocks.json
                                                 ↓
                                   [Node.js generator: PptxGenJS]
                                                 ↓
                                             output.pptx
```

1. **Parse** — Python (`python-docx`) extracts runs with bold flags, classifies each paragraph block
2. **Generate** — Node.js (PptxGenJS) reads the JSON and builds slides with rich text
3. **QA** — Slides are converted to images for visual inspection before delivery

Full implementation details are in [`SKILL.md`](./SKILL.md).

---

## Slide Design

| Element | Value |
|---------|-------|
| Background | White `#FFFFFF` |
| Title font | Georgia 26–28pt bold, black |
| Body font | Calibri 14pt, black |
| Type label | Calibri 9pt, grey `#555555`, SCRIPTURE / QUOTE |
| Continuation indicator | Italic 10pt, grey `#666666`, bottom-right |
| Slide counter | 9pt, grey `#666666`, bottom-left |

---

## Version History

See [`CHANGELOG.md`](./CHANGELOG.md).

---

## Contributing

1. Fork the repo
2. Create a feature branch: `git checkout -b feat/your-improvement`
3. Edit `SKILL.md` with your changes — bump the version in `CHANGELOG.md`
4. Open a PR with a description of what changed and why

### Reporting Issues
Use the [bug report template](.github/ISSUE_TEMPLATE/bug_report.md) when a document doesn't convert correctly. Include a minimal `.docx` sample where possible.

---

## Licence

MIT

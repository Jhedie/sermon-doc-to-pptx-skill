---
name: sermon-doc-to-pptx
version: 1.0.0
description: "Convert sermon/church study documents (.docx) containing Bible verses and William Branham sermon quotes into PowerPoint presentations. Use this skill whenever a user uploads a .docx file that contains Bible scripture references (e.g. 'Matthew 16:15', 'Romans 8:30') mixed with sermon quote references in the format XX-XXXX - Title (e.g. '60-1206 - The Smyrnaean Church Age'). Also trigger when a user asks to turn church notes, sermon quotes, Bible study documents, or vindication/message-believer study materials into slides or a presentation. The skill preserves document order exactly, maintains bold formatting, and splits long content across multiple slides with continuation arrows."
---

# Sermon Document to PowerPoint Converter

This skill converts a structured church study / sermon quote document into a clean, readable PowerPoint presentation. The source document contains two types of content blocks — **Bible verses** and **sermon quotes** — that must be identified, parsed, and rendered as slides while preserving exact document order and bold formatting.

## Prerequisites

Before starting, read the pptx creation guide:
```
/mnt/skills/public/pptx/pptxgenjs.md
```

Install dependencies:
```bash
pip install python-docx --break-system-packages
npm install -g pptxgenjs
```

## Step 1: Parse the Source Document

Use `python-docx` to read the uploaded `.docx` file. Do NOT use pandoc — pandoc loses critical formatting detail. Specifically, pandoc merges adjacent bold/non-bold runs and drops the exact boundaries of inline bold emphasis. `python-docx` preserves the per-run bold flag which is essential for this task.

### Content Block Types

Walk through every paragraph in order and classify it into one of two block types:

#### 1. Bible Verse Block
Identified by a bold opening that matches a Bible book name followed by chapter (and optionally verse). Examples of how they appear in the raw document:
- `**Matthew 16:**15 He saith unto them...` — bold wraps "Matthew 16:" and the verse number is in the non-bold body
- `**Romans 8:30**Moreover whom he did predestinate...` — bold wraps the full reference
- `**Romans 9**:13As it is written...` — bold wraps "Romans 9" and the colon+verse is in the body
- `**Jeremiah 1:5**Before I formed thee...`

The pattern: bold text starts with a recognised Bible book name (Genesis through Revelation, including numbered books like 1 Corinthians, 2 Timothy, etc.) followed by a chapter number and optionally a colon.

**Title extraction — key edge cases learned from testing:**
- If the bold text ends with `:` (e.g. "Matthew 16:"), pull the verse number from the start of the body text to form the title "Matthew 16:15"
- If the bold text has no colon (e.g. "Romans 9") and the body starts with `:13...`, concatenate to form "Romans 9:13"
- If the bold text already contains the full reference (e.g. "Romans 8:30"), use it as-is

**Slide mapping:**
- **Title** = The Bible reference (e.g. "Matthew 16:15", "Romans 9:13")
- **Body** = The full verse text, preserving bold runs exactly as they appear

#### 2. Sermon Quote Block
Identified by a bold opening that matches the pattern `XX-XXXX - Title` where XX is a 2-digit number (year), XXXX is a 4-digit number (date code), followed by a dash and the sermon title. Examples:
- `**60-1206 - The Smyrnaean Church Age**`
- `**60-1204M - The Revelation Of Jesus Christ**`
- `**63-1129 - The Super Sign**`

The date code may include a trailing letter (M, E, etc.) indicating morning/evening service.

**Title extraction — key edge case learned from testing:**
Sometimes the bold formatting does not cover the full sermon title. For example, `**60-1206 -**` may be bold while `The Smyrnaean Church Age` is in the next non-bold run. The parser must detect this (bold text matching `^\d{2}-\d{4}[A-Za-z]?\s*[-–—]\s*$`) and pull the sermon name from the first body run up to the first period-followed-by-space. This ensures the title is complete.

**Slide mapping:**
- **Title** = The full quote reference (e.g. "60-1206 - The Smyrnaean Church Age")
- **Body** = Everything after the reference, preserving bold runs exactly

#### 3. Standalone Bold Text (Section Headers)
Some paragraphs are entirely bold and don't match either pattern above (e.g. "**The True Church of God**"). These can be short section titles or longer thematic questions. Treat them as **section divider slides** with the text as the title. Use `shrinkText: true` in PptxGenJS so longer headers auto-fit without overflowing.

### Body Text Cleanup

After extracting the title, the remaining body text often has leading artifacts from where the title was split off. **Always strip leading colons, periods, and whitespace** from the first body run. For example, if the title is "Romans 9:13" and the body starts with `:13As it is written...`, strip the `:13` prefix since the verse number is now in the title. Use a regex like `^[:\.\s]+` on the first run's text.

### Grouping Paragraphs into Blocks

A content block may span multiple consecutive paragraphs. The key rule: **a new block starts only when a new Bible reference or quote reference pattern is detected at the beginning of a paragraph.** Paragraphs that follow without a new reference pattern are continuation of the current block — append their runs to the current block's body with a `\n\n` separator between paragraphs.

Preserve the exact sequence from the document. Do not reorder, merge across block boundaries, or add content.

## Step 2: Generate the PowerPoint

Use PptxGenJS (Node.js) to create the `.pptx`. Write a generation script that reads parsed JSON data and produces slides.

### Slide Design — Plain Black & White

Use a clean, minimal black-and-white design. No colour accents, no decorative shapes, no background fills.

- **Background**: White (`FFFFFF`)
- **Title text**: Black (`000000`), 26-28pt, bold, Georgia font
- **Body text**: Black (`000000`), 14pt, regular weight, Calibri font
- **Bold text within body**: Black (`000000`), bold — same colour as regular text, the bold weight alone provides the emphasis
- **Type label** (SCRIPTURE / QUOTE): Dark grey (`555555`), 9pt, Calibri, letter-spaced — a subtle label above the title
- **Continuation indicator**: Dark grey (`666666`), 10pt, italic, bottom-right corner
- **Slide counter**: Dark grey (`666666`), 9pt, bottom-left corner
- **Layout**: Left-aligned text, 0.6" margins on all sides
- **No decorative lines, shapes, or separators** — whitespace alone provides visual structure

### Title Slide

The presentation opens with a simple title slide:
- Document title centred, 36pt Georgia bold, black on white
- A subtitle line "Quotes & Scripture" in 14pt Calibri, grey (`777777`), centred below

### Section Header Slides

For section headers, centre the title text vertically and horizontally on a plain white slide. Use 26-28pt Georgia bold. Enable `shrinkText: true` so longer headers (like the thematic questions) auto-fit.

### Content Slides (Bible Verses & Quotes)

Each content slide has this layout:
1. **Type label** at top (y: 0.3) — "SCRIPTURE" or "QUOTE" in 9pt grey, letter-spaced
2. **Title** below (y: 0.55) — reference in 26pt Georgia bold, black
3. **Body text** below (y: 1.3) — verse/quote content in 14pt Calibri, black, `valign: "top"`, `lineSpacingMultiple: 1.35` for comfortable reading

### Handling Long Content — Multi-Slide Splits

When the body text of a block is too long to fit on a single slide, split it across multiple slides. From testing, **~600 characters** is a reliable threshold for comfortable reading at 14pt on a 16:9 slide with the title area above.

1. **Split at sentence boundaries**: Find periods followed by a space or a digit (verse numbers often follow periods directly like `.15For he saith...`). Never break mid-sentence.
2. **If no good split point near the threshold**: Find the nearest sentence boundary to the midpoint of the text and split there.
3. **Continuation slides**: Add `"continued →"` in the bottom-right corner (grey, italic, 10pt). Repeat the same title on the next slide, appending `" (cont'd)"`.
4. **Slide counter**: Show `"1/2"`, `"2/2"` etc. in the bottom-left for multi-slide blocks.
5. **Trim leading whitespace** on each chunk's first run after splitting.

### Rich Text (Bold Preservation)

The source document uses bold for emphasis on key phrases. When building PptxGenJS text arrays, map each run from the parsed JSON:

- **Bold run** → `{ text: "...", options: { bold: true, fontSize: 14, fontFace: "Calibri", color: "000000" } }`
- **Normal run** → `{ text: "...", options: { fontSize: 14, fontFace: "Calibri", color: "000000" } }`

On a white background, bold weight alone provides clear visual distinction without needing colour contrast.

## Step 3: Implementation Workflow

1. **Parse** the docx with a Python script → outputs structured JSON
2. **Generate** the pptx with a Node.js script that reads JSON → builds slides via PptxGenJS
3. **QA** — convert to images and visually inspect using the pptx skill's QA process

### Python Parser Output Format

```json
[
  {
    "type": "bible_verse",
    "title": "Matthew 16:15",
    "body": [
      { "text": "15 He saith unto them, But whom say ye that I am? ...", "bold": false },
      { "text": "upon this rock I will build my church; and the gates of hell shall not prevail against it.", "bold": true },
      { "text": " 19And I will give unto thee the keys of the kingdom of heaven...", "bold": false }
    ]
  },
  {
    "type": "section_header",
    "title": "The True Church of God",
    "body": []
  },
  {
    "type": "quote",
    "title": "60-1204M - The Revelation Of Jesus Christ",
    "body": [
      { "text": "We are Christians. Our Kingdom is of Above...", "bold": false },
      { "text": "We're of a Kingdom, and we have a King.", "bold": true },
      { "text": " And He is the King of saints...", "bold": false }
    ]
  }
]
```

### Node.js Generator Key Points

- Read the JSON file as input
- Loop through blocks in exact document order
- For each block, check if body text exceeds ~600 chars; if so, split into chunks at sentence boundaries
- Build rich text arrays preserving bold/normal distinction (both black, differentiated by weight only)
- Add `"continued →"` and `"(cont'd)"` titles for multi-slide blocks
- White background throughout, no decorative elements
- Save the final `.pptx`

## Important Rules

- **Never add, remove, or reword content.** The output must contain exactly the text from the source document.
- **Preserve document order exactly.** Slide sequence matches the document's block sequence.
- **Preserve bold formatting.** Every bold phrase in the source must be bold on the slide.
- **Plain black and white only.** No colour accents, no decorative shapes, no background tints. White slides, black text.
- **Comfortable readability over compactness.** More slides with breathing room is preferred over fewer cramped slides.
- **Use the pptx skill's QA process** to visually verify the output before delivering.

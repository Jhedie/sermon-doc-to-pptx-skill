# Changelog

All notable changes to this skill are documented here.

Format follows [Keep a Changelog](https://keepachangelog.com/en/1.0.0/).  
Versioning follows [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

---

## [1.0.0] — 2026-03-22

### Added
- Initial release of the `sermon-doc-to-pptx` Claude skill
- Bible verse block detection with edge-case handling for partial bold references (e.g. `Matthew 16:` bold + verse number in body)
- Sermon quote block detection supporting date codes with optional trailing letter (M/E)
- Section header / divider slide support for standalone bold paragraphs (`shrinkText: true`)
- Multi-slide splitting at sentence boundaries (~600 char threshold) with `continued →` indicators and slide counters
- Rich text preservation: per-run bold flag mapped through Python parser → JSON → PptxGenJS
- Body text cleanup: strips leading `:`, `.`, and whitespace artifacts after title extraction
- Plain black & white slide design (Georgia titles, Calibri body, grey type labels)
- Title slide with document name and "Quotes & Scripture" subtitle
- Python (`python-docx`) parser + Node.js (PptxGenJS) generator two-step workflow
- QA step via pptx skill image conversion process

---

<!-- Template for future entries:

## [X.Y.Z] — YYYY-MM-DD

### Added
- New feature or detection rule

### Changed
- Modified behaviour or design tweak

### Fixed
- Bug fix description (reference issue # if applicable)

### Removed
- Deprecated feature removed

-->

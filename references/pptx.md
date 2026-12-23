# PowerPoint OOXML Guide (`.pptx`)

## Core Capabilities

- **Read-only OOXML Inspection:** Inspect slide dimensions (`cx`/`cy` in cm), exact presentation slide order (`<p:sldIdLst>`), slide layouts, shapes (including nested `<p:grpSp>`), `<a:tbl>` table dimensions, speaker notes, media files, charts, and OLE objects (`uv run --no-project scripts/pptx_patch.py target.pptx --inspect --format markdown`).
- **Lossless XML Patching:** Cross-run `<a:t>` substring replacement inside `<a:p>` (preserving `<a:rPr>`, `<a:pPr>`, and `xml:space="preserve"`), targeted table cell edits (`replace_table_cell`), speaker notes updates (`set_notes`), and post-patch verification of `<p:sldIdLst>` order, `ppt/media/*` preservation, and forbidden/required substrings.

## Manifest Schema Summary

- `edits`: non-empty list of objects with `slide` (1-based presentation index) and `op`:
  - `replace_text`: `{"op": "replace_text", "slide": 1, "old": "...", "new": "...", ["expected_count": 1], ["shape_name": "Title 1"]}`
  - `replace_table_cell`: `{"op": "replace_table_cell", "slide": 2, "table_index": 0, "row_index": 0, "col_index": 1, "new": "...", ["old": "..."]}`
  - `set_notes`: `{"op": "set_notes", "slide": 1, "notes_text": "..."}`
- `assertions`: `{"forbidden_substrings": [...], "required_substrings": [...], "preserve_slide_order": true, "preserve_media": true}`.

## Operational Gotchas

1. Slide numbers in `pptx_patch.py` follow `<p:sldIdLst>` presentation order in `ppt/presentation.xml`, not numeric filename order (`slide10.xml` vs `slide2.xml`).
2. `replace_text` matches substrings across split `<a:r>` runs while preserving the first run's `<a:rPr>` formatting; always inspect first (`--inspect`) to see exact paragraph splits and optional `shape_name`.
3. `set_notes` updates an existing `notesSlide` linked to the target slide via relationships and fails explicitly if the slide has no `notesSlide` part.

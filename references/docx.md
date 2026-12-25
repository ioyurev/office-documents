# Word OOXML Guide (`.docx`)

## Core Capabilities

- **Read-only OOXML Inspection:** Inspect paragraph structure, `word/styles.xml`, `pPr`/`rPr` formatting signatures, protected `<m:oMath>`/`<w:object>`/`<w:drawing>` nodes, comments, tables, and text segments before editing (`uv run --no-project scripts/docx_patch.py target.docx --inspect --format markdown`).
- **Deterministic Patching:** Exact-anchor paragraph edits, cross-run substring replacements (`new`, inline `markup`, `whole_segment`, opt-in `in_math`), inline markup (`<b>`, `<i>`, `<hl:color>`, `_{...}`, `^{...}`), native Word tables, Word comments, media replacement (PNG/TIFF/JPEG + `<asvg:svgBlip>`) and proportional drawing resizing (`target_width_cm` on `format_only`), global `style_normalization`, and orphaned `word/media/*` cleanup.

## Operational Gotchas

1. Always inspect a target `.docx` upfront so `replace_substring` targets contiguous text segments and avoids `<w:fldChar>` field splits.
2. Multiple `insert_after` edits targeting the same anchor are inserted in LIFO order immediately after the anchor; order them bottom-to-top to preserve forward sequence.
3. In paragraphs mixing `<m:oMath>` and plain text formulas with `vertAlign`, restrict `replace_substring` spans to plain-text segments between formulas.
4. `replace_substring` matches raw `<w:t>` XML text without normalizing `\u00a0` (NBSP), `\u202f`, `\u200b`, or repeated spaces, whereas `match` rules (`equals`, `startswith`, `contains`) match normalized paragraph text with regular spaces; `--inspect` emits `segments(...)` via `repr()` whenever raw paragraph text differs from normalized text so exact characters (e.g., `\xa0`) can be copied into `replacements[].old` while keeping normal spaces in `match`.
5. Enforce Word pagination cohesion on every edited or normalized `.docx`: set `keep_next: true` on all section/subsection headings, table titles above tables, figure/drawing paragraphs above captions, and the first paragraph of paired captions; apply `keep_tables_together` / `cantSplit` on tables where appropriate.
6. Valid `match` rule keys in JSON manifests are `equals` (not `exact`), `startswith`, `contains` (string or list of strings), optional `occurrence` (1-based positive int), and optional `has_drawing` (bool); at least one of `equals`, `startswith`, or `contains` is required.
7. `docx_patch.py` takes positional arguments `target_docx [manifest_json]` (there is no `--manifest` flag). For `op=replace_substring`, supply a non-empty `"replacements": [{"old": ..., "new"|"markup": ..., "expected_count": ...}]` list (flat `old`/`new` on the edit object raises `ValueError`, and `expected_count` lives on each replacement item rather than `occurrence` on `match`).
8. Before rebuilding or patching a `.docx` that may have been opened and resaved in Word between turns, check its `mtime`/size on disk and run a fresh `--inspect`. After patching or generating a `.docx`, verify `Style Summary (rPr)` (not just paragraph/object counts) for accidental font/size resets (`font=noFontAttr`/`sz=inhSz`) and stray bold flags on `vertAlign=subscript/superscript`; in custom builder scripts, match style flags as discrete tokens (`flags.split()`) rather than substrings (`"b" in "sub"`).

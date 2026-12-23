---
name: office-documents
description: Deterministic inspection and editing of office documents (.docx OOXML, styles, tables, formulas, embedded images, Word comments, and media cleanup). Use this skill whenever a task requires inspecting, patching, formatting, normalizing styles, or replacing tables and figures in .docx files cleanly without corrupting equations or drawings. Not for prose style editing or scientific argumentation without document file operations.
compatibility: Requires Python 3.11+ and uv. Uses lxml for deterministic OOXML processing.
metadata:
  context-categories: |
    code:
      title: "Код"
      description: "Пакет детерминированного OOXML-патчера и инспектора офисных документов (scripts/)"
      patterns:
        - scripts/**
    tests:
      title: "Тесты"
      description: "Автотесты офисного патчера и очистки медиа (tests/)"
      patterns:
        - tests/**
    configs:
      title: "Конфиги и метаданные"
      description: "Конфигурация сборки, линтинга, прекоммит-хуков, AGENTS.md, .gitignore и .gitattributes скилла office-documents"
      patterns:
        - pyproject.toml
        - .pre-commit-config.yaml
        - AGENTS.md
        - .gitignore
        - .gitattributes
---

# Office Documents Toolkit

## Core Capabilities

- **Read-only OOXML Inspection:** Inspect paragraph structure, styles (`word/styles.xml`), `pPr`/`rPr` formatting signatures, protected `<m:oMath>`/`<w:object>`/`<w:drawing>` nodes, comments, tables, and text segments before editing.
- **Deterministic Patching:** Apply exact-anchor paragraph edits, cross-run substring replacements (plain-text `new`, inline `markup`, `whole_segment`, and opt-in `in_math` for `<m:oMath>` `<m:t>` segments), inline markup (`<b>`, `<i>`, `<hl:color>`, `_{...}`, `^{...}`), native Word tables, Word comments, media replacement (PNG/TIFF/JPEG + `<asvg:svgBlip>`) and proportional drawing resizing (`target_width_cm` on `format_only`), style normalization, and orphaned media cleanup.

## Operational Gotchas

1. Always inspect a target `.docx` upfront so `replace_substring` targets contiguous text segments and avoids `<w:fldChar>` field splits.
2. Multiple `insert_after` edits targeting the same anchor are inserted in LIFO order immediately after the anchor; order them bottom-to-top to preserve forward sequence.
3. In paragraphs mixing `<m:oMath>` and plain text formulas with `vertAlign`, restrict `replace_substring` spans to plain-text segments between formulas.
4. `replace_substring` matches raw `<w:t>` XML text without normalizing `\u00a0` (NBSP), `\u202f`, `\u200b`, or repeated spaces; `--inspect` emits `segments(...)` via `repr()` whenever raw paragraph text differs from normalized text so exact characters (e.g., `\xa0`) can be copied into `old`.
5. Enforce Word pagination cohesion on every edited or normalized `.docx`: set `keep_next: true` on all section/subsection headings, on table titles placed above tables, on figure/drawing paragraphs placed above captions, and on the first caption paragraph of paired bilingual captions (so headings and captions never orphan across page breaks); apply `keep_tables_together` / `cantSplit` on tables where appropriate.
6. Valid `match` rule keys in JSON manifests are `equals` (not `exact`), `startswith`, `contains` (string or list of strings), optional `occurrence` (1-based positive int), and optional `has_drawing` (bool); at least one of `equals`, `startswith`, or `contains` is required.
7. `docx_patch.py` takes positional arguments `target_docx [manifest_json]` (there is no `--manifest` flag). For `op=replace_substring`, supply a non-empty `"replacements": [{"old": ..., "new"|"markup": ..., "expected_count": ...}]` list (flat `old`/`new` on the edit object raises `ValueError`, and `expected_count` lives on each replacement item rather than `occurrence` on `match`).
8. Before rebuilding or patching a `.docx` that may have been opened and resaved in Word between turns, check its `mtime`/size on disk and run a fresh `--inspect`. After patching or generating a `.docx`, verify `Style Summary (rPr)` (not just paragraph/object counts) for accidental font/size resets (`font=noFontAttr`/`sz=inhSz`) and stray bold flags on `vertAlign=subscript/superscript`; in custom builder scripts, match style flags as discrete tokens (`flags.split()`) rather than substrings (`"b" in "sub"`).

## Available Scripts

- **`scripts/docx_patch.py`** — CLI entrypoint (`--inspect` for read-only structure/styles/segments analysis, `--dry-run`, `--candidate`, `--format json|markdown`) backed by `scripts/docx_lib/`. Run `uv run --script scripts/docx_patch.py --help` for exit codes and flags, and run skill tests with `uv run --directory .agents/skills/office-documents pytest -q`.

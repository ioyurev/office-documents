---
name: office-documents
description: Deterministic inspection and lossless OOXML editing of office documents (.docx, .xlsx, .pptx — styles, tables, formulas, x14 data validations, embedded images, Word comments, media cleanup, and slide decks). Use this skill whenever a task requires inspecting, patching, recalculating Excel formulas via LibreOffice, normalizing styles, or editing tables, figures, and slides in .docx, .xlsx, or .pptx files without corrupting equations, x14 validations, printer settings, or drawings. Not for prose style editing or scientific argumentation without document file operations.
compatibility: Requires Python 3.11+ and uv (uses lxml). Optional LibreOffice soffice for .xlsx formula recalculation.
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

## Workflow

1. Identify the target OOXML format (`.docx`, `.xlsx`, `.pptx`) and load its reference guide on demand (paths resolve against this skill directory).
2. Always run `--inspect` first on a target file before constructing a JSON patch manifest; when `--inspect` reports embedded media (`pics >= 1` or `PROT=drawing`), extract and visually inspect `ppt/media/*` or `word/media/*` rather than relying on the text layer alone.
3. Prefer `--dry-run` (and `--candidate` when verifying complex edits) before committing edits in place.

## Reference Files — Load on Demand

| Format | Guide | CLI Entrypoint |
| --- | --- | --- |
| `.docx` (Word) | `references/docx.md` | `scripts/docx_patch.py` |
| `.xlsx` (Excel) | `references/xlsx.md` | `scripts/xlsx_patch.py` |
| `.pptx` (PowerPoint) | `references/pptx.md` | `scripts/pptx_patch.py` |

## Available Scripts

- **`scripts/docx_patch.py`** — Read-only `--inspect` and deterministic patching for `.docx` (paragraphs, cross-run substrings, `<m:oMath>`, tables, comments, media, styles, orphan cleanup).
- **`scripts/xlsx_patch.py`** — Read-only `--inspect` and lossless XML patching for `.xlsx` (inline strings, numbers, bools, formulas, print areas, `x14:dataValidations` preservation, and LibreOffice recalculation merged back as `<v>`/`t` only).
- **`scripts/pptx_patch.py`** — Read-only `--inspect` and lossless XML patching for `.pptx` (slides in `<p:sldIdLst>` order, cross-run text replacement, table cells, speaker notes).

Run `--help` on each CLI (`uv run --no-project scripts/<tool>.py --help`) for exact flags and exit codes. Never use `openpyxl` round-trip (`load_workbook` + `save`) on existing `.xlsx` templates containing `x14:dataValidations` or printer binaries.

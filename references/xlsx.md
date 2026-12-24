# Excel OOXML Guide (`.xlsx`)

## Core Capabilities

- **Read-only OOXML Inspection:** Inspect sheet list and visibility, `max_row`/`max_col`, formula counts, formula errors, standard `<dataValidations>` and Microsoft `<x14:dataValidations>`, `<extLst>`, `<mergeCells>`, `_xlnm.Print_Area`, `<definedNames>`, `<calcPr>`, `xl/printerSettings/*.bin`, VBA/pivots/charts/external links (`uv run --no-project scripts/xlsx_patch.py target.xlsx --inspect --format markdown`).
- **Lossless XML Patching:** Update designated cells (`string` via `inlineStr`, `number`, `bool`, `formula`, `clear`) with optional `copy_style_from`, update `_xlnm.Print_Area`, toggle `fullCalcOnLoad="1"`, optionally recalculate cached formula values via headless LibreOffice on a temporary copy, and assert zero formula errors, preserved `x14` validations, preserved `printerSettings`, and `expected_values`.

## Manifest Schema Summary

- `writes`: list of `{"sheet": str, "cell": "B13", "kind": "string"|"number"|"formula"|"bool"|"clear", ["value": ...], ["copy_style_from": "B12"]}`.
- `print_areas`: list of `{"sheet": str, "range": "$A$1:$I$49"}`.
- `calc_options`: `{"full_calc_on_load": bool, "clear_formula_cache_sheets": [str, ...]}`.
- `recalc_mode`: `"none"` (default), `"libreoffice"` (requires `soffice.com`/`soffice`), or `"auto"` (uses LibreOffice if present, otherwise sets `fullCalcOnLoad="1"`).
- `assertions`: `{"max_formula_errors": 0, "preserve_x14_validations": true, "preserve_printer_settings": true, "preserve_sheets": true, "expected_values": {"Sheet!H13": "12182.35"}}`.

## Operational Gotchas

1. **Never use `openpyxl` round-trip (`load_workbook` + `save`) on templates with `x14:dataValidations`, `extLst`, or `printerSettings*.bin`**: `openpyxl` silently strips `x14` dropdowns and printer settings. Always patch via `scripts/xlsx_patch.py`.
2. **Never replace target files directly with LibreOffice `--convert-to xlsx` output**: LibreOffice drops `printerSettings*.bin` and `<extLst>` (converting `x14` validations). `xlsx_patch.py` runs LibreOffice strictly on a temp copy and copies back **only `<v>` and `t`** (resolving `t="s"` into `t="str"`) into the lossless-patched original archive.
3. **LibreOffice cache clearing is mandatory for recalculation**: setting `fullCalcOnLoad="1"` alone does not make headless LibreOffice overwrite existing stale `<v>` caches; `recalc.py` automatically strips `<v>` and stale `t` (`b`, `str`, `s`, `e`) on all formula cells in the temp copy prior to conversion.
4. **Windows console safety**: `recalc.py` selects `soffice.com` (never `soffice.exe`, which can open a blocking console prompt) with `CREATE_NO_WINDOW` and an isolated `-env:UserInstallation` profile.
5. **String writes use `t="inlineStr"`**: `xlsx_patch.py` writes text cells as `inlineStr` so `xl/sharedStrings.xml` indices across untouched sheets never shift.
6. **Stale `xl/calcChain.xml` is stripped automatically on cell writes**: replacing or clearing a formula cell while keeping an outdated `calcChain.xml` causes Microsoft Excel to display a workbook repair prompt on open. `xlsx_patch.py` removes `xl/calcChain.xml` together with its `[Content_Types].xml` override and `xl/_rels/workbook.xml.rels` relationship so Excel rebuilds the chain cleanly.

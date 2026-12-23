"""Tests for lossless .xlsx patching, x14 preservation, recalculation merge, and CLI."""

from __future__ import annotations

import json
import zipfile
from typing import TYPE_CHECKING

import pytest
import xlsx_patch
from ooxml_common.archive import read_zip_entries
from ooxml_common.xml_utils import parse_xml_bytes, serialize_xml
from xlsx_lib.archive import XlsxApplyOptions, apply_patch, render_patch_report_markdown
from xlsx_lib.coords import PKG_REL_NS, REL_NS, SML, SML_NS, X14_NS
from xlsx_lib.inspector import inspect_xlsx_file
from xlsx_lib.manifest import parse_manifest_data
from xlsx_lib.models import InvariantViolationError, RecalcMode, XlsxLockError
from xlsx_lib.patcher import clear_formula_caches, merge_recalc_values
from xlsx_lib.recalc import find_soffice_binary

if TYPE_CHECKING:
    from pathlib import Path


def _write_template_xlsx(target: Path) -> None:
    ct_xml = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        b'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        b'<Default Extension="xml" ContentType="application/xml"/>'
        b'<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"/>'
        b'<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        b'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        b'<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        b"</Types>"
    )
    wb_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<workbook xmlns="{SML_NS}" xmlns:r="{REL_NS}">'
        '<sheets><sheet name="Main" sheetId="1" r:id="rId1"/>'
        '<sheet name="Rates" sheetId="2" state="hidden" r:id="rId2"/></sheets>'
        "<definedNames>"
        '<definedName name="_xlnm.Print_Area" localSheetId="0">Main!$A$1:$D$5</definedName>'
        '<definedName name="period">OFFSET(Rates!$A$1,0,0,2,1)</definedName>'
        "</definedNames>"
        '<calcPr calcId="191029"/>'
        "</workbook>"
    ).encode()
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{PKG_REL_NS}">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>'
        "</Relationships>"
    ).encode()
    sheet1_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<worksheet xmlns="{SML_NS}" xmlns:x14="{X14_NS}">'
        "<sheetData>"
        '<row r="1"><c r="A1" s="7" t="inlineStr"><is><t>Role</t></is></c>'
        '<c r="B1" s="7" t="inlineStr"><is><t>Qty</t></is></c>'
        '<c r="C1" s="7" t="inlineStr"><is><t>Rate</t></is></c>'
        '<c r="D1" s="7" t="inlineStr"><is><t>Total</t></is></c></row>'
        '<row r="2"><c r="A2" s="3"/><c r="B2" s="3"/>'
        '<c r="C2" s="9" t="str"><f>IF(A2=Rates!$A$1,Rates!$B$1,IF(A2=Rates!$A$2,Rates!$B$2,0))</f><v/></c>'
        '<c r="D2" s="9" t="str"><f>ROUND(B2*C2,2)</f><v/></c></row>'
        "</sheetData>"
        '<dataValidations count="1"><dataValidation type="list" sqref="A2"><formula1>period</formula1></dataValidation></dataValidations>'
        "<extLst><ext>"
        '<x14:dataValidations count="2"><x14:dataValidation type="list"/><x14:dataValidation type="list"/></x14:dataValidations>'
        "</ext></extLst>"
        "</worksheet>"
    ).encode()
    sheet2_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<worksheet xmlns="{SML_NS}"><sheetData>'
        '<row r="1"><c r="A1" t="inlineStr"><is><t>Lecturer</t></is></c><c r="B1"><v>12182.35</v></c></row>'
        '<row r="2"><c r="A2" t="inlineStr"><is><t>Professor</t></is></c><c r="B2"><v>24364.65</v></c></row>'
        "</sheetData></worksheet>"
    ).encode()
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{PKG_REL_NS}">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    ).encode()
    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", ct_xml)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", wb_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        zf.writestr("xl/worksheets/sheet1.xml", sheet1_xml)
        zf.writestr("xl/worksheets/sheet2.xml", sheet2_xml)
        zf.writestr("xl/printerSettings/printerSettings1.bin", b"PRINTERBIN")


def test_manifest_validation_errors() -> None:
    with pytest.raises(ValueError, match="must not provide"):
        parse_manifest_data(
            {"writes": [{"sheet": "Main", "cell": "A1", "kind": "clear", "value": "x"}]}
        )
    with pytest.raises(ValueError, match="invalid bool"):
        parse_manifest_data(
            {"writes": [{"sheet": "Main", "cell": "A1", "kind": "bool", "value": "maybe"}]}
        )
    with pytest.raises(ValueError, match="recalc_timeout_s"):
        parse_manifest_data({"recalc_timeout_s": 0})
    with pytest.raises(ValueError, match="Print area"):
        parse_manifest_data({"print_areas": [{"sheet": "Main", "range": "BAD"}]})


def test_lossless_patch_preserves_x14_printer_and_styles(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "tpl.xlsx"
    _write_template_xlsx(xlsx_path)

    manifest = parse_manifest_data(
        {
            "writes": [
                {"sheet": "Main", "cell": "A2", "kind": "string", "value": "Lecturer"},
                {"sheet": "Main", "cell": "B2", "kind": "number", "value": 2},
                {
                    "sheet": "Main",
                    "cell": "A3",
                    "kind": "string",
                    "value": "Total",
                    "copy_style_from": "A2",
                },
                {"sheet": "Main", "cell": "D3", "kind": "formula", "value": "=SUM(D2:D2)"},
                {"sheet": "Main", "cell": "E2", "kind": "bool", "value": True},
                {"sheet": "Main", "cell": "F2", "kind": "clear"},
            ],
            "print_areas": [{"sheet": "Main", "range": "$A$1:$D$3"}],
            "calc_options": {"full_calc_on_load": True},
            "recalc_mode": "none",
        }
    )
    report = apply_patch(xlsx_path, manifest, options=XlsxApplyOptions(dry_run=False))
    assert report.cells_written == 6
    assert report.print_areas_updated == 1
    assert report.x14_validations_before == 2
    assert report.x14_validations_after == 2
    assert report.printer_settings_after == 1
    assert "XLSX PATCH REPORT (COMMITTED)" in render_patch_report_markdown(report)

    after = inspect_xlsx_file(xlsx_path)
    assert after.calc_pr_attrs["fullCalcOnLoad"] == "1"
    main_sheet = next(s for s in after.sheets if s.name == "Main")
    assert main_sheet.print_area == "Main!$A$1:$D$3"

    with zipfile.ZipFile(xlsx_path, "r") as zf:
        assert zf.read("xl/printerSettings/printerSettings1.bin") == b"PRINTERBIN"
        s1_root = parse_xml_bytes(zf.read("xl/worksheets/sheet1.xml"))
        assert s1_root.find(f".//{SML}c[@r='A3']").get("s") == "3"
        assert s1_root.find(f".//{SML}c[@r='D3']/{SML}f").text == "SUM(D2:D2)"
        assert s1_root.find(f".//{SML}c[@r='E2']").get("t") == "b"


def test_clear_formula_caches_and_merge_recalc_shared_string(tmp_path: Path) -> None:
    target_path = tmp_path / "target.xlsx"
    recalc_path = tmp_path / "recalc.xlsx"
    _write_template_xlsx(target_path)
    _write_template_xlsx(recalc_path)

    target_entries = read_zip_entries(target_path)
    s1_root = parse_xml_bytes(target_entries["xl/worksheets/sheet1.xml"].data)
    assert clear_formula_caches(s1_root) == 2

    recalc_entries = read_zip_entries(recalc_path)
    with zipfile.ZipFile(recalc_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for fname, entry in recalc_entries.items():
            data = entry.data
            if fname == "xl/worksheets/sheet1.xml":
                r_root = parse_xml_bytes(data)
                c2 = r_root.find(f".//{SML}c[@r='C2']")
                d2 = r_root.find(f".//{SML}c[@r='D2']")
                assert c2 is not None
                assert d2 is not None
                c2.set("t", "s")
                c2.find(f"{SML}v").text = "0"
                d2.set("t", "n")
                d2.find(f"{SML}v").text = "24364.7"
                data = serialize_xml(r_root)
            zf.writestr(fname, data)
        zf.writestr(
            "xl/sharedStrings.xml",
            (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<sst xmlns="{SML_NS}" count="1" uniqueCount="1"><si><t>RESOLVED</t></si></sst>'
            ).encode(),
        )

    overrides: dict[str, bytes] = {}
    updated = merge_recalc_values(target_entries, overrides, read_zip_entries(recalc_path))
    assert updated == 2
    merged_root = parse_xml_bytes(overrides["xl/worksheets/sheet1.xml"])
    merged_c2 = merged_root.find(f".//{SML}c[@r='C2']")
    merged_d2 = merged_root.find(f".//{SML}c[@r='D2']")
    assert merged_c2.get("s") == "9"
    assert merged_c2.get("t") == "str"
    assert merged_c2.find(f"{SML}v").text == "RESOLVED"
    assert merged_d2.get("s") == "9"
    assert merged_d2.find(f"{SML}v").text == "24364.7"


def test_lock_file_assertion_error_and_cli_exit_codes(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    xlsx_path = tmp_path / "locked.xlsx"
    _write_template_xlsx(xlsx_path)
    lock_file = tmp_path / "~$locked.xlsx"
    lock_file.write_bytes(b"lock")
    manifest = parse_manifest_data(
        {"writes": [{"sheet": "Main", "cell": "A2", "kind": "string", "value": "Lecturer"}]}
    )
    with pytest.raises(XlsxLockError):
        apply_patch(xlsx_path, manifest)
    lock_file.unlink()

    bad_assert = parse_manifest_data(
        {
            "writes": [{"sheet": "Main", "cell": "A2", "kind": "string", "value": "Lecturer"}],
            "assertions": {"expected_values": {"Main!A2": "WRONG"}},
        }
    )
    with pytest.raises(InvariantViolationError, match="Assertion failed"):
        apply_patch(xlsx_path, bad_assert, options=XlsxApplyOptions(dry_run=True))

    m_path = tmp_path / "m.json"
    m_path.write_text(
        json.dumps(
            {
                "writes": [{"sheet": "Main", "cell": "A2", "kind": "string", "value": "Lecturer"}],
                "recalc_mode": "none",
            }
        ),
        encoding="utf-8",
    )
    assert xlsx_patch.main([str(xlsx_path), str(m_path), "--dry-run", "--format", "json"]) == 0
    assert json.loads(capsys.readouterr().out)["cells_written"] == 1

    miss_sheet = tmp_path / "miss.json"
    miss_sheet.write_text(
        json.dumps({"writes": [{"sheet": "Ghost", "cell": "A1", "kind": "number", "value": 1}]}),
        encoding="utf-8",
    )
    assert xlsx_patch.main([str(xlsx_path), str(miss_sheet)]) == 4


@pytest.mark.skipif(find_soffice_binary() is None, reason="LibreOffice soffice not installed")
def test_live_libreoffice_recalc_preserves_x14_and_computes_values(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "live.xlsx"
    _write_template_xlsx(xlsx_path)

    manifest = parse_manifest_data(
        {
            "writes": [
                {"sheet": "Main", "cell": "A2", "kind": "string", "value": "Lecturer"},
                {"sheet": "Main", "cell": "B2", "kind": "number", "value": 2},
            ],
            "recalc_mode": RecalcMode.LIBREOFFICE.value,
            "assertions": {
                "max_formula_errors": 0,
                "preserve_x14_validations": True,
                "preserve_printer_settings": True,
                "expected_values": {"Main!C2": "12182.35", "Main!D2": "24364.7"},
            },
        }
    )
    report = apply_patch(xlsx_path, manifest, options=XlsxApplyOptions(dry_run=False))
    assert report.recalc.ran is True
    assert report.recalc.updated_cells >= 2
    assert report.x14_validations_after == 2
    assert report.printer_settings_after == 1
    assert report.formula_errors_after == 0

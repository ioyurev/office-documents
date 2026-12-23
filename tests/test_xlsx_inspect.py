"""Unit and CLI tests for xlsx_lib inspection, x14 validations, and coordinates."""

from __future__ import annotations

import json
import zipfile
from typing import TYPE_CHECKING

import pytest
import xlsx_patch
from xlsx_lib.coords import (
    PKG_REL_NS,
    REL_NS,
    SML_NS,
    X14_NS,
    col_letters_to_index,
    split_cell_coord,
)
from xlsx_lib.inspector import inspect_xlsx_file
from xlsx_lib.models import XlsxLockError, XlsxPatchError

if TYPE_CHECKING:
    from pathlib import Path


def _write_sample_xlsx(target: Path) -> None:
    ct_xml = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        b'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        b'<Default Extension="xml" ContentType="application/xml"/>'
        b'<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"/>'
        b"</Types>"
    )
    wb_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<workbook xmlns="{SML_NS}" xmlns:r="{REL_NS}">'
        '<sheets><sheet name="Data" sheetId="1" r:id="rId1"/>'
        '<sheet name="Ref" sheetId="2" state="hidden" r:id="rId2"/></sheets>'
        "<definedNames>"
        '<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$C$10</definedName>'
        '<definedName name="period">OFFSET(Ref!$A$1,0,0,2,1)</definedName>'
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
    ss_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<sst xmlns="{SML_NS}" count="2" uniqueCount="2">'
        "<si><t>Header</t></si><si><t>#REF!</t></si></sst>"
    ).encode()
    sheet1_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<worksheet xmlns="{SML_NS}" xmlns:x14="{X14_NS}">'
        "<sheetData>"
        '<row r="1"><c r="A1" t="s"><v>0</v></c></row>'
        '<row r="2"><c r="B2"><f>SUM(A1:A1)</f><v>0</v></c>'
        '<c r="C2" t="e"><f>1/0</f><v>#DIV/0!</v></c></row>'
        "</sheetData>"
        '<mergeCells count="1"><mergeCell ref="A1:C1"/></mergeCells>'
        '<dataValidations count="1">'
        '<dataValidation type="list" sqref="A2"><formula1>period</formula1></dataValidation>'
        "</dataValidations>"
        "<extLst><ext>"
        '<x14:dataValidations count="2">'
        '<x14:dataValidation type="list"/>'
        '<x14:dataValidation type="list"/>'
        "</x14:dataValidations></ext></extLst>"
        "</worksheet>"
    ).encode()
    sheet2_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<worksheet xmlns="{SML_NS}"><sheetData>'
        '<row r="1"><c r="A1" t="s"><v>1</v></c></row>'
        "</sheetData></worksheet>"
    ).encode()
    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", ct_xml)
        zf.writestr("xl/workbook.xml", wb_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        zf.writestr("xl/sharedStrings.xml", ss_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet1_xml)
        zf.writestr("xl/worksheets/sheet2.xml", sheet2_xml)
        zf.writestr("xl/printerSettings/printerSettings1.bin", b"BIN")


def test_coords_parse_and_reject_invalid() -> None:
    coord = split_cell_coord("$aa$12")
    assert coord.col == "AA"
    assert coord.row == 12
    assert coord.ref == "AA12"
    assert col_letters_to_index("AA") == 27
    with pytest.raises(XlsxPatchError):
        split_cell_coord("A0")
    with pytest.raises(XlsxPatchError):
        col_letters_to_index("12")
    assert issubclass(XlsxLockError, XlsxPatchError)


def test_inspect_xlsx_reports_x14_validations_printer_settings_and_errors(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "sample.xlsx"
    _write_sample_xlsx(xlsx_path)
    report = inspect_xlsx_file(xlsx_path)

    assert len(report.sheets) == 2
    assert report.total_x14_validations == 2
    assert report.printer_settings == ("xl/printerSettings/printerSettings1.bin",)
    assert report.calc_pr_attrs["calcId"] == "191029"
    assert "period" in report.defined_names

    s_iter = iter(report.sheets)
    data_sh = next(s_iter)
    ref_sh = next(s_iter)
    assert data_sh.name == "Data"
    assert data_sh.max_row == 2
    assert data_sh.max_col == 3
    assert data_sh.formula_count == 2
    assert data_sh.std_validation_count == 1
    assert data_sh.x14_validation_count == 2
    assert data_sh.ext_lst_count == 1
    assert data_sh.merged_cell_count == 1
    assert data_sh.print_area == "Data!$A$1:$C$10"
    assert ref_sh.state == "hidden"

    assert len(report.formula_errors) == 2
    tokens = {(e.sheet, e.cell, e.token) for e in report.formula_errors}
    assert ("Data", "C2", "#DIV/0!") in tokens
    assert ("Ref", "A1", "#REF!") in tokens


def test_xlsx_cli_inspect_json_markdown_and_error_codes(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    xlsx_path = tmp_path / "cli.xlsx"
    _write_sample_xlsx(xlsx_path)

    rc_json = xlsx_patch.main([str(xlsx_path), "--inspect", "--format", "json"])
    cap_json = capsys.readouterr()
    assert rc_json == 0
    payload = json.loads(cap_json.out)
    assert payload["total_x14_validations"] == 2

    rc_md = xlsx_patch.main([str(xlsx_path), "--inspect", "--format", "markdown"])
    cap_md = capsys.readouterr()
    assert rc_md == 0
    assert "# XLSX INSPECT REPORT" in cap_md.out
    assert "x14_dv=2" in cap_md.out

    assert xlsx_patch.main([str(xlsx_path)]) == 2
    assert xlsx_patch.main([str(tmp_path / "missing.xlsx"), "--inspect"]) == 3

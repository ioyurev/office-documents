"""Regression test ensuring stale xl/calcChain.xml is removed on cell writes."""

from __future__ import annotations

import zipfile
from typing import TYPE_CHECKING

from lxml import etree
from xlsx_lib.archive import XlsxApplyOptions, apply_patch
from xlsx_lib.models import (
    CellValueKind,
    CellWriteSpec,
    RecalcMode,
    XlsxPatchManifest,
)

if TYPE_CHECKING:
    from pathlib import Path

_CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def _write_xlsx_with_calc_chain(target: Path) -> None:
    ct_xml = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        b'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        b'<Default Extension="xml" ContentType="application/xml"/>'
        b'<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        b'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        b'<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>'
        b"</Types>"
    )
    root_rels = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        b"</Relationships>"
    )
    wb_xml = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        b'<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>'
        b"</workbook>"
    )
    wb_rels = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        b'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/>'
        b"</Relationships>"
    )
    s1_xml = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b'<sheetData><row r="1"><c r="A1"><f>1+1</f><v>2</v></c></row></sheetData>'
        b"</worksheet>"
    )
    cc_xml = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b'<c r="A1" i="1"/>'
        b"</calcChain>"
    )
    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", ct_xml)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", wb_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        zf.writestr("xl/worksheets/sheet1.xml", s1_xml)
        zf.writestr("xl/calcChain.xml", cc_xml)


def test_apply_patch_strips_stale_calc_chain_on_cell_write(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "with_cc.xlsx"
    _write_xlsx_with_calc_chain(xlsx_path)

    manifest = XlsxPatchManifest(
        writes=(
            CellWriteSpec(sheet="Sheet1", cell="A1", kind=CellValueKind.STRING, value="Total"),
        ),
        recalc_mode=RecalcMode.NONE,
    )
    report = apply_patch(xlsx_path, manifest, options=XlsxApplyOptions(dry_run=False))
    assert report.cells_written == 1

    with zipfile.ZipFile(xlsx_path, "r") as zf:
        assert zf.testzip() is None
        assert "xl/calcChain.xml" not in zf.namelist()
        ct_root = etree.fromstring(zf.read("[Content_Types].xml"))
        assert not any(
            el.get("PartName") == "/xl/calcChain.xml"
            for el in ct_root.findall(f"{{{_CT_NS}}}Override")
        )
        rels_root = etree.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        assert not any(
            "calcChain" in (el.get("Target") or "")
            for el in rels_root.findall(f"{{{_REL_NS}}}Relationship")
        )

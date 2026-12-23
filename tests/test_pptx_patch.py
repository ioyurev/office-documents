"""Tests for lossless .pptx inspection, cross-run patching, tables, notes, and CLI."""

from __future__ import annotations

import json
import zipfile
from typing import TYPE_CHECKING

import pptx_patch
import pytest
from ooxml_common.xml_utils import parse_xml_bytes
from pptx_lib.archive import PptxApplyOptions, apply_patch, render_patch_report_markdown
from pptx_lib.constants import DML, DML_NS, PKG_REL_NS, PML_NS, REL_NS
from pptx_lib.inspector import inspect_pptx_file
from pptx_lib.manifest import parse_manifest_data
from pptx_lib.models import (
    AnchorMatchError,
    InvariantViolationError,
    PptxLockError,
    SlideNotFoundError,
)

if TYPE_CHECKING:
    from pathlib import Path


def _write_sample_pptx(target: Path) -> None:
    ct_xml = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        b'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        b'<Default Extension="xml" ContentType="application/xml"/>'
        b'<Default Extension="png" ContentType="image/png"/>'
        b"</Types>"
    )
    pres_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:presentation xmlns:p="{PML_NS}" xmlns:r="{REL_NS}">'
        '<p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId2"/></p:sldIdLst>'
        '<p:sldSz cx="12192000" cy="6858000"/>'
        "</p:presentation>"
    ).encode()
    pres_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{PKG_REL_NS}">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>'
        "</Relationships>"
    ).encode()
    layout_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:sldLayout xmlns:p="{PML_NS}"><p:cSld name="Title Slide"><p:spTree/></p:cSld></p:sldLayout>'
    ).encode()
    slide1_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:sld xmlns:p="{PML_NS}" xmlns:a="{DML_NS}">'
        "<p:cSld><p:spTree>"
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/>'
        '<p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
        '<p:txBody><a:bodyPr/><a:p><a:r><a:rPr b="1"/><a:t>Deck </a:t></a:r>'
        '<a:r><a:rPr b="1"/><a:t>Title</a:t></a:r></a:p></p:txBody></p:sp>'
        '<p:pic><p:nvPicPr><p:cNvPr id="3" name="Logo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr></p:pic>'
        "</p:spTree></p:cSld></p:sld>"
    ).encode()
    slide1_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{PKG_REL_NS}">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/>'
        "</Relationships>"
    ).encode()
    slide2_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:sld xmlns:p="{PML_NS}" xmlns:a="{DML_NS}">'
        "<p:cSld><p:spTree>"
        '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Route Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        "<p:txBody><a:bodyPr/><a:p><a:r><a:t>Old </a:t></a:r><a:r><a:t>Approver</a:t></a:r></a:p></p:txBody></p:sp>"
        '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="5" name="Tbl 1"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
        "<a:graphic><a:graphicData><a:tbl><a:tr><a:tc><a:txBody><a:p><a:r><a:t>Stage 1</a:t></a:r></a:p></a:txBody></a:tc>"
        "<a:tc><a:txBody><a:p><a:r><a:t>Pending</a:t></a:r></a:p></a:txBody></a:tc></a:tr>"
        "</a:tbl></a:graphicData></a:graphic></p:graphicFrame>"
        "</p:spTree></p:cSld></p:sld>"
    ).encode()
    notes1_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:notes xmlns:p="{PML_NS}" xmlns:a="{DML_NS}">'
        "<p:cSld><p:spTree>"
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/>'
        '<p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr>'
        "<p:txBody><a:bodyPr/><a:p><a:r><a:t>Initial note</a:t></a:r></a:p></p:txBody></p:sp>"
        "</p:spTree></p:cSld></p:notes>"
    ).encode()
    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", ct_xml)
        zf.writestr("ppt/presentation.xml", pres_xml)
        zf.writestr("ppt/_rels/presentation.xml.rels", pres_rels)
        zf.writestr("ppt/slideLayouts/slideLayout1.xml", layout_xml)
        zf.writestr("ppt/slides/slide1.xml", slide1_xml)
        zf.writestr("ppt/slides/_rels/slide1.xml.rels", slide1_rels)
        zf.writestr("ppt/slides/slide2.xml", slide2_xml)
        zf.writestr("ppt/notesSlides/notesSlide1.xml", notes1_xml)
        zf.writestr("ppt/media/image1.png", b"\x89PNG\r\n\x1a\n")


def test_inspect_pptx_reads_dimensions_layouts_tables_and_notes(tmp_path: Path) -> None:
    pptx_path = tmp_path / "sample.pptx"
    _write_sample_pptx(pptx_path)
    report = inspect_pptx_file(pptx_path)

    assert report.width_cm == 33.87
    assert report.height_cm == 19.05
    assert report.slide_count == 2
    assert report.layouts == ("Title Slide",)
    assert report.media_files == ("ppt/media/image1.png",)
    s_iter = iter(report.slides)
    s1 = next(s_iter)
    s2 = next(s_iter)
    assert s1.layout_name == "Title Slide"
    assert s1.title == "Deck Title"
    assert s1.image_count == 1
    assert s1.notes_text == "Initial note"
    assert any(sh.shape_id == "2" and sh.name == "Title 1" for sh in s1.shapes)
    assert any(sh.kind == "table" and sh.table_rows == 1 and sh.table_cols == 2 for sh in s2.shapes)


def test_lossless_patch_cross_run_table_and_notes(tmp_path: Path) -> None:
    pptx_path = tmp_path / "patch.pptx"
    _write_sample_pptx(pptx_path)

    manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "P-1",
                    "op": "replace_text",
                    "slide": 1,
                    "shape_name": "Title 1",
                    "old": "Deck Title",
                    "new": " New Deck ",
                    "expected_count": 1,
                },
                {
                    "id": "P-2",
                    "op": "replace_text",
                    "slide": 2,
                    "old": "Old Approver",
                    "new": "New Approver",
                    "expected_count": 1,
                },
                {
                    "id": "P-3",
                    "op": "replace_table_cell",
                    "slide": 2,
                    "table_index": 0,
                    "row_index": 0,
                    "col_index": 1,
                    "new": "Approved",
                },
                {
                    "id": "P-4",
                    "op": "set_notes",
                    "slide": 1,
                    "notes_text": "Updated speaker note",
                },
            ],
            "assertions": {
                "forbidden_substrings": ["Old Approver", "Pending"],
                "required_substrings": [
                    "New Deck",
                    "New Approver",
                    "Approved",
                    "Updated speaker note",
                ],
            },
        }
    )
    report = apply_patch(pptx_path, manifest, options=PptxApplyOptions(dry_run=False))
    assert report.replacements_applied == 3
    assert report.notes_updated == 1
    assert "PPTX PATCH REPORT (COMMITTED)" in render_patch_report_markdown(report)

    with zipfile.ZipFile(pptx_path, "r") as zf:
        s1_root = parse_xml_bytes(zf.read("ppt/slides/slide1.xml"))
        first_rpr = s1_root.find(f".//{DML}r/{DML}rPr")
        assert first_rpr is not None
        assert first_rpr.get("b") == "1"
        assert "New Deck" in "".join(el.text or "" for el in s1_root.iter(f"{DML}t"))


def test_pptx_errors_lock_and_cli_exit_codes(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    pptx_path = tmp_path / "cli.pptx"
    _write_sample_pptx(pptx_path)

    lock_file = tmp_path / "~$cli.pptx"
    lock_file.write_bytes(b"lock")
    with pytest.raises(PptxLockError):
        apply_patch(
            pptx_path,
            parse_manifest_data(
                {"edits": [{"op": "replace_text", "slide": 1, "old": "Deck", "new": "X"}]}
            ),
        )
    lock_file.unlink()

    with pytest.raises(SlideNotFoundError):
        apply_patch(
            pptx_path,
            parse_manifest_data(
                {"edits": [{"op": "replace_text", "slide": 9, "old": "Deck", "new": "X"}]}
            ),
        )
    with pytest.raises(AnchorMatchError):
        apply_patch(
            pptx_path,
            parse_manifest_data(
                {"edits": [{"op": "replace_text", "slide": 1, "old": "Missing", "new": "X"}]}
            ),
        )
    with pytest.raises(InvariantViolationError):
        apply_patch(
            pptx_path,
            parse_manifest_data(
                {
                    "edits": [{"op": "replace_text", "slide": 1, "old": "Title", "new": "Deck"}],
                    "assertions": {"forbidden_substrings": ["Deck"]},
                }
            ),
            options=PptxApplyOptions(dry_run=True),
        )

    assert pptx_patch.main([str(pptx_path), "--inspect", "--format", "markdown"]) == 0
    assert "# PPTX INSPECT REPORT" in capsys.readouterr().out

    m_file = tmp_path / "m.json"
    m_file.write_text(
        json.dumps(
            {"edits": [{"op": "replace_text", "slide": 2, "old": "Pending", "new": "Done"}]}
        ),
        encoding="utf-8",
    )
    assert pptx_patch.main([str(pptx_path), str(m_file), "--dry-run", "--format", "json"]) == 0
    assert json.loads(capsys.readouterr().out)["replacements_applied"] == 1
    assert pptx_patch.main([str(pptx_path)]) == 2
    assert pptx_patch.main([str(tmp_path / "missing.pptx"), "--inspect"]) == 3

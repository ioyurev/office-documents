"""End-to-end tests for orphaned media cleanup during .docx archive patching."""

from __future__ import annotations

import json
import zipfile
from typing import TYPE_CHECKING

import docx_patch
from conftest import FIXED_TS, make_fake_png, make_fake_tiff
from docx_lib.archive import ApplyOptions, apply_patch, render_report_markdown
from docx_lib.constants import (
    A_NS,
    ASVG_NS,
    IMAGE_REL_TYPE,
    M_NS,
    PIC_NS,
    R_NS,
    REL,
    REL_NS,
    SVG_BLIP_EXT_URI,
    W_NS,
    WP_NS,
)
from docx_lib.manifest import parse_manifest_data
from docx_lib.models import OoxmlParts
from lxml import etree

if TYPE_CHECKING:
    from pathlib import Path

    import pytest


def _write_archive_with_header_media(target: Path) -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" xmlns:m="{M_NS}" xmlns:r="{R_NS}" '
        f'xmlns:a="{A_NS}" xmlns:wp="{WP_NS}" xmlns:pic="{PIC_NS}" xmlns:asvg="{ASVG_NS}">'
        "<w:body>"
        "<w:p><w:r><w:drawing><wp:inline>"
        '<wp:extent cx="4000000" cy="4000000"/>'
        "<a:graphic><a:graphicData><pic:pic><pic:blipFill>"
        '<a:blip r:embed="rId5"><a:extLst>'
        f'<a:ext uri="{SVG_BLIP_EXT_URI}">'
        '<asvg:svgBlip r:embed="rId6"/></a:ext>'
        "</a:extLst></a:blip></pic:blipFill>"
        '<pic:spPr><a:xfrm><a:ext cx="4000000" cy="4000000"/></a:xfrm></pic:spPr>'
        "</pic:pic></a:graphicData></a:graphic>"
        "</wp:inline></w:drawing></w:r></w:p>"
        "<w:p><w:r><w:drawing><wp:inline>"
        '<wp:extent cx="1000000" cy="1000000"/>'
        "<a:graphic><a:graphicData><pic:pic><pic:blipFill>"
        '<a:blip r:embed="rId7"/>'
        "</pic:blipFill>"
        '<pic:spPr><a:xfrm><a:ext cx="1000000" cy="1000000"/></a:xfrm></pic:spPr>'
        "</pic:pic></a:graphicData></a:graphic>"
        "</wp:inline></w:drawing></w:r></w:p>"
        "<w:p><w:r><w:t>Footer anchor</w:t></w:r></w:p>"
        "</w:body></w:document>"
    ).encode()
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{REL_NS}">'
        f'<Relationship Id="rId5" Type="{IMAGE_REL_TYPE}" Target="media/image1.png"/>'
        f'<Relationship Id="rId6" Type="{IMAGE_REL_TYPE}" Target="media/image2.svg"/>'
        f'<Relationship Id="rId7" Type="{IMAGE_REL_TYPE}" Target="media/header_logo.png"/>'
        "</Relationships>"
    ).encode()
    header_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{REL_NS}">'
        f'<Relationship Id="rId1" Type="{IMAGE_REL_TYPE}" Target="media/header_logo.png"/>'
        "</Relationships>"
    ).encode()
    ct_xml = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        b'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        b'<Default Extension="xml" ContentType="application/xml"/>'
        b'<Default Extension="png" ContentType="image/png"/>'
        b'<Default Extension="svg" ContentType="image/svg+xml"/>'
        b"</Types>"
    )
    parts = OoxmlParts(document_xml=doc_xml, content_types_xml=ct_xml, rels_xml=rels_xml)
    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", parts.content_types_xml)
        zf.writestr("word/document.xml", parts.document_xml)
        zf.writestr("word/_rels/document.xml.rels", parts.rels_xml)
        zf.writestr("word/_rels/header1.xml.rels", header_rels_xml)
        zf.writestr("word/media/image1.png", make_fake_png(100, 100))
        zf.writestr("word/media/image2.svg", b"<svg>old</svg>")
        zf.writestr("word/media/header_logo.png", make_fake_png(50, 50))


def test_apply_patch_removes_orphaned_media_while_keeping_header_referenced_media(
    tmp_path: Path,
) -> None:
    docx_file = tmp_path / "cleanup.docx"
    _write_archive_with_header_media(docx_file)

    new_tiff = tmp_path / "replacement.tiff"
    new_tiff.write_bytes(make_fake_tiff(1200, 600))

    manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-REP-IMG",
                    "op": "replace_media",
                    "match": {"equals": "", "has_drawing": True, "occurrence": 1},
                    "media_path": "replacement.tiff",
                },
                {
                    "id": "E-DEL-LOGO",
                    "op": "delete",
                    "match": {"equals": "", "has_drawing": True, "occurrence": 2},
                    "allow_protected_delete": True,
                },
            ]
        }
    )
    report = apply_patch(
        docx_file,
        manifest,
        options=ApplyOptions(
            dry_run=False,
            timestamp_iso=FIXED_TS,
            manifest_dir=tmp_path,
        ),
    )
    assert report.media_replaced == 1
    assert report.media_removed == 2
    assert "Media removed: 2" in render_report_markdown(report)

    with zipfile.ZipFile(docx_file, "r") as zf:
        assert zf.testzip() is None
        names = set(zf.namelist())
        assert "word/media/image1.png" not in names
        assert "word/media/image2.svg" not in names
        assert "word/media/header_logo.png" in names
        assert any(n.startswith("word/media/replaced_rId") and n.endswith(".tiff") for n in names)
        v_rels = etree.fromstring(zf.read("word/_rels/document.xml.rels"))
        rel_ids = {el.get("Id") for el in v_rels.findall(f"{REL}Relationship")}
        assert "rId5" not in rel_ids
        assert "rId6" not in rel_ids
        assert "rId7" not in rel_ids


def test_cli_inspect_and_patch_entrypoint(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    docx_file = tmp_path / "cli_check.docx"
    _write_archive_with_header_media(docx_file)

    rc_insp = docx_patch.main([str(docx_file), "--inspect", "--format", "json"])
    out_insp = capsys.readouterr()
    assert rc_insp == 0
    assert json.loads(out_insp.out)["stats"]["drawings"] == 2

    m_file = tmp_path / "m.json"
    m_file.write_text(
        json.dumps(
            {
                "edits": [
                    {
                        "id": "E-CMT",
                        "op": "comment_only",
                        "match": {"equals": "Footer anchor"},
                        "comment": "CLI ok",
                    }
                ]
            }
        ),
        encoding="utf-8",
    )
    rc_patch = docx_patch.main([str(docx_file), str(m_file), "--format", "json"])
    out_patch = capsys.readouterr()
    assert rc_patch == 0
    assert json.loads(out_patch.out)["comments_added"] == 1

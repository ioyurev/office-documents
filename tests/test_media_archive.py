"""Integration tests for media replacement, SVG blips, OLE migration, and CLI --inspect."""

from __future__ import annotations

import json
import zipfile
from typing import TYPE_CHECKING

import docx_patch
from conftest import FIXED_TS
from conftest import make_fake_png as _make_fake_png
from conftest import make_fake_tiff as _make_fake_tiff
from conftest import make_sample_ooxml_parts as _sample_ooxml_parts
from conftest import write_sample_docx as _write_sample_docx
from docx_lib.archive import ApplyOptions, apply_patch
from docx_lib.constants import (
    A_NS,
    ASVG,
    ASVG_NS,
    IMAGE_REL_TYPE,
    M_NS,
    PIC,
    PIC_NS,
    R_NS,
    REL,
    REL_NS,
    SVG_BLIP_EXT_URI,
    W_NS,
    WP,
    WP_NS,
    A,
    R,
)
from docx_lib.manifest import parse_manifest_data
from docx_lib.models import OoxmlParts
from lxml import etree

if TYPE_CHECKING:
    from pathlib import Path

    import pytest


def test_replace_media_updates_bytes_and_aspect_ratio(tmp_path: Path) -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" '
        f'xmlns:m="{M_NS}" xmlns:r="{R_NS}" '
        f'xmlns:a="{A_NS}" xmlns:wp="{WP_NS}" '
        f'xmlns:pic="{PIC_NS}">'
        "<w:body><w:p><w:r><w:drawing><wp:inline>"
        '<wp:extent cx="4000000" cy="4000000"/>'
        "<a:graphic><a:graphicData><pic:pic>"
        '<pic:blipFill><a:blip r:embed="rId5"/></pic:blipFill>'
        '<pic:spPr><a:xfrm><a:ext cx="4000000" cy="4000000"/></a:xfrm></pic:spPr>'
        "</pic:pic></a:graphicData></a:graphic>"
        "</wp:inline></w:drawing></w:r></w:p></w:body></w:document>"
    ).encode()
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{REL_NS}">'
        f'<Relationship Id="rId5" Type="{IMAGE_REL_TYPE}" '
        'Target="media/image1.png"/>'
        "</Relationships>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=rels_xml,
        comments_xml=None,
    )
    docx_file = tmp_path / "with_fig.docx"
    _write_sample_docx(docx_file, parts)

    new_png = tmp_path / "fig3_new.png"
    new_png_bytes = _make_fake_png(width=2000, height=1000)
    new_png.write_bytes(new_png_bytes)

    manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-IMG",
                    "op": "replace_media",
                    "match": {"equals": "", "has_drawing": True},
                    "media_path": "fig3_new.png",
                }
            ]
        }
    )
    report = apply_patch(
        docx_file,
        manifest,
        options=ApplyOptions(dry_run=False, timestamp_iso=FIXED_TS, manifest_dir=tmp_path),
    )
    assert report.media_replaced == 1
    assert report.after_stats.drawings == 1

    with zipfile.ZipFile(docx_file, "r") as zf:
        assert zf.testzip() is None
        assert zf.read("word/media/image1.png") == new_png_bytes
        v_doc = etree.fromstring(zf.read("word/document.xml"))
        wp_ext = v_doc.find(f".//{WP}extent")
        a_ext = v_doc.find(f".//{PIC}spPr/{A}xfrm/{A}ext")
        assert wp_ext is not None
        assert wp_ext.get("cy") == "2000000"
        assert a_ext is not None
        assert a_ext.get("cy") == "2000000"


def test_cli_inspect_mode_reports_structure_and_segments(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    docx_file = tmp_path / "inspect_sample.docx"
    _write_sample_docx(docx_file, _sample_ooxml_parts())

    rc_json = docx_patch.main([str(docx_file), "--inspect", "--format", "json"])
    cap_json = capsys.readouterr()
    assert rc_json == 0
    payload = json.loads(cap_json.out)
    assert payload["stats"]["omath"] == 1
    assert payload["media"] == ["word/media/image1.png"]
    formula_para = next(p for p in payload["paragraphs"] if "oMath" in p["protected_tags"])
    assert formula_para["segments"] == ["Formula paragraph "]

    rc_md = docx_patch.main([str(docx_file), "--inspect", "--format", "markdown"])
    cap_md = capsys.readouterr()
    assert rc_md == 0
    assert "# DOCX INSPECT REPORT" in cap_md.out
    assert "[PROT=oMath]" in cap_md.out


def _make_dual_svg_docx(target: Path) -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" '
        f'xmlns:m="{M_NS}" xmlns:r="{R_NS}" '
        f'xmlns:a="{A_NS}" xmlns:wp="{WP_NS}" '
        f'xmlns:pic="{PIC_NS}" xmlns:asvg="{ASVG_NS}">'
        "<w:body><w:p><w:r><w:drawing><wp:inline>"
        '<wp:extent cx="4000000" cy="4000000"/>'
        "<a:graphic><a:graphicData><pic:pic><pic:blipFill>"
        '<a:blip r:embed="rId5"><a:extLst>'
        f'<a:ext uri="{SVG_BLIP_EXT_URI}">'
        '<asvg:svgBlip r:embed="rId6"/></a:ext>'
        "</a:extLst></a:blip></pic:blipFill>"
        '<pic:spPr><a:xfrm><a:ext cx="4000000" cy="4000000"/></a:xfrm></pic:spPr>'
        "</pic:pic></a:graphicData></a:graphic>"
        "</wp:inline></w:drawing></w:r></w:p></w:body></w:document>"
    ).encode()
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{REL_NS}">'
        f'<Relationship Id="rId5" Type="{IMAGE_REL_TYPE}" '
        'Target="media/image1.png"/>'
        f'<Relationship Id="rId6" Type="{IMAGE_REL_TYPE}" '
        'Target="media/image2.svg"/>'
        "</Relationships>"
    ).encode()
    base = _sample_ooxml_parts()
    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", base.content_types_xml)
        zf.writestr("word/document.xml", doc_xml)
        zf.writestr("word/_rels/document.xml.rels", rels_xml)
        zf.writestr("word/media/image1.png", _make_fake_png(100, 100))
        zf.writestr("word/media/image2.svg", b"<svg>old</svg>")


def test_replace_media_strips_stale_svg_blip_on_png_only_replacement(
    tmp_path: Path,
) -> None:
    docx_file = tmp_path / "dual_strip.docx"
    _make_dual_svg_docx(docx_file)
    new_png = tmp_path / "new.png"
    new_png_bytes = _make_fake_png(1600, 800)
    new_png.write_bytes(new_png_bytes)

    manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-PNG",
                    "op": "replace_media",
                    "match": {"equals": "", "has_drawing": True},
                    "media_path": "new.png",
                }
            ]
        }
    )
    report = apply_patch(
        docx_file,
        manifest,
        options=ApplyOptions(dry_run=False, timestamp_iso=FIXED_TS, manifest_dir=tmp_path),
    )
    assert report.media_replaced == 1
    with zipfile.ZipFile(docx_file, "r") as zf:
        assert zf.read("word/media/image1.png") == new_png_bytes
        v_doc = etree.fromstring(zf.read("word/document.xml"))
        assert v_doc.find(f".//{ASVG}svgBlip") is None


def test_replace_media_updates_both_png_and_svg_blip_when_svg_path_given(
    tmp_path: Path,
) -> None:
    docx_file = tmp_path / "dual_both.docx"
    _make_dual_svg_docx(docx_file)
    new_png = tmp_path / "new.png"
    new_svg = tmp_path / "new.svg"
    new_png_bytes = _make_fake_png(2000, 1000)
    new_svg_bytes = b"<svg>updated-vector</svg>"
    new_png.write_bytes(new_png_bytes)
    new_svg.write_bytes(new_svg_bytes)

    manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-BOTH",
                    "op": "replace_media",
                    "match": {"equals": "", "has_drawing": True},
                    "media_path": "new.png",
                    "svg_path": "new.svg",
                }
            ]
        }
    )
    report = apply_patch(
        docx_file,
        manifest,
        options=ApplyOptions(dry_run=False, timestamp_iso=FIXED_TS, manifest_dir=tmp_path),
    )
    assert report.media_replaced == 1
    with zipfile.ZipFile(docx_file, "r") as zf:
        assert zf.testzip() is None
        assert zf.read("word/media/image1.png") == new_png_bytes
        assert zf.read("word/media/image2.svg") == new_svg_bytes
        v_doc = etree.fromstring(zf.read("word/document.xml"))
        svg_el = v_doc.find(f".//{ASVG}svgBlip")
        assert svg_el is not None
        assert svg_el.get(f"{R}embed") == "rId6"


def test_replace_media_tiff_aspect_width_and_cleanup_flags(tmp_path: Path) -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" '
        f'xmlns:m="{M_NS}" xmlns:r="{R_NS}" '
        f'xmlns:a="{A_NS}" xmlns:wp="{WP_NS}" '
        f'xmlns:pic="{PIC_NS}">'
        "<w:body><w:p><w:r><w:drawing><wp:inline>"
        '<wp:extent cx="4000000" cy="4000000"/>'
        '<wp:docPr id="5" name="Pic 5" descr="C:\\private\\old.tif"/>'
        "<a:graphic><a:graphicData><pic:pic>"
        '<pic:nvPicPr><pic:cNvPr id="0" name="P5" descr="C:\\private\\old.tif"/>'
        "<pic:cNvPicPr/></pic:nvPicPr>"
        '<pic:blipFill><a:blip r:embed="rId5"/>'
        '<a:srcRect t="9919"/><a:stretch/></pic:blipFill>'
        '<pic:spPr><a:xfrm><a:ext cx="4000000" cy="4000000"/></a:xfrm></pic:spPr>'
        "</pic:pic></a:graphicData></a:graphic>"
        "</wp:inline></w:drawing></w:r></w:p></w:body></w:document>"
    ).encode()
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{REL_NS}">'
        f'<Relationship Id="rId5" Type="{IMAGE_REL_TYPE}" '
        'Target="media/image1.png"/>'
        "</Relationships>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=rels_xml,
        comments_xml=None,
    )
    docx_file = tmp_path / "tiff_replace.docx"
    _write_sample_docx(docx_file, parts)

    new_tiff = tmp_path / "fig6_new.tiff"
    new_tiff_bytes = _make_fake_tiff(width=1400, height=700)
    new_tiff.write_bytes(new_tiff_bytes)

    manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-TIFF",
                    "op": "replace_media",
                    "match": {"equals": "", "has_drawing": True},
                    "media_path": "fig6_new.tiff",
                    "target_width_cm": 10.0,
                    "clear_src_rect": True,
                    "clear_pic_descr": True,
                }
            ]
        }
    )
    report = apply_patch(
        docx_file,
        manifest,
        options=ApplyOptions(dry_run=False, timestamp_iso=FIXED_TS, manifest_dir=tmp_path),
    )
    assert report.media_replaced == 1
    assert report.after_stats.drawings == 1

    with zipfile.ZipFile(docx_file, "r") as zf:
        assert zf.testzip() is None
        v_doc = etree.fromstring(zf.read("word/document.xml"))
        wp_ext = v_doc.find(f".//{WP}extent")
        a_ext = v_doc.find(f".//{PIC}spPr/{A}xfrm/{A}ext")
        assert wp_ext is not None
        assert wp_ext.get("cx") == "3600000"
        assert wp_ext.get("cy") == "1800000"
        assert a_ext is not None
        assert a_ext.get("cx") == "3600000"
        assert a_ext.get("cy") == "1800000"
        assert v_doc.find(f".//{A}srcRect") is None
        doc_pr = v_doc.find(f".//{WP}docPr")
        c_nv_pr = v_doc.find(f".//{PIC}cNvPr")
        assert doc_pr is not None
        assert "descr" not in doc_pr.attrib
        assert c_nv_pr is not None
        assert "descr" not in c_nv_pr.attrib


def test_replace_media_object_to_drawing_migration(tmp_path: Path) -> None:
    v_ns = "urn:schemas-microsoft-com:vml"
    o_ns = "urn:schemas-microsoft-com:office:office"
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" '
        f'xmlns:m="{M_NS}" xmlns:r="{R_NS}" '
        f'xmlns:v="{v_ns}" xmlns:o="{o_ns}">'
        "<w:body><w:p><w:r><w:object>"
        '<v:shape id="_x0000_i1025" style="width:200pt;height:100pt">'
        '<v:imagedata r:id="rId21" o:title=""/></v:shape>'
        '<o:OLEObject Type="Embed" ProgID="Origin50.Graph" r:id="rId22"/>'
        "</w:object></w:r></w:p></w:body></w:document>"
    ).encode()
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{REL_NS}">'
        f'<Relationship Id="rId21" Type="{IMAGE_REL_TYPE}" '
        'Target="media/image1.png"/>'
        '<Relationship Id="rId22" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" '
        'Target="embeddings/ole1.bin"/>'
        "</Relationships>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=rels_xml,
        comments_xml=None,
    )
    docx_file = tmp_path / "ole_replace.docx"
    _write_sample_docx(docx_file, parts)

    new_tiff = tmp_path / "fig13.tiff"
    new_tiff_bytes = _make_fake_tiff(width=1000, height=500)
    new_tiff.write_bytes(new_tiff_bytes)

    manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-OBJ",
                    "op": "replace_media",
                    "match": {"equals": ""},
                    "media_path": "fig13.tiff",
                    "target_width_cm": 12.0,
                    "allow_object_to_drawing": True,
                }
            ]
        }
    )
    report = apply_patch(
        docx_file,
        manifest,
        options=ApplyOptions(dry_run=False, timestamp_iso=FIXED_TS, manifest_dir=tmp_path),
    )
    assert report.drawings_added == 1
    assert report.ole_objects_removed == 1
    assert report.after_stats.drawings == 1
    assert report.after_stats.ole_objects == 0

    with zipfile.ZipFile(docx_file, "r") as zf:
        assert zf.testzip() is None
        v_rels = etree.fromstring(zf.read("word/_rels/document.xml.rels"))
        rel_ids = {el.get("Id") for el in v_rels.findall(f"{REL}Relationship")}
        assert "rId21" not in rel_ids
        assert "rId22" not in rel_ids
        v_doc = etree.fromstring(zf.read("word/document.xml"))
        wp_ext = v_doc.find(f".//{WP}extent")
        assert wp_ext is not None
        assert wp_ext.get("cx") == "4320000"
        assert wp_ext.get("cy") == "2160000"

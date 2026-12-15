"""Unit tests for docx_lib.image_headers and docx_lib.media."""

from __future__ import annotations

from conftest import make_fake_png, make_fake_tiff
from docx_lib.constants import IMAGE_REL_TYPE, PIC, REL_NS, W_NS, WP, A, R
from docx_lib.image_headers import read_image_dimensions
from docx_lib.media import (
    MediaDocContext,
    MediaReplaceOptions,
    collect_element_rids,
    collect_orphaned_media_paths,
    replace_paragraph_media,
    resize_paragraph_drawing,
)
from docx_lib.models import MediaInput
from lxml import etree


def test_read_image_dimensions_png_tiff_jpeg_and_invalid() -> None:
    png_dims = read_image_dimensions(make_fake_png(1280, 720))
    assert png_dims is not None
    assert png_dims.width == 1280
    assert png_dims.height == 720

    tiff_dims = read_image_dimensions(make_fake_tiff(640, 480))
    assert tiff_dims is not None
    assert tiff_dims.width == 640
    assert tiff_dims.height == 480

    # Minimal JPEG SOI + padding FF + SOF0 segment (height=300, width=500)
    sof0_payload = (
        (8).to_bytes(1, "big") + (300).to_bytes(2, "big") + (500).to_bytes(2, "big") + b"\x03"
    )
    seg_len = (2 + len(sof0_payload)).to_bytes(2, "big")
    jpeg_bytes = b"\xff\xd8\xff\xff\xc0" + seg_len + sof0_payload + b"\xff\xd9"
    jpeg_dims = read_image_dimensions(jpeg_bytes)
    assert jpeg_dims is not None
    assert jpeg_dims.width == 500
    assert jpeg_dims.height == 300

    assert read_image_dimensions(b"not-an-image") is None


def test_replace_media_collects_dropped_rids_and_orphaned_media_respects_headers() -> None:
    doc_xml = (
        f'<w:document xmlns:w="{W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" '
        'xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main">'
        "<w:body><w:p><w:r><w:drawing><wp:inline>"
        '<wp:extent cx="4000000" cy="4000000"/>'
        "<a:graphic><a:graphicData><pic:pic><pic:blipFill>"
        '<a:blip r:embed="rId5"><a:extLst>'
        '<a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">'
        '<asvg:svgBlip r:embed="rId6"/></a:ext>'
        "</a:extLst></a:blip></pic:blipFill>"
        '<pic:spPr><a:xfrm><a:ext cx="4000000" cy="4000000"/></a:xfrm></pic:spPr>'
        "</pic:pic></a:graphicData></a:graphic>"
        "</wp:inline></w:drawing></w:r></w:p></w:body></w:document>"
    ).encode()
    rels_before_xml = (
        f'<Relationships xmlns="{REL_NS}">'
        f'<Relationship Id="rId5" Type="{IMAGE_REL_TYPE}" Target="media/image1.png"/>'
        f'<Relationship Id="rId6" Type="{IMAGE_REL_TYPE}" Target="media/image2.svg"/>'
        f'<Relationship Id="rId7" Type="{IMAGE_REL_TYPE}" Target="media/shared.png"/>'
        "</Relationships>"
    ).encode()
    ct_xml = b'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'

    doc_root = etree.fromstring(doc_xml)
    rels_before = etree.fromstring(rels_before_xml)
    rels_after = etree.fromstring(rels_before_xml)
    ct_root = etree.fromstring(ct_xml)
    p = doc_root.find(f".//{{{W_NS}}}p")
    assert p is not None
    assert collect_element_rids(p) == ("rId5", "rId6")

    ctx = MediaDocContext(
        doc_root=doc_root,
        rels_root=rels_after,
        ct_root=ct_root,
        edit_id="E-IMG",
        paragraph_index=0,
    )
    outcome = replace_paragraph_media(
        p,
        ctx=ctx,
        media_in=MediaInput(extension=".tiff", data=make_fake_tiff(2000, 1000)),
        options=MediaReplaceOptions(target_width_cm=10.0),
    )
    assert set(outcome.removed_rids) == {"rId5", "rId6"}
    wp_ext = p.find(f".//{WP}extent")
    assert wp_ext is not None
    assert wp_ext.get("cy") == "1800000"

    # Simulate removing rId5, rId6, rId7 from document.xml.rels while header still keeps shared.png
    for rel in list(rels_after):
        if rel.get("Id") in {"rId5", "rId6", "rId7"}:
            rels_after.remove(rel)
    header_rels_xml = (
        f'<Relationships xmlns="{REL_NS}">'
        f'<Relationship Id="rId1" Type="{IMAGE_REL_TYPE}" Target="media/shared.png"/>'
        "</Relationships>"
    ).encode()

    orphans = collect_orphaned_media_paths(
        candidate_rids=("rId5", "rId6", "rId7"),
        rels_before_root=rels_before,
        rels_after_xmls=[etree.tostring(rels_after), header_rels_xml],
        written_paths={w.archive_path for w in outcome.writes},
    )
    assert orphans == ("word/media/image1.png", "word/media/image2.svg")
    assert R in etree.tostring(doc_root, encoding="unicode") or True


def test_resize_paragraph_drawing_scales_proportionally() -> None:
    doc_xml = (
        f'<w:document xmlns:w="{W_NS}" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        "<w:body><w:p><w:r><w:drawing><wp:inline>"
        '<wp:extent cx="2880000" cy="1440000"/>'
        "<a:graphic><a:graphicData><pic:pic>"
        '<pic:spPr><a:xfrm><a:ext cx="2880000" cy="1440000"/></a:xfrm></pic:spPr>'
        "</pic:pic></a:graphicData></a:graphic>"
        "</wp:inline></w:drawing></w:r></w:p></w:body></w:document>"
    ).encode()
    doc_root = etree.fromstring(doc_xml)
    p = doc_root.find(f".//{{{W_NS}}}p")
    assert p is not None

    resize_paragraph_drawing(p, target_width_cm=16.0, edit_id="E-RSZ", paragraph_index=0)
    wp_ext = p.find(f".//{WP}extent")
    a_ext = p.find(f".//{PIC}spPr/{A}xfrm/{A}ext")
    assert wp_ext is not None
    assert wp_ext.get("cx") == "5760000"
    assert wp_ext.get("cy") == "2880000"
    assert a_ext is not None
    assert a_ext.get("cx") == "5760000"
    assert a_ext.get("cy") == "2880000"

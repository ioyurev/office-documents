"""Shared OOXML fixtures and binary image helpers for office-documents tests."""

from __future__ import annotations

import zipfile
from typing import TYPE_CHECKING

import pytest
from docx_lib.constants import CT_NS, M_NS, PNG_SIGNATURE, R_NS, REL_NS, W_NS
from docx_lib.models import OoxmlParts

if TYPE_CHECKING:
    from pathlib import Path

FIXED_TS = "2026-04-06T12:00:00Z"


def make_sample_ooxml_parts() -> OoxmlParts:
    """Return minimal in-memory OOXML parts for unit tests."""
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" '
        f'xmlns:m="{M_NS}" xmlns:r="{R_NS}">'
        "<w:body>"
        "<w:p>"
        "<w:r><w:rPr><w:i/></w:rPr>"
        '<w:t xml:space="preserve">Address: </w:t></w:r>'
        '<w:hyperlink r:id="rId2"><w:r><w:t>Old Link</w:t></w:r></w:hyperlink>'
        "</w:p>"
        "<w:p>"
        "<w:r><w:t>Formula paragraph </w:t></w:r>"
        "<m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath>"
        "</w:p>"
        "<w:p><w:r><w:t>Obsolete duplicate paragraph</w:t></w:r></w:p>"
        "<w:p><w:r><w:t>Anchor for insertion</w:t></w:r></w:p>"
        "<w:p><w:r><w:t>Duplicate anchor text</w:t></w:r></w:p>"
        "<w:p><w:r><w:t>Duplicate anchor text</w:t></w:r></w:p>"
        "</w:body></w:document>"
    ).encode()
    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Types xmlns="{CT_NS}">'
        '<Default Extension="rels" '
        'ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="png" ContentType="image/png"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.'
        'wordprocessingml.document.main+xml"/>'
        "</Types>"
    ).encode()
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{REL_NS}">'
        '<Relationship Id="rId2" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
        'Target="https://example.invalid/old" TargetMode="External"/>'
        "</Relationships>"
    ).encode()
    return OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=ct_xml,
        rels_xml=rels_xml,
        comments_xml=None,
    )


def write_sample_docx(target: Path, parts: OoxmlParts) -> bytes:
    """Write an OoxmlParts bundle to a valid .docx ZIP archive on disk."""
    media_bytes = b"\x89PNG\r\n\x1a\nFAKEPNG"
    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", parts.content_types_xml)
        zf.writestr("word/document.xml", parts.document_xml)
        zf.writestr("word/_rels/document.xml.rels", parts.rels_xml)
        zf.writestr("word/media/image1.png", media_bytes)
        if parts.comments_xml is not None:
            zf.writestr("word/comments.xml", parts.comments_xml)
    return media_bytes


def make_fake_png(width: int, height: int) -> bytes:
    """Create minimal valid PNG header bytes with the specified IHDR dimensions."""
    ihdr_len = (13).to_bytes(4, "big")
    w_bytes = width.to_bytes(4, "big")
    h_bytes = height.to_bytes(4, "big")
    return PNG_SIGNATURE + ihdr_len + b"IHDR" + w_bytes + h_bytes + b"\x08\x02\x00\x00\x00"


def make_fake_tiff(width: int, height: int) -> bytes:
    """Create minimal little-endian TIFF header bytes with width/height tags."""
    header = b"II" + (42).to_bytes(2, "little") + (8).to_bytes(4, "little")
    num_entries = (2).to_bytes(2, "little")
    e_width = (
        (256).to_bytes(2, "little")
        + (4).to_bytes(2, "little")
        + (1).to_bytes(4, "little")
        + width.to_bytes(4, "little")
    )
    e_height = (
        (257).to_bytes(2, "little")
        + (4).to_bytes(2, "little")
        + (1).to_bytes(4, "little")
        + height.to_bytes(4, "little")
    )
    return header + num_entries + e_width + e_height + b"\x00\x00\x00\x00"


@pytest.fixture
def sample_parts() -> OoxmlParts:
    return make_sample_ooxml_parts()

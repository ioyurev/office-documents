"""Tests for header/footer inspection & deletion, lock reporting, and PDF page counting."""

from __future__ import annotations

import zipfile
from typing import TYPE_CHECKING

import docx_patch
import pytest
from conftest import FIXED_TS
from docx_lib.archive import ApplyOptions, apply_patch
from docx_lib.constants import CT_NS, M_NS, R_NS, REL_NS, W_NS
from docx_lib.inspector import inspect_docx_file, render_inspect_markdown
from docx_lib.manifest import parse_manifest_data
from lxml import etree
from ooxml_common.libreoffice import count_pdf_pages, find_soffice_binary
from pypdf import PdfWriter

if TYPE_CHECKING:
    from pathlib import Path


def _write_docx_with_header_footer(target: Path) -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" xmlns:m="{M_NS}" xmlns:r="{R_NS}">'
        "<w:body>"
        "<w:p><w:r><w:t>Body UDK 544.344</w:t></w:r></w:p>"
        '<w:sectPr><w:headerReference w:type="first" r:id="rId23"/>'
        '<w:footerReference w:type="default" r:id="rId22"/>'
        "<w:titlePg/></w:sectPr>"
        "</w:body></w:document>"
    ).encode()
    header_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:hdr xmlns:w="{W_NS}"><w:p><w:r><w:t>Duplicate UDK</w:t></w:r></w:p></w:hdr>'
    ).encode()
    footer_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:ftr xmlns:w="{W_NS}"><w:p><w:r>'
        "<w:instrText> PAGE </w:instrText><w:t>2</w:t></w:r></w:p></w:ftr>"
    ).encode()
    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Types xmlns="{CT_NS}">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>'
        '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
        "</Types>"
    ).encode()
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{REL_NS}">'
        '<Relationship Id="rId23" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>'
        '<Relationship Id="rId22" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>'
        "</Relationships>"
    ).encode()
    pkg_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{REL_NS}">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    ).encode()
    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", ct_xml)
        zf.writestr("_rels/.rels", pkg_rels_xml)
        zf.writestr("word/document.xml", doc_xml)
        zf.writestr("word/header1.xml", header_xml)
        zf.writestr("word/footer1.xml", footer_xml)
        zf.writestr("word/_rels/document.xml.rels", rels_xml)


def test_inspect_reports_headers_footers_title_pg_and_lock(tmp_path: Path) -> None:
    docx_file = tmp_path / "hf.docx"
    _write_docx_with_header_footer(docx_file)
    (tmp_path / "~$hf.docx").write_bytes(b"lock")

    report = inspect_docx_file(docx_file)
    assert report.has_title_pg is True
    assert report.lock_file == "~$hf.docx"
    assert len(report.headers_footers) == 2
    by_part = {hf.part_name: hf for hf in report.headers_footers}
    assert by_part["word/header1.xml"].ref_type == "first"
    assert by_part["word/header1.xml"].text == "Duplicate UDK"
    assert by_part["word/footer1.xml"].fields == ("PAGE",)

    md = render_inspect_markdown(report)
    assert "Lock file: ~$hf.docx" in md
    assert "## Headers & Footers (2, titlePg=True)" in md


def test_delete_header_footer_cleans_archive_rels_and_content_types(tmp_path: Path) -> None:
    docx_file = tmp_path / "hf_del.docx"
    _write_docx_with_header_footer(docx_file)

    manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-DEL-HDR",
                    "op": "delete_header_footer",
                    "header_footer": {"kind": "header", "ref_type": "first"},
                }
            ]
        }
    )
    apply_patch(
        docx_file,
        manifest,
        options=ApplyOptions(dry_run=False, timestamp_iso=FIXED_TS),
    )

    with zipfile.ZipFile(docx_file, "r") as zf:
        assert zf.testzip() is None
        names = set(zf.namelist())
        assert "word/header1.xml" not in names
        assert "word/footer1.xml" in names
        doc_root = etree.fromstring(zf.read("word/document.xml"))
        assert doc_root.find(f".//{{{W_NS}}}headerReference") is None
        assert doc_root.find(f".//{{{W_NS}}}footerReference") is not None
        rels_root = etree.fromstring(zf.read("word/_rels/document.xml.rels"))
        rel_ids = {el.get("Id") for el in rels_root}
        assert "rId23" not in rel_ids
        assert "rId22" in rel_ids
        ct_root = etree.fromstring(zf.read("[Content_Types].xml"))
        part_names = {el.get("PartName") for el in ct_root}
        assert "/word/header1.xml" not in part_names


def test_count_pdf_pages_on_generated_pdf(tmp_path: Path) -> None:
    pdf_path = tmp_path / "two.pdf"
    writer = PdfWriter()
    writer.add_blank_page(width=200, height=200)
    writer.add_blank_page(width=200, height=200)
    with pdf_path.open("wb") as fh:
        writer.write(fh)

    info = count_pdf_pages(pdf_path)
    assert info.page_count == 2
    assert len(info.chars_per_page) == 2


@pytest.mark.skipif(find_soffice_binary() is None, reason="LibreOffice soffice not installed")
def test_cli_inspect_pdf_pages_live(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    docx_file = tmp_path / "pdf_check.docx"
    _write_docx_with_header_footer(docx_file)
    rc = docx_patch.main([str(docx_file), "--inspect", "--pdf-pages", "--format", "markdown"])
    out = capsys.readouterr().out
    assert rc == 0
    assert "PDF pages: 1" in out

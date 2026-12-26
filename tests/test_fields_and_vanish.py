"""Tests for hidden-text (<w:vanish/>) and Word field inspection and cleanup."""

from __future__ import annotations

import zipfile
from typing import TYPE_CHECKING

import pytest
from docx_lib.archive import ApplyOptions, apply_patch
from docx_lib.inspector import inspect_docx_file, render_inspect_markdown
from docx_lib.manifest import parse_manifest_data
from docx_lib.models import InvariantViolationError
from lxml import etree

if TYPE_CHECKING:
    from pathlib import Path

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_W = f"{{{_W_NS}}}"
_CONTENT_TYPES = (
    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    b'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    b'<Default Extension="rels" '
    b'ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    b'<Default Extension="xml" ContentType="application/xml"/>'
    b'<Override PartName="/word/document.xml" '
    b'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    b'<Override PartName="/word/footer1.xml" '
    b'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
    b"</Types>"
)
_RELS = (
    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    b'<Relationship Id="rId1" '
    b'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" '
    b'Target="footer1.xml"/>'
    b"</Relationships>"
)
_FOOTER = (
    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    b'<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    b'<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
    b'<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
    b'<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
    b"<w:r><w:t>1</w:t></w:r>"
    b'<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>'
)


def _write_docx(path: Path, body_inner_xml: str) -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f"<w:body>{body_inner_xml}"
        '<w:sectPr><w:footerReference w:type="default" r:id="rId1"/></w:sectPr>'
        "</w:body></w:document>"
    ).encode()
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", _CONTENT_TYPES)
        zf.writestr("word/_rels/document.xml.rels", _RELS)
        zf.writestr("word/document.xml", doc_xml)
        zf.writestr("word/footer1.xml", _FOOTER)


def _sample_body_xml() -> str:
    return (
        "<w:p>"
        '<w:bookmarkStart w:id="1" w:name="_Ref100"/>'
        "<w:r><w:t>Eq. (1)</w:t></w:r>"
        '<w:bookmarkEnd w:id="1"/>'
        "</w:p>"
        "<w:p>"
        '<w:r><w:t xml:space="preserve">See </w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> REF _Ref100 \\h </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        "<w:r><w:rPr><w:vanish/></w:rPr><w:t>(1)</w:t></w:r>"
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> ADDIN ZOTERO_ITEM {} </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> REF _Ref999 \\h </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        "<w:r><w:t>.</w:t></w:r>"
        "</w:p>"
        "<w:p>"
        "<w:r><w:rPr><w:b/><w:vanish/></w:rPr><w:t>Hidden caption.</w:t></w:r>"
        "</w:p>"
        "<w:p>"
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> ADDIN ZOTERO_BIBL </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        "<w:r><w:t>1. First ref.</w:t></w:r>"
        "</w:p>"
        "<w:p>"
        "<w:r><w:t>2. Second ref.</w:t></w:r>"
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        "</w:p>"
    )


def test_inspect_detects_vanish_empty_and_broken_ref(tmp_path: Path) -> None:
    docx_path = tmp_path / "sample.docx"
    _write_docx(docx_path, _sample_body_xml())

    report = inspect_docx_file(docx_path)
    assert report.fields_count == 4
    assert len(report.hidden_runs) == 2
    assert any("flags=BV" in sig for sig in report.rpr_summary)
    assert any("flags=V" in sig for sig in report.rpr_summary)
    issue_kinds = {fi.kind for fi in report.field_issues}
    assert "empty_display" in issue_kinds
    assert "broken_ref" in issue_kinds

    md = render_inspect_markdown(report)
    assert "## Hidden Text (2)" in md
    assert "## Field Issues" in md


def test_document_cleanup_clears_vanish_and_unlinks_fields(tmp_path: Path) -> None:
    docx_path = tmp_path / "clean_me.docx"
    _write_docx(docx_path, _sample_body_xml())

    manifest = parse_manifest_data(
        {
            "document_cleanup": {
                "clear_vanish": True,
                "unlink_fields": True,
                "clear_ref_bookmarks": True,
            },
            "assertions": {
                "max_hidden_runs": 0,
                "max_fields": 0,
                "required_substrings": [
                    "See (1).",
                    "Hidden caption.",
                    "1. First ref.",
                    "2. Second ref.",
                ],
            },
        }
    )
    report = apply_patch(docx_path, manifest, options=ApplyOptions(dry_run=False))
    assert report.vanish_cleared == 2
    assert report.fields_unlinked == 4
    assert report.before_stats.paragraphs == report.after_stats.paragraphs == 5

    after = inspect_docx_file(docx_path)
    assert after.fields_count == 0
    assert after.hidden_runs == ()
    assert after.field_issues == ()
    (footer,) = after.headers_footers
    assert footer.fields == ("PAGE",)

    with zipfile.ZipFile(docx_path, "r") as zf:
        doc_root = etree.fromstring(zf.read("word/document.xml"))
    assert list(doc_root.iter(f"{_W}bookmarkStart")) == []
    assert list(doc_root.iter(f"{_W}bookmarkEnd")) == []


def test_assertions_fail_when_hidden_runs_exceed_limit(tmp_path: Path) -> None:
    docx_path = tmp_path / "fail_hidden.docx"
    _write_docx(docx_path, _sample_body_xml())

    manifest = parse_manifest_data(
        {
            "document_cleanup": {"unlink_fields": True},
            "assertions": {"max_hidden_runs": 0},
        }
    )
    with pytest.raises(InvariantViolationError, match="Hidden runs count"):
        apply_patch(docx_path, manifest, options=ApplyOptions(dry_run=True))


def test_insert_after_does_not_inherit_vanish(tmp_path: Path) -> None:
    docx_path = tmp_path / "inherit.docx"
    _write_docx(
        docx_path,
        "<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>Hidden anchor</w:t></w:r></w:p>",
    )
    manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-01",
                    "op": "insert_after",
                    "match": {"equals": "Hidden anchor"},
                    "markup": "Visible sibling",
                }
            ]
        }
    )
    apply_patch(docx_path, manifest, options=ApplyOptions(dry_run=False))
    after = inspect_docx_file(docx_path)
    (hidden_run,) = after.hidden_runs
    assert hidden_run.paragraph_index == 0

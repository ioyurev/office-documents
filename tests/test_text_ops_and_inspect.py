"""Unit tests for docx_lib.text_ops and docx_lib.inspector."""

from __future__ import annotations

from typing import TYPE_CHECKING

import pytest
from conftest import FIXED_TS, write_sample_docx
from docx_lib.constants import M_NS, R_NS, W_NS
from docx_lib.inspector import inspect_docx_file, inspect_ooxml, render_inspect_markdown
from docx_lib.models import (
    AssertionsSpec,
    InvariantViolationError,
    OoxmlParts,
    SubstringReplacement,
)
from docx_lib.text_ops import (
    CommentSpec,
    ValidationExpected,
    ValidationXmlParts,
    apply_substring_replacements,
    attach_comment,
    insert_paragraph_after,
    remove_paragraph_comments,
    replace_paragraph,
    validate_ooxml_outcome,
)
from lxml import etree

if TYPE_CHECKING:
    from pathlib import Path


def test_text_ops_replace_substring_comments_and_validation(
    sample_parts: OoxmlParts,
) -> None:
    doc_root = etree.fromstring(sample_parts.document_xml)
    ct_root = etree.fromstring(sample_parts.content_types_xml)
    rels_root = etree.fromstring(sample_parts.rels_xml)
    comm_root = etree.Element(f"{{{W_NS}}}comments", nsmap={"w": W_NS})

    paras = list(doc_root.iter(f"{{{W_NS}}}p"))
    p_iter = iter(paras)
    p0 = next(p_iter)
    next(p_iter)
    next(p_iter)
    p3 = next(p_iter)

    removed_rids = replace_paragraph(p0, "Address: <b>clean</b>")
    assert removed_rids == ["rId2"]

    inserted_p = insert_paragraph_after(p3, "Inserted H_{2}O")
    assert inserted_p is not None
    cnt = apply_substring_replacements(
        inserted_p,
        (SubstringReplacement(old="Inserted", new="Added", expected_count=1),),
        edit_id="E-SUB",
        p_idx=4,
    )
    assert cnt == 1

    attach_comment(
        p3,
        comm_root,
        CommentSpec(
            comment_id=0,
            text="Check anchor",
            author="Tester",
            initials="T",
            timestamp_iso=FIXED_TS,
        ),
    )
    assert len(comm_root.findall(f"{{{W_NS}}}comment")) == 1
    assert remove_paragraph_comments(p3, comm_root) == 1
    assert len(comm_root.findall(f"{{{W_NS}}}comment")) == 0

    with pytest.raises(InvariantViolationError, match="Forbidden substring"):
        validate_ooxml_outcome(
            ValidationXmlParts(
                doc_root=doc_root,
                ct_root=ct_root,
                rels_root=rels_root,
                comm_root=None,
            ),
            ValidationExpected(
                before_stats=inspect_ooxml(sample_parts, target="t.docx", size_bytes=10).stats,
                inserted=1,
                deleted=0,
                comments_before=0,
                comments_added=0,
                comments_removed=0,
                assertions=AssertionsSpec(forbidden_substrings=("Added",)),
            ),
        )


def test_inspector_ooxml_file_and_markdown(
    tmp_path: Path,
    sample_parts: OoxmlParts,
) -> None:
    docx_file = tmp_path / "sample.docx"
    write_sample_docx(docx_file, sample_parts)
    report = inspect_docx_file(docx_file)
    assert report.stats.omath == 1
    assert report.media == ("word/media/image1.png",)

    md = render_inspect_markdown(report)
    assert "# DOCX INSPECT REPORT" in md
    assert "[PROT=oMath]" in md

    assert M_NS in etree.tostring(etree.fromstring(sample_parts.document_xml), encoding="unicode")
    assert R_NS in etree.tostring(etree.fromstring(sample_parts.document_xml), encoding="unicode")

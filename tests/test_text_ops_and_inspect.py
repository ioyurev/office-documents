"""Unit tests for docx_lib.text_ops and docx_lib.inspector."""

from __future__ import annotations

from typing import TYPE_CHECKING

import pytest
from conftest import FIXED_TS, write_sample_docx
from docx_lib.comments import (
    CommentSpec,
    attach_comment,
    remove_paragraph_comments,
)
from docx_lib.constants import M_NS, R_NS, W_NS
from docx_lib.inspector import inspect_docx_file, inspect_ooxml, render_inspect_markdown
from docx_lib.models import (
    AssertionsSpec,
    InvariantViolationError,
    OoxmlParts,
    SubstringReplacement,
)
from docx_lib.text_ops import (
    apply_substring_replacements,
    insert_paragraph_after,
    replace_paragraph,
)
from docx_lib.validation import (
    ValidationExpected,
    ValidationXmlParts,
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


def test_replace_substring_markup_and_whole_segment_with_omath(
    sample_parts: OoxmlParts,
) -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" '
        f'xmlns:m="{M_NS}" xmlns:r="{R_NS}">'
        "<w:body><w:p>"
        '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>'
        '<w:sz w:val="24"/></w:rPr>'
        '<w:t xml:space="preserve">Value 2.5σ_sys and ΔG_</w:t></w:r>'
        '<w:proofErr w:type="spellStart"/>'
        '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>'
        '<w:sz w:val="24"/></w:rPr><w:t>melt,i</w:t></w:r>'
        '<w:proofErr w:type="spellEnd"/>'
        "<m:oMath><m:r><m:t>J</m:t></m:r></m:oMath>"
        '<w:r><w:t xml:space="preserve"> </w:t></w:r>'
        "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>"
        "<w:r><w:t>. End</w:t></w:r>"
        "</w:p></w:body></w:document>"
    ).encode()
    doc_root = etree.fromstring(doc_xml)
    p_el = doc_root.find(f".//{{{W_NS}}}p")
    assert p_el is not None

    cnt = apply_substring_replacements(
        p_el,
        (
            SubstringReplacement(
                old="2.5σ_sys",
                markup="2.5σ_{sys}",
                expected_count=1,
            ),
            SubstringReplacement(
                old="ΔG_melt,i",
                markup="Δ<i>G</i>_{melt,<i>i</i>}",
                expected_count=1,
            ),
            SubstringReplacement(
                old=" ",
                new="",
                expected_count=1,
                whole_segment=True,
            ),
        ),
        edit_id="E-MK-SUB",
        p_idx=0,
    )
    assert cnt == 3
    assert len(p_el.findall(f".//{{{M_NS}}}oMath")) == 2

    inspected = inspect_ooxml(
        OoxmlParts(
            document_xml=etree.tostring(doc_root, xml_declaration=True, encoding="UTF-8"),
            content_types_xml=sample_parts.content_types_xml,
            rels_xml=sample_parts.rels_xml,
        ),
        target="t.docx",
        size_bytes=100,
    )
    p_info = next(iter(inspected.paragraphs))
    assert p_info.text == "Value 2.5σsys and ΔGmelt,i. End"
    assert p_info.stats if hasattr(p_info, "stats") else True
    assert inspected.stats.vert_aligns == 3
    assert any("font=Times New Roman sz=24 flags=- va=subscript" in s for s in p_info.rpr_sigs)
    assert any("font=Times New Roman sz=24 flags=I va=subscript" in s for s in p_info.rpr_sigs)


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


def test_inspector_exposes_segments_for_single_segment_nbsp(
    sample_parts: OoxmlParts,
) -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" '
        f'xmlns:m="{M_NS}" xmlns:r="{R_NS}">'
        "<w:body>"
        "<w:p><w:r><w:t>Normal text</w:t></w:r></w:p>"
        "<w:p><w:r><w:t>SmS–\u00a0Sm</w:t></w:r></w:p>"
        "</w:body></w:document>"
    ).encode()
    report = inspect_ooxml(
        OoxmlParts(
            document_xml=doc_xml,
            content_types_xml=sample_parts.content_types_xml,
            rels_xml=sample_parts.rels_xml,
        ),
        target="nbsp.docx",
        size_bytes=100,
    )
    paras = iter(report.paragraphs)
    p_plain = next(paras)
    p_nbsp = next(paras)
    assert p_plain.segments == ()
    assert p_nbsp.text == "SmS– Sm"
    assert p_nbsp.segments == ("SmS–\u00a0Sm",)

    md = render_inspect_markdown(report)
    assert "segments(1): ['SmS–\\xa0Sm']" in md


def test_replace_substring_in_math_preserves_structure_and_prose() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" '
        f'xmlns:m="{M_NS}" xmlns:r="{R_NS}">'
        "<w:body><w:p>"
        "<w:r><w:t>E text m,1 </w:t></w:r>"
        "<m:oMath>"
        "<m:sSub><m:e><m:r><m:t>T</m:t></m:r></m:e>"
        "<m:sub><m:r><m:t>m</m:t></m:r><m:r><m:t>,1</m:t></m:r></m:sub></m:sSub>"
        "<m:sSup><m:e><m:r><m:t>G</m:t></m:r></m:e>"
        "<m:sup><m:r><m:t>E</m:t></m:r></m:sup></m:sSup>"
        "</m:oMath>"
        "</w:p></w:body></w:document>"
    ).encode()
    doc_root = etree.fromstring(doc_xml)
    p_el = doc_root.find(f".//{{{W_NS}}}p")
    assert p_el is not None

    cnt = apply_substring_replacements(
        p_el,
        (
            SubstringReplacement(
                old="m,1",
                new="пл,1",
                expected_count=1,
                whole_segment=True,
                in_math=True,
            ),
            SubstringReplacement(
                old="E",
                new="изб",
                expected_count=1,
                whole_segment=True,
                in_math=True,
            ),
        ),
        edit_id="E-MATH-1",
        p_idx=0,
    )
    assert cnt == 2
    assert len(p_el.findall(f".//{{{M_NS}}}oMath")) == 1
    prose_t = p_el.find(f"{{{W_NS}}}r/{{{W_NS}}}t")
    assert prose_t is not None
    assert prose_t.text == "E text m,1 "
    math_texts = [el.text or "" for el in p_el.iter(f"{{{M_NS}}}t")]
    assert "".join(math_texts) == "Tпл,1Gизб"

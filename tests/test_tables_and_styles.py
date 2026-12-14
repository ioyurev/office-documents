"""Integration tests for OOXML tables, proofErr spans, and protected deletion."""

from __future__ import annotations

import pytest
from conftest import FIXED_TS
from conftest import make_sample_ooxml_parts as _sample_ooxml_parts
from docx_lib.constants import M_NS, R_NS, W_NS, W
from docx_lib.manifest import parse_manifest_data
from docx_lib.markup import paragraph_text
from docx_lib.models import AnchorMatchError, OoxmlParts, ProtectedNodeError
from docx_lib.patcher import patch_ooxml_parts
from lxml import etree


def test_insert_table_after_with_markup_vmerge_colspan_and_note() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" '
        f'xmlns:m="{M_NS}" xmlns:r="{R_NS}">'
        "<w:body>"
        "<w:p><w:r><w:t>Table 1. Metrics</w:t></w:r></w:p>"
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="1701"/></w:sectPr>'
        "</w:body></w:document>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=base.rels_xml,
        comments_xml=None,
    )
    manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-TBL",
                    "op": "insert_table_after",
                    "match": {"equals": "Table 1. Metrics"},
                    "comment": "Added native table",
                    "table": {
                        "borders": "academic",
                        "headers": ["Sample", {"markup": "R^{2}", "col_span": 2}],
                        "rows": [
                            [
                                {"markup": "A", "v_merge": "restart"},
                                "BG",
                                {"markup": "1,70 × 10^{-2}", "bold": True},
                            ],
                            [
                                {"markup": "", "v_merge": "continue"},
                                "FS",
                                "1,54 × 10^{-2}",
                            ],
                        ],
                        "note": "Note: <b>FS</b> wins.",
                    },
                }
            ],
            "assertions": {"required_substrings": ["Note: FS wins.", "1,70 × 10"]},
        }
    )
    outcome = patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert outcome.tables_inserted == 1
    assert outcome.after_stats.tables == 1
    assert outcome.comments_added == 1
    assert outcome.after_stats.vert_aligns == 3
    assert outcome.after_stats.paragraphs == 1 + 2 + 6 + 1

    v_doc = etree.fromstring(outcome.parts.document_xml)
    tbl = v_doc.find(f".//{W}tbl")
    assert tbl is not None
    tbl_w = tbl.find(f"{W}tblPr/{W}tblW")
    assert tbl_w is not None
    assert tbl_w.get(f"{W}w") == "9355"
    left_border = tbl.find(f"{W}tblPr/{W}tblBorders/{W}left")
    top_border = tbl.find(f"{W}tblPr/{W}tblBorders/{W}top")
    assert left_border is not None
    assert left_border.get(f"{W}val") == "none"
    assert top_border is not None
    assert top_border.get(f"{W}val") == "single"

    rows = tbl.findall(f"{W}tr")
    assert len(rows) == 3
    row_iter = iter(rows)
    r0 = next(row_iter)
    r1 = next(row_iter)
    r2 = next(row_iter)
    assert r0.find(f"{W}trPr/{W}tblHeader") is not None
    assert r1.find(f"{W}trPr/{W}tblHeader") is None
    r0_cells = iter(r0.findall(f"{W}tc"))
    next(r0_cells)
    span_cell_gs = next(r0_cells).find(f"{W}tcPr/{W}gridSpan")
    assert span_cell_gs is not None
    assert span_cell_gs.get(f"{W}val") == "2"

    vmerge_r1 = next(iter(r1.findall(f"{W}tc"))).find(f"{W}tcPr/{W}vMerge")
    vmerge_r2 = next(iter(r2.findall(f"{W}tc"))).find(f"{W}tcPr/{W}vMerge")
    assert vmerge_r1 is not None
    assert vmerge_r1.get(f"{W}val") == "restart"
    assert vmerge_r2 is not None
    assert vmerge_r2.get(f"{W}val") is None

    body_paras = v_doc.findall(f"{W}body/{W}p")
    assert any(paragraph_text(p) == "Note: FS wins." for p in body_paras)


def test_replace_with_table_requires_opt_in_for_drawing_and_protects_omath() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" '
        f'xmlns:m="{M_NS}" xmlns:r="{R_NS}">'
        "<w:body>"
        "<w:p><w:r><w:drawing/></w:r></w:p>"
        "<w:p><m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath></w:p>"
        "</w:body></w:document>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=base.rels_xml,
        comments_xml=None,
    )
    table_payload = {"headers": ["Col1", "Col2"], "rows": [["1", "2"]]}

    no_opt_in = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-NO-OPT",
                    "op": "replace_with_table",
                    "match": {"equals": "", "has_drawing": True},
                    "table": table_payload,
                }
            ]
        }
    )
    with pytest.raises(ProtectedNodeError):
        patch_ooxml_parts(parts, no_opt_in, timestamp_iso=FIXED_TS)

    omath_target = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-MATH",
                    "op": "replace_with_table",
                    "match": {"equals": ""},
                    "allow_drawing_replacement": True,
                    "table": table_payload,
                }
            ]
        }
    )
    with pytest.raises(AnchorMatchError):
        patch_ooxml_parts(parts, omath_target, timestamp_iso=FIXED_TS)

    omath_occ2 = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-MATH-2",
                    "op": "replace_with_table",
                    "match": {"equals": "", "occurrence": 2},
                    "allow_drawing_replacement": True,
                    "table": table_payload,
                }
            ]
        }
    )
    with pytest.raises(ProtectedNodeError):
        patch_ooxml_parts(parts, omath_occ2, timestamp_iso=FIXED_TS)

    allowed = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-OK",
                    "op": "replace_with_table",
                    "match": {"equals": "", "has_drawing": True},
                    "allow_drawing_replacement": True,
                    "table": table_payload,
                }
            ]
        }
    )
    outcome = patch_ooxml_parts(parts, allowed, timestamp_iso=FIXED_TS)
    assert outcome.tables_inserted == 1
    assert outcome.drawings_removed == 1
    assert outcome.deleted == 1
    assert outcome.after_stats.tables == 1
    assert outcome.after_stats.drawings == 0
    assert outcome.after_stats.omath == 1


def test_insert_table_after_multiline_headers_col_widths_and_invalid_align() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" '
        f'xmlns:m="{M_NS}" xmlns:r="{R_NS}">'
        "<w:body>"
        "<w:p><w:r><w:t>Anchor</w:t></w:r></w:p>"
        "</w:body></w:document>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=base.rels_xml,
        comments_xml=None,
    )
    manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-MULTI-HDR",
                    "op": "insert_table_after",
                    "match": {"equals": "Anchor"},
                    "table": {
                        "col_widths_dxa": [1500, 2500],
                        "headers": [
                            [{"markup": "Group", "col_span": 2}],
                            ["Left", "Right"],
                        ],
                        "rows": [
                            [
                                {"markup": "a", "align": "left"},
                                {"markup": "1,0", "align": "right"},
                            ]
                        ],
                    },
                }
            ]
        }
    )
    outcome = patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert outcome.tables_inserted == 1
    assert outcome.after_stats.paragraphs == 1 + 1 + 2 + 2

    v_doc = etree.fromstring(outcome.parts.document_xml)
    tbl = v_doc.find(f".//{W}tbl")
    assert tbl is not None
    tbl_w = tbl.find(f"{W}tblPr/{W}tblW")
    assert tbl_w is not None
    assert tbl_w.get(f"{W}w") == "4000"
    rows = tbl.findall(f"{W}tr")
    assert len(rows) == 3
    row_iter = iter(rows)
    r0 = next(row_iter)
    r1 = next(row_iter)
    r2 = next(row_iter)
    assert r0.find(f"{W}trPr/{W}tblHeader") is not None
    assert r1.find(f"{W}trPr/{W}tblHeader") is not None
    dc_iter = iter(r2.findall(f"{W}tc"))
    dc0 = next(dc_iter)
    dc1 = next(dc_iter)
    assert dc0.find(f"{W}p/{W}pPr/{W}jc").get(f"{W}val") == "left"
    assert dc1.find(f"{W}p/{W}pPr/{W}jc").get(f"{W}val") == "right"

    with pytest.raises(ValueError, match="invalid cell align"):
        parse_manifest_data(
            {
                "edits": [
                    {
                        "id": "E-BAD-ALIGN",
                        "op": "insert_table_after",
                        "match": {"equals": "Anchor"},
                        "table": {
                            "headers": ["A"],
                            "rows": [[{"markup": "x", "align": "justify"}]],
                        },
                    }
                ]
            }
        )


def test_replace_substring_ignores_proof_err_markers() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" '
        f'xmlns:m="{M_NS}" xmlns:r="{R_NS}">'
        "<w:body><w:p>"
        "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>"
        '<w:r><w:t xml:space="preserve"> method </w:t></w:r>'
        '<w:proofErr w:type="spellStart"/>'
        "<w:r><w:t>Trust</w:t></w:r>"
        '<w:proofErr w:type="spellEnd"/>'
        '<w:r><w:t xml:space="preserve"> Region</w:t></w:r>'
        "</w:p></w:body></w:document>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=base.rels_xml,
        comments_xml=None,
    )
    manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-PROOF",
                    "op": "replace_substring",
                    "match": {"contains": ["Trust Region"]},
                    "replacements": [
                        {
                            "old": "method Trust Region",
                            "new": "algorithm TRF",
                            "expected_count": 1,
                        }
                    ],
                }
            ],
            "assertions": {"required_substrings": ["algorithm TRF"]},
        }
    )
    out = patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert out.after_stats.omath == 1


def test_allow_protected_delete_and_comment_removal_without_new_comment() -> None:
    parts = _sample_ooxml_parts()
    add_cmt = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-C1",
                    "op": "comment_only",
                    "match": {"startswith": "Formula paragraph"},
                    "comment": "Remove this formula",
                },
                {
                    "id": "E-C2",
                    "op": "comment_only",
                    "match": {"equals": "Anchor for insertion"},
                    "comment": "Strip me only",
                },
            ]
        }
    )
    with_cmts = patch_ooxml_parts(parts, add_cmt, timestamp_iso=FIXED_TS)

    blocked_del = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-DEL-BLOCK",
                    "op": "delete",
                    "match": {"startswith": "Formula paragraph"},
                }
            ]
        }
    )
    with pytest.raises(ProtectedNodeError):
        patch_ooxml_parts(with_cmts.parts, blocked_del, timestamp_iso=FIXED_TS)

    allowed_del = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-DEL-OK",
                    "op": "delete",
                    "match": {"startswith": "Formula paragraph"},
                    "allow_protected_delete": True,
                    "replace_existing_comments": True,
                },
                {
                    "id": "E-STRIP-CMT",
                    "op": "comment_only",
                    "match": {"equals": "Anchor for insertion"},
                    "replace_existing_comments": True,
                },
            ]
        }
    )
    out = patch_ooxml_parts(with_cmts.parts, allowed_del, timestamp_iso=FIXED_TS)
    assert out.deleted == 1
    assert out.omath_removed == 1
    assert out.after_stats.omath == 0
    assert out.comments_removed == 2
    assert out.comments_added == 0
    assert out.after_stats.comment_starts == 0

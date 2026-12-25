"""Tests for structural OOXML table ops (delete table/row, merge rows, set cell)."""

from __future__ import annotations

from conftest import FIXED_TS, make_sample_ooxml_parts
from docx_lib.constants import M_NS, R_NS, W_NS, W
from docx_lib.manifest import parse_manifest_data
from docx_lib.markup import paragraph_text
from docx_lib.models import OoxmlParts
from docx_lib.patcher import patch_ooxml_parts
from lxml import etree


def _parts_with_two_tables() -> OoxmlParts:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" xmlns:m="{M_NS}" xmlns:r="{R_NS}">'
        "<w:body>"
        "<w:tbl>"
        "<w:tr><w:tc><w:p><w:r><w:t>H1</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>H2</w:t></w:r></w:p></w:tc></w:tr>"
        "<w:tr><w:tc><w:p><w:r><w:t>Intro A</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Old right 1</w:t></w:r></w:p></w:tc></w:tr>"
        "<w:tr><w:tc><w:p><w:r><w:t>Intro B</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Old right 2</w:t></w:r></w:p></w:tc></w:tr>"
        "<w:tr><w:tc><w:p><w:r><w:t>Drop L</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>Drop R</w:t></w:r></w:p></w:tc></w:tr>"
        "</w:tbl>"
        "<w:tbl>"
        "<w:tr><w:tc><w:p><w:r><w:t>Extra tbl</w:t></w:r></w:p></w:tc></w:tr>"
        "</w:tbl>"
        "</w:body></w:document>"
    ).encode()
    base = make_sample_ooxml_parts()
    return OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=base.rels_xml,
    )


def test_merge_delete_row_set_cell_and_delete_table() -> None:
    parts = _parts_with_two_tables()
    manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "T-MERGE",
                    "op": "merge_table_rows",
                    "table_op": {
                        "table_index": 0,
                        "row_index": 1,
                        "merge_row_index": 2,
                        "right_markups": ["Thanks!", "Short <i>note</i>."],
                    },
                },
                {
                    "id": "T-DEL-ROW",
                    "op": "delete_table_row",
                    "table_op": {"table_index": 0, "row_index": 2},
                },
                {
                    "id": "T-SET",
                    "op": "set_table_cell",
                    "table_op": {
                        "table_index": 0,
                        "row_index": 0,
                        "col_index": 1,
                        "cell_markups": ["<b>Reply</b>"],
                    },
                },
                {
                    "id": "T-DEL-TBL",
                    "op": "delete_table",
                    "table_op": {"table_index": 1},
                },
            ]
        }
    )
    out = patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert out.tables_deleted == 1
    assert out.after_stats.tables == 1

    v_doc = etree.fromstring(out.parts.document_xml)
    tbl = v_doc.find(f".//{W}tbl")
    assert tbl is not None
    rows = tbl.findall(f"{W}tr")
    assert len(rows) == 2
    texts = [paragraph_text(p) for p in tbl.iter(f"{W}p")]
    assert texts == ["H1", "Reply", "Intro A", "Intro B", "Thanks!", "Short note."]

"""Unit tests for docx_lib.paragraph_format and docx_lib.styles."""

from __future__ import annotations

from docx_lib.constants import W_NS, W
from docx_lib.models import ParagraphFormatSpec, StyleNormalizationSpec, TabStopSpec
from docx_lib.paragraph_format import (
    apply_paragraph_format,
    format_equation_paragraph_tabs,
    format_ppr_signature,
    format_rpr_signature,
)
from docx_lib.styles import apply_style_normalization, remove_empty_body_paragraphs
from lxml import etree


def test_apply_paragraph_format_signatures_and_tabs() -> None:
    p_xml = (
        f'<w:p xmlns:w="{W_NS}">'
        '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>'
        "<w:r><w:rPr><w:b/></w:rPr><w:t>Item</w:t><w:tab/></w:r>"
        "</w:p>"
    ).encode()
    p_el = etree.fromstring(p_xml)
    apply_paragraph_format(
        p_el,
        ParagraphFormatSpec(
            style="Custom",
            align="both",
            first_line_dxa=709,
            clear_num_pr=True,
            clear_tabs=True,
            clear_run_bold=True,
            font_size_pt=12.0,
            tab_stops=(TabStopSpec(val="right", pos_dxa=9000),),
        ),
    )
    assert p_el.find(f"{W}pPr/{W}numPr") is None
    assert "style=Custom jc=both" in format_ppr_signature(p_el.find(f"{W}pPr"))
    assert "sz=24 flags=-" in format_rpr_signature(p_el.find(f"{W}r/{W}rPr"))


def test_equation_tabs_and_style_normalization_cleanup() -> None:
    doc_xml = (
        f'<w:document xmlns:w="{W_NS}" '
        'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
        "<w:body>"
        "<w:p/>"
        "<w:p><m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath>"
        "<w:r><w:t> (1)</w:t></w:r></w:p>"
        "</w:body></w:document>"
    ).encode()
    doc_root = etree.fromstring(doc_xml)
    removed = remove_empty_body_paragraphs(doc_root)
    assert removed == 1

    eq_p = doc_root.find(f"{W}body/{W}p")
    assert eq_p is not None
    format_equation_paragraph_tabs(eq_p, edit_id="E-1", p_idx=0)
    assert len(eq_p.findall(f".//{W}tab")) == 2

    apply_style_normalization(
        doc_root,
        None,
        StyleNormalizationSpec(use_style_inheritance=True, clear_direct_color=True),
    )
    assert doc_root.find(f".//{W}color") is None

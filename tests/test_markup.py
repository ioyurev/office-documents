"""Unit tests for docx_lib.markup and docx_lib.models."""

from __future__ import annotations

import pytest
from docx_lib import markup
from docx_lib.constants import W_NS
from docx_lib.models import MatchRule, OoxmlParts, RunSegment
from lxml import etree


def test_parse_markup_nested_bold_italic_and_indices() -> None:
    actual = markup.parse_markup("<b>La_{2}O_{3}</b> and <i>S_{r}</i>^{2}")
    expected = (
        RunSegment(text="La", bold=True, italic=False, vert_align=None),
        RunSegment(text="2", bold=True, italic=False, vert_align="subscript"),
        RunSegment(text="O", bold=True, italic=False, vert_align=None),
        RunSegment(text="3", bold=True, italic=False, vert_align="subscript"),
        RunSegment(text=" and ", bold=False, italic=False, vert_align=None),
        RunSegment(text="S", bold=False, italic=True, vert_align=None),
        RunSegment(text="r", bold=False, italic=True, vert_align="subscript"),
        RunSegment(text="2", bold=False, italic=False, vert_align="superscript"),
    )
    assert actual == expected


def test_parse_markup_literal_brace_and_unclosed_tag_errors() -> None:
    literal = markup.parse_markup("set } value")
    assert literal == (
        RunSegment(text="set ", bold=False, italic=False, vert_align=None),
        RunSegment(text="}", bold=False, italic=False, vert_align=None),
        RunSegment(text=" value", bold=False, italic=False, vert_align=None),
    )
    with pytest.raises(ValueError, match="Unclosed markup"):
        markup.parse_markup("La_{2")
    with pytest.raises(ValueError, match="Unmatched </b>"):
        markup.parse_markup("text</b>")


def test_parse_markup_highlight_tags_and_errors() -> None:
    parsed = markup.parse_markup("Keep <hl:cyan><b>[CHECK]</b></hl> clear")
    assert parsed == (
        RunSegment(text="Keep ", bold=False, italic=False, vert_align=None, highlight=None),
        RunSegment(text="[CHECK]", bold=True, italic=False, vert_align=None, highlight="cyan"),
        RunSegment(text=" clear", bold=False, italic=False, vert_align=None, highlight=None),
    )
    with pytest.raises(ValueError, match="Unsupported highlight color"):
        markup.parse_markup("<hl:neon>x</hl>")
    with pytest.raises(ValueError, match="Unmatched </hl>"):
        markup.parse_markup("text</hl>")
    with pytest.raises(ValueError, match="Unclosed markup"):
        markup.parse_markup("<hl:cyan>open")


def test_paragraph_text_sym_decoding_and_stats(sample_parts: OoxmlParts) -> None:
    doc_root = etree.fromstring(sample_parts.document_xml)
    stats = markup.count_stats(doc_root)
    assert stats.paragraphs == 6
    assert stats.omath == 1
    assert stats.hyperlinks == 1

    sym_xml = (
        f'<w:p xmlns:w="{W_NS}"><w:r><w:t>max</w:t>'
        '<w:sym w:font="Symbol" w:char="F07C"/><w:t>FIR</w:t>'
        '<w:sym w:font="Symbol" w:char="F07C"/></w:r></w:p>'
    ).encode()
    sym_p = etree.fromstring(sym_xml)
    assert markup.paragraph_text(sym_p) == "max|FIR|"
    assert markup.match_rule_on_element(MatchRule(startswith="max|FIR|"), sym_p)


def test_build_base_rpr_strips_overrides_and_make_run_expands_tabs() -> None:
    p_xml = (
        f'<w:p xmlns:w="{W_NS}"><w:r><w:rPr><w:b/><w:i/><w:color w:val="FF0000"/>'
        "</w:rPr><w:t>old</w:t></w:r></w:p>"
    ).encode()
    p_el = etree.fromstring(p_xml)
    base_rpr = markup.build_base_rpr(p_el)
    assert len(base_rpr) == 0

    run = markup.make_run(
        RunSegment(text="\tA\t(1)", bold=False, italic=True, vert_align=None),
        base_rpr,
    )
    assert len(run.findall(f"{{{W_NS}}}tab")) == 2
    assert run.find(f"{{{W_NS}}}rPr/{{{W_NS}}}i") is not None

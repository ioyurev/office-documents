"""Integration tests for style normalization, inheritance, renaming, and equation tabs."""

from __future__ import annotations

from conftest import FIXED_TS
from conftest import make_sample_ooxml_parts as _sample_ooxml_parts
from docx_lib.constants import M_NS, R_NS, W_NS, M, W
from docx_lib.inspector import inspect_ooxml
from docx_lib.manifest import parse_manifest_data
from docx_lib.models import OoxmlParts
from docx_lib.patcher import patch_ooxml_parts
from lxml import etree


def test_deterministic_base_rpr_style_overrides_and_substring_rpr_flags() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" '
        f'xmlns:m="{M_NS}" xmlns:r="{R_NS}">'
        "<w:body>"
        "<w:p>"
        "<w:r><w:rPr><w:i/></w:rPr><w:t>G</w:t></w:r>"
        "<w:r><w:t> is the excess Gibbs energy of the ternary melt.</w:t></w:r>"
        "</w:p>"
        "<w:p>"
        "<w:r><w:t>data</w:t></w:r>"
        '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>[1–3]</w:t></w:r>'
        "</w:p>"
        '<w:p><w:pPr><w:pStyle w:val="ad"/></w:pPr>'
        "<w:r><w:rPr><w:b/></w:rPr><w:t>Рис. 1. Зависимость энергии.</w:t></w:r>"
        "</w:p>"
        '<w:p><w:pPr><w:pStyle w:val="af4"/></w:pPr>'
        "<w:r><w:t>Author biography paragraph</w:t></w:r>"
        "</w:p>"
        "</w:body></w:document>"
    ).encode()
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:styles xmlns:w="{W_NS}">'
        "<w:docDefaults>"
        '<w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi"/>'
        '<w:sz w:val="22"/></w:rPr></w:rPrDefault>'
        "<w:pPrDefault><w:pPr/></w:pPrDefault>"
        "</w:docDefaults>"
        '<w:style w:type="paragraph" w:styleId="a"><w:name w:val="Normal"/>'
        '<w:rPr><w:sz w:val="28"/></w:rPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="ad"><w:name w:val="caption"/>'
        "<w:rPr><w:b/></w:rPr></w:style>"
        "</w:styles>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=base.rels_xml,
        comments_xml=None,
        styles_xml=styles_xml,
    )

    manifest = parse_manifest_data(
        {
            "style_normalization": {
                "font_name": "Times New Roman",
                "body_font_size_pt": 12.0,
                "body_line_dxa": 360,
                "style_overrides": {
                    "ad": {
                        "align": "both",
                        "first_line_dxa": 0,
                        "clear_run_bold": True,
                    }
                },
            },
            "edits": [
                {
                    "id": "E-DOM",
                    "op": "replace",
                    "match": {"startswith": "G is the excess"},
                    "markup": "Replaced body paragraph without accidental italic.",
                },
                {
                    "id": "E-CIT",
                    "op": "replace_substring",
                    "match": {"startswith": "data[1–3]"},
                    "replacements": [
                        {
                            "old": "[1–3]",
                            "new": " [1–3]",
                            "expected_count": 1,
                            "clear_vert_align": True,
                        }
                    ],
                },
                {
                    "id": "E-CAP",
                    "op": "replace_substring",
                    "match": {"startswith": "Рис. 1."},
                    "p_format": {"first_line_dxa": 0, "clear_run_bold": True},
                    "replacements": [
                        {
                            "old": "Рис. 1.",
                            "new": "Рис. 1.",
                            "expected_count": 1,
                            "set_bold": True,
                        }
                    ],
                },
                {
                    "id": "E-BIO",
                    "op": "format_only",
                    "match": {"equals": "Author biography paragraph"},
                    "p_format": {
                        "style": "none",
                        "align": "both",
                        "first_line_dxa": 709,
                    },
                },
            ],
            "assertions": {
                "required_substrings": ["data [1–3]"],
            },
        }
    )
    outcome = patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    inspected = inspect_ooxml(outcome.parts, target="test.docx", size_bytes=100)
    assert len(inspected.superscript_citations) == 0
    assert inspected.inline_citations_count == 1
    assert "font=Times New Roman sz=24" in inspected.doc_defaults_rpr

    paras = list(inspected.paragraphs)
    p_dom = next(p for p in paras if p.text.startswith("Replaced body"))
    assert all("flags=-" in rsig for rsig in p_dom.rpr_sigs)

    p_cap = next(p for p in paras if p.text.startswith("Рис. 1."))
    assert len(p_cap.rpr_sigs) == 2
    assert any("flags=B" in rsig for rsig in p_cap.rpr_sigs)
    assert any("flags=-" in rsig for rsig in p_cap.rpr_sigs)

    p_bio = next(p for p in paras if p.text == "Author biography paragraph")
    assert p_bio.style is None
    assert "first=709" in p_bio.ppr_sig


def test_style_inheritance_custom_style_and_override_cleanup() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" '
        f'xmlns:m="{M_NS}" xmlns:r="{R_NS}">'
        "<w:body>"
        "<w:p>"
        '<w:pPr><w:jc w:val="center"/><w:ind w:firstLine="709"/></w:pPr>'
        '<w:r><w:rPr><w:color w:val="00B0F0"/><w:sz w:val="28"/>'
        '<w:highlight w:val="yellow"/></w:rPr><w:t>1. INTRO</w:t></w:r>'
        "</w:p>"
        "<w:p>"
        '<w:pPr><w:rPr><w:color w:val="0F1115"/><w:highlight w:val="yellow"/>'
        '<w:sz w:val="28"/></w:rPr></w:pPr>'
        '<w:r><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/>'
        '<w:color w:val="0F1115"/><w:highlight w:val="white"/></w:rPr>'
        "<w:t>D</w:t></w:r>"
        '<w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>'
        '<w:sz w:val="28"/><w:color w:val="0F1115"/></w:rPr>'
        "<w:t> unchanged body</w:t></w:r>"
        "</w:p>"
        "<w:p>"
        '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>'
        "<w:r><w:t>Ref item</w:t></w:r>"
        "</w:p>"
        "<w:p>"
        '<w:r><w:rPr><w:color w:val="C00000"/><w:highlight w:val="yellow"/></w:rPr>'
        "<w:t>Funding placeholder</w:t></w:r>"
        "</w:p>"
        "</w:body></w:document>"
    ).encode()
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:styles xmlns:w="{W_NS}">'
        "<w:docDefaults>"
        '<w:rPrDefault><w:rPr><w:sz w:val="22"/></w:rPr></w:rPrDefault>'
        "<w:pPrDefault><w:pPr/></w:pPrDefault>"
        "</w:docDefaults>"
        '<w:style w:type="paragraph" w:styleId="a"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:styleId="10"><w:name w:val="heading 1"/>'
        '<w:rPr><w:color w:val="2F5496"/></w:rPr></w:style>'
        "</w:styles>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=base.rels_xml,
        comments_xml=None,
        styles_xml=styles_xml,
    )

    manifest = parse_manifest_data(
        {
            "style_normalization": {
                "font_name": "Times New Roman",
                "body_font_size_pt": 12.0,
                "clear_direct_color": True,
                "clear_direct_highlight": True,
                "use_style_inheritance": True,
                "style_overrides": {
                    "10": {
                        "align": "left",
                        "first_line_dxa": 0,
                        "space_before_dxa": 240,
                        "space_after_dxa": 120,
                        "set_bold": True,
                        "keep_next": True,
                        "font_size_pt": 12.0,
                    },
                    "JACReference": {
                        "display_name": "JAC Reference",
                        "based_on": "a",
                        "align": "both",
                        "left_dxa": 482,
                        "hanging_dxa": 482,
                        "space_after_dxa": 80,
                        "line_dxa": 360,
                    },
                },
            },
            "edits": [
                {
                    "id": "E-H1",
                    "op": "replace",
                    "match": {"equals": "1. INTRO"},
                    "markup": "1. Introduction",
                    "p_format": {"style": "10", "clear_direct_ppr": True},
                },
                {
                    "id": "E-REF",
                    "op": "replace",
                    "match": {"equals": "Ref item"},
                    "markup": "[1] Author, Title, J. 1 (2026) 1–5.",
                    "p_format": {
                        "style": "JACReference",
                        "clear_direct_ppr": True,
                        "clear_num_pr": True,
                    },
                },
                {
                    "id": "E-FUND",
                    "op": "replace",
                    "match": {"equals": "Funding placeholder"},
                    "markup": "Supported by <hl:cyan>[CONFIRM FEWZ]</hl>.",
                },
            ],
        }
    )

    outcome = patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert outcome.parts.styles_xml is not None
    v_styles = etree.fromstring(outcome.parts.styles_xml)
    h1_style = next(st for st in v_styles.findall(f"{W}style") if st.get(f"{W}styleId") == "10")
    assert h1_style.find(f"{W}rPr/{W}color") is None
    assert h1_style.find(f"{W}rPr/{W}b") is not None
    assert h1_style.find(f"{W}pPr/{W}keepNext") is not None

    ref_style = next(
        st for st in v_styles.findall(f"{W}style") if st.get(f"{W}styleId") == "JACReference"
    )
    assert ref_style.find(f"{W}name").get(f"{W}val") == "JAC Reference"
    assert ref_style.find(f"{W}basedOn").get(f"{W}val") == "a"
    assert ref_style.find(f"{W}qFormat") is not None

    v_doc = etree.fromstring(outcome.parts.document_xml)
    assert v_doc.find(f".//{W}color") is None
    assert v_doc.find(f".//{W}numPr") is None

    hl_nodes = list(v_doc.iter(f"{W}highlight"))
    assert len(hl_nodes) == 1
    assert next(iter(hl_nodes)).get(f"{W}val") == "cyan"

    body_paras = v_doc.findall(f"{W}body/{W}p")
    p_iter = iter(body_paras)
    p_h1 = next(p_iter)
    p_unchanged = next(p_iter)
    p_ref = next(p_iter)
    assert p_h1.find(f"{W}pPr/{W}pStyle").get(f"{W}val") == "10"
    assert p_h1.find(f"{W}pPr/{W}jc") is None
    assert p_h1.find(f"{W}pPr/{W}ind") is None
    assert p_ref.find(f"{W}pPr/{W}pStyle").get(f"{W}val") == "JACReference"

    assert p_unchanged.find(f"{W}pPr/{W}rPr") is None
    sym_run_iter = iter(p_unchanged.findall(f"{W}r"))
    r_sym = next(sym_run_iter)
    r_plain = next(sym_run_iter)
    assert r_sym.find(f"{W}rPr/{W}rFonts").get(f"{W}ascii") == "Symbol"
    assert r_plain.find(f"{W}rPr") is None


def test_clear_caps_keep_lines_and_strip_non_math_rfonts() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" '
        f'xmlns:m="{M_NS}" xmlns:r="{R_NS}">'
        "<w:body>"
        '<w:p><w:pPr><w:pStyle w:val="afff2"/></w:pPr>'
        "<w:r><w:t>Title La2O3</w:t></w:r></w:p>"
        "<w:p>"
        '<w:r><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr>'
        "<w:t>Unicode ΔE text</w:t></w:r>"
        '<w:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/>'
        '<w:shd w:val="clear" w:color="auto" w:fill="F7F7F7"/></w:rPr>'
        "<w:t> and more</w:t></w:r>"
        '<w:r><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr>'
        '<w:sym w:font="Symbol" w:char="F07C"/></w:r>'
        "</w:p>"
        "<w:p>"
        '<w:r><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr>'
        "<w:t>Old symbol para</w:t></w:r>"
        "</w:p>"
        "</w:body></w:document>"
    ).encode()
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:styles xmlns:w="{W_NS}">'
        "<w:docDefaults><w:rPrDefault><w:rPr/></w:rPrDefault>"
        "<w:pPrDefault><w:pPr/></w:pPrDefault></w:docDefaults>"
        '<w:style w:type="paragraph" w:styleId="a"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:styleId="afff2"><w:name w:val="Title"/>'
        "<w:rPr><w:caps/></w:rPr></w:style>"
        '<w:style w:type="character" w:styleId="afff3"><w:name w:val="Title Char"/>'
        "<w:rPr><w:caps/></w:rPr></w:style>"
        "</w:styles>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=base.rels_xml,
        comments_xml=None,
        styles_xml=styles_xml,
    )
    manifest = parse_manifest_data(
        {
            "style_normalization": {
                "font_name": "Times New Roman",
                "clear_direct_shading": True,
                "use_style_inheritance": True,
                "strip_non_math_rfonts": True,
                "style_overrides": {
                    "afff2": {"clear_caps": True, "keep_lines": True, "keep_next": True},
                    "afff3": {"clear_caps": True},
                },
            },
            "edits": [
                {
                    "id": "E-REP-SYM",
                    "op": "replace",
                    "match": {"equals": "Old symbol para"},
                    "markup": "Clean replaced para",
                }
            ],
        }
    )
    outcome = patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert outcome.parts.styles_xml is not None
    v_styles = etree.fromstring(outcome.parts.styles_xml)
    assert v_styles.find(f".//{W}caps") is None
    st_afff3 = next(st for st in v_styles.findall(f"{W}style") if st.get(f"{W}styleId") == "afff3")
    assert st_afff3.find(f"{W}pPr") is None
    st_afff2 = next(st for st in v_styles.findall(f"{W}style") if st.get(f"{W}styleId") == "afff2")
    assert st_afff2.find(f"{W}pPr/{W}keepLines") is not None

    v_doc = etree.fromstring(outcome.parts.document_xml)
    paras = v_doc.findall(f"{W}body/{W}p")
    p_iter = iter(paras)
    next(p_iter)
    p_mixed = next(p_iter)
    p_rep = next(p_iter)
    r_iter = iter(p_mixed.findall(f"{W}r"))
    r_unicode = next(r_iter)
    r_cambria = next(r_iter)
    r_sym_el = next(r_iter)
    assert r_unicode.find(f"{W}rPr") is None
    assert r_cambria.find(f"{W}rPr") is None
    assert r_sym_el.find(f"{W}rPr/{W}rFonts").get(f"{W}ascii") == "Symbol"
    assert p_rep.find(f".//{W}rFonts") is None
    assert v_doc.find(f".//{W}shd") is None


def test_rename_styles_updates_display_name_and_clear_tabs() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" '
        f'xmlns:m="{M_NS}" xmlns:r="{R_NS}">'
        "<w:body>"
        '<w:p><w:pPr><w:pStyle w:val="JACOld"/>'
        '<w:tabs><w:tab w:val="right" w:pos="9000"/></w:tabs></w:pPr>'
        "<w:r><w:t>Eq</w:t><w:tab/><w:t>(1)</w:t></w:r></w:p>"
        "</w:body></w:document>"
    ).encode()
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:styles xmlns:w="{W_NS}">'
        "<w:docDefaults><w:rPrDefault><w:rPr/></w:rPrDefault>"
        "<w:pPrDefault><w:pPr/></w:pPrDefault></w:docDefaults>"
        '<w:style w:type="paragraph" w:styleId="a"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:customStyle="1" w:styleId="JACOld">'
        '<w:name w:val="JAC Old"/><w:basedOn w:val="a"/></w:style>'
        '<w:style w:type="paragraph" w:customStyle="1" w:styleId="JACChild">'
        '<w:name w:val="JAC Child"/><w:basedOn w:val="JACOld"/></w:style>'
        "</w:styles>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=base.rels_xml,
        comments_xml=None,
        styles_xml=styles_xml,
    )
    manifest = parse_manifest_data(
        {
            "style_normalization": {
                "rename_styles": {"JACOld": "CleanStyle"},
                "style_overrides": {
                    "CleanStyle": {"display_name": "Clean Style", "align": "center"}
                },
            },
            "edits": [
                {
                    "id": "E-EQ",
                    "op": "replace_substring",
                    "match": {"startswith": "Eq"},
                    "replacements": [{"old": "(1)", "new": "", "expected_count": 1}],
                    "p_format": {"style": "CleanStyle", "clear_tabs": True},
                }
            ],
        }
    )
    outcome = patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert outcome.parts.styles_xml is not None
    v_styles = etree.fromstring(outcome.parts.styles_xml)
    sids = {st.get(f"{W}styleId") for st in v_styles.findall(f"{W}style")}
    assert "JACOld" not in sids
    assert "CleanStyle" in sids
    clean_st = next(
        st for st in v_styles.findall(f"{W}style") if st.get(f"{W}styleId") == "CleanStyle"
    )
    assert clean_st.find(f"{W}name").get(f"{W}val") == "Clean Style"
    child_st = next(
        st for st in v_styles.findall(f"{W}style") if st.get(f"{W}styleId") == "JACChild"
    )
    assert child_st.find(f"{W}basedOn").get(f"{W}val") == "CleanStyle"

    v_doc = etree.fromstring(outcome.parts.document_xml)
    p_el = v_doc.find(f"{W}body/{W}p")
    assert p_el is not None
    assert p_el.find(f"{W}pPr/{W}pStyle").get(f"{W}val") == "CleanStyle"
    assert p_el.find(f".//{W}tab") is None
    assert p_el.find(f"{W}pPr/{W}tabs") is None


def test_equation_tab_stops_and_markup_tabs() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" '
        f'xmlns:m="{M_NS}" xmlns:r="{R_NS}">'
        "<w:body>"
        "<w:p>"
        f'<w:pPr><w:pStyle w:val="Equation"/></w:pPr>'
        "<m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath>"
        '<w:r><w:t xml:space="preserve"> </w:t></w:r>'
        "<w:r><w:tab/><w:tab/><w:t>(5),</w:t></w:r>"
        "</w:p>"
        "<w:p><w:r><w:t>FIR = 8.32 (2)</w:t></w:r></w:p>"
        "</w:body></w:document>"
    ).encode()
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:styles xmlns:w="{W_NS}">'
        "<w:docDefaults><w:rPrDefault><w:rPr/></w:rPrDefault>"
        "<w:pPrDefault><w:pPr/></w:pPrDefault></w:docDefaults>"
        '<w:style w:type="paragraph" w:styleId="a"><w:name w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Equation">'
        '<w:name w:val="Equation"/></w:style>'
        "</w:styles>"
    ).encode()
    base = _sample_ooxml_parts()
    parts = OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base.content_types_xml,
        rels_xml=base.rels_xml,
        comments_xml=None,
        styles_xml=styles_xml,
    )
    manifest = parse_manifest_data(
        {
            "style_normalization": {
                "style_overrides": {
                    "Equation": {
                        "align": "left",
                        "first_line_dxa": 0,
                        "tab_stops": [
                            {"val": "center", "pos_dxa": 4819},
                            {"val": "right", "pos_dxa": 9638},
                        ],
                    }
                }
            },
            "edits": [
                {
                    "id": "E-EQ5",
                    "op": "format_only",
                    "match": {"equals": "(5),"},
                    "p_format": {"style": "Equation", "clear_direct_ppr": True},
                    "center_tab_equation": True,
                },
                {
                    "id": "E-EQ2",
                    "op": "replace",
                    "match": {"equals": "FIR = 8.32 (2)"},
                    "markup": "\tFIR = 8.32 exp(−898 / <i>T</i>)\t(2)",
                    "p_format": {"style": "Equation", "clear_direct_ppr": True},
                },
            ],
        }
    )
    outcome = patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert outcome.parts.styles_xml is not None
    v_styles = etree.fromstring(outcome.parts.styles_xml)
    eq_st = next(st for st in v_styles.findall(f"{W}style") if st.get(f"{W}styleId") == "Equation")
    tabs = eq_st.findall(f"{W}pPr/{W}tabs/{W}tab")
    assert len(tabs) == 2
    t_iter = iter(tabs)
    t_center = next(t_iter)
    t_right = next(t_iter)
    assert t_center.get(f"{W}val") == "center"
    assert t_center.get(f"{W}pos") == "4819"
    assert t_right.get(f"{W}val") == "right"
    assert t_right.get(f"{W}pos") == "9638"

    v_doc = etree.fromstring(outcome.parts.document_xml)
    p_iter = iter(v_doc.findall(f"{W}body/{W}p"))
    p_eq5 = next(p_iter)
    p_eq2 = next(p_iter)
    assert len(p_eq5.findall(f".//{W}tab")) == 2
    assert p_eq5.find(f".//{M}oMath") is not None
    assert "".join(t.text or "" for t in p_eq5.findall(f".//{W}t")) == "(5),"
    assert len(p_eq2.findall(f".//{W}tab")) == 2
    assert p_eq2.find(f".//{W}i") is not None


def test_remove_empty_paragraphs_and_keep_tables_together() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" '
        f'xmlns:m="{M_NS}" xmlns:r="{R_NS}">'
        "<w:body>"
        "<w:p/>"
        "<w:p><w:r><w:t>   \t  </w:t></w:r></w:p>"
        "<w:p><w:r><w:drawing/></w:r></w:p>"
        "<w:p><w:r><w:t>Caption</w:t></w:r></w:p>"
        "<w:tbl>"
        "<w:tr><w:tc><w:p><w:r><w:t>R1</w:t></w:r></w:p></w:tc></w:tr>"
        "<w:tr><w:tc><w:p><w:r><w:t>R2</w:t></w:r></w:p></w:tc></w:tr>"
        "</w:tbl>"
        "<w:p><w:pPr><w:sectPr/></w:pPr></w:p>"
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
            "style_normalization": {
                "remove_empty_paragraphs": True,
                "keep_tables_together": True,
            },
            "edits": [],
        }
    )
    outcome = patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert outcome.deleted == 2
    assert outcome.after_stats.drawings == 1
    assert outcome.after_stats.paragraphs == outcome.before_stats.paragraphs - 2

    v_doc = etree.fromstring(outcome.parts.document_xml)
    tbl = v_doc.find(f".//{W}tbl")
    assert tbl is not None
    tr_iter = iter(tbl.findall(f"{W}tr"))
    tr0 = next(tr_iter)
    tr1 = next(tr_iter)
    assert tr0.find(f"{W}trPr/{W}cantSplit") is not None
    assert tr1.find(f"{W}trPr/{W}cantSplit") is not None
    assert tr0.find(f".//{W}pPr/{W}keepNext") is not None
    assert tr1.find(f".//{W}pPr/{W}keepNext") is None

"""OOXML paragraph/run signatures, formatting overrides, and equation tabs."""

from __future__ import annotations

import re
from typing import TYPE_CHECKING

from lxml import etree

from docx_lib.constants import PRESERVED_MATH_FONTS, M, W
from docx_lib.fields import has_vanish_flag
from docx_lib.models import AnchorMatchError, DocxPatchError

if TYPE_CHECKING:
    from docx_lib.models import ParagraphFormatSpec


def _is_flag_enabled(rpr: etree._Element, tag_name: str) -> bool:
    el = rpr.find(f"{W}{tag_name}")
    if el is None:
        return False
    val = el.get(f"{W}val")
    return val not in ("0", "false", "none")


def format_ppr_signature(ppr: etree._Element | None) -> str:
    """Format a compact diagnostic signature of paragraph properties."""
    if ppr is None:
        return "pPr=NONE"
    st = ppr.find(f"{W}pStyle")
    jc = ppr.find(f"{W}jc")
    sp = ppr.find(f"{W}spacing")
    ind = ppr.find(f"{W}ind")
    parts = [
        f"style={st.get(f'{W}val') if st is not None else 'none'}",
        f"jc={jc.get(f'{W}val') if jc is not None else 'inh'}",
    ]
    if sp is not None:
        parts.append(
            f"sp(bef={sp.get(f'{W}before')},aft={sp.get(f'{W}after')},line={sp.get(f'{W}line')})"
        )
    else:
        parts.append("sp=inh")
    if ind is not None:
        parts.append(
            f"ind(L={ind.get(f'{W}left')},first={ind.get(f'{W}firstLine')},"
            f"hang={ind.get(f'{W}hanging')})"
        )
    else:
        parts.append("ind=inh")
    return " ".join(parts)


def format_rpr_signature(rpr: etree._Element | None) -> str:
    """Format a compact diagnostic signature of run properties."""
    if rpr is None:
        return "rPr=NONE"
    rf = rpr.find(f"{W}rFonts")
    sz = rpr.find(f"{W}sz")
    va = rpr.find(f"{W}vertAlign")
    col = rpr.find(f"{W}color")
    font_str = (
        rf.get(f"{W}ascii") or rf.get(f"{W}hAnsi") or rf.get(f"{W}asciiTheme") or "noFontAttr"
        if rf is not None
        else "inhFont"
    )
    sz_str = sz.get(f"{W}val") if sz is not None else "inhSz"
    va_str = va.get(f"{W}val") if va is not None else "-"
    col_str = col.get(f"{W}val") if col is not None else "-"
    flags = (
        ("B" if _is_flag_enabled(rpr, "b") else "")
        + ("I" if _is_flag_enabled(rpr, "i") else "")
        + ("U" if _is_flag_enabled(rpr, "u") else "")
        + ("V" if has_vanish_flag(rpr) else "")
    ) or "-"
    return f"font={font_str} sz={sz_str} flags={flags} va={va_str} col={col_str}"


def ensure_ppr(p: etree._Element) -> etree._Element:
    """Return existing <w:pPr> or insert a new one as the first child of <w:p>."""
    ppr = p.find(f"{W}pPr")
    if ppr is None:
        ppr = etree.Element(f"{W}pPr")
        p.insert(0, ppr)
    return ppr


def set_rfonts(rpr: etree._Element, font_name: str) -> None:
    """Set explicit font attributes on <w:rPr> unless a preserved math font is active."""
    rf = rpr.find(f"{W}rFonts")
    if rf is not None:
        if rf.get(f"{W}ascii") in PRESERVED_MATH_FONTS:
            return
    else:
        rf = etree.SubElement(rpr, f"{W}rFonts")
    for attr in ("asciiTheme", "hAnsiTheme", "cstheme", "eastAsiaTheme"):
        if rf.get(f"{W}{attr}") is not None:
            del rf.attrib[f"{W}{attr}"]
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        rf.set(f"{W}{attr}", font_name)


def set_run_size_hp(rpr: etree._Element, sz_hp: str) -> None:
    """Set <w:sz> and <w:szCs> in half-points on <w:rPr>."""
    for tag in ("sz", "szCs"):
        el = rpr.find(f"{W}{tag}")
        if el is None:
            el = etree.SubElement(rpr, f"{W}{tag}")
        el.set(f"{W}val", sz_hp)


def set_bool_rpr_flag(
    rpr: etree._Element,
    tags: tuple[str, ...],
    *,
    enabled: bool,
) -> None:
    """Enable or strip boolean <w:rPr> toggle elements such as b/bCs or i/iCs."""
    for tag in tags:
        for el in list(rpr.findall(f"{W}{tag}")):
            rpr.remove(el)
        if enabled:
            etree.SubElement(rpr, f"{W}{tag}")


def _apply_ind_attrs(ppr: etree._Element, fmt: ParagraphFormatSpec) -> None:
    if fmt.first_line_dxa is None and fmt.left_dxa is None and fmt.hanging_dxa is None:
        return
    ind_el = ppr.find(f"{W}ind")
    if ind_el is None:
        ind_el = etree.SubElement(ppr, f"{W}ind")
    if fmt.left_dxa is not None:
        ind_el.set(f"{W}left", str(fmt.left_dxa))
    if fmt.first_line_dxa is not None:
        ind_el.set(f"{W}firstLine", str(fmt.first_line_dxa))
        if fmt.hanging_dxa is None and ind_el.get(f"{W}hanging") is not None:
            del ind_el.attrib[f"{W}hanging"]
    if fmt.hanging_dxa is not None:
        ind_el.set(f"{W}hanging", str(fmt.hanging_dxa))
        if fmt.first_line_dxa is None and ind_el.get(f"{W}firstLine") is not None:
            del ind_el.attrib[f"{W}firstLine"]


def _apply_spacing_attrs(ppr: etree._Element, fmt: ParagraphFormatSpec) -> None:
    if fmt.space_before_dxa is None and fmt.space_after_dxa is None and fmt.line_dxa is None:
        return
    sp_el = ppr.find(f"{W}spacing")
    if sp_el is None:
        sp_el = etree.SubElement(ppr, f"{W}spacing")
    if fmt.space_before_dxa is not None:
        sp_el.set(f"{W}before", str(fmt.space_before_dxa))
    if fmt.space_after_dxa is not None:
        sp_el.set(f"{W}after", str(fmt.space_after_dxa))
    if fmt.line_dxa is not None:
        sp_el.set(f"{W}line", str(fmt.line_dxa))
        sp_el.set(f"{W}lineRule", "auto")


def apply_ppr_box_format(ppr: etree._Element, fmt: ParagraphFormatSpec) -> None:
    """Apply alignment, indentation, spacing, keep flags, and tab stops to <w:pPr>."""
    if fmt.align is not None:
        jc_el = ppr.find(f"{W}jc")
        if jc_el is None:
            jc_el = etree.SubElement(ppr, f"{W}jc")
        jc_el.set(f"{W}val", fmt.align)
    _apply_ind_attrs(ppr, fmt)
    _apply_spacing_attrs(ppr, fmt)
    if fmt.keep_next and ppr.find(f"{W}keepNext") is None:
        etree.SubElement(ppr, f"{W}keepNext")
    if fmt.keep_lines and ppr.find(f"{W}keepLines") is None:
        etree.SubElement(ppr, f"{W}keepLines")
    if fmt.tab_stops:
        for el in list(ppr.findall(f"{W}tabs")):
            ppr.remove(el)
        tabs_el = etree.SubElement(ppr, f"{W}tabs")
        for ts in fmt.tab_stops:
            tab_el = etree.SubElement(tabs_el, f"{W}tab")
            tab_el.set(f"{W}val", ts.val)
            tab_el.set(f"{W}pos", str(ts.pos_dxa))


def _clear_paragraph_tabs(p: etree._Element, ppr: etree._Element) -> None:
    for el in list(ppr.findall(f"{W}tabs")):
        ppr.remove(el)
    for run in p.findall(f"{W}r"):
        for tab_el in list(run.findall(f"{W}tab")):
            run.remove(tab_el)


def _apply_paragraph_pstyle(ppr: etree._Element, style_id: str) -> None:
    st_el = ppr.find(f"{W}pStyle")
    if style_id in ("", "none"):
        if st_el is not None:
            ppr.remove(st_el)
        return
    if st_el is None:
        st_el = etree.SubElement(ppr, f"{W}pStyle")
    st_el.set(f"{W}val", style_id)


def _apply_single_run_format(
    run: etree._Element,
    fmt: ParagraphFormatSpec,
    sz_hp: str | None,
) -> None:
    rpr = run.find(f"{W}rPr")
    if rpr is None:
        if sz_hp is None and fmt.set_bold is None and fmt.set_italic is None:
            return
        rpr = etree.Element(f"{W}rPr")
        run.insert(0, rpr)
    if fmt.clear_run_bold:
        set_bool_rpr_flag(rpr, ("b", "bCs"), enabled=False)
    elif fmt.set_bold is not None:
        set_bool_rpr_flag(rpr, ("b", "bCs"), enabled=fmt.set_bold)
    if fmt.clear_run_italic:
        set_bool_rpr_flag(rpr, ("i", "iCs"), enabled=False)
    elif fmt.set_italic is not None:
        set_bool_rpr_flag(rpr, ("i", "iCs"), enabled=fmt.set_italic)
    if sz_hp is not None:
        set_run_size_hp(rpr, sz_hp)


def _apply_runs_format(p: etree._Element, fmt: ParagraphFormatSpec) -> None:
    needs_run_pass = (
        fmt.clear_run_bold
        or fmt.clear_run_italic
        or fmt.set_bold is not None
        or fmt.set_italic is not None
        or fmt.font_size_pt is not None
    )
    if not needs_run_pass:
        return
    sz_hp = str(round(fmt.font_size_pt * 2)) if fmt.font_size_pt is not None else None
    for run in p.iter(f"{W}r"):
        if any(anc.tag == f"{M}oMath" for anc in run.iterancestors()):
            continue
        _apply_single_run_format(run, fmt, sz_hp)


def apply_paragraph_format(p: etree._Element, fmt: ParagraphFormatSpec) -> None:
    """Apply paragraph-level and run-level formatting directives to a paragraph."""
    ppr = ensure_ppr(p)
    if fmt.clear_direct_ppr:
        for tag in ("jc", "spacing", "ind", "keepNext", "keepLines", "tabs"):
            for el in list(ppr.findall(f"{W}{tag}")):
                ppr.remove(el)
    if fmt.clear_num_pr:
        for el in list(ppr.findall(f"{W}numPr")):
            ppr.remove(el)
    if fmt.clear_tabs:
        _clear_paragraph_tabs(p, ppr)
    if fmt.style is not None:
        _apply_paragraph_pstyle(ppr, fmt.style)
    apply_ppr_box_format(ppr, fmt)
    _apply_runs_format(p, fmt)


def format_equation_paragraph_tabs(
    p: etree._Element,
    *,
    edit_id: str,
    p_idx: int,
) -> None:
    """Wrap an <m:oMath> paragraph with leading and trailing tab-aligned number."""
    omaths = [ch for ch in list(p) if ch.tag in (f"{M}oMath", f"{M}oMathPara")]
    if not omaths:
        raise AnchorMatchError(
            f"Edit {edit_id} @ p#{p_idx}: center_tab_equation requires at least 1 "
            "direct <m:oMath> or <m:oMathPara> child."
        )
    children = list(p)
    first_omath = next(iter(omaths))
    last_omath = next(reversed(omaths))
    first_idx = children.index(first_omath)
    last_idx = children.index(last_omath)

    leading_runs = [ch for ch in children[:first_idx] if ch.tag == f"{W}r"]
    for lr in leading_runs:
        txt = "".join(t.text or "" for t in lr.findall(f"{W}t")).strip()
        if txt:
            raise DocxPatchError(
                f"Edit {edit_id} @ p#{p_idx}: unexpected non-empty leading run {txt!r} "
                "before equation."
            )
        p.remove(lr)

    trailing_runs = [ch for ch in children[last_idx + 1 :] if ch.tag == f"{W}r"]
    tail_text = "".join(t.text or "" for tr in trailing_runs for t in tr.findall(f"{W}t"))
    num_match = re.match(r"^\s*(\(\d+\)\s*[.,;:]?)\s*$", tail_text)
    if num_match is None:
        raise DocxPatchError(
            f"Edit {edit_id} @ p#{p_idx}: trailing equation number not matched in {tail_text!r}."
        )
    eq_num = num_match.group(1)
    for tr in trailing_runs:
        p.remove(tr)

    lead_tab_run = etree.Element(f"{W}r")
    etree.SubElement(lead_tab_run, f"{W}tab")
    insert_pos = 1 if p.find(f"{W}pPr") is not None else 0
    p.insert(insert_pos, lead_tab_run)

    tail_tab_run = etree.SubElement(p, f"{W}r")
    etree.SubElement(tail_tab_run, f"{W}tab")
    t_el = etree.SubElement(tail_tab_run, f"{W}t")
    t_el.text = eq_num

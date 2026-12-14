"""OOXML paragraph formatting, style normalization, and equation tab alignment."""

from __future__ import annotations

from dataclasses import dataclass
from typing import TYPE_CHECKING

from lxml import etree

from docx_lib.constants import (
    PRESERVED_MATH_FONTS,
    SYMBOL_PUA_MAX,
    SYMBOL_PUA_OFFSET,
    M,
    W,
)
from docx_lib.markup import (
    has_protected_nodes,
    normalize_text,
    paragraph_text,
)
from docx_lib.models import DocxPatchError, ParagraphFormatSpec
from docx_lib.paragraph_format import (
    apply_paragraph_format,
    apply_ppr_box_format,
    ensure_ppr,
    set_bool_rpr_flag,
    set_rfonts,
    set_run_size_hp,
)

if TYPE_CHECKING:
    from docx_lib.models import StyleNormalizationSpec


@dataclass(frozen=True)
class _RunCleanupOpts:
    clear_color: bool
    clear_highlight: bool
    clear_shading: bool = False
    strip_font_and_size: bool = False
    strip_non_math_rfonts: bool = False


def _strip_rpr_tags(rpr: etree._Element, tags: tuple[str, ...]) -> None:
    for tag in tags:
        for el in list(rpr.findall(f"{W}{tag}")):
            rpr.remove(el)


def _apply_rpr_style_overrides(
    rpr: etree._Element,
    fmt: ParagraphFormatSpec,
    *,
    font_name: str,
    clear_color: bool,
) -> None:
    set_rfonts(rpr, font_name)
    if clear_color:
        _strip_rpr_tags(rpr, ("color",))
    if fmt.clear_caps:
        _strip_rpr_tags(rpr, ("caps", "smallCaps"))
    if fmt.clear_run_bold:
        set_bool_rpr_flag(rpr, ("b", "bCs"), enabled=False)
    elif fmt.set_bold is not None:
        set_bool_rpr_flag(rpr, ("b", "bCs"), enabled=fmt.set_bold)
    if fmt.clear_run_italic:
        set_bool_rpr_flag(rpr, ("i", "iCs"), enabled=False)
    elif fmt.set_italic is not None:
        set_bool_rpr_flag(rpr, ("i", "iCs"), enabled=fmt.set_italic)
    if fmt.font_size_pt is not None:
        set_run_size_hp(rpr, str(round(fmt.font_size_pt * 2)))


def apply_style_definition_override(
    st: etree._Element,
    fmt: ParagraphFormatSpec,
    *,
    font_name: str,
    clear_color: bool = False,
) -> None:
    """Update a <w:style> definition in word/styles.xml with ParagraphFormatSpec."""
    if st.get(f"{W}type") != "character":
        ppr = st.find(f"{W}pPr")
        if ppr is None:
            ppr = etree.SubElement(st, f"{W}pPr")
        if fmt.clear_direct_ppr:
            for tag in ("jc", "spacing", "ind", "keepNext", "keepLines", "tabs"):
                for el in list(ppr.findall(f"{W}{tag}")):
                    ppr.remove(el)
        apply_ppr_box_format(ppr, fmt)

    if fmt.display_name is not None:
        name_el = st.find(f"{W}name")
        if name_el is None:
            name_el = etree.Element(f"{W}name")
            st.insert(0, name_el)
        name_el.set(f"{W}val", fmt.display_name)

    rpr = st.find(f"{W}rPr")
    if rpr is None:
        rpr = etree.SubElement(st, f"{W}rPr")
    _apply_rpr_style_overrides(rpr, fmt, font_name=font_name, clear_color=clear_color)


def _create_paragraph_style(
    styles_root: etree._Element,
    *,
    style_id: str,
    fmt: ParagraphFormatSpec,
    font_name: str,
    clear_color: bool,
) -> None:
    new_st = etree.SubElement(styles_root, f"{W}style")
    new_st.set(f"{W}type", "paragraph")
    new_st.set(f"{W}customStyle", "1")
    new_st.set(f"{W}styleId", style_id)
    name_el = etree.SubElement(new_st, f"{W}name")
    name_el.set(f"{W}val", fmt.display_name or style_id)
    if fmt.based_on:
        based_el = etree.SubElement(new_st, f"{W}basedOn")
        based_el.set(f"{W}val", fmt.based_on)
    etree.SubElement(new_st, f"{W}qFormat")
    apply_style_definition_override(new_st, fmt, font_name=font_name, clear_color=clear_color)


def _normalize_doc_defaults(
    styles_root: etree._Element,
    norm: StyleNormalizationSpec,
    body_sz_hp: str,
) -> None:
    doc_def = styles_root.find(f"{W}docDefaults")
    if doc_def is None:
        return
    rpr_d = doc_def.find(f"{W}rPrDefault/{W}rPr")
    if rpr_d is not None:
        set_rfonts(rpr_d, norm.font_name)
        set_run_size_hp(rpr_d, body_sz_hp)
    ppr_d = doc_def.find(f"{W}pPrDefault/{W}pPr")
    if ppr_d is not None:
        sp_d = ppr_d.find(f"{W}spacing")
        if sp_d is None:
            sp_d = etree.SubElement(ppr_d, f"{W}spacing")
        sp_d.set(f"{W}before", str(norm.body_space_before_dxa))
        sp_d.set(f"{W}after", str(norm.body_space_after_dxa))
        sp_d.set(f"{W}line", str(norm.body_line_dxa))
        sp_d.set(f"{W}lineRule", "auto")


def _normalize_styles_xml(
    styles_root: etree._Element,
    norm: StyleNormalizationSpec,
) -> None:
    body_sz_hp = str(round(norm.body_font_size_pt * 2))
    _normalize_doc_defaults(styles_root, norm, body_sz_hp)
    default_normal_fmt = ParagraphFormatSpec(
        align=norm.body_align,
        first_line_dxa=norm.body_first_line_dxa,
        space_before_dxa=norm.body_space_before_dxa,
        space_after_dxa=norm.body_space_after_dxa,
        line_dxa=norm.body_line_dxa,
        font_size_pt=norm.body_font_size_pt,
    )
    seen_sids: set[str] = set()
    for st in styles_root.findall(f"{W}style"):
        sid = st.get(f"{W}styleId", "")
        seen_sids.add(sid)
        rpr = st.find(f"{W}rPr")
        if rpr is not None:
            set_rfonts(rpr, norm.font_name)
        target_fmt = norm.style_overrides.get(
            sid, default_normal_fmt if sid in ("a", "Normal") else None
        )
        if target_fmt is not None:
            apply_style_definition_override(
                st,
                target_fmt,
                font_name=norm.font_name,
                clear_color=norm.clear_direct_color,
            )

    for sid, fmt in norm.style_overrides.items():
        if sid not in seen_sids:
            _create_paragraph_style(
                styles_root,
                style_id=sid,
                fmt=fmt,
                font_name=norm.font_name,
                clear_color=norm.clear_direct_color,
            )


def _run_needs_symbol_font(parent: etree._Element) -> bool:
    if parent.tag != f"{W}r":
        return False
    if parent.find(f"{W}sym") is not None:
        return True
    for t_el in parent.findall(f"{W}t"):
        txt = t_el.text or ""
        if any(SYMBOL_PUA_OFFSET <= ord(ch) <= SYMBOL_PUA_MAX for ch in txt):
            return True
    return False


def _strip_run_fonts_and_size(
    parent: etree._Element,
    rpr: etree._Element,
    *,
    strip_non_math_rfonts: bool,
) -> None:
    needs_sym = _run_needs_symbol_font(parent)
    for rf in list(rpr.findall(f"{W}rFonts")):
        is_math_font = rf.get(f"{W}ascii") in PRESERVED_MATH_FONTS
        if not is_math_font or (strip_non_math_rfonts and not needs_sym):
            rpr.remove(rf)
    for tag in ("sz", "szCs"):
        for el in list(rpr.findall(f"{W}{tag}")):
            rpr.remove(el)


def _clear_run_direct_overrides(
    parent: etree._Element,
    rpr: etree._Element,
    opts: _RunCleanupOpts,
) -> None:
    if opts.clear_color:
        for el in list(rpr.findall(f"{W}color")):
            rpr.remove(el)
    if opts.clear_highlight:
        for el in list(rpr.findall(f"{W}highlight")):
            rpr.remove(el)
    if opts.clear_shading:
        for el in list(rpr.findall(f"{W}shd")):
            rpr.remove(el)
    if opts.strip_font_and_size:
        _strip_run_fonts_and_size(parent, rpr, strip_non_math_rfonts=opts.strip_non_math_rfonts)
    if len(rpr) == 0:
        parent.remove(rpr)


def _apply_keep_tables_together(doc_root: etree._Element) -> None:
    for tbl in doc_root.iter(f"{W}tbl"):
        rows = tbl.findall(f"{W}tr")
        for tr in rows:
            tr_pr = tr.find(f"{W}trPr")
            if tr_pr is None:
                tr_pr = etree.Element(f"{W}trPr")
                tr.insert(0, tr_pr)
            if tr_pr.find(f"{W}cantSplit") is None:
                etree.SubElement(tr_pr, f"{W}cantSplit")
        for tr in rows[:-1]:
            for cell_p in tr.iter(f"{W}p"):
                ppr = ensure_ppr(cell_p)
                if ppr.find(f"{W}keepNext") is None:
                    etree.SubElement(ppr, f"{W}keepNext")


def remove_empty_body_paragraphs(doc_root: etree._Element) -> int:
    """Remove empty top-level body paragraphs that carry no protected or section nodes."""
    body = doc_root.find(f"{W}body")
    if body is None:
        return 0
    removed = 0
    for child in list(body):
        if child.tag != f"{W}p" or normalize_text(paragraph_text(child)):
            continue
        if has_protected_nodes(child):
            continue
        if (
            child.find(f".//{W}commentRangeStart") is not None
            or child.find(f".//{W}commentRangeEnd") is not None
            or child.find(f".//{W}commentReference") is not None
        ):
            continue
        ppr = child.find(f"{W}pPr")
        if ppr is not None and ppr.find(f"{W}sectPr") is not None:
            continue
        body.remove(child)
        removed += 1
    return removed


def _validate_rename_map(
    styles_root: etree._Element,
    rename_styles: dict[str, str],
) -> None:
    existing_sids = {st.get(f"{W}styleId", "") for st in styles_root.findall(f"{W}style")}
    for old_sid, new_sid in rename_styles.items():
        if not new_sid:
            raise DocxPatchError(f"Target styleId for renaming {old_sid!r} cannot be empty.")
        if new_sid != old_sid and new_sid in existing_sids and new_sid not in rename_styles:
            raise DocxPatchError(
                f"Cannot rename style {old_sid!r} to {new_sid!r}: target styleId already exists."
            )


def _rename_val_refs(
    root: etree._Element,
    tags: tuple[str, ...],
    rename_styles: dict[str, str],
) -> None:
    for tag in tags:
        for el in root.iter(f"{W}{tag}"):
            val = el.get(f"{W}val")
            if val in rename_styles:
                el.set(f"{W}val", rename_styles[val])


def _rename_styles_in_ooxml(
    doc_root: etree._Element,
    styles_root: etree._Element | None,
    rename_styles: dict[str, str],
) -> None:
    if not rename_styles:
        return
    if styles_root is not None:
        _validate_rename_map(styles_root, rename_styles)
        for st in styles_root.findall(f"{W}style"):
            sid = st.get(f"{W}styleId", "")
            if sid in rename_styles:
                st.set(f"{W}styleId", rename_styles[sid])
        _rename_val_refs(styles_root, ("basedOn", "next", "link"), rename_styles)
    _rename_val_refs(doc_root, ("pStyle", "rStyle", "tblStyle"), rename_styles)


def _normalize_direct_run(
    run: etree._Element,
    norm: StyleNormalizationSpec,
    target_sz_hp: str,
) -> None:
    r_txt = "".join(t.text or "" for t in run.findall(f"{W}t"))
    rpr = run.find(f"{W}rPr")
    if rpr is None and r_txt:
        rpr = etree.Element(f"{W}rPr")
        run.insert(0, rpr)
    if rpr is None:
        return
    set_rfonts(rpr, norm.font_name)
    if r_txt or rpr.find(f"{W}sz") is not None:
        set_run_size_hp(rpr, target_sz_hp)
    if norm.clear_direct_color or norm.clear_direct_highlight or norm.clear_direct_shading:
        _clear_run_direct_overrides(
            run,
            rpr,
            _RunCleanupOpts(
                clear_color=norm.clear_direct_color,
                clear_highlight=norm.clear_direct_highlight,
                clear_shading=norm.clear_direct_shading,
            ),
        )


def _normalize_single_paragraph(
    p: etree._Element,
    norm: StyleNormalizationSpec,
    target_sz_hp: str,
    *,
    in_table: bool,
) -> None:
    strip_ppr_font = norm.use_style_inheritance and not in_table
    ppr_existing = p.find(f"{W}pPr")
    if ppr_existing is not None:
        if norm.clear_direct_shading and not in_table:
            for el in list(ppr_existing.findall(f"{W}shd")):
                ppr_existing.remove(el)
        ppr_rpr = ppr_existing.find(f"{W}rPr")
        if ppr_rpr is not None and (
            norm.clear_direct_color
            or norm.clear_direct_highlight
            or norm.clear_direct_shading
            or strip_ppr_font
        ):
            _clear_run_direct_overrides(
                ppr_existing,
                ppr_rpr,
                _RunCleanupOpts(
                    clear_color=norm.clear_direct_color,
                    clear_highlight=norm.clear_direct_highlight,
                    clear_shading=norm.clear_direct_shading,
                    strip_font_and_size=strip_ppr_font,
                    strip_non_math_rfonts=norm.strip_non_math_rfonts,
                ),
            )

    for run in p.iter(f"{W}r"):
        if any(anc.tag == f"{M}oMath" for anc in run.iterancestors()):
            continue
        if norm.use_style_inheritance and not in_table:
            rpr = run.find(f"{W}rPr")
            if rpr is not None:
                _clear_run_direct_overrides(
                    run,
                    rpr,
                    _RunCleanupOpts(
                        clear_color=norm.clear_direct_color,
                        clear_highlight=norm.clear_direct_highlight,
                        clear_shading=norm.clear_direct_shading,
                        strip_font_and_size=True,
                        strip_non_math_rfonts=norm.strip_non_math_rfonts,
                    ),
                )
        else:
            _normalize_direct_run(run, norm, target_sz_hp)

    if in_table:
        ppr = ensure_ppr(p)
        jc_el = ppr.find(f"{W}jc")
        cur_jc = jc_el.get(f"{W}val") if jc_el is not None else None
        apply_paragraph_format(
            p,
            ParagraphFormatSpec(
                style="none",
                align="left" if cur_jc == "left" else "center",
                first_line_dxa=0,
                space_before_dxa=0,
                space_after_dxa=0,
                line_dxa=norm.table_line_dxa,
            ),
        )


def apply_style_normalization(
    doc_root: etree._Element,
    styles_root: etree._Element | None,
    norm: StyleNormalizationSpec,
) -> None:
    """Apply global style renaming, styles.xml normalization, and run cleanup."""
    if norm.rename_styles:
        _rename_styles_in_ooxml(doc_root, styles_root, norm.rename_styles)
    if styles_root is not None:
        _normalize_styles_xml(styles_root, norm)

    body_sz_hp = str(round(norm.body_font_size_pt * 2))
    table_sz_hp = str(round(norm.table_font_size_pt * 2))
    for p in doc_root.iter(f"{W}p"):
        in_table = any(anc.tag == f"{W}tbl" for anc in p.iterancestors())
        _normalize_single_paragraph(
            p,
            norm,
            table_sz_hp if in_table else body_sz_hp,
            in_table=in_table,
        )

    if norm.keep_tables_together:
        _apply_keep_tables_together(doc_root)

"""Paragraph-level text replacement and cross-run substring editing."""

from __future__ import annotations

import copy
import re
from dataclasses import dataclass
from typing import TYPE_CHECKING

from lxml import etree

from docx_lib.constants import XML_SPACE, M, R, W
from docx_lib.markup import (
    build_base_rpr,
    build_span_base_rpr,
    has_protected_nodes,
    make_run,
    parse_markup,
)
from docx_lib.models import (
    AnchorMatchError,
    DocxPatchError,
    ProtectedNodeError,
)
from docx_lib.paragraph_format import set_bool_rpr_flag

if TYPE_CHECKING:
    from collections.abc import Sequence

    from docx_lib.models import RunSegment, SubstringReplacement


@dataclass(frozen=True)
class TextSpan:
    """Character span of a single <w:t> node within a contiguous paragraph segment."""

    element: etree._Element
    start: int
    end: int


def _preserve_paragraph_markers(p: etree._Element) -> list[etree._Element]:
    return [
        child
        for child in list(p)
        if child.tag
        in (
            f"{W}bookmarkStart",
            f"{W}bookmarkEnd",
            f"{W}commentRangeStart",
            f"{W}commentRangeEnd",
        )
        or (child.tag == f"{W}r" and child.find(f"{W}commentReference") is not None)
    ]


def replace_paragraph(p: etree._Element, markup: str) -> list[str]:
    """Replace all runs of a non-protected paragraph with parsed inline markup."""
    if has_protected_nodes(p):
        raise ProtectedNodeError(
            "Refusing to replace paragraph containing oMath, OLE object, or drawing."
        )
    removed_rids = [
        rid for hl in p.findall(f"{W}hyperlink") if (rid := hl.get(f"{R}id")) is not None and rid
    ]
    segments = parse_markup(markup)
    base_rpr = build_base_rpr(p)
    ppr = p.find(f"{W}pPr")
    preserved = _preserve_paragraph_markers(p)
    for child in list(p):
        p.remove(child)
    if ppr is not None:
        p.append(ppr)

    end_tags = {f"{W}commentRangeEnd"}
    for el in preserved:
        if el.tag not in end_tags and el.find(f"{W}commentReference") is None:
            p.append(el)
    for seg in segments:
        p.append(make_run(seg, base_rpr))
    for el in preserved:
        if el.tag in end_tags or el.find(f"{W}commentReference") is not None:
            p.append(el)
    return removed_rids


def _is_plain_text_run(el: etree._Element) -> bool:
    if el.tag != f"{W}r" or el.find(f"{W}t") is None:
        return False
    if el.find(f"{W}commentReference") is not None or el.find(f"{W}sym") is not None:
        return False
    return not has_protected_nodes(el)


def collect_text_segments(p: etree._Element) -> list[list[etree._Element]]:
    """Group contiguous plain-text <w:t> nodes across transparent <w:proofErr/> nodes."""
    segments: list[list[etree._Element]] = []
    current: list[etree._Element] = []
    for child in p:
        if child.tag == f"{W}proofErr":
            continue
        if _is_plain_text_run(child):
            current.extend(child.findall(f"{W}t"))
        elif current:
            segments.append(current)
            current = []
    if current:
        segments.append(current)
    return segments


def _collect_math_container_segments(parent: etree._Element) -> list[list[etree._Element]]:
    segments: list[list[etree._Element]] = []
    current: list[etree._Element] = []
    for child in parent:
        if child.tag == f"{M}r":
            t_nodes = child.findall(f"{M}t")
            if t_nodes:
                current.extend(t_nodes)
            elif current:
                segments.append(current)
                current = []
        elif current:
            segments.append(current)
            current = []
    if current:
        segments.append(current)
    return segments


def collect_math_segments(p: etree._Element) -> list[list[etree._Element]]:
    """Group contiguous <m:t> nodes inside each <m:oMath> container element."""
    segments: list[list[etree._Element]] = []
    for omath in p.iter(f"{M}oMath"):
        for parent in omath.iter():
            segments.extend(_collect_math_container_segments(parent))
    return segments


def _mutate_run_rpr(run_el: etree._Element, rep: SubstringReplacement) -> None:
    if not rep.clear_vert_align and rep.set_bold is None and rep.set_italic is None:
        return
    rpr = run_el.find(f"{W}rPr")
    if rpr is None:
        rpr = etree.Element(f"{W}rPr")
        run_el.insert(0, rpr)
    if rep.clear_vert_align:
        for el in list(rpr.findall(f"{W}vertAlign")):
            rpr.remove(el)
    if rep.set_bold is not None:
        set_bool_rpr_flag(rpr, ("b", "bCs"), enabled=rep.set_bold)
    if rep.set_italic is not None:
        set_bool_rpr_flag(rpr, ("i", "iCs"), enabled=rep.set_italic)


def _split_single_span_with_rpr(
    first_sp: TextSpan,
    rel_s: int,
    rel_e: int,
    rep: SubstringReplacement,
    new_text: str,
) -> bool:
    cur = first_sp.element.text or ""
    prefix_txt = cur[:rel_s]
    suffix_txt = cur[rel_e:]
    run_el = first_sp.element.getparent()
    p_parent = run_el.getparent() if run_el is not None else None
    if (
        run_el is None
        or run_el.tag != f"{W}r"
        or p_parent is None
        or (not prefix_txt and not suffix_txt)
    ):
        return False
    run_idx = list(p_parent).index(run_el)
    if suffix_txt:
        after_run = copy.deepcopy(run_el)
        after_t = after_run.find(f"{W}t")
        if after_t is not None:
            after_t.text = suffix_txt
            after_t.set(XML_SPACE, "preserve")
        p_parent.insert(run_idx + 1, after_run)
    if prefix_txt:
        mid_run = copy.deepcopy(run_el)
        mid_t = mid_run.find(f"{W}t")
        if mid_t is not None:
            mid_t.text = new_text
            mid_t.set(XML_SPACE, "preserve")
        _mutate_run_rpr(mid_run, rep)
        first_sp.element.text = prefix_txt
        first_sp.element.set(XML_SPACE, "preserve")
        p_parent.insert(run_idx + 1, mid_run)
    else:
        first_sp.element.text = new_text
        first_sp.element.set(XML_SPACE, "preserve")
        _mutate_run_rpr(run_el, rep)
    return True


def _insert_runs_at(
    p_parent: etree._Element,
    insert_idx: int,
    new_runs: Sequence[etree._Element],
) -> None:
    for offset, new_run in enumerate(new_runs):
        p_parent.insert(insert_idx + offset, new_run)


def _apply_markup_to_single_span(
    first_sp: TextSpan,
    rel_s: int,
    rel_e: int,
    segments: tuple[RunSegment, ...],
) -> None:
    run_el = first_sp.element.getparent()
    p_parent = run_el.getparent() if run_el is not None else None
    if run_el is None or run_el.tag != f"{W}r" or p_parent is None:
        raise DocxPatchError("Matched <w:t> element is not inside a paragraph <w:r>.")
    span_rpr = build_span_base_rpr(run_el)
    new_runs = [make_run(seg, span_rpr) for seg in segments]
    cur = first_sp.element.text or ""
    prefix_txt = cur[:rel_s]
    suffix_txt = cur[rel_e:]
    run_idx = list(p_parent).index(run_el)

    if prefix_txt:
        first_sp.element.text = prefix_txt
        first_sp.element.set(XML_SPACE, "preserve")
        _insert_runs_at(p_parent, run_idx + 1, new_runs)
        if suffix_txt:
            after_run = copy.deepcopy(run_el)
            after_t = after_run.find(f"{W}t")
            if after_t is not None:
                after_t.text = suffix_txt
                after_t.set(XML_SPACE, "preserve")
            p_parent.insert(run_idx + 1 + len(new_runs), after_run)
        return

    if suffix_txt or len(run_el.findall(f"{W}t")) > 1:
        first_sp.element.text = suffix_txt
        first_sp.element.set(XML_SPACE, "preserve")
        _insert_runs_at(p_parent, run_idx, new_runs)
        return

    _insert_runs_at(p_parent, run_idx, new_runs)
    p_parent.remove(run_el)


def _apply_markup_to_spans(
    overlapping: list[TextSpan],
    m_start: int,
    m_end: int,
    markup_str: str,
) -> None:
    segments = parse_markup(markup_str)
    first_sp = next(iter(overlapping))
    last_sp = next(reversed(overlapping))
    if first_sp is last_sp:
        _apply_markup_to_single_span(
            first_sp,
            m_start - first_sp.start,
            m_end - first_sp.start,
            segments,
        )
        return

    first_run = first_sp.element.getparent()
    p_parent = first_run.getparent() if first_run is not None else None
    if first_run is None or first_run.tag != f"{W}r" or p_parent is None:
        raise DocxPatchError("Matched <w:t> element is not inside a paragraph <w:r>.")
    span_rpr = build_span_base_rpr(first_run)
    new_runs = [make_run(seg, span_rpr) for seg in segments]

    first_cur = first_sp.element.text or ""
    first_sp.element.text = first_cur[: m_start - first_sp.start]
    first_sp.element.set(XML_SPACE, "preserve")
    last_cur = last_sp.element.text or ""
    last_sp.element.text = last_cur[m_end - last_sp.start :]
    last_sp.element.set(XML_SPACE, "preserve")
    for mid in overlapping:
        if mid is not first_sp and mid is not last_sp:
            mid.element.text = ""
    run_idx = list(p_parent).index(first_run)
    _insert_runs_at(p_parent, run_idx + 1, new_runs)


def _apply_match_to_spans(
    overlapping: list[TextSpan],
    m_start: int,
    m_end: int,
    rep: SubstringReplacement,
) -> None:
    if rep.markup is not None:
        _apply_markup_to_spans(overlapping, m_start, m_end, rep.markup)
        return

    new_text = rep.new if rep.new is not None else ""
    has_rpr_mod = rep.clear_vert_align or rep.set_bold is not None or rep.set_italic is not None
    first_sp = next(iter(overlapping))
    last_sp = next(reversed(overlapping))
    if first_sp is last_sp:
        rel_s = m_start - first_sp.start
        rel_e = m_end - first_sp.start
        if has_rpr_mod and _split_single_span_with_rpr(first_sp, rel_s, rel_e, rep, new_text):
            return
        cur = first_sp.element.text or ""
        first_sp.element.text = cur[:rel_s] + new_text + cur[rel_e:]
        first_sp.element.set(XML_SPACE, "preserve")
        run_el = first_sp.element.getparent()
        if has_rpr_mod and run_el is not None and run_el.tag == f"{W}r":
            _mutate_run_rpr(run_el, rep)
        return

    first_cur = first_sp.element.text or ""
    first_sp.element.text = first_cur[: m_start - first_sp.start] + new_text
    first_sp.element.set(XML_SPACE, "preserve")
    last_cur = last_sp.element.text or ""
    last_sp.element.text = last_cur[m_end - last_sp.start :]
    last_sp.element.set(XML_SPACE, "preserve")
    for mid in overlapping:
        if mid is not first_sp and mid is not last_sp:
            mid.element.text = ""
    if has_rpr_mod:
        for sp in overlapping:
            r_el = sp.element.getparent()
            if r_el is not None and r_el.tag == f"{W}r":
                _mutate_run_rpr(r_el, rep)


def _replace_in_segment(
    t_nodes: list[etree._Element],
    rep: SubstringReplacement,
) -> int:
    spans: list[TextSpan] = []
    cursor = 0
    parts: list[str] = []
    for t_el in t_nodes:
        txt = t_el.text or ""
        spans.append(TextSpan(element=t_el, start=cursor, end=cursor + len(txt)))
        parts.append(txt)
        cursor += len(txt)

    joined = "".join(parts)
    if rep.whole_segment:
        full_m = re.fullmatch(re.escape(rep.old), joined)
        matches = [full_m] if full_m is not None else []
    else:
        matches = list(re.finditer(re.escape(rep.old), joined))

    for m in reversed(matches):
        m_start = m.start()
        m_end = m.end()
        overlapping = [sp for sp in spans if sp.end > m_start and sp.start < m_end]
        if overlapping:
            _apply_match_to_spans(overlapping, m_start, m_end, rep)
    return len(matches)


def apply_substring_replacements(
    p: etree._Element,
    replacements: tuple[SubstringReplacement, ...],
    *,
    edit_id: str,
    p_idx: int,
) -> int:
    """Apply ordered substring replacements across plain-text or oMath segments of p."""
    total_all = 0
    for rep in replacements:
        segments = collect_math_segments(p) if rep.in_math else collect_text_segments(p)
        replaced = sum(_replace_in_segment(seg_nodes, rep) for seg_nodes in segments)
        if replaced == 0:
            raise AnchorMatchError(f"Edit {edit_id} @ p#{p_idx}: substring {rep.old!r} not found.")
        if rep.expected_count is not None and replaced != rep.expected_count:
            raise AnchorMatchError(
                f"Edit {edit_id} @ p#{p_idx}: substring {rep.old!r} expected "
                f"{rep.expected_count} replacements, got {replaced}."
            )
        total_all += replaced
    return total_all


def insert_paragraph_after(anchor_p: etree._Element, markup: str) -> etree._Element:
    """Insert a new paragraph formatted from markup immediately after anchor_p."""
    parent = anchor_p.getparent()
    if parent is None:
        raise DocxPatchError("Anchor paragraph has no parent element.")
    segments = parse_markup(markup)
    base_rpr = build_base_rpr(anchor_p)
    new_p = etree.Element(f"{W}p")
    anchor_ppr = anchor_p.find(f"{W}pPr")
    if anchor_ppr is not None:
        new_p.append(copy.deepcopy(anchor_ppr))
    for seg in segments:
        new_p.append(make_run(seg, base_rpr))
    insert_idx = list(parent).index(anchor_p) + 1
    parent.insert(insert_idx, new_p)
    return new_p

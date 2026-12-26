"""Inspection and lossless cleanup of hidden runs (<w:vanish/>) and Word fields."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import TYPE_CHECKING

from docx_lib.constants import M, W

if TYPE_CHECKING:
    from lxml import etree

VANISH_TAGS = ("vanish", "webHidden", "specVanish")
_NON_DISPLAY_FIELD_PREFIXES = (
    "XE",
    "TC",
    "TOC",
    "RD",
    "SET",
    "ADVANCE",
    "TA",
    "PRIVATE",
    "AUTOTEXTLIST",
)
_REF_BOOKMARK_RE = re.compile(r"\bREF\s+([A-Za-z0-9_]+)")
_KEEP_RUN_CHILD_TAGS = frozenset(
    {f"{W}t", f"{W}drawing", f"{W}pict", f"{W}object", f"{W}sym", f"{W}tab", f"{W}br"}
)
_MAX_SNIPPET_LEN = 120


@dataclass(frozen=True)
class DocumentCleanupSpec:
    """Document-level cleanup directives applied independently of style normalization."""

    clear_vanish: bool = False
    unlink_fields: bool = False
    clear_ref_bookmarks: bool = False


@dataclass(frozen=True)
class HiddenRunInfo:
    """Single paragraph run or style-hidden block carrying vanish/webHidden flags."""

    paragraph_index: int
    tags: tuple[str, ...]
    text: str


@dataclass(frozen=True)
class FieldIssue:
    """Detected Word field anomaly (empty display, broken REF bookmark, or imbalance)."""

    paragraph_index: int
    kind: str
    instruction: str
    display: str = ""


@dataclass(frozen=True)
class FieldsAuditResult:
    """Summary of Word fields, hidden runs, and field anomalies in word/document.xml."""

    total_fields: int
    hidden_runs: tuple[HiddenRunInfo, ...] = ()
    field_issues: tuple[FieldIssue, ...] = ()


@dataclass(frozen=True)
class UnlinkFieldsResult:
    """Counters emitted after flattening Word fields in word/document.xml."""

    fields_unlinked: int
    runs_removed: int
    empty_fields_removed: int
    bookmarks_removed: int = 0


@dataclass
class _FieldFrame:
    start_p: int
    in_instr: bool = True
    instr_parts: list[str] = field(default_factory=list)
    disp_parts: list[str] = field(default_factory=list)


def _norm_ws(text: str) -> str:
    cleaned = (
        text.replace("\u00a0", " ")
        .replace("\u202f", " ")
        .replace("\u200b", "")
        .replace("\ufeff", "")
    )
    return re.sub(r"\s+", " ", cleaned).strip()


def _is_vanish_el_enabled(el: etree._Element) -> bool:
    val = el.get(f"{W}val")
    if val is None:
        return True
    return val.lower() not in {"0", "false"}


def active_vanish_tags(rpr: etree._Element | None) -> tuple[str, ...]:
    """Return enabled hidden-text tag local names present on <w:rPr>."""
    if rpr is None:
        return ()
    return tuple(
        tag
        for tag in VANISH_TAGS
        if (el := rpr.find(f"{W}{tag}")) is not None and _is_vanish_el_enabled(el)
    )


def has_vanish_flag(rpr: etree._Element | None) -> bool:
    """Return True if <w:rPr> enables vanish, webHidden, or specVanish."""
    return bool(active_vanish_tags(rpr))


def _collect_hidden_styles(styles_root: etree._Element | None) -> set[str]:
    if styles_root is None:
        return set()
    hidden: set[str] = set()
    for st in styles_root.findall(f"{W}style"):
        sid = st.get(f"{W}styleId", "")
        if sid and has_vanish_flag(st.find(f"{W}rPr")):
            hidden.add(sid)
    return hidden


def _is_non_display_field(instr: str) -> bool:
    head = next(iter(instr.split()), "").upper()
    return head in _NON_DISPLAY_FIELD_PREFIXES


def _check_completed_field(
    *,
    start_p: int,
    instr_s: str,
    disp_s: str,
    bookmarks: set[str],
    issues: list[FieldIssue],
) -> None:
    ref_match = _REF_BOOKMARK_RE.search(instr_s)
    if ref_match is not None and ref_match.group(1) not in bookmarks:
        issues.append(
            FieldIssue(
                paragraph_index=start_p,
                kind="broken_ref",
                instruction=instr_s[:_MAX_SNIPPET_LEN],
                display=disp_s[:_MAX_SNIPPET_LEN],
            )
        )
    if not disp_s and not _is_non_display_field(instr_s):
        issues.append(
            FieldIssue(
                paragraph_index=start_p,
                kind="empty_display",
                instruction=instr_s[:_MAX_SNIPPET_LEN],
                display="",
            )
        )


def _inspect_paragraph_hidden(
    p_idx: int,
    p: etree._Element,
    *,
    hidden_styles: set[str],
    out: list[HiddenRunInfo],
) -> None:
    ppr = p.find(f"{W}pPr")
    if ppr is not None:
        p_style_el = ppr.find(f"{W}pStyle")
        p_style = p_style_el.get(f"{W}val") if p_style_el is not None else None
        if p_style in hidden_styles:
            p_txt = _norm_ws("".join(t.text or "" for t in p.iter(f"{W}t")))
            out.append(
                HiddenRunInfo(
                    paragraph_index=p_idx,
                    tags=(f"pStyle:{p_style}",),
                    text=p_txt[:_MAX_SNIPPET_LEN],
                )
            )
        ppr_tags = active_vanish_tags(ppr.find(f"{W}rPr"))
        if ppr_tags:
            p_txt = _norm_ws("".join(t.text or "" for t in p.iter(f"{W}t")))
            out.append(
                HiddenRunInfo(
                    paragraph_index=p_idx,
                    tags=tuple(f"pPr:{t}" for t in ppr_tags),
                    text=p_txt[:_MAX_SNIPPET_LEN],
                )
            )

    for r in p.iter(f"{W}r"):
        if any(anc.tag == f"{M}oMath" for anc in r.iterancestors()):
            continue
        rpr = r.find(f"{W}rPr")
        tags = list(active_vanish_tags(rpr))
        if rpr is not None:
            r_style_el = rpr.find(f"{W}rStyle")
            r_style = r_style_el.get(f"{W}val") if r_style_el is not None else None
            if r_style in hidden_styles:
                tags.append(f"rStyle:{r_style}")
        if tags:
            r_txt = "".join(t.text or "" for t in r.findall(f"{W}t"))
            out.append(
                HiddenRunInfo(
                    paragraph_index=p_idx,
                    tags=tuple(tags),
                    text=r_txt[:_MAX_SNIPPET_LEN],
                )
            )


def _process_fld_char(
    ft: str | None,
    *,
    p_idx: int,
    stack: list[_FieldFrame],
    bookmarks: set[str],
    issues: list[FieldIssue],
) -> int:
    if ft == "begin":
        stack.append(_FieldFrame(start_p=p_idx))
        return 1
    if ft == "separate":
        if stack:
            next(reversed(stack)).in_instr = False
        return 0
    if ft == "end":
        if not stack:
            issues.append(
                FieldIssue(paragraph_index=p_idx, kind="unbalanced_field", instruction="")
            )
            return 0
        frame = stack.pop()
        _check_completed_field(
            start_p=frame.start_p,
            instr_s=_norm_ws("".join(frame.instr_parts)),
            disp_s=_norm_ws("".join(frame.disp_parts)),
            bookmarks=bookmarks,
            issues=issues,
        )
    return 0


def _process_field_run(
    p_idx: int,
    r: etree._Element,
    *,
    stack: list[_FieldFrame],
    bookmarks: set[str],
    issues: list[FieldIssue],
) -> int:
    fld_chars = r.findall(f"{W}fldChar")
    if fld_chars:
        return sum(
            _process_fld_char(
                fc.get(f"{W}fldCharType"),
                p_idx=p_idx,
                stack=stack,
                bookmarks=bookmarks,
                issues=issues,
            )
            for fc in fld_chars
        )
    if not stack:
        return 0
    top = next(reversed(stack))
    r_instr = "".join(t.text or "" for t in r.findall(f"{W}instrText"))
    r_txt = "".join(t.text or "" for t in r.findall(f"{W}t"))
    if top.in_instr:
        if r_instr:
            top.instr_parts.append(r_instr)
        if r_txt:
            issues.append(
                FieldIssue(
                    paragraph_index=p_idx,
                    kind="hidden_text_in_instr",
                    instruction=_norm_ws("".join(top.instr_parts))[:_MAX_SNIPPET_LEN],
                    display=r_txt[:_MAX_SNIPPET_LEN],
                )
            )
    elif r_txt:
        for fr in stack:
            if not fr.in_instr:
                fr.disp_parts.append(r_txt)
    return 0


def inspect_fields_and_hidden(
    doc_root: etree._Element,
    styles_root: etree._Element | None = None,
) -> FieldsAuditResult:
    """Audit all hidden runs and Word fields (complex and simple) in word/document.xml."""
    hidden_styles = _collect_hidden_styles(styles_root)
    bookmarks = {
        name for bm in doc_root.iter(f"{W}bookmarkStart") if (name := bm.get(f"{W}name", ""))
    }

    hidden_runs: list[HiddenRunInfo] = []
    issues: list[FieldIssue] = []
    stack: list[_FieldFrame] = []
    total_fields = 0

    for p_idx, p in enumerate(doc_root.iter(f"{W}p")):
        _inspect_paragraph_hidden(p_idx, p, hidden_styles=hidden_styles, out=hidden_runs)
        for fs in p.iter(f"{W}fldSimple"):
            total_fields += 1
            instr_s = _norm_ws(fs.get(f"{W}instr", ""))
            disp_s = _norm_ws("".join(t.text or "" for t in fs.iter(f"{W}t")))
            _check_completed_field(
                start_p=p_idx,
                instr_s=instr_s,
                disp_s=disp_s,
                bookmarks=bookmarks,
                issues=issues,
            )
        for r in p.iter(f"{W}r"):
            if any(anc.tag == f"{M}oMath" for anc in r.iterancestors()):
                continue
            total_fields += _process_field_run(
                p_idx, r, stack=stack, bookmarks=bookmarks, issues=issues
            )

    issues.extend(
        FieldIssue(
            paragraph_index=unclosed.start_p,
            kind="unbalanced_field",
            instruction=_norm_ws("".join(unclosed.instr_parts))[:_MAX_SNIPPET_LEN],
        )
        for unclosed in stack
    )

    return FieldsAuditResult(
        total_fields=total_fields,
        hidden_runs=tuple(hidden_runs),
        field_issues=tuple(issues),
    )


def clear_vanish_in_document(doc_root: etree._Element) -> int:
    """Strip <w:vanish/>, <w:webHidden/>, and <w:specVanish/> from all <w:rPr> in document."""
    cleared = 0
    for rpr in list(doc_root.iter(f"{W}rPr")):
        if any(anc.tag == f"{M}oMath" for anc in rpr.iterancestors()):
            continue
        for tag in VANISH_TAGS:
            for el in list(rpr.findall(f"{W}{tag}")):
                rpr.remove(el)
                cleared += 1
        parent = rpr.getparent()
        if len(rpr) == 0 and parent is not None and parent.tag in {f"{W}r", f"{W}pPr"}:
            parent.remove(rpr)
    return cleared


def _unwrap_simple_fields(doc_root: etree._Element) -> tuple[int, int]:
    unlinked = 0
    empty_removed = 0
    for fs in list(doc_root.iter(f"{W}fldSimple")):
        parent = fs.getparent()
        if parent is None:
            continue
        has_disp = any((t.text or "") for t in fs.iter(f"{W}t"))
        idx = list(parent).index(fs)
        for offset, child in enumerate(list(fs)):
            fs.remove(child)
            parent.insert(idx + offset, child)
        parent.remove(fs)
        unlinked += 1
        if not has_disp:
            empty_removed += 1
    return unlinked, empty_removed


def _strip_ref_bookmarks(doc_root: etree._Element) -> int:
    ref_ids: set[str] = set()
    removed = 0
    for bm in list(doc_root.iter(f"{W}bookmarkStart")):
        name = bm.get(f"{W}name", "")
        if not name.startswith("_Ref"):
            continue
        bid = bm.get(f"{W}id")
        if bid is not None:
            ref_ids.add(bid)
        parent = bm.getparent()
        if parent is not None:
            parent.remove(bm)
            removed += 1
    if ref_ids:
        for bm_end in list(doc_root.iter(f"{W}bookmarkEnd")):
            if bm_end.get(f"{W}id") in ref_ids:
                parent = bm_end.getparent()
                if parent is not None:
                    parent.remove(bm_end)
    return removed


def _run_has_kept_payload(r: etree._Element) -> bool:
    return any(child.tag in _KEEP_RUN_CHILD_TAGS for child in r)


def _consume_unlink_fld_chars(
    r: etree._Element,
    fld_chars: list[etree._Element],
    *,
    in_instr_stack: list[bool],
    has_disp_stack: list[bool],
    runs_to_remove: list[etree._Element],
) -> tuple[int, int]:
    unlinked = 0
    empty_removed = 0
    for fc in fld_chars:
        ft = fc.get(f"{W}fldCharType")
        if ft == "begin":
            in_instr_stack.append(True)
            has_disp_stack.append(False)
            unlinked += 1
        elif ft == "separate" and in_instr_stack:
            in_instr_stack.pop()
            in_instr_stack.append(False)
        elif ft == "end" and in_instr_stack:
            in_instr_stack.pop()
            if not has_disp_stack.pop():
                empty_removed += 1
    if not _run_has_kept_payload(r):
        runs_to_remove.append(r)
    else:
        for tag in ("fldChar", "instrText"):
            for el in list(r.findall(f"{W}{tag}")):
                r.remove(el)
    return unlinked, empty_removed


def _remove_runs(runs_to_remove: list[etree._Element]) -> int:
    runs_removed = 0
    for r in runs_to_remove:
        parent = r.getparent()
        if parent is not None:
            parent.remove(r)
            runs_removed += 1
    return runs_removed


def unlink_fields_in_document(
    doc_root: etree._Element,
    *,
    clear_ref_bookmarks: bool = False,
) -> UnlinkFieldsResult:
    """Flatten all Word fields in word/document.xml while keeping visible display runs intact."""
    simple_res = _unwrap_simple_fields(doc_root)
    fields_unlinked = next(iter(simple_res))
    empty_removed = next(reversed(simple_res))
    in_instr_stack: list[bool] = []
    has_disp_stack: list[bool] = []
    runs_to_remove: list[etree._Element] = []

    for r in doc_root.iter(f"{W}r"):
        if any(anc.tag == f"{M}oMath" for anc in r.iterancestors()):
            continue
        fld_chars = r.findall(f"{W}fldChar")
        if fld_chars:
            delta = _consume_unlink_fld_chars(
                r,
                fld_chars,
                in_instr_stack=in_instr_stack,
                has_disp_stack=has_disp_stack,
                runs_to_remove=runs_to_remove,
            )
            fields_unlinked += next(iter(delta))
            empty_removed += next(reversed(delta))
            continue
        if not in_instr_stack:
            continue
        if any(in_instr_stack):
            runs_to_remove.append(r)
        elif _run_has_kept_payload(r):
            has_disp_stack = [True for _ in has_disp_stack]

    runs_removed = _remove_runs(runs_to_remove)
    bm_removed = _strip_ref_bookmarks(doc_root) if clear_ref_bookmarks else 0
    return UnlinkFieldsResult(
        fields_unlinked=fields_unlinked,
        runs_removed=runs_removed,
        empty_fields_removed=empty_removed,
        bookmarks_removed=bm_removed,
    )

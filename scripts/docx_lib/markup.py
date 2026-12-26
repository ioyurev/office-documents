"""Inline markup parser, normalized text helpers, and OOXML run/stat utilities."""

from __future__ import annotations

import copy
import re
from dataclasses import dataclass, field

from lxml import etree

from docx_lib.constants import (
    ASCII_PRINTABLE_MAX,
    ASCII_PRINTABLE_MIN,
    DRAWING_TAGS,
    MARKUP_TOKEN_RE,
    NON_DRAWING_PROTECTED_TAGS,
    PROTECTED_TAGS,
    SYMBOL_PUA_OFFSET,
    VALID_HIGHLIGHT_COLORS,
    XML_SPACE,
    M,
    W,
)
from docx_lib.models import DocxStats, MatchRule, RunSegment


def normalize_text(text: str) -> str:
    """Normalize non-breaking spaces, zero-width characters, and whitespace."""
    cleaned = (
        text.replace("\u00a0", " ")
        .replace("\u202f", " ")
        .replace("\u200b", "")
        .replace("\ufeff", "")
    )
    return re.sub(r"\s+", " ", cleaned).strip()


def decode_sym_char(char_hex: str) -> str:
    """Decode a Word <w:sym w:char='...'/> hex codepoint into printable ASCII."""
    if not char_hex:
        return ""
    try:
        code = int(char_hex, 16)
    except ValueError:
        return ""
    if SYMBOL_PUA_OFFSET + ASCII_PRINTABLE_MIN <= code <= SYMBOL_PUA_OFFSET + ASCII_PRINTABLE_MAX:
        return chr(code - SYMBOL_PUA_OFFSET)
    if ASCII_PRINTABLE_MIN <= code <= ASCII_PRINTABLE_MAX:
        return chr(code)
    return ""


def paragraph_text(p: etree._Element) -> str:
    """Extract concatenated text and decoded <w:sym> characters from a paragraph."""
    chunks: list[str] = []
    for el in p.iter():
        if el.tag == f"{W}t":
            chunks.append(el.text or "")
        elif el.tag == f"{W}sym":
            chunks.append(decode_sym_char(el.get(f"{W}char", "")))
    return "".join(chunks)


def has_drawing_nodes(p: etree._Element) -> bool:
    """Return True if the paragraph contains any <w:drawing> or <w:pict> node."""
    return any(p.find(f".//{tag}") is not None for tag in DRAWING_TAGS)


def has_non_drawing_protected_nodes(p: etree._Element) -> bool:
    """Return True if the paragraph contains any <m:oMath> or <w:object> node."""
    return any(p.find(f".//{tag}") is not None for tag in NON_DRAWING_PROTECTED_TAGS)


def has_protected_nodes(p: etree._Element) -> bool:
    """Return True if the paragraph contains any protected math, OLE, or drawing node."""
    return any(p.find(f".//{tag}") is not None for tag in PROTECTED_TAGS)


def match_rule_on_element(rule: MatchRule, p: etree._Element) -> bool:
    """Evaluate a MatchRule predicate against a paragraph XML element."""
    if rule.has_drawing is not None and has_drawing_nodes(p) != rule.has_drawing:
        return False
    return rule.matches(normalize_text(paragraph_text(p)))


def count_stats(doc_root: etree._Element) -> DocxStats:
    """Collect structural OOXML counters from word/document.xml root."""
    return DocxStats(
        paragraphs=len(list(doc_root.iter(f"{W}p"))),
        tables=len(list(doc_root.iter(f"{W}tbl"))),
        omath=len(list(doc_root.iter(f"{M}oMath"))),
        ole_objects=len(list(doc_root.iter(f"{W}object"))),
        drawings=len(list(doc_root.iter(f"{W}drawing"))),
        hyperlinks=len(list(doc_root.iter(f"{W}hyperlink"))),
        comment_starts=len(list(doc_root.iter(f"{W}commentRangeStart"))),
        comment_ends=len(list(doc_root.iter(f"{W}commentRangeEnd"))),
        comment_refs=len(list(doc_root.iter(f"{W}commentReference"))),
        vert_aligns=len(list(doc_root.iter(f"{W}vertAlign"))),
    )


@dataclass
class _MarkupState:
    markup: str
    bold_depth: int = 0
    italic_depth: int = 0
    va_stack: list[str] = field(default_factory=list)
    hl_stack: list[str] = field(default_factory=list)
    segments: list[RunSegment] = field(default_factory=list)

    def emit(self, chunk: str) -> None:
        if not chunk:
            return
        cur_va = next(reversed(self.va_stack), None)
        cur_hl = next(reversed(self.hl_stack), None)
        self.segments.append(
            RunSegment(
                text=chunk,
                bold=self.bold_depth > 0,
                italic=self.italic_depth > 0,
                vert_align=cur_va,
                highlight=cur_hl,
            )
        )

    def _apply_open_tag(self, tok: str, hl_color: str | None) -> None:
        if tok == "<b>":
            self.bold_depth += 1
        elif tok == "<i>":
            self.italic_depth += 1
        elif tok == "^{":
            self.va_stack.append("superscript")
        elif tok == "_{":
            self.va_stack.append("subscript")
        elif tok.startswith("<hl:"):
            if hl_color is None or hl_color not in VALID_HIGHLIGHT_COLORS:
                raise ValueError(
                    f"Unsupported highlight color {hl_color!r} in markup: {self.markup!r}"
                )
            self.hl_stack.append(hl_color)

    def _apply_close_tag(self, tok: str) -> None:
        if tok == "</b>":
            if self.bold_depth == 0:
                raise ValueError(f"Unmatched </b> in markup: {self.markup!r}")
            self.bold_depth -= 1
        elif tok == "</i>":
            if self.italic_depth == 0:
                raise ValueError(f"Unmatched </i> in markup: {self.markup!r}")
            self.italic_depth -= 1
        elif tok == "</hl>":
            if not self.hl_stack:
                raise ValueError(f"Unmatched </hl> in markup: {self.markup!r}")
            self.hl_stack.pop()
        elif tok == "}":
            if self.va_stack:
                self.va_stack.pop()
            else:
                self.emit("}")

    def apply_token(self, tok: str, hl_color: str | None) -> None:
        """Update inline formatting stacks for one matched markup token."""
        if tok in {"<b>", "<i>", "^{", "_{"} or tok.startswith("<hl:"):
            self._apply_open_tag(tok, hl_color)
        else:
            self._apply_close_tag(tok)


def parse_markup(markup: str) -> tuple[RunSegment, ...]:
    """Parse inline markup (<b>, <i>, <hl:color>, ^{...}, _{...}) into run segments."""
    state = _MarkupState(markup=markup)
    pos = 0
    for tok_match in MARKUP_TOKEN_RE.finditer(markup):
        state.emit(markup[pos : tok_match.start()])
        state.apply_token(tok_match.group(0), tok_match.group(1))
        pos = tok_match.end()
    state.emit(markup[pos:])
    if state.bold_depth != 0 or state.italic_depth != 0 or state.va_stack or state.hl_stack:
        raise ValueError(
            f"Unclosed markup tags (bold={state.bold_depth}, italic={state.italic_depth}, "
            f"va={state.va_stack}, hl={state.hl_stack}) in: {markup!r}"
        )
    return tuple(state.segments)


_INLINE_STYLE_RPR_TAGS = (
    "vertAlign",
    "highlight",
    "b",
    "bCs",
    "i",
    "iCs",
    "vanish",
    "webHidden",
    "specVanish",
)


def build_base_rpr(p: etree._Element) -> etree._Element:
    """Clone base run properties from the first non-script run, stripping overrides."""
    chosen: etree._Element | None = None
    for run in p.findall(f"{W}r"):
        rpr = run.find(f"{W}rPr")
        if rpr is not None and rpr.find(f"{W}vertAlign") is None:
            chosen = rpr
            break

    out = copy.deepcopy(chosen) if chosen is not None else etree.Element(f"{W}rPr")
    for tag in (
        "vertAlign",
        "highlight",
        "shd",
        "color",
        "rFonts",
        "rStyle",
        "u",
        "b",
        "bCs",
        "i",
        "iCs",
        "caps",
        "smallCaps",
        "vanish",
        "webHidden",
        "specVanish",
    ):
        for el in list(out.findall(f"{W}{tag}")):
            out.remove(el)
    return out


def build_span_base_rpr(run_el: etree._Element | None) -> etree._Element:
    """Clone <w:rPr> from a run, preserving font/size while stripping inline tags."""
    rpr = run_el.find(f"{W}rPr") if run_el is not None else None
    out = copy.deepcopy(rpr) if rpr is not None else etree.Element(f"{W}rPr")
    for tag in _INLINE_STYLE_RPR_TAGS:
        for el in list(out.findall(f"{W}{tag}")):
            out.remove(el)
    return out


def _apply_bold_italic_flags(
    rpr: etree._Element,
    *,
    bold: bool,
    italic: bool,
) -> None:
    if bold:
        if rpr.find(f"{W}b") is None:
            etree.SubElement(rpr, f"{W}b")
        if rpr.find(f"{W}bCs") is None:
            etree.SubElement(rpr, f"{W}bCs")
    if italic:
        if rpr.find(f"{W}i") is None:
            etree.SubElement(rpr, f"{W}i")
        if rpr.find(f"{W}iCs") is None:
            etree.SubElement(rpr, f"{W}iCs")


def _append_tabbed_text(run: etree._Element, text: str) -> None:
    parts = text.split("\t")
    for idx, chunk in enumerate(parts):
        if idx > 0:
            etree.SubElement(run, f"{W}tab")
        if chunk:
            t_el = etree.SubElement(run, f"{W}t")
            t_el.set(XML_SPACE, "preserve")
            t_el.text = chunk


def make_run(seg: RunSegment, base_rpr: etree._Element) -> etree._Element:
    """Construct a <w:r> element from a RunSegment and base <w:rPr>."""
    run = etree.Element(f"{W}r")
    rpr = copy.deepcopy(base_rpr)
    if seg.vert_align is not None:
        va_el = etree.SubElement(rpr, f"{W}vertAlign")
        va_el.set(f"{W}val", seg.vert_align)
    _apply_bold_italic_flags(rpr, bold=seg.bold, italic=seg.italic)
    if seg.highlight is not None:
        hl_el = etree.SubElement(rpr, f"{W}highlight")
        hl_el.set(f"{W}val", seg.highlight)
    if len(rpr) > 0:
        run.append(rpr)
    _append_tabbed_text(run, seg.text)
    return run

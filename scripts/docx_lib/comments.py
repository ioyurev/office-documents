"""Native Word comment creation and removal helpers for OOXML paragraphs and tables."""

from __future__ import annotations

from dataclasses import dataclass

from lxml import etree

from docx_lib.constants import XML_SPACE, W


@dataclass(frozen=True)
class CommentSpec:
    """Metadata and payload for attaching one native Word comment."""

    comment_id: int
    text: str
    author: str
    initials: str
    timestamp_iso: str


def remove_paragraph_comments(
    p: etree._Element,
    comments_root: etree._Element,
) -> int:
    """Remove all comment anchors on p and their matching nodes from comments.xml."""
    comment_ids: set[str] = set()
    for child in list(p):
        if child.tag in (f"{W}commentRangeStart", f"{W}commentRangeEnd"):
            cid = child.get(f"{W}id")
            if cid is not None:
                comment_ids.add(cid)
            p.remove(child)
        elif child.tag == f"{W}r":
            cref = child.find(f"{W}commentReference")
            if cref is not None:
                cid = cref.get(f"{W}id")
                if cid is not None:
                    comment_ids.add(cid)
                p.remove(child)

    removed = 0
    for c_el in list(comments_root.findall(f"{W}comment")):
        if c_el.get(f"{W}id") in comment_ids:
            comments_root.remove(c_el)
            removed += 1
    return removed


def attach_comment(
    p: etree._Element,
    comments_root: etree._Element,
    spec: CommentSpec,
) -> None:
    """Attach a native Word comment range and definition to paragraph p."""
    ppr = p.find(f"{W}pPr")
    insert_idx = list(p).index(ppr) + 1 if ppr is not None else 0
    c_start = etree.Element(f"{W}commentRangeStart")
    c_start.set(f"{W}id", str(spec.comment_id))
    p.insert(insert_idx, c_start)

    c_end = etree.SubElement(p, f"{W}commentRangeEnd")
    c_end.set(f"{W}id", str(spec.comment_id))

    ref_run = etree.SubElement(p, f"{W}r")
    ref_rpr = etree.SubElement(ref_run, f"{W}rPr")
    ref_style = etree.SubElement(ref_rpr, f"{W}rStyle")
    ref_style.set(f"{W}val", "CommentReference")
    c_ref = etree.SubElement(ref_run, f"{W}commentReference")
    c_ref.set(f"{W}id", str(spec.comment_id))

    c_el = etree.SubElement(comments_root, f"{W}comment")
    c_el.set(f"{W}id", str(spec.comment_id))
    c_el.set(f"{W}author", spec.author)
    c_el.set(f"{W}date", spec.timestamp_iso)
    c_el.set(f"{W}initials", spec.initials)
    cp = etree.SubElement(c_el, f"{W}p")
    cr = etree.SubElement(cp, f"{W}r")
    ct = etree.SubElement(cr, f"{W}t")
    ct.set(XML_SPACE, "preserve")
    ct.text = spec.text


def attach_table_comment(
    tbl_el: etree._Element,
    comments_root: etree._Element,
    spec: CommentSpec,
) -> bool:
    """Attach a Word comment to the first paragraph inside a table."""
    first_cell_p = tbl_el.find(f".//{W}tc/{W}p")
    if first_cell_p is None:
        return False
    attach_comment(first_cell_p, comments_root, spec)
    return True

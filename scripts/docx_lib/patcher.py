"""In-memory OOXML patch orchestrator dispatching all PatchOp edits."""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import TYPE_CHECKING

from lxml import etree

from docx_lib.constants import COMMENTS_CONTENT_TYPE, COMMENTS_REL_TYPE, CT, REL, W_NS, W
from docx_lib.fields import clear_vanish_in_document, unlink_fields_in_document
from docx_lib.markup import count_stats
from docx_lib.media import collect_orphaned_media_paths
from docx_lib.models import OoxmlParts, OoxmlPatchOutcome
from docx_lib.patcher_ops import PatchRuntime, PatchState, apply_resolved_edit, resolve_edits
from docx_lib.styles import apply_style_normalization, remove_empty_body_paragraphs
from docx_lib.tables import detect_printable_width_dxa
from docx_lib.validation import ValidationExpected, ValidationXmlParts, validate_ooxml_outcome

if TYPE_CHECKING:
    from collections.abc import Sequence

    from docx_lib.models import DocxStats, MediaInput, PatchManifest


@dataclass(frozen=True)
class _CommentsInit:
    root: etree._Element
    comments_before: int
    next_comment_id: int


@dataclass(frozen=True)
class _FinalizeContext:
    doc_root: etree._Element
    ct_root: etree._Element
    rels_before_root: etree._Element
    rels_root: etree._Element
    comments_root: etree._Element
    styles_root: etree._Element | None
    before_stats: DocxStats
    comments_before: int
    manifest: PatchManifest
    state: PatchState
    extra_rels_xmls: Sequence[bytes]
    has_existing_comments: bool
    vanish_cleared: int = 0
    fields_unlinked: int = 0


def _init_comments_root(
    comments_xml: bytes | None,
    parser: etree.XMLParser,
) -> _CommentsInit:
    if comments_xml is None:
        return _CommentsInit(
            root=etree.Element(f"{W}comments", nsmap={"w": W_NS}),
            comments_before=0,
            next_comment_id=0,
        )
    comments_root = etree.fromstring(comments_xml, parser)
    existing_ids = [int(c.get(f"{W}id", "-1")) for c in comments_root.findall(f"{W}comment")]
    return _CommentsInit(
        root=comments_root,
        comments_before=len(existing_ids),
        next_comment_id=(max(existing_ids) + 1) if existing_ids else 0,
    )


def _ensure_comments_registered(ct_root: etree._Element, rels_root: etree._Element) -> None:
    if not any(
        el.get("PartName") == "/word/comments.xml" for el in ct_root.findall(f"{CT}Override")
    ):
        ov = etree.SubElement(ct_root, f"{CT}Override")
        ov.set("PartName", "/word/comments.xml")
        ov.set("ContentType", COMMENTS_CONTENT_TYPE)
    if not any(
        el.get("Type") == COMMENTS_REL_TYPE for el in rels_root.findall(f"{REL}Relationship")
    ):
        rid_nums: list[int] = []
        for el in rels_root.findall(f"{REL}Relationship"):
            m = re.match(r"^rId(\d+)$", el.get("Id", ""))
            if m:
                rid_nums.append(int(m.group(1)))
        new_rid = f"rId{(max(rid_nums) + 1) if rid_nums else 1}"
        rel_el = etree.SubElement(rels_root, f"{REL}Relationship")
        rel_el.set("Id", new_rid)
        rel_el.set("Type", COMMENTS_REL_TYPE)
        rel_el.set("Target", "comments.xml")


def _drop_unused_rids(
    doc_xml_text: str,
    rels_root: etree._Element,
    removed_rids: list[str],
) -> list[str]:
    dropped_rids: list[str] = []
    for rid in dict.fromkeys(removed_rids):
        if f'"{rid}"' in doc_xml_text:
            continue
        for rel_el in list(rels_root):
            if rel_el.get("Id") == rid:
                rels_root.remove(rel_el)
                dropped_rids.append(rid)
    return dropped_rids


def _finalize_patch_outcome(ctx: _FinalizeContext) -> OoxmlPatchOutcome:
    state = ctx.state
    doc_xml_text = etree.tostring(ctx.doc_root, encoding="unicode")
    dropped_rids = _drop_unused_rids(doc_xml_text, ctx.rels_root, state.removed_rids)

    write_comments = state.comments_added > 0 or ctx.has_existing_comments
    if write_comments:
        _ensure_comments_registered(ctx.ct_root, ctx.rels_root)

    out_doc_xml = etree.tostring(
        ctx.doc_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    out_ct_xml = etree.tostring(
        ctx.ct_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    out_rels_xml = etree.tostring(
        ctx.rels_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    out_comm_xml = (
        etree.tostring(ctx.comments_root, xml_declaration=True, encoding="UTF-8", standalone=True)
        if write_comments
        else None
    )
    out_styles_xml = (
        etree.tostring(ctx.styles_root, xml_declaration=True, encoding="UTF-8", standalone=True)
        if ctx.styles_root is not None
        else None
    )

    orphaned_media = collect_orphaned_media_paths(
        candidate_rids=dropped_rids,
        rels_before_root=ctx.rels_before_root,
        rels_after_xmls=[out_rels_xml, *ctx.extra_rels_xmls],
        written_paths={mw.archive_path for mw in state.media_writes},
    )

    after_stats = validate_ooxml_outcome(
        ValidationXmlParts(
            doc_root=etree.fromstring(out_doc_xml),
            ct_root=etree.fromstring(out_ct_xml),
            rels_root=etree.fromstring(out_rels_xml),
            comm_root=etree.fromstring(out_comm_xml) if out_comm_xml is not None else None,
            styles_root=etree.fromstring(out_styles_xml) if out_styles_xml is not None else None,
        ),
        ValidationExpected(
            before_stats=ctx.before_stats,
            inserted=state.inserted_count,
            deleted=state.deleted_count,
            comments_before=ctx.comments_before,
            comments_added=state.comments_added,
            comments_removed=state.comments_removed,
            assertions=ctx.manifest.assertions,
            tables_inserted=state.tables_inserted,
            tables_deleted=state.tables_deleted,
            drawings_added=state.drawings_added,
            drawings_removed=state.drawings_removed,
            omath_removed=state.omath_removed,
            ole_objects_removed=state.ole_objects_removed,
        ),
    )

    return OoxmlPatchOutcome(
        parts=OoxmlParts(
            document_xml=out_doc_xml,
            content_types_xml=out_ct_xml,
            rels_xml=out_rels_xml,
            comments_xml=out_comm_xml,
            styles_xml=out_styles_xml,
        ),
        before_stats=ctx.before_stats,
        after_stats=after_stats,
        inserted=state.inserted_count,
        deleted=state.deleted_count,
        comments_before=ctx.comments_before,
        comments_added=state.comments_added,
        applied=tuple(state.applied_log),
        comments_removed=state.comments_removed,
        tables_inserted=state.tables_inserted,
        tables_deleted=state.tables_deleted,
        drawings_added=state.drawings_added,
        drawings_removed=state.drawings_removed,
        omath_removed=state.omath_removed,
        ole_objects_removed=state.ole_objects_removed,
        media_replaced=state.media_replaced,
        media_writes=tuple(state.media_writes),
        removed_media_paths=orphaned_media,
        dropped_parts=tuple(dict.fromkeys(state.dropped_parts)),
        vanish_cleared=ctx.vanish_cleared,
        fields_unlinked=ctx.fields_unlinked,
    )


def patch_ooxml_parts(
    parts: OoxmlParts,
    manifest: PatchManifest,
    *,
    timestamp_iso: str,
    media_inputs: dict[str, MediaInput] | None = None,
    extra_rels_xmls: Sequence[bytes] = (),
) -> OoxmlPatchOutcome:
    """Apply manifest edits to in-memory OOXML XML parts (pure Functional Core)."""
    parser = etree.XMLParser(remove_blank_text=False)
    doc_root = etree.fromstring(parts.document_xml, parser)
    ct_root = etree.fromstring(parts.content_types_xml, parser)
    rels_before_root = etree.fromstring(parts.rels_xml, parser)
    rels_root = etree.fromstring(parts.rels_xml, parser)
    styles_root = (
        etree.fromstring(parts.styles_xml, parser) if parts.styles_xml is not None else None
    )
    before_stats = count_stats(doc_root)
    comm_init = _init_comments_root(parts.comments_xml, parser)
    cleanup_logs: list[str] = []
    vanish_cleared = 0
    fields_unlinked = 0
    cleanup = manifest.document_cleanup
    if cleanup is not None:
        if cleanup.clear_vanish:
            vanish_cleared = clear_vanish_in_document(doc_root)
            cleanup_logs.append(f"[DOCUMENT_CLEANUP] vanish_cleared={vanish_cleared}")
        if cleanup.unlink_fields or cleanup.clear_ref_bookmarks:
            u_res = unlink_fields_in_document(
                doc_root, clear_ref_bookmarks=cleanup.clear_ref_bookmarks
            )
            fields_unlinked = u_res.fields_unlinked
            cleanup_logs.append(
                f"[DOCUMENT_CLEANUP] fields_unlinked={u_res.fields_unlinked}, "
                f"runs_removed={u_res.runs_removed}, "
                f"empty_fields_removed={u_res.empty_fields_removed}, "
                f"bookmarks_removed={u_res.bookmarks_removed}"
            )
    resolved = resolve_edits(list(doc_root.iter(f"{W}p")), manifest.edits)
    rt = PatchRuntime(
        doc_root=doc_root,
        ct_root=ct_root,
        rels_root=rels_root,
        comments_root=comm_init.root,
        printable_width=detect_printable_width_dxa(doc_root),
        manifest=manifest,
        timestamp_iso=timestamp_iso,
        media_inputs=media_inputs,
    )
    state = PatchState(next_comment_id=comm_init.next_comment_id, applied_log=cleanup_logs)

    norm = manifest.style_normalization
    if norm is not None:
        apply_style_normalization(doc_root, styles_root, norm)
        state.applied_log.append(
            f"[STYLE_NORMALIZATION] font={norm.font_name!r}, "
            f"body={norm.body_font_size_pt}pt, table={norm.table_font_size_pt}pt"
        )

    for item in resolved:
        apply_resolved_edit(item, rt, state)

    if norm is not None and norm.remove_empty_paragraphs:
        empty_removed = remove_empty_body_paragraphs(doc_root)
        state.deleted_count += empty_removed
        state.applied_log.append(f"[REMOVE_EMPTY_PARAGRAPHS] removed={empty_removed}")

    return _finalize_patch_outcome(
        _FinalizeContext(
            doc_root=doc_root,
            ct_root=ct_root,
            rels_before_root=rels_before_root,
            rels_root=rels_root,
            comments_root=comm_init.root,
            styles_root=styles_root,
            before_stats=before_stats,
            comments_before=comm_init.comments_before,
            manifest=manifest,
            state=state,
            extra_rels_xmls=extra_rels_xmls,
            has_existing_comments=parts.comments_xml is not None,
            vanish_cleared=vanish_cleared,
            fields_unlinked=fields_unlinked,
        )
    )

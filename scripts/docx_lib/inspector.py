"""Read-only OOXML inspector for .docx structure, styles, and segments."""

from __future__ import annotations

import re
import tempfile
import zipfile
from collections import Counter
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import TYPE_CHECKING

from lxml import etree
from ooxml_common.archive import find_office_lock
from ooxml_common.libreoffice import PdfPagesInfo, convert_to_pdf, count_pdf_pages

from docx_lib.constants import PROTECTED_TAGS, M, W
from docx_lib.fields import inspect_fields_and_hidden
from docx_lib.header_footer import inspect_headers_footers
from docx_lib.markup import (
    count_stats,
    normalize_text,
    paragraph_text,
)
from docx_lib.media import extract_drawing_rids
from docx_lib.models import (
    CommentInfo,
    DocxInspectReport,
    OoxmlParts,
    ParagraphInfo,
    TableInfo,
)
from docx_lib.paragraph_format import (
    format_ppr_signature,
    format_rpr_signature,
)
from docx_lib.text_ops import collect_text_segments

if TYPE_CHECKING:
    from collections.abc import Mapping

_MAX_PREVIEW_CITATIONS = 20


@dataclass(frozen=True)
class _StylesHeaderSummary:
    doc_defaults_rpr: str = ""
    doc_defaults_ppr: str = ""
    normal_style_sig: str = ""


@dataclass(frozen=True)
class _RunSigResult:
    run_sigs: tuple[str, ...]
    inline_cnt: int


@dataclass(frozen=True)
class _SingleParagraphResult:
    info: ParagraphInfo
    inline_delta: int


@dataclass(frozen=True)
class _InspectAcc:
    ppr_counts: Counter[str]
    rpr_counts: Counter[str]
    sup_citations: list[str]
    comment_to_paras: dict[str, list[int]]


def _inspect_styles_header(
    styles_xml: bytes | None,
    parser: etree.XMLParser,
) -> _StylesHeaderSummary:
    if styles_xml is None:
        return _StylesHeaderSummary()
    st_root = etree.fromstring(styles_xml, parser)
    doc_def_rpr = ""
    doc_def_ppr = ""
    normal_sig = ""
    doc_def = st_root.find(f"{W}docDefaults")
    if doc_def is not None:
        doc_def_rpr = format_rpr_signature(doc_def.find(f"{W}rPrDefault/{W}rPr"))
        doc_def_ppr = format_ppr_signature(doc_def.find(f"{W}pPrDefault/{W}pPr"))
    for st in st_root.findall(f"{W}style"):
        if st.get(f"{W}styleId") in ("a", "Normal"):
            normal_sig = (
                f"{format_ppr_signature(st.find(f'{W}pPr'))} | "
                f"{format_rpr_signature(st.find(f'{W}rPr'))}"
            )
            break
    return _StylesHeaderSummary(
        doc_defaults_rpr=doc_def_rpr,
        doc_defaults_ppr=doc_def_ppr,
        normal_style_sig=normal_sig,
    )


def _inspect_paragraph_runs(
    idx: int,
    p: etree._Element,
    *,
    in_table: bool,
    rpr_counts: Counter[str],
    sup_citations: list[str],
) -> _RunSigResult:
    run_sigs: list[str] = []
    inline_cnt = 0
    tbl_flag = "Y" if in_table else "N"
    for r in p.iter(f"{W}r"):
        if any(anc.tag == f"{M}oMath" for anc in r.iterancestors()):
            continue
        t_txt = "".join(t.text or "" for t in r.findall(f"{W}t"))
        if not t_txt:
            continue
        rpr = r.find(f"{W}rPr")
        rsig = format_rpr_signature(rpr)
        rpr_counts[f"[TBL={tbl_flag}] {rsig}"] += 1
        if rsig not in run_sigs:
            run_sigs.append(rsig)
        va_el = rpr.find(f"{W}vertAlign") if rpr is not None else None
        va_val = va_el.get(f"{W}val") if va_el is not None else None
        if re.search(r"\[\d+", t_txt):
            if va_val == "superscript":
                sup_citations.append(f"p#{idx:03d}:{t_txt.strip()}")
            else:
                inline_cnt += 1
    return _RunSigResult(run_sigs=tuple(run_sigs), inline_cnt=inline_cnt)


def _inspect_single_paragraph(
    idx: int,
    p: etree._Element,
    *,
    acc: _InspectAcc,
) -> _SingleParagraphResult:
    in_table = any(anc.tag == f"{W}tbl" for anc in p.iterancestors())
    ppr = p.find(f"{W}pPr")
    p_style_el = ppr.find(f"{W}pStyle") if ppr is not None else None
    style_name = p_style_el.get(f"{W}val") if p_style_el is not None else None
    psig = format_ppr_signature(ppr)
    acc.ppr_counts[f"[TBL={'Y' if in_table else 'N'}] {psig}"] += 1

    run_res = _inspect_paragraph_runs(
        idx,
        p,
        in_table=in_table,
        rpr_counts=acc.rpr_counts,
        sup_citations=acc.sup_citations,
    )
    prot_found = tuple(
        etree.QName(tag).localname for tag in PROTECTED_TAGS if p.find(f".//{tag}") is not None
    )
    c_ids: list[str] = []
    for cs in p.findall(f"{W}commentRangeStart"):
        cid = cs.get(f"{W}id")
        if cid is not None and cid not in c_ids:
            c_ids.append(cid)
            acc.comment_to_paras.setdefault(cid, []).append(idx)
    raw_text = paragraph_text(p)
    norm_text = normalize_text(raw_text)
    segs_raw = collect_text_segments(p)
    seg_texts = tuple("".join(t.text or "" for t in seg) for seg in segs_raw)
    has_hidden_ws = bool(seg_texts) and raw_text != norm_text
    info = ParagraphInfo(
        index=idx,
        in_table=in_table,
        style=style_name,
        protected_tags=prot_found,
        hyperlinks=len(p.findall(f".//{W}hyperlink")),
        comment_ids=tuple(c_ids),
        drawing_rids=extract_drawing_rids(p),
        text=norm_text,
        segments=(seg_texts if (bool(prot_found) or len(seg_texts) > 1 or has_hidden_ws) else ()),
        ppr_sig=psig,
        rpr_sigs=run_res.run_sigs,
    )
    return _SingleParagraphResult(info=info, inline_delta=run_res.inline_cnt)


def _inspect_comments(
    comments_xml: bytes | None,
    comment_to_paras: dict[str, list[int]],
    parser: etree.XMLParser,
) -> tuple[CommentInfo, ...]:
    if comments_xml is None:
        return ()
    comm_root = etree.fromstring(comments_xml, parser)
    out: list[CommentInfo] = []
    for c_el in comm_root.findall(f"{W}comment"):
        cid = c_el.get(f"{W}id", "")
        author = c_el.get(f"{W}author", "")
        c_text = normalize_text("".join(t.text or "" for t in c_el.iter(f"{W}t")))
        out.append(
            CommentInfo(
                comment_id=cid,
                author=author,
                text=c_text,
                paragraph_indices=tuple(comment_to_paras.get(cid, [])),
            )
        )
    return tuple(out)


def _inspect_tables(doc_root: etree._Element) -> tuple[TableInfo, ...]:
    out: list[TableInfo] = []
    for t_idx, tbl in enumerate(doc_root.iter(f"{W}tbl")):
        rows = tbl.findall(f"{W}tr")
        first_row = next(iter(rows), None)
        cols = len(first_row.findall(f"{W}tc")) if first_row is not None else 0
        out.append(TableInfo(index=t_idx, rows=len(rows), cols_first_row=cols))
    return tuple(out)


def inspect_ooxml(  # noqa: PLR0913 -- optional inspection metadata fields
    parts: OoxmlParts,
    *,
    target: str,
    size_bytes: int,
    media_files: tuple[str, ...] = (),
    header_footer_parts: Mapping[str, bytes] | None = None,
    lock_file: str | None = None,
    pdf_pages: PdfPagesInfo | None = None,
) -> DocxInspectReport:
    """Inspect OOXML parts and return structured paragraph, table, style, and segment map."""
    parser = etree.XMLParser(remove_blank_text=False)
    doc_root = etree.fromstring(parts.document_xml, parser)
    styles_root = (
        etree.fromstring(parts.styles_xml, parser) if parts.styles_xml is not None else None
    )
    stats = count_stats(doc_root)
    styles_hdr = _inspect_styles_header(parts.styles_xml, parser)
    fields_audit = inspect_fields_and_hidden(doc_root, styles_root)
    hf_res = inspect_headers_footers(
        doc_root,
        parts.rels_xml,
        header_footer_parts if header_footer_parts is not None else {},
        parser,
    )

    acc = _InspectAcc(
        ppr_counts=Counter(),
        rpr_counts=Counter(),
        sup_citations=[],
        comment_to_paras={},
    )
    inline_cit_cnt = 0
    paragraphs_out: list[ParagraphInfo] = []

    for idx, p in enumerate(doc_root.iter(f"{W}p")):
        p_res = _inspect_single_paragraph(idx, p, acc=acc)
        paragraphs_out.append(p_res.info)
        inline_cit_cnt += p_res.inline_delta

    return DocxInspectReport(
        target=target,
        size_bytes=size_bytes,
        stats=stats,
        media=media_files,
        comments=_inspect_comments(parts.comments_xml, acc.comment_to_paras, parser),
        tables=_inspect_tables(doc_root),
        paragraphs=tuple(paragraphs_out),
        doc_defaults_rpr=styles_hdr.doc_defaults_rpr,
        doc_defaults_ppr=styles_hdr.doc_defaults_ppr,
        normal_style_sig=styles_hdr.normal_style_sig,
        ppr_summary=dict(acc.ppr_counts.most_common()),
        rpr_summary=dict(acc.rpr_counts.most_common()),
        superscript_citations=tuple(acc.sup_citations),
        inline_citations_count=inline_cit_cnt,
        headers_footers=hf_res.items,
        has_title_pg=hf_res.has_title_pg,
        lock_file=lock_file,
        pdf_page_count=(pdf_pages.page_count if pdf_pages is not None else None),
        pdf_chars_per_page=(pdf_pages.chars_per_page if pdf_pages is not None else ()),
        fields_count=fields_audit.total_fields,
        hidden_runs=fields_audit.hidden_runs,
        field_issues=fields_audit.field_issues,
    )


def _is_header_footer_part(name: str) -> bool:
    return name.endswith(".xml") and name.startswith(("word/header", "word/footer"))


def inspect_docx_file(
    target_docx: Path,
    *,
    include_pdf_pages: bool = False,
) -> DocxInspectReport:
    """Read a .docx archive on disk in read-only mode and build a DocxInspectReport."""
    if not target_docx.is_file():
        raise FileNotFoundError(f"Target .docx not found: {target_docx}")
    lock_path = find_office_lock(target_docx)
    with zipfile.ZipFile(target_docx, "r") as zf:
        names = set(zf.namelist())
        parts = OoxmlParts(
            document_xml=zf.read("word/document.xml"),
            content_types_xml=zf.read("[Content_Types].xml"),
            rels_xml=zf.read("word/_rels/document.xml.rels"),
            comments_xml=(zf.read("word/comments.xml") if "word/comments.xml" in names else None),
            styles_xml=(zf.read("word/styles.xml") if "word/styles.xml" in names else None),
        )
        hf_parts = {n: zf.read(n) for n in sorted(names) if _is_header_footer_part(n)}
        media = tuple(sorted(n for n in names if n.startswith("word/media/")))
    pdf_info: PdfPagesInfo | None = None
    if include_pdf_pages:
        with tempfile.TemporaryDirectory(prefix="docx_pdf_") as tmp_str:
            pdf_path = convert_to_pdf(target_docx, work_dir=Path(tmp_str))
            pdf_info = count_pdf_pages(pdf_path)
    return inspect_ooxml(
        parts,
        target=str(target_docx),
        size_bytes=target_docx.stat().st_size,
        media_files=media,
        header_footer_parts=hf_parts,
        lock_file=(lock_path.name if lock_path is not None else None),
        pdf_pages=pdf_info,
    )


def render_inspect_markdown(report: DocxInspectReport) -> str:
    """Format a DocxInspectReport as human-readable Markdown."""
    lines = [
        "# DOCX INSPECT REPORT",
        "",
        f"Target: {report.target}",
        f"Size (bytes): {report.size_bytes}",
        f"Stats: {asdict(report.stats)}",
        f"Media ({len(report.media)}): {', '.join(report.media) if report.media else 'none'}",
        f"docDefaults: rPr=[{report.doc_defaults_rpr}] | pPr=[{report.doc_defaults_ppr}]",
        f"Normal style: {report.normal_style_sig or 'none'}",
        (
            f"Citations: superscript={len(report.superscript_citations)} "
            f"({', '.join(report.superscript_citations[:_MAX_PREVIEW_CITATIONS]) or 'none'}), "
            f"inline={report.inline_citations_count}"
        ),
        "",
        "## Style Summary (pPr)",
        *(f"- {cnt:4d}x {sig}" for sig, cnt in report.ppr_summary.items()),
        "",
        "## Style Summary (rPr)",
        *(f"- {cnt:4d}x {sig}" for sig, cnt in report.rpr_summary.items()),
        "",
        *([f"Lock file: {report.lock_file}"] if report.lock_file is not None else []),
        *(
            [
                f"PDF pages: {report.pdf_page_count} "
                f"(chars_per_page={list(report.pdf_chars_per_page)})"
            ]
            if report.pdf_page_count is not None
            else []
        ),
        "",
        f"## Headers & Footers ({len(report.headers_footers)}, titlePg={report.has_title_pg})",
        *(
            f"- {hf.part_name} [{hf.kind} type={hf.ref_type or 'unreferenced'} "
            f"rel={hf.rel_id or 'none'} drawings={hf.drawings} "
            f"fields={list(hf.fields) if hf.fields else []}]: {hf.text!r}"
            for hf in report.headers_footers
        ),
        "",
        f"Fields: total={report.fields_count}, issues={len(report.field_issues)}",
        "",
        f"## Hidden Text ({len(report.hidden_runs)})",
        *(
            f"- p#{hr.paragraph_index:03d} [{','.join(hr.tags)}]: {hr.text!r}"
            for hr in report.hidden_runs
        ),
        "",
        f"## Field Issues ({len(report.field_issues)})",
        *(
            f"- p#{fi.paragraph_index:03d} [{fi.kind}] instr={fi.instruction!r} disp={fi.display!r}"
            for fi in report.field_issues
        ),
        "",
        f"## Comments ({len(report.comments)})",
        *(
            f"- id={c.comment_id} author={c.author!r} "
            f"[{', '.join(f'p#{i}' for i in c.paragraph_indices) or 'unattached'}]: {c.text}"
            for c in report.comments
        ),
        "",
        f"## Tables ({len(report.tables)})",
        *(
            f"- tbl#{t.index}: rows={t.rows}, cols_first_row={t.cols_first_row}"
            for t in report.tables
        ),
        "",
        f"## Paragraphs ({len(report.paragraphs)})",
    ]
    for p in report.paragraphs:
        tbl_flag = "yes" if p.in_table else "no"
        prot_str = ",".join(p.protected_tags) if p.protected_tags else "none"
        style_str = p.style or "none"
        cmt_str = f" [CMT={','.join(p.comment_ids)}]" if p.comment_ids else ""
        rid_str = f" [RID={','.join(p.drawing_rids)}]" if p.drawing_rids else ""
        lines.append(
            f"p#{p.index:03d} [TBL={tbl_flag}] [PROT={prot_str}] "
            f"[HL={p.hyperlinks}] [STYLE={style_str}]{cmt_str}{rid_str} "
            f"[{p.ppr_sig}] | {p.text}"
        )
        if p.segments:
            lines.append(f"  segments({len(p.segments)}): {list(p.segments)!r}")
    return "\n".join(lines)

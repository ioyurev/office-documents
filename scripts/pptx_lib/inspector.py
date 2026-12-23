"""Read-only OOXML inspector for .pptx presentations."""

from __future__ import annotations

from pathlib import PurePosixPath
from typing import TYPE_CHECKING

from ooxml_common.archive import ZipEntry, read_zip_entries
from ooxml_common.xml_utils import parse_xml_bytes

from pptx_lib.constants import (
    CHART_REL_TYPE,
    DML,
    EMU_PER_CM,
    NOTES_SLIDE_REL_TYPE,
    PKG_REL,
    PML,
    REL,
    SLIDE_LAYOUT_REL_TYPE,
)
from pptx_lib.models import PptxInspectReport, PptxPatchError, ShapeSummary, SlideInfo

if TYPE_CHECKING:
    from collections.abc import Mapping
    from pathlib import Path

    from lxml import etree

_CM_DECIMALS = 2


def _normalize_target(base_part: str, target: str) -> str:
    base_dir = PurePosixPath(base_part).parent
    joined = (base_dir / target.replace("\\", "/")).parts
    stack: list[str] = []
    for part in joined:
        if part in {"", "."}:
            continue
        if part == "..":
            if stack:
                stack.pop()
        else:
            stack.append(part)
    return "/".join(stack)


def _part_rels_path(part_path: str) -> str:
    pure = PurePosixPath(part_path)
    return str(pure.parent / "_rels" / f"{pure.name}.rels")


def read_part_rels(entries: Mapping[str, ZipEntry], part_path: str) -> dict[str, tuple[str, str]]:
    """Return {rel_id: (rel_type, normalized_target)} for a part's .rels file."""
    rels_entry = entries.get(_part_rels_path(part_path))
    if rels_entry is None:
        return {}
    rels_root = parse_xml_bytes(rels_entry.data)
    out: dict[str, tuple[str, str]] = {}
    for rel_el in rels_root.findall(f"{PKG_REL}Relationship"):
        if rel_el.get("TargetMode") == "External":
            continue
        rid = rel_el.get("Id")
        rtype = rel_el.get("Type", "")
        target = rel_el.get("Target")
        if rid and target:
            out[rid] = (rtype, _normalize_target(part_path, target))
    return out


def resolve_slide_paths(entries: Mapping[str, ZipEntry]) -> tuple[str, ...]:
    """Resolve slide XML paths in exact <p:sldIdLst> presentation order."""
    pres_entry = entries.get("ppt/presentation.xml")
    if pres_entry is None:
        raise PptxPatchError("Archive is missing ppt/presentation.xml.")
    pres_root = parse_xml_bytes(pres_entry.data)
    pres_rels = read_part_rels(entries, "ppt/presentation.xml")
    paths: list[str] = []
    for sld_id in pres_root.findall(f"./{PML}sldIdLst/{PML}sldId"):
        rid = sld_id.get(f"{REL}id")
        if rid is None or rid not in pres_rels:
            raise PptxPatchError(f"Presentation slide entry references missing rel: {rid!r}")
        _, target_path = pres_rels[rid]
        if target_path not in entries:
            raise PptxPatchError(f"Slide XML part missing from archive: {target_path!r}")
        paths.append(target_path)
    return tuple(paths)


def resolve_notes_path(entries: Mapping[str, ZipEntry], slide_path: str) -> str | None:
    """Return the notesSlide XML archive path linked from slide_path, or None."""
    rels = read_part_rels(entries, slide_path)
    return next(
        (target for rtype, target in rels.values() if rtype == NOTES_SLIDE_REL_TYPE),
        None,
    )


def drawing_paragraph_text(p_el: etree._Element) -> str:
    """Extract concatenated text from all <a:t> elements in a DrawingML paragraph."""
    return "".join(t_el.text or "" for t_el in p_el.iter(f"{DML}t"))


def _read_slide_dimensions_cm(pres_root: etree._Element) -> tuple[float | None, float | None]:
    sld_sz = pres_root.find(f"{PML}sldSz")
    if sld_sz is None:
        return None, None
    cx_raw = sld_sz.get("cx", "")
    cy_raw = sld_sz.get("cy", "")
    if cx_raw.isdigit() and cy_raw.isdigit():
        return (
            round(int(cx_raw) / EMU_PER_CM, _CM_DECIMALS),
            round(int(cy_raw) / EMU_PER_CM, _CM_DECIMALS),
        )
    return None, None


def _read_layout_name(entries: Mapping[str, ZipEntry], layout_path: str) -> str | None:
    entry = entries.get(layout_path)
    if entry is None:
        return None
    root = parse_xml_bytes(entry.data)
    c_sld = root.find(f"{PML}cSld")
    return c_sld.get("name") if c_sld is not None else None


def _collect_shape_summaries(sp_tree: etree._Element) -> tuple[list[ShapeSummary], str | None]:
    summaries: list[ShapeSummary] = []
    slide_title: str | None = None
    for child in sp_tree:
        if not isinstance(child.tag, str):
            continue
        if child.tag == f"{PML}sp":
            c_nv_pr = child.find(f"{PML}nvSpPr/{PML}cNvPr")
            sid = c_nv_pr.get("id", "") if c_nv_pr is not None else ""
            sname = c_nv_pr.get("name", "") if c_nv_pr is not None else ""
            paras = tuple(
                txt for p_el in child.findall(f".//{DML}p") if (txt := drawing_paragraph_text(p_el))
            )
            ph = child.find(f"{PML}nvSpPr/{PML}nvPr/{PML}ph")
            if slide_title is None and ph is not None and ph.get("type") in {"title", "ctrTitle"}:
                slide_title = " ".join(paras) if paras else None
            summaries.append(
                ShapeSummary(shape_id=sid, name=sname, kind="shape", text_paragraphs=paras)
            )
        elif child.tag == f"{PML}graphicFrame":
            c_nv_pr = child.find(f"{PML}nvGraphicFramePr/{PML}cNvPr")
            sid = c_nv_pr.get("id", "") if c_nv_pr is not None else ""
            sname = c_nv_pr.get("name", "") if c_nv_pr is not None else ""
            tbl = child.find(f".//{DML}tbl")
            if tbl is not None:
                rows = tbl.findall(f"{DML}tr")
                first_row = next(iter(rows), None)
                cols = len(first_row.findall(f"{DML}tc")) if first_row is not None else 0
                summaries.append(
                    ShapeSummary(
                        shape_id=sid,
                        name=sname,
                        kind="table",
                        table_rows=len(rows),
                        table_cols=cols,
                    )
                )
            else:
                summaries.append(ShapeSummary(shape_id=sid, name=sname, kind="graphicFrame"))
        elif child.tag == f"{PML}pic":
            c_nv_pr = child.find(f"{PML}nvPicPr/{PML}cNvPr")
            sid = c_nv_pr.get("id", "") if c_nv_pr is not None else ""
            sname = c_nv_pr.get("name", "") if c_nv_pr is not None else ""
            summaries.append(ShapeSummary(shape_id=sid, name=sname, kind="picture"))
        elif child.tag == f"{PML}grpSp":
            nested, nested_title = _collect_shape_summaries(child)  # noqa: PU001 -- recursive group unpack
            summaries.extend(nested)
            if slide_title is None:
                slide_title = nested_title
    return summaries, slide_title


def read_notes_text(entries: Mapping[str, ZipEntry], slide_path: str) -> str | None:
    """Extract concatenated body paragraphs from slide_path's linked notesSlide."""
    notes_path = resolve_notes_path(entries, slide_path)
    if notes_path is None or notes_path not in entries:
        return None
    notes_root = parse_xml_bytes(entries[notes_path].data)
    lines = [
        txt
        for sp in notes_root.iter(f"{PML}sp")
        for ph in sp.findall(f"{PML}nvSpPr/{PML}nvPr/{PML}ph")
        if ph.get("type") == "body"
        for p_el in sp.findall(f".//{DML}p")
        if (txt := drawing_paragraph_text(p_el))
    ]
    return "\n".join(lines) if lines else ""


def inspect_pptx_entries(
    entries: Mapping[str, ZipEntry],
    *,
    target: str,
    size_bytes: int,
) -> PptxInspectReport:
    """Inspect in-memory .pptx archive entries and return a PptxInspectReport."""
    pres_entry = entries.get("ppt/presentation.xml")
    if pres_entry is None:
        raise PptxPatchError("Archive is missing ppt/presentation.xml.")
    pres_root = parse_xml_bytes(pres_entry.data)
    width_cm, height_cm = _read_slide_dimensions_cm(pres_root)  # noqa: PU001 -- internal dimension pair

    layout_paths = sorted(
        n for n in entries if n.startswith("ppt/slideLayouts/") and n.endswith(".xml")
    )
    layouts = tuple(
        name for lp in layout_paths if (name := _read_layout_name(entries, lp)) is not None
    )
    media_files = tuple(sorted(n for n in entries if n.startswith("ppt/media/")))

    slide_paths = resolve_slide_paths(entries)
    slides_out: list[SlideInfo] = []
    for idx, s_path in enumerate(slide_paths, start=1):
        s_root = parse_xml_bytes(entries[s_path].data)
        s_rels = read_part_rels(entries, s_path)
        layout_target = next(
            (t for rtype, t in s_rels.values() if rtype == SLIDE_LAYOUT_REL_TYPE), None
        )
        layout_name = _read_layout_name(entries, layout_target) if layout_target else None
        sp_tree = s_root.find(f"{PML}cSld/{PML}spTree")
        shapes: list[ShapeSummary] = []
        title: str | None = None
        if sp_tree is not None:
            shapes, title = _collect_shape_summaries(sp_tree)  # noqa: PU001 -- internal summary pair
        chart_cnt = sum(1 for rtype, _ in s_rels.values() if rtype == CHART_REL_TYPE)
        ole_cnt = len(list(s_root.iter(f"{PML}oleObj")))
        pic_cnt = sum(1 for sh in shapes if sh.kind == "picture")
        slides_out.append(
            SlideInfo(
                number=idx,
                xml_path=s_path,
                layout_name=layout_name,
                title=title,
                shapes=tuple(shapes),
                notes_text=read_notes_text(entries, s_path),
                image_count=pic_cnt,
                chart_count=chart_cnt,
                ole_count=ole_cnt,
            )
        )

    return PptxInspectReport(
        target=target,
        size_bytes=size_bytes,
        width_cm=width_cm,
        height_cm=height_cm,
        slide_count=len(slides_out),
        layouts=layouts,
        media_files=media_files,
        slides=tuple(slides_out),
    )


def inspect_pptx_file(target_pptx: Path) -> PptxInspectReport:
    """Read a .pptx archive on disk in read-only mode and build a PptxInspectReport."""
    if not target_pptx.is_file():
        raise FileNotFoundError(f"Target .pptx not found: {target_pptx}")
    entries = read_zip_entries(target_pptx)
    return inspect_pptx_entries(
        entries,
        target=str(target_pptx),
        size_bytes=target_pptx.stat().st_size,
    )


def render_inspect_markdown(report: PptxInspectReport) -> str:
    """Format a PptxInspectReport as human-readable Markdown."""
    dims = f"{report.width_cm} x {report.height_cm} cm" if report.width_cm else "unknown"
    lines = [
        "# PPTX INSPECT REPORT",
        "",
        f"Target: {report.target}",
        f"Size (bytes): {report.size_bytes}",
        f"Dimensions: {dims}, Slides: {report.slide_count}, Media: {len(report.media_files)}",
        f"Layouts ({len(report.layouts)}): {', '.join(report.layouts) if report.layouts else 'none'}",
    ]
    for sl in report.slides:
        lines.extend(
            [
                "",
                f"## Slide {sl.number} ({sl.xml_path}, layout={sl.layout_name or 'none'})",
                f"Title: {sl.title or 'none'} | pics={sl.image_count}, charts={sl.chart_count}, ole={sl.ole_count}",
            ]
        )
        for sh in sl.shapes:
            if sh.kind == "table":
                lines.append(f"- [TABLE {sh.name!r}] {sh.table_rows}x{sh.table_cols}")
            elif sh.text_paragraphs:
                joined = " | ".join(sh.text_paragraphs)
                lines.append(f"- [{sh.kind} {sh.name!r}] {joined}")
        if sl.notes_text:
            lines.append(f"- [NOTES] {sl.notes_text}")
    return "\n".join(lines)

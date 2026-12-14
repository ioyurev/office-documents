"""Integration tests for patch_ooxml_parts, apply_patch, and CLI error codes."""

from __future__ import annotations

import json
import zipfile
from typing import TYPE_CHECKING

import docx_patch
import pytest
from conftest import FIXED_TS
from conftest import make_sample_ooxml_parts as _sample_ooxml_parts
from conftest import write_sample_docx as _write_sample_docx
from docx_lib.archive import ApplyOptions, apply_patch
from docx_lib.constants import CT, M_NS, R_NS, REL, W_NS, W
from docx_lib.manifest import parse_manifest_data
from docx_lib.models import (
    AnchorMatchError,
    DocxLockError,
    InvariantViolationError,
    OoxmlParts,
    ProtectedNodeError,
)
from docx_lib.patcher import patch_ooxml_parts
from lxml import etree

if TYPE_CHECKING:
    from pathlib import Path


def test_patch_ooxml_parts_all_ops_and_hyperlink_cleanup() -> None:
    parts = _sample_ooxml_parts()
    manifest = parse_manifest_data(
        {
            "comment_author": "Reviewer A",
            "comment_initials": "RA",
            "edits": [
                {
                    "id": "E-REP",
                    "op": "replace",
                    "match": {"startswith": "Address:"},
                    "markup": "Address: La_{2}O_{3} clean",
                    "comment": "Removed link",
                },
                {
                    "id": "E-CMT",
                    "op": "comment_only",
                    "match": {"startswith": "Formula paragraph"},
                    "comment": "Check formula units",
                },
                {
                    "id": "E-DEL",
                    "op": "delete",
                    "match": {"equals": "Obsolete duplicate paragraph"},
                },
                {
                    "id": "E-INS",
                    "op": "insert_after",
                    "match": {"equals": "Anchor for insertion"},
                    "markup": "Inserted ^{4}S_{3/2} paragraph",
                },
            ],
            "assertions": {
                "forbidden_substrings": ["Old Link", "Obsolete duplicate"],
                "required_substrings": ["clean", "Inserted"],
                "max_removed_hyperlinks": 1,
            },
        }
    )

    outcome = patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert outcome.inserted == 1
    assert outcome.deleted == 1
    assert outcome.comments_before == 0
    assert outcome.comments_added == 2
    assert outcome.after_stats.paragraphs == outcome.before_stats.paragraphs
    assert outcome.after_stats.omath == 1
    assert outcome.after_stats.hyperlinks == 0
    assert outcome.after_stats.comment_starts == 2
    assert outcome.after_stats.vert_aligns == 4
    assert outcome.parts.comments_xml is not None

    rels_root = etree.fromstring(outcome.parts.rels_xml)
    rel_ids = {el.get("Id") for el in rels_root.findall(f"{REL}Relationship")}
    assert "rId2" not in rel_ids

    comm_root = etree.fromstring(outcome.parts.comments_xml)
    comm_ids = [el.get(f"{W}id") for el in comm_root.findall(f"{W}comment")]
    comm_dates = {el.get(f"{W}date") for el in comm_root.findall(f"{W}comment")}
    assert comm_ids == ["0", "1"]
    assert comm_dates == {FIXED_TS}


def test_patch_ooxml_parts_appends_to_existing_comments() -> None:
    parts = _sample_ooxml_parts()
    first_manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-1",
                    "op": "comment_only",
                    "match": {"equals": "Anchor for insertion"},
                    "comment": "First note",
                }
            ]
        }
    )
    first_outcome = patch_ooxml_parts(parts, first_manifest, timestamp_iso=FIXED_TS)

    second_manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-2",
                    "op": "comment_only",
                    "match": {"startswith": "Formula paragraph"},
                    "comment": "Second note",
                }
            ]
        }
    )
    second_outcome = patch_ooxml_parts(first_outcome.parts, second_manifest, timestamp_iso=FIXED_TS)

    assert second_outcome.comments_before == 1
    assert second_outcome.comments_added == 1
    assert second_outcome.parts.comments_xml is not None

    comm_root = etree.fromstring(second_outcome.parts.comments_xml)
    comm_ids = [el.get(f"{W}id") for el in comm_root.findall(f"{W}comment")]
    assert comm_ids == ["0", "1"]

    ct_root = etree.fromstring(second_outcome.parts.content_types_xml)
    ct_matches = [
        el for el in ct_root.findall(f"{CT}Override") if el.get("PartName") == "/word/comments.xml"
    ]
    assert len(ct_matches) == 1


def test_patch_ooxml_parts_rejects_protected_ambiguous_and_invariant_errors() -> None:
    parts = _sample_ooxml_parts()

    protected_manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-PROT",
                    "op": "replace",
                    "match": {"startswith": "Formula paragraph"},
                    "markup": "Overwrite math",
                }
            ]
        }
    )
    with pytest.raises(ProtectedNodeError):
        patch_ooxml_parts(parts, protected_manifest, timestamp_iso=FIXED_TS)

    ambiguous_manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-AMB",
                    "op": "delete",
                    "match": {"equals": "Duplicate anchor text"},
                }
            ]
        }
    )
    with pytest.raises(AnchorMatchError):
        patch_ooxml_parts(parts, ambiguous_manifest, timestamp_iso=FIXED_TS)

    bad_assert_manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-INV",
                    "op": "replace",
                    "match": {"startswith": "Address:"},
                    "markup": "Address: clean",
                }
            ],
            "assertions": {"forbidden_substrings": ["Anchor for insertion"]},
        }
    )
    with pytest.raises(InvariantViolationError):
        patch_ooxml_parts(parts, bad_assert_manifest, timestamp_iso=FIXED_TS)


def test_apply_patch_dry_run_and_commit_preserve_media(tmp_path: Path) -> None:
    docx_file = tmp_path / "sample.docx"
    expected_media = _write_sample_docx(docx_file, _sample_ooxml_parts())
    original_bytes = docx_file.read_bytes()

    manifest = parse_manifest_data(
        {
            "comment_author": "Tester",
            "comment_initials": "TS",
            "edits": [
                {
                    "id": "E-1",
                    "op": "replace",
                    "match": {"equals": "Anchor for insertion"},
                    "markup": "Updated ^{2}H_{11/2}",
                    "comment": "Verified",
                }
            ],
        }
    )

    dry_report = apply_patch(
        docx_file,
        manifest,
        options=ApplyOptions(dry_run=True, timestamp_iso=FIXED_TS),
    )
    assert dry_report.dry_run is True
    assert docx_file.read_bytes() == original_bytes

    cand_file = tmp_path / "cand.docx"
    commit_report = apply_patch(
        docx_file,
        manifest,
        options=ApplyOptions(candidate_path=cand_file, dry_run=False, timestamp_iso=FIXED_TS),
    )
    assert commit_report.dry_run is False
    assert commit_report.comments_added == 1
    assert cand_file.is_file()

    with zipfile.ZipFile(docx_file, "r") as zf:
        assert zf.testzip() is None
        assert zf.read("word/media/image1.png") == expected_media
        assert "word/comments.xml" in zf.namelist()


def test_apply_patch_fails_when_word_lock_file_present(tmp_path: Path) -> None:
    docx_file = tmp_path / "sample.docx"
    _write_sample_docx(docx_file, _sample_ooxml_parts())
    (tmp_path / "~$sample.docx").write_bytes(b"lock")

    manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-1",
                    "op": "delete",
                    "match": {"equals": "Obsolete duplicate paragraph"},
                }
            ]
        }
    )
    with pytest.raises(DocxLockError):
        apply_patch(
            docx_file,
            manifest,
            options=ApplyOptions(timestamp_iso=FIXED_TS),
        )


def test_cli_main_json_output_and_exit_codes(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    docx_file = tmp_path / "cli_sample.docx"
    _write_sample_docx(docx_file, _sample_ooxml_parts())
    manifest_file = tmp_path / "edits.json"
    manifest_file.write_text(
        json.dumps(
            {
                "edits": [
                    {
                        "id": "CLI-1",
                        "op": "comment_only",
                        "match": {"equals": "Anchor for insertion"},
                        "comment": "CLI note",
                    }
                ]
            }
        ),
        encoding="utf-8",
    )

    rc_ok = docx_patch.main([str(docx_file), str(manifest_file), "--format", "json"])
    captured_ok = capsys.readouterr()
    assert rc_ok == 0
    assert captured_ok.err == ""
    payload = json.loads(captured_ok.out)
    assert payload["comments_added"] == 1

    bad_manifest = tmp_path / "bad.json"
    bad_manifest.write_text("{invalid", encoding="utf-8")
    assert docx_patch.main([str(docx_file), str(bad_manifest)]) == 2

    missing_docx = tmp_path / "missing.docx"
    assert docx_patch.main([str(missing_docx), str(manifest_file)]) == 3

    miss_anchor_manifest = tmp_path / "miss.json"
    miss_anchor_manifest.write_text(
        json.dumps(
            {
                "edits": [
                    {
                        "id": "CLI-MISS",
                        "op": "delete",
                        "match": {"equals": "Nonexistent text"},
                    }
                ]
            }
        ),
        encoding="utf-8",
    )
    assert docx_patch.main([str(docx_file), str(miss_anchor_manifest)]) == 4


def test_sym_matching_and_replace_existing_comments() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" '
        f'xmlns:m="{M_NS}" xmlns:r="{R_NS}">'
        "<w:body>"
        "<w:p><w:r><w:t>R=1-(max</w:t>"
        '<w:sym w:font="Symbol" w:char="F07C"/>'
        "<w:t>FIR</w:t>"
        '<w:sym w:font="Symbol" w:char="F07C"/>'
        "<w:t>)</w:t></w:r></w:p>"
        "<w:p><w:r><w:t>Second paragraph</w:t></w:r></w:p>"
        "</w:body></w:document>"
    ).encode()
    base_parts = _sample_ooxml_parts()
    parts = OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base_parts.content_types_xml,
        rels_xml=base_parts.rels_xml,
        comments_xml=None,
    )

    first_manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-SYM",
                    "op": "comment_only",
                    "match": {"startswith": "R=1-(max|FIR|)"},
                    "comment": "Old comment 1",
                },
                {
                    "id": "E-P2",
                    "op": "replace",
                    "match": {"equals": "Second paragraph"},
                    "markup": "Second paragraph v1",
                    "comment": "Old comment 2",
                },
            ]
        }
    )
    first_out = patch_ooxml_parts(parts, first_manifest, timestamp_iso=FIXED_TS)
    assert first_out.comments_added == 2
    assert first_out.comments_removed == 0

    second_manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-SYM-UPD",
                    "op": "comment_only",
                    "match": {"startswith": "R=1-(max|FIR|)"},
                    "comment": "New verified comment 1",
                    "replace_existing_comments": True,
                },
                {
                    "id": "E-P2-UPD",
                    "op": "replace",
                    "match": {"equals": "Second paragraph v1"},
                    "markup": "Second paragraph v2",
                    "comment": "New verified comment 2",
                    "replace_existing_comments": True,
                },
            ]
        }
    )
    second_out = patch_ooxml_parts(first_out.parts, second_manifest, timestamp_iso=FIXED_TS)
    assert second_out.comments_before == 2
    assert second_out.comments_removed == 2
    assert second_out.comments_added == 2
    assert second_out.after_stats.comment_starts == 2
    assert second_out.parts.comments_xml is not None

    comm_text = second_out.parts.comments_xml.decode("utf-8")
    assert "Old comment 1" not in comm_text
    assert "Old comment 2" not in comm_text
    assert "New verified comment 1" in comm_text
    assert "New verified comment 2" in comm_text


def test_replace_substring_preserves_omath_across_split_runs() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" '
        f'xmlns:m="{M_NS}" xmlns:r="{R_NS}">'
        "<w:body><w:p>"
        "<m:oMath><m:r><m:t>dT=1/Sr</m:t></m:r></m:oMath>"
        '<w:r><w:t xml:space="preserve"> (5), see [</w:t></w:r>'
        "<w:r><w:t>57</w:t></w:r>"
        '<w:r><w:t xml:space="preserve">]. Formula [</w:t></w:r>'
        "<w:r><w:t>57</w:t></w:r>"
        "<w:r><w:t>]:</w:t></w:r>"
        "</w:p></w:body></w:document>"
    ).encode()
    base_parts = _sample_ooxml_parts()
    parts = OoxmlParts(
        document_xml=doc_xml,
        content_types_xml=base_parts.content_types_xml,
        rels_xml=base_parts.rels_xml,
        comments_xml=None,
    )

    manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-SUB",
                    "op": "replace_substring",
                    "match": {"contains": ["Formula [57]:"]},
                    "replacements": [{"old": "[57]", "new": "[38]", "expected_count": 2}],
                }
            ],
            "assertions": {
                "forbidden_substrings": ["[57]"],
                "required_substrings": ["see [38]. Formula [38]:"],
            },
        }
    )
    out = patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert out.after_stats.omath == 1

    bad_count_manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-BAD",
                    "op": "replace_substring",
                    "match": {"contains": ["Formula [57]:"]},
                    "replacements": [{"old": "[57]", "new": "[38]", "expected_count": 1}],
                }
            ]
        }
    )
    with pytest.raises(AnchorMatchError):
        patch_ooxml_parts(parts, bad_count_manifest, timestamp_iso=FIXED_TS)


def test_match_rule_occurrence_deletes_second_duplicate_only() -> None:
    parts = _sample_ooxml_parts()
    manifest = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-DUP2",
                    "op": "delete",
                    "match": {
                        "equals": "Duplicate anchor text",
                        "occurrence": 2,
                    },
                }
            ]
        }
    )
    out = patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert out.deleted == 1
    assert out.after_stats.paragraphs == out.before_stats.paragraphs - 1
    assert "Duplicate anchor text" in out.parts.document_xml.decode("utf-8")

    too_high = parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-DUP3",
                    "op": "delete",
                    "match": {
                        "equals": "Duplicate anchor text",
                        "occurrence": 3,
                    },
                }
            ]
        }
    )
    with pytest.raises(AnchorMatchError):
        patch_ooxml_parts(parts, too_high, timestamp_iso=FIXED_TS)

    with pytest.raises(ValueError, match="positive integer"):
        parse_manifest_data(
            {
                "edits": [
                    {
                        "id": "E-BAD-OCC",
                        "op": "delete",
                        "match": {"equals": "x", "occurrence": 0},
                    }
                ]
            }
        )


def test_has_drawing_filter_skips_drawing_paragraph_on_empty_delete() -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" '
        f'xmlns:m="{M_NS}" xmlns:r="{R_NS}">'
        "<w:body>"
        "<w:p><w:r><w:drawing/></w:r></w:p>"
        "<w:p/>"
        "<w:p><w:r><w:t>Keep me</w:t></w:r></w:p>"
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
            "edits": [
                {
                    "id": "E-DEL-EMPTY",
                    "op": "delete",
                    "match": {"equals": "", "has_drawing": False},
                }
            ]
        }
    )
    outcome = patch_ooxml_parts(parts, manifest, timestamp_iso=FIXED_TS)
    assert outcome.deleted == 1
    assert outcome.after_stats.paragraphs == 2
    assert outcome.after_stats.drawings == 1

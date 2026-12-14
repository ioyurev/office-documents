"""Classical unit tests for docx_lib.manifest validation and assertions."""

from __future__ import annotations

import pytest
from docx_lib import manifest as docx_patch


def test_parse_manifest_data_validation_and_errors() -> None:
    manifest = docx_patch.parse_manifest_data(
        {
            "comment_author": "Reviewer A",
            "comment_initials": "RA",
            "edits": [
                {
                    "id": "E-1",
                    "op": "replace",
                    "match": {"startswith": "Address:"},
                    "markup": "Address: Clean",
                }
            ],
            "assertions": {"forbidden_substrings": ["Old"]},
        }
    )
    assert manifest.comment_author == "Reviewer A"
    assert manifest.comment_initials == "RA"
    assert len(manifest.edits) == 1

    with pytest.raises(TypeError):
        docx_patch.parse_manifest_data(["not-a-dict"])
    with pytest.raises(ValueError, match="cannot be empty"):
        docx_patch.parse_manifest_data({"edits": [{"op": "delete", "match": {}}]})
    with pytest.raises(ValueError, match="requires 'markup'"):
        docx_patch.parse_manifest_data({"edits": [{"op": "replace", "match": {"equals": "x"}}]})
    with pytest.raises(ValueError, match="requires 'comment'"):
        docx_patch.parse_manifest_data(
            {"edits": [{"op": "comment_only", "match": {"equals": "x"}}]}
        )


def test_parse_manifest_rejects_self_contradictory_forbidden_substrings() -> None:
    with pytest.raises(ValueError, match="Self-contradictory manifest"):
        docx_patch.parse_manifest_data(
            {
                "edits": [
                    {
                        "id": "E-1",
                        "op": "replace",
                        "match": {"equals": "old"},
                        "markup": "fluorescence intensity ratio",
                    }
                ],
                "assertions": {
                    "forbidden_substrings": ["luorescence"],
                    "required_substrings": ["fluorescence intensity ratio"],
                },
            }
        )

    with pytest.raises(ValueError, match="Self-contradictory manifest"):
        docx_patch.parse_manifest_data(
            {
                "edits": [
                    {
                        "id": "E-2",
                        "op": "insert_after",
                        "match": {"equals": "anchor"},
                        "markup": "Placeholder for [48] reference",
                    }
                ],
                "assertions": {
                    "forbidden_substrings": ["[48]"],
                },
            }
        )

    with pytest.raises(ValueError, match="Self-contradictory manifest"):
        docx_patch.parse_manifest_data(
            {
                "edits": [
                    {
                        "id": "E-3",
                        "op": "replace_substring",
                        "match": {"equals": "anchor"},
                        "replacements": [{"old": "[57]", "new": "ref [57]"}],
                    }
                ],
                "assertions": {
                    "forbidden_substrings": ["[57]"],
                },
            }
        )


def test_parse_manifest_validates_table_specs_and_forbidden_table_text() -> None:
    with pytest.raises(ValueError, match="inconsistent column count"):
        docx_patch.parse_manifest_data(
            {
                "edits": [
                    {
                        "id": "E-COLS",
                        "op": "insert_table_after",
                        "match": {"equals": "anchor"},
                        "table": {"headers": ["A", "B"], "rows": [["1"]]},
                    }
                ]
            }
        )

    with pytest.raises(ValueError, match="at least one header or data row"):
        docx_patch.parse_manifest_data(
            {
                "edits": [
                    {
                        "id": "E-EMPTY-TBL",
                        "op": "insert_table_after",
                        "match": {"equals": "anchor"},
                        "table": {"headers": [], "rows": []},
                    }
                ]
            }
        )

    with pytest.raises(ValueError, match="Self-contradictory manifest"):
        docx_patch.parse_manifest_data(
            {
                "edits": [
                    {
                        "id": "E-FORB-TBL",
                        "op": "insert_table_after",
                        "match": {"equals": "anchor"},
                        "table": {
                            "headers": ["Col"],
                            "rows": [["bad-val"]],
                        },
                    }
                ],
                "assertions": {"forbidden_substrings": ["bad-val"]},
            }
        )

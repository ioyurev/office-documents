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

    with pytest.raises(ValueError, match="Self-contradictory manifest"):
        docx_patch.parse_manifest_data(
            {
                "edits": [
                    {
                        "id": "E-4",
                        "op": "replace_substring",
                        "match": {"equals": "anchor"},
                        "replacements": [{"old": "bad", "markup": "<b>bad</b>_{1}"}],
                    }
                ],
                "assertions": {
                    "forbidden_substrings": ["bad1"],
                },
            }
        )


def test_parse_manifest_validates_substring_markup_and_whole_segment() -> None:
    parsed = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-SUB-MK",
                    "op": "replace_substring",
                    "match": {"equals": "anchor"},
                    "replacements": [
                        {"old": "2.5σ_sys", "markup": "2.5σ_{sys}", "whole_segment": True}
                    ],
                }
            ]
        }
    )
    rep = next(iter(next(iter(parsed.edits)).replacements))
    assert rep.markup == "2.5σ_{sys}"
    assert rep.new is None
    assert rep.whole_segment is True

    with pytest.raises(ValueError, match="exactly one of 'new' or 'markup'"):
        docx_patch.parse_manifest_data(
            {
                "edits": [
                    {
                        "id": "E-BOTH",
                        "op": "replace_substring",
                        "match": {"equals": "anchor"},
                        "replacements": [{"old": "a", "new": "b", "markup": "c"}],
                    }
                ]
            }
        )

    with pytest.raises(ValueError, match="cannot combine 'markup'"):
        docx_patch.parse_manifest_data(
            {
                "edits": [
                    {
                        "id": "E-MIX",
                        "op": "replace_substring",
                        "match": {"equals": "anchor"},
                        "replacements": [{"old": "a", "markup": "b", "set_bold": True}],
                    }
                ]
            }
        )

    with pytest.raises(ValueError, match="Unclosed markup"):
        docx_patch.parse_manifest_data(
            {
                "edits": [
                    {
                        "id": "E-UNCLOSED",
                        "op": "replace_substring",
                        "match": {"equals": "anchor"},
                        "replacements": [{"old": "a", "markup": "σ_{sys"}],
                    }
                ]
            }
        )

    math_manifest = docx_patch.parse_manifest_data(
        {
            "edits": [
                {
                    "id": "E-MATH-SUB",
                    "op": "replace_substring",
                    "match": {"equals": ""},
                    "replacements": [
                        {"old": "m,1", "new": "пл,1", "whole_segment": True, "in_math": True}
                    ],
                },
                {
                    "id": "E-RESIZE",
                    "op": "format_only",
                    "match": {"equals": "", "has_drawing": True},
                    "target_width_cm": 15.9,
                },
            ]
        }
    )
    e_iter = iter(math_manifest.edits)
    e_math = next(e_iter)
    e_resize = next(e_iter)
    assert next(iter(e_math.replacements)).in_math is True
    assert e_resize.target_width_cm == 15.9

    with pytest.raises(ValueError, match="cannot combine 'in_math'"):
        docx_patch.parse_manifest_data(
            {
                "edits": [
                    {
                        "id": "E-MATH-BAD",
                        "op": "replace_substring",
                        "match": {"equals": ""},
                        "replacements": [{"old": "m", "markup": "пл", "in_math": True}],
                    }
                ]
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

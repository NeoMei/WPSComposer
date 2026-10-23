"""Offline source-to-plan regression for temporary landscape page numbering."""
from __future__ import annotations

import pytest

from skills.WPSComposer.scripts.longform.pipeline import build_longform_generation


_WIDE = ''':::table {#tab:wide caption="Wide" orientation="landscape"}
| A |
|---|
| 1 |
:::
'''


def _sections(source: str) -> list[dict]:
    build = build_longform_generation(source)
    return [op["args"] for op in build.plan.to_dict()["operations"]
            if op["op"] == "writer.configure_section"]


@pytest.mark.parametrize("front", ["", '''---
title: Report
title_page: true
toc: true
---

'''])
def test_body_resumes_continuous_numbering_after_landscape(front: str) -> None:
    sections = _sections(front + "# First\n\nBody.\n\n# Wide\n\n" + _WIDE
                         + "\n# Last\n\nBody again.\n")
    content = [s for s in sections if s["role"] in {"body", "landscape"}]
    assert [s["role"] for s in content] == ["body", "landscape", "body"]
    assert content[0]["pageNumberFormat"] == "arabic"
    assert content[0]["restartPageNumbering"] is True
    assert content[0]["startPageNumber"] == 1
    for section in content[1:]:
        assert section["pageNumberFormat"] == "continue"
        assert section["restartPageNumbering"] is False
        assert "startPageNumber" not in section
        assert section["linkToPreviousHeader"] is True
        assert section["linkToPreviousFooter"] is True


def test_first_body_after_unestablished_landscape_starts_arabic_one() -> None:
    sections = _sections(_WIDE + "\n# First body\n\nBody.\n")
    assert [s["role"] for s in sections] == ["landscape", "body"]
    body = sections[-1]
    assert body["pageNumberFormat"] == "arabic"
    assert body["restartPageNumbering"] is True
    assert body["startPageNumber"] == 1


def test_multiple_landscape_returns_keep_one_arabic_sequence() -> None:
    second_wide = _WIDE.replace("tab:wide", "tab:wide2")
    sections = _sections("# First\n\nBody.\n\n# Wide\n\n" + _WIDE
                         + "\n# Middle\n\nBody.\n\n# Wide again\n\n" + second_wide
                         + "\n# Last\n\nBody.\n")
    assert [s["role"] for s in sections] == [
        "body", "landscape", "body", "landscape", "body"
    ]
    assert [s["restartPageNumbering"] for s in sections] == [True, False, False, False, False]
    assert all(s["pageNumberFormat"] == "continue" for s in sections[1:])
    assert all("startPageNumber" not in s for s in sections[1:])

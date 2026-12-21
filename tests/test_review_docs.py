"""Compare each published topic with the corresponding CLI options and diagnostics."""

import re
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]


def _changed_for_061(text):
    sections = {
        match[1]: match[2] for match in re.finditer(r"^## \[([^\]]+)\].*?\n(.*?)(?=^## |\Z)", text, re.M | re.S)
    }
    releases = [body for version, body in sections.items() if re.fullmatch(r"0\.6\.1(?:(?:a|b|rc)\d+)?", version)]
    return "\n".join(
        match[1]
        for section in [sections.get("Unreleased", ""), *releases]
        if (match := re.search(r"^### Changed\n(.*?)(?=^### |\Z)", section, re.M | re.S))
    )


def test_release_notes_cover_automation_and_filter_changes():
    changes = (ROOT / "CHANGELOG.md").read_text(encoding="utf-8")
    changed = _changed_for_061(changes)
    for example in ("Util*", "Utils/*", "Ctrl+C", "130", "check all", "--force-overwrite"):
        assert example in changed


def test_release_notes_still_match_after_new_unreleased_changes():
    notes = "## [Unreleased]\n### Changed\nNewer\n## [0.6.1]\n### Changed\n130\n## [0.6.0]\n### Changed\nOlder"
    assert "130" in _changed_for_061(notes) and "Older" not in _changed_for_061(notes)


@pytest.mark.parametrize(
    "page,expected",
    [
        (
            "troubleshooting",
            (
                "Office reports a URL for an open document",
                "Office reports a cloud URL for the active document",
                "UserForms require their full header information",
            ),
        ),
        ("versions", ("0.6.1", "130")),
        ("folders", ("Unsafe @Folder annotation", "Unsafe component name")),
        ("config", ("[general]", "[references]", "refs_file")),
        ("references", ("--force-overwrite", "--refs-file")),
    ],
)
def test_handbook_both_languages(page, expected):
    guide = (ROOT / "website/public/guide.html").read_text(encoding="utf-8")
    english = guide.split(f'<section id="{page}">', 1)[1].split("</section>", 1)[0]
    german = (ROOT / f"website/handbook/de/{page}.md").read_text(encoding="utf-8")
    for text in (english, german):
        assert all(term in text for term in expected), page
        if page == "config":
            assert "[office]" not in text and "[advanced]" not in text
    if page in ("troubleshooting", "folders"):
        source = "\n".join(
            (ROOT / "src/vba_edit" / file).read_text(encoding="utf-8")
            for file in ("office_vba.py", "utils.py", "office_cli.py")
        )
        assert all(term in source for term in expected)


def test_verification_guide_distinguishes_windows_controls():
    guide = (ROOT / "SECURITY_VERIFICATION.md").read_text(encoding="utf-8")
    assert "gh auth login" in guide and "Smart App Control" in guide

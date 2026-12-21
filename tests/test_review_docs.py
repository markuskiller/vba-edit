"""Check the release notes and both handbook languages against current CLI behaviour."""

from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]


def test_release_notes_cover_automation_and_filter_changes():
    changes = (ROOT / "CHANGELOG.md").read_text(encoding="utf-8").split("## [0.6.0]")[0]
    changed = changes.split("### Changed")[1].split("### Fixed")[0]
    for example in ("Util*", "Utils/*", "Ctrl+C", "130", "check all", "--force-overwrite"):
        assert example in changed


@pytest.mark.parametrize(
    "page,expected",
    [
        (
            "troubleshooting",
            ("Office reports a URL", "Office reports a cloud URL", "UserForms require their full header information"),
        ),
        ("versions", ("0.6.1", "130")),
        ("folders", ("Unsafe @Folder annotation", "Unsafe component name")),
        ("config", ("{file.", "refs_file")),
        ("references", ("--force-overwrite", "--refs-file")),
    ],
)
def test_handbook_both_languages(page, expected):
    for path in [ROOT / "website/public/guide.html", ROOT / f"website/handbook/de/{page}.md"]:
        text = path.read_text(encoding="utf-8")
        assert "but preferred header option is not enabled" not in text
        assert all(term in text for term in expected), path


def test_verification_guide_distinguishes_windows_controls():
    guide = (ROOT / "SECURITY_VERIFICATION.md").read_text(encoding="utf-8")
    assert "gh auth login" in guide and "Smart App Control" in guide
    assert "can trigger false positives" in guide and "report it privately" in guide

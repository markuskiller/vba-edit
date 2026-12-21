"""Map editable English and German documentation sources to their public page names."""

from pathlib import Path

DOCS = Path(__file__).resolve().parents[1]
LANGUAGES = ("en", "de")


def pages(language):
    """Keep both quickstarts at quickstart.html alongside the chapters for their language."""
    if language not in LANGUAGES:
        raise ValueError(f"Unsupported documentation language: {language}")
    guide = DOCS / "guide" / language
    paths = {page.stem: page for page in sorted(guide.glob("*.md"))}
    if "quickstart" in paths:
        raise ValueError(f"Use docs/quickstart_{language}.md instead of {paths['quickstart']}")
    paths["quickstart"] = DOCS / f"quickstart_{language}.md"
    return paths

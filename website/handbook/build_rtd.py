"""Build the checked-out handbook at the root of one Read the Docs version."""

import argparse
import os
import re
import tempfile
import tomllib
from pathlib import Path

from preview import HERE, PUBLIC, build_edition, check, load, prepare, raw


def prepare_german(english, source):
    """Keep page names, explicit deep links and interactive controls in sync."""
    pages = {page.stem: page for page in (HERE / "de").glob("*.md")}
    expected = set(english["pages"])
    if set(pages) != expected:
        raise ValueError(f"German and English page lists differ: {sorted(expected ^ pages.keys())}")

    setup = load(PUBLIC, "guide").select_one(".setup")
    setup["aria-label"] = "Deine Umgebung"
    setup.select_one(".setup-label").string = setup["aria-label"]
    apps, runners = setup.select(".seg")
    apps["aria-label"] = "Office-Anwendung"
    runners["aria-label"] = "Aufruf"
    installed = runners.select_one('[data-run="installed"]')
    installed.string = "installiert"
    installed.insert_before(runners.select_one('[data-run="uvx"]'))
    setup.select_one(".setup-hint").string = (
        "Die Befehle passen sich deiner Auswahl an. Die Aufzeichnungen zeigen Excel."
    )
    source.mkdir()
    for slug, page in pages.items():
        body = page.read_text(encoding="utf-8")
        if re.search("[ßẞ]", body):
            raise ValueError(f"{page}: use Swiss spelling")
        if set(re.findall(r"^\(([\w-]+)\)=$", body, re.MULTILINE)) != set(english["pages"][slug]):
            raise ValueError(f"{page}: German and English link targets differ")
        (source / page.name).write_text(body.replace("<!-- setup -->", raw(setup)), encoding="utf-8")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--both", action="store_true", help="mirror both language paths for local tests")
    args = parser.parse_args()
    language = os.environ.get("READTHEDOCS_LANGUAGE", "en")
    if language not in {"en", "de"}:
        raise ValueError(f"Unsupported handbook language: {language}")
    version = os.environ.get("READTHEDOCS_VERSION", "latest")
    # The public alias may be "stable". Display the version from the actual Git tag.
    ref = os.environ.get("READTHEDOCS_GIT_IDENTIFIER", "dev")
    if ref == "prerelease":
        # This branch is advanced to the tagged commit only after both TestPyPI uploads.
        ref = tomllib.loads((HERE.parents[1] / "pyproject.toml").read_text(encoding="utf-8"))["project"]["version"]
    tag = re.fullmatch(r"v?(\d+\.\d+\.\d+(?:(?:a|b|rc)\d+)?)", ref)
    edition = tag[1] if tag else "dev"
    dest = Path(os.environ["READTHEDOCS_OUTPUT"]) / "html"
    with tempfile.TemporaryDirectory() as work:
        english = prepare(edition, PUBLIC, Path(work) / "en")
        for code in ("en", "de") if args.both else (language,):
            source = Path(work) / code
            output = dest / code / version if args.both else dest
            if code == "de":
                prepare_german(english, source)
            build_edition(edition, PUBLIC, source, output, language=code)
            check(output, version=version)
            print(f"Built {edition} documentation ({code}) in {output}")


if __name__ == "__main__":
    main()

"""Build the checked-out documentation at the root of one Read the Docs version."""

import argparse
import os
import re
import tempfile
import tomllib
from pathlib import Path

from edition import resolve_edition
from preview import HERE, build_edition, check, prepare, raw
from tools.sources import LANGUAGES


def pin_release(source, edition, language):
    """Pin the current install instructions while leaving historical version notes intact."""
    german = language == "de"
    for slug in ("quickstart", "versions"):
        page = source / f"{slug}.md"
        text = page.read_text(encoding="utf-8").replace("<!-- edition -->", f" {edition}")
        text = text.replace("/blob/main/CHANGELOG.md", f"/blob/v{edition}/CHANGELOG.md")
        page.write_text(text, encoding="utf-8")

    if re.search(r"(?:a|b|rc)\d+$", edition):
        intro = (
            f"Aktiviere für die Vorabversion {edition} eine neue virtuelle Umgebung. Wechsle in einen leeren Ordner. "
            "Lade nur das vba-edit-Paket von TestPyPI herunter. Beim Installieren holt pip die Abhängigkeiten von PyPI. "
            "Wähle für die Beispiele in der Dokumentation «installiert»."
            if german
            else f"For pre-release {edition}, activate a fresh virtual environment and switch to an empty folder. "
            "Download only the vba-edit wheel from TestPyPI. When you install it, pip gets dependencies from PyPI. "
            "Choose “installed” for the examples in this guide."
        )
        commands = [
            "python -m pip download --only-binary=:all: --no-deps "
            f"--index-url https://test.pypi.org/simple/ vba-edit=={edition}",
            rf"python -m pip install .\vba_edit-{edition}-py3-none-any.whl",
            "excel-vba --version",
        ]
    else:
        intro = (
            f"So installierst du Version {edition} in einer virtuellen Umgebung."
            if german
            else f"Install version {edition} in a virtual environment."
        )
        commands = [f"python -m pip install vba-edit=={edition}", "excel-vba --version"]
        uvx = "Für einen einzelnen Aufruf genügt" if german else "To run it once without installing it, use"
        intro += f" {uvx} <code data-fixed>uvx --from vba-edit=={edition} excel-vba --version</code>."
    prompt = '<span class="p">PS&gt; </span>'
    command_block = "\n".join(prompt + command for command in commands)
    link = f"https://github.com/markuskiller/vba-edit/releases/tag/v{edition}"
    label = "Windows-Programme unter Assets" if german else "Windows executables under Assets"
    block = raw(
        f'<p>{intro}</p>\n<pre class="cmd" data-fixed>{command_block}</pre>\n'
        f'<p><a href="{link}">{label} · {edition}</a></p>'
    )
    with (source / "install.md").open("a", encoding="utf-8") as page:
        page.write(f"\n\n{block}\n")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--both", action="store_true", help="mirror both language paths for local tests")
    args = parser.parse_args()
    language = os.environ.get("READTHEDOCS_LANGUAGE", "en")
    version = os.environ.get("READTHEDOCS_VERSION", "latest")
    # The public alias may be "stable". Display the version from the actual Git tag.
    ref = os.environ.get("READTHEDOCS_GIT_IDENTIFIER", "dev")
    project = tomllib.loads((HERE.parent / "pyproject.toml").read_text(encoding="utf-8"))["project"]
    edition = resolve_edition(ref, project["version"])
    dest = Path(os.environ["READTHEDOCS_OUTPUT"]) / "html"
    with tempfile.TemporaryDirectory() as work:
        for code in LANGUAGES if args.both else (language,):
            source = Path(work) / code
            output = dest / code / version if args.both else dest
            prepare(edition, source, code)
            if edition != "dev":
                pin_release(source, edition, code)
            build_edition(edition, HERE, source, output, language=code)
            check(output, version=version, edition=edition, language=code)
            print(f"Built {edition} documentation ({code}) in {output}")


if __name__ == "__main__":
    main()

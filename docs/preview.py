"""Build the local Sphinx preview for the current guide and the frozen 0.5.1 snapshot.

Run from the repository root with the documentation requirements installed:
    python docs/preview.py --serve 8767

Generated pages and doctrees stay under build/docs/.
"""

from __future__ import annotations

import argparse
import functools
import http.server
import re
import shutil
import subprocess
import sys
import tempfile
import webbrowser
from collections import Counter
from pathlib import Path

from bs4 import BeautifulSoup
from jinja2 import Environment, FileSystemLoader, StrictUndefined

from tools.sources import DOCS as HERE, pages

BUILD = HERE.parent / "build" / "docs"
SITE = BUILD / "html"
SNAPSHOT = HERE / "versions" / "0.5.1"
SOURCES = {"dev": HERE, "0.5.1": SNAPSHOT}
TEMPLATES = Environment(loader=FileSystemLoader(HERE / "_templates"), undefined=StrictUndefined, autoescape=True)


def raw(fragment):
    """Keep terminal transcripts and command markup byte-for-byte after HTML parsing."""
    return "~~~{raw} html\n" + str(fragment).strip() + "\n~~~"


# Update only after publication on GitHub and TestPyPI. Empty between previews.
PUBLISHED_PREVIEW = "0.6.1a5"


def pin_release(source, edition, language):
    """Pin the current install instructions while leaving historical version notes intact."""
    german = language == "de"
    if edition == PUBLISHED_PREVIEW:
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


def prepare(edition, src, language="en"):
    """Stage a flat MyST tree so translated chapters and quickstarts keep their public URLs."""
    sources = pages(language)
    english = pages("en")
    if sources.keys() != english.keys():
        raise ValueError(f"German and English page lists differ: {sorted(english.keys() ^ sources.keys())}")
    src.mkdir(parents=True, exist_ok=True)
    labels = re.compile(r"^\(([\w-]+)\)=$", re.MULTILINE)
    setup = TEMPLATES.get_template("setup.html")
    repository = "https://github.com/markuskiller/vba-edit/blob"
    ref = "dev" if edition == "dev" else f"v{edition}"
    anchors = {}
    for slug, page in sources.items():
        body = page.read_text(encoding="utf-8")
        anchors[slug] = labels.findall(body)
        if language == "de":
            original = english[slug].read_text(encoding="utf-8")
            if re.search("[ßẞ]", body):
                raise ValueError(f"{page}: use Swiss spelling")
            if set(anchors[slug]) != set(labels.findall(original)):
                raise ValueError(f"{page}: German and English link targets differ")
            if body.count("<!-- setup -->") != original.count("<!-- setup -->"):
                raise ValueError(f"{page}: German and English setup controls differ")
        if "<!-- setup -->" in body:
            controls = setup.render(german=language == "de", quickstart=slug == "quickstart")
            body = body.replace("<!-- setup -->", raw(controls))
        # Use the verification guide and changelog from the same ref as this handbook.
        body = body.replace(f"{repository}/main/", f"{repository}/{ref}/")
        if edition != "dev":
            body = body.replace("<!-- edition -->", f" {edition}")
        (src / f"{slug}.md").write_text(body, encoding="utf-8")
    version = PUBLISHED_PREVIEW if edition == "dev" else edition
    if version:
        pin_release(src, version, language)
    return picker_entry(edition, anchors)


def load(folder, name):
    return BeautifulSoup((folder / f"{name}.html").read_text(encoding="utf-8"), "html.parser")


def prepare_snapshot(edition, folder, src):
    """Turn the original guide's navigation and sections into MyST pages and toctrees."""
    src.mkdir(parents=True, exist_ok=True)
    guide, quick, home = (load(folder, page) for page in ("guide", "quickstart", "index"))
    groups = {}
    for heading in guide.select(".toc h2"):
        groups[heading.get_text(strip=True)] = {
            a["href"][1:]: a.get_text(strip=True) for a in heading.find_next_sibling("ul").select("a[href]")
        }
    first = next(iter(groups))
    groups[first] = {"quickstart": "Quickstart", **groups[first]}
    sections = {s["id"]: s for s in guide.select("main > section[id]")}
    if set(sections) != {slug for pages in groups.values() for slug in pages} - {"quickstart"}:
        raise ValueError(f"{edition}: guide contents no longer match the chapter list")
    owners = {tag["id"]: slug for slug, section in sections.items() for tag in section.select("[id]")}
    for document in (guide, quick):
        # Put uvx first in the preview without changing the release snapshots.
        setup_group = document.select_one(".setup")
        installed = setup_group.select_one('[data-run="installed"]')
        installed.insert_before(setup_group.select_one('[data-run="uvx"]'))

        # All pages are siblings. Keep guide links in their own edition.
        for a in document.select("main a[href]"):
            path, _, anchor = a["href"].partition("#")
            if path in ("", "guide.html") and anchor:
                if anchor in sections:
                    a["href"] = f"{anchor}.html"
                else:
                    a["href"] = f"{owners[anchor]}.html#{anchor}"
        for img in document.select("main img[src]"):
            img["src"] = img["src"].replace("assets/img/", "_static/img/")

    anchors = {}
    setup = raw(guide.select_one(".setup"))

    def write(slug, body):
        # Keep the original HTML heading targets available to the picker.
        anchors[slug] = re.findall(r"^\(([\w-]+)\)=$", body, flags=re.MULTILINE)
        ref = "dev" if edition == "dev" else f"v{edition}"
        body = body.replace("/blob/main/CHANGELOG.md", f"/blob/{ref}/CHANGELOG.md")
        if edition != "dev":
            body = body.replace("<!-- edition -->", f" {edition}")
        (src / f"{slug}.md").write_text(body.strip() + "\n", encoding="utf-8")

    def heading_md(heading, anchor=None):
        badges = [str(b.extract()) for b in heading.select(".badge")]
        for clock in heading.select(".time"):
            clock.decompose()
        title = heading.get_text(" ", strip=True)
        target = f"({anchor})=\n" if anchor else ""
        marks = "\n\n" + raw('<div class="vba-marks">' + " ".join(badges) + "</div>") if badges else ""
        return f"{target}## {title}{marks}"

    def content(container):
        for el in container.find_all(recursive=False):
            if el.name == "h3":
                yield heading_md(el, el.get("id"))
            elif el.name == "p" and not el.attrs and not el.find() and not any(c in el.text for c in "\\*_[]<>"):
                yield el.get_text(strip=True)
            else:
                yield raw(el)

    toc = []
    for group, entries in groups.items():
        lines = [f"{text} <{slug}>" for slug, text in entries.items()]
        toc.append(f"~~~{{toctree}}\n:hidden:\n:maxdepth: 1\n:caption: {group}\n\n" + "\n".join(lines) + "\n~~~")
    index = (HERE / "_templates" / "snapshot-index.md").read_text(encoding="utf-8")
    index = index.replace("<!-- setup -->", setup).replace("<!-- terminal -->", raw(home.select_one(".term")))
    write("index", index.replace("<!-- contents -->", "\n\n".join(toc)))

    parts = ["# Quickstart", raw(quick.select_one(".lede")), raw(quick.select_one(".setup"))]
    for step in quick.select(".step[id]"):
        parts.append(heading_md(step.h2.extract(), step["id"]))
        parts.extend(content(step))
    more = quick.select_one(".next")
    more["class"] = ["vba-next"]
    parts.extend(["## Where next", raw(more)])
    write("quickstart", "\n\n".join(parts))

    for slug, section in sections.items():
        usecase = section.select_one(".usecase")
        heading = (usecase.header.h3 if usecase else section.h2).extract()
        badges = [str(b.extract()) for b in heading.select(".badge")]
        parts = ["# " + heading.get_text(" ", strip=True)]
        if badges:
            parts.append(raw('<div class="vba-marks">' + " ".join(badges) + "</div>"))
        if usecase:
            parts.append(raw(usecase.select_one(".who")))
            section = usecase.select_one(".body")
        if section.select_one(
            "pre.cmd, .synopsis, [data-app-noun], [data-app-name], [data-only], [data-doc-stem], "
            "code:not([data-fixed]):-soup-contains('excel-vba')"
        ):
            parts.append(setup)
        parts.extend(content(section))
        write(slug, "\n\n".join(parts))

    return picker_entry(edition, anchors)


def picker_entry(edition, anchors):
    return {
        "id": edition,
        "base": f"../{edition}/",
        "pages": anchors,
        "label": "latest" if edition == "dev" else edition,
        "note": "Development" if edition == "dev" else "Legacy",
    }


def build_edition(edition, folder, source, dest, *, local_preview=False, language="en"):
    """Build one edition, using the recordings and images from that checkout."""
    static = source / "_static"
    if folder == SNAPSHOT:
        # Keep modern recordings and screenshots out of the historical comparison.
        shutil.copytree(HERE / "_static", static, ignore=shutil.ignore_patterns("img", "casts.js", "favicon.png"))
        shutil.copytree(folder / "assets/img", static / "img")
        shutil.copyfile(folder / "favicon.png", static / "favicon.png")
    else:
        shutil.copytree(HERE / "_static", static)
    subprocess.run(
        [
            sys.executable,
            "-m",
            "sphinx",
            "-b",
            "html",
            "-W",
            "-q",
            "-c",
            str(HERE),
            "-d",
            str(source.parent / "doctrees" / source.name),
            *(["-t", "local_preview"] if local_preview else []),
            "-D",
            f"language={language}",
            "-D",
            f"release={edition}",
            "-A",
            f"published_preview={PUBLISHED_PREVIEW}",
            "-D",
            f"html_favicon={static / 'favicon.png'}",
            str(source),
            str(dest),
        ],
        check=True,
    )


def add_pickers(site, editions):
    """Use actual section IDs, including those assigned by Sphinx to unlabelled headings."""
    template = TEMPLATES.get_template("version-picker.html")
    for edition in editions:
        edition["pages"]["search"] = []
        for slug, ids in edition["pages"].items():
            page = site / edition["id"] / f"{slug}.html"
            document = BeautifulSoup(page.read_text(encoding="utf-8"), "html.parser")
            ids.extend(section["id"] for section in document.select("section[id]") if section["id"] not in ids)
    for page in site.glob("*/*.html"):
        edition = page.parent.name
        html = page.read_text(encoding="utf-8")
        picker = template.render(picker_current=edition, picker_editions=editions, pagename=page.stem)
        if "</body>" not in html:
            raise ValueError(f"Cannot place version picker on {page}")
        html = html.replace("</body>", picker + "\n</body>", 1)
        page.write_text(html, encoding="utf-8")


def check_release_pages(documents, root, edition):
    """Verify the instructions a reader sees in the rendered release documentation."""
    install = documents[root / "install.html"]
    quick = documents[root / "quickstart.html"]
    versions = documents[root / "versions.html"]
    if not any(edition in link.get_text() for link in quick.select('p a[href="install.html#install-version"]')):
        raise ValueError(f"{root}: quickstart does not name version {edition}")
    if (
        not versions.select_one(f'a[href$="/v{edition}/CHANGELOG.md"]')
        or f"vba-edit {edition}" not in versions.get_text()
    ):
        raise ValueError(f"{root}: changelog does not match {edition}")
    if not install.select_one(f'a[href$="/releases/tag/v{edition}"]'):
        raise ValueError(f"{root}: release link does not match {edition}")
    commands = "\n".join(block.get_text() for block in install.select("pre.cmd"))
    if f"vba-edit=={edition}" not in commands:
        raise ValueError(f"{root}: no pinned install command for {edition}")
    if "test.pypi.org" in commands:
        raise ValueError(f"{root}: stable installation uses TestPyPI")


def check(site, *, local_preview=False, version="latest", edition="dev", language="en"):
    """Verify the hosted edition or the full local site with cross-edition links."""
    site = site.resolve()
    roots = {site / name: folder for name, folder in SOURCES.items()} if local_preview else {site: HERE}
    documents = {
        path: BeautifulSoup(path.read_text(encoding="utf-8"), "html.parser")
        for root in roots
        for path in root.glob("*.html")
    }
    if not documents:
        raise ValueError("No documentation pages found")
    for root, folder in roots.items():
        if edition != "dev":
            check_release_pages(documents, root, edition)
        elif folder != SNAPSHOT and PUBLISHED_PREVIEW:
            install = documents[root / "install.html"].get_text()
            if f"vba-edit=={PUBLISHED_PREVIEW}" not in install or f"vba_edit-{PUBLISHED_PREVIEW}-" not in install:
                raise ValueError(f"{root}: missing preview wheel instructions")

        def examples(docs):
            return Counter(
                (term["data-cast"], term.get("data-steps"), term.has_attr("data-running"))
                for doc in docs
                for term in doc.select(".term[data-cast]")
            )

        if folder == SNAPSHOT:
            originals = (load(folder, page) for page in ("index", "quickstart", "guide"))
        else:
            originals = (
                BeautifulSoup(page.read_text(encoding="utf-8"), "html.parser") for page in pages(language).values()
            )
        rendered = (doc for path, doc in documents.items() if path.parent == root)
        recordings = examples(originals)
        if recordings != examples(rendered):
            raise ValueError(f"{root}: terminal examples no longer match the source pages")
        start = documents[root / "index.html"]
        if len(start.select(".setup [data-tool]")) != 4 or len(start.select(".setup [data-run]")) != 3:
            raise ValueError(f"{root}: missing Office application or runner controls")
        scripts = {s["src"].split("?")[0].split("/")[-1] for s in start.select("script[src]")}
        if "handbook.js" not in scripts or ("casts.js" in scripts) != bool(recordings):
            raise ValueError(f"{root}: missing or unexpected interactive scripts")
        if not (root / "searchindex.js").is_file() or not start.select_one("article .vba-edition"):
            raise ValueError(f"{root}: missing search index or edition label")
    for page, document in documents.items():
        if not document.select_one(".searchbox input"):
            raise ValueError(f"{page}: missing search field for the Read the Docs search addon")
        for setup in document.select(".setup"):
            if [b["data-run"] for b in setup.select("[data-run]")] != ["uvx", "installed", "exe"]:
                raise ValueError(f"{page}: unexpected runner order")
        choices = document.select(".vba-languages a")
        if local_preview:
            if len(document.select(".vba-picker a[aria-current]")) != 1 or len(document.select(".vba-picker a")) != len(
                SOURCES
            ):
                raise ValueError(f"{page}: invalid version picker")
            if not document.select_one('script[src*="picker.js"]'):
                raise ValueError(f"{page}: missing picker script")
        elif document.select_one('.vba-picker, script[src*="picker.js"], link[href*="picker.css"]'):
            raise ValueError(f"{page}: Read the Docs provides its own version picker")
        else:
            current = [a["hreflang"] for a in choices if a.has_attr("aria-current")]
            links = {a["hreflang"]: a["href"] for a in choices}
            if current != [document.html["lang"]] or links != {
                code: f"/{code}/{version}/{page.name}" for code in ("en", "de")
            }:
                raise ValueError(f"{page}: missing or incorrect language links")
        for tag in document.select("a[href], link[href], img[src], script[src]"):
            href = tag.get("href", tag.get("src"))
            if tag in choices and not local_preview:
                # Read the Docs serves the other language from its own build.
                continue
            if re.match(r"^(?:[a-zA-Z][\w+.-]*:|//)", href):
                continue
            path, _, fragment = href.partition("#")
            path = path.partition("?")[0]
            target = (page.parent / path).resolve() if path else page
            if not target.is_relative_to(site) or not target.is_file():
                raise ValueError(f"{page}: invalid link {href}")
            if fragment and target in documents and not documents[target].find(id=fragment):
                raise ValueError(f"{page}: missing section {href}")
    print(f"Checked {len(documents)} pages and their links.")


def build():
    BUILD.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=BUILD) as work:
        stage = Path(work)
        dest = stage / "html"
        editions = [prepare("dev", stage / "dev"), prepare_snapshot("0.5.1", SNAPSHOT, stage / "0.5.1")]
        for name, folder in SOURCES.items():
            build_edition(name, folder, stage / name, dest / name, local_preview=True)
        add_pickers(dest, editions)
        (dest / "index.html").write_text(
            '<!doctype html><html lang="en"><meta charset="utf-8"><title>vba-edit</title>'
            '<meta http-equiv="refresh" content="0;url=dev/index.html"><a href="dev/index.html">Documentation</a></html>',
            encoding="utf-8",
        )
        check(dest, local_preview=True)
        if SITE.exists():
            if not (SITE / "dev" / "_static" / "picker.js").is_file():
                raise ValueError(f"Unrecognized output directory: {SITE}")
            shutil.rmtree(SITE)
        dest.rename(SITE)
    print(f"Built {SITE}")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--serve", type=int, metavar="PORT", help="serve on loopback (0 chooses an unused port)")
    parser.add_argument("--open", action="store_true", help="open the preview in the default browser")
    args = parser.parse_args()
    build()
    if args.serve is not None or args.open:
        handler = functools.partial(http.server.SimpleHTTPRequestHandler, directory=str(SITE))
        with http.server.ThreadingHTTPServer(("127.0.0.1", args.serve or 0), handler) as server:
            url = f"http://127.0.0.1:{server.server_port}/dev/index.html"
            print(f"Preview at {url} (Ctrl+C to stop)", flush=True)
            if args.open:
                webbrowser.open(url)
            try:
                server.serve_forever()
            except KeyboardInterrupt:
                pass


if __name__ == "__main__":
    main()

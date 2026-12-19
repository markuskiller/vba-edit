"""Build the frozen 0.5.1 handbook in the language selected by Read the Docs."""
from pathlib import Path
import os
import re
import subprocess
import sys
import tempfile
from bs4 import BeautifulSoup

HERE = Path(__file__).resolve().parent
LANGUAGE = os.environ.get("READTHEDOCS_LANGUAGE", "en")
VERSION = os.environ.get("READTHEDOCS_VERSION", "0.5.1")
OUTPUT = Path(os.environ["READTHEDOCS_OUTPUT"]).resolve() / "html"

def check_sources():
    langs = [{p.stem: p.read_text(encoding="utf-8") for p in (HERE / lang).glob("*.md")} for lang in ("en", "de")]
    if langs[0].keys() != langs[1].keys():
        raise ValueError("English and German page lists differ")
    anchors = lambda page: set(re.findall(r"^\(([\w-]+)\)=$", page, flags=re.M))
    for name, english in langs[0].items():
        german = langs[1][name]
        if re.search("[ßẞ]", german):
            raise ValueError(f"{name}: use Swiss spelling")
        if anchors(english) != anchors(german):
            raise ValueError(f"{name}: explicit deep links differ")

def check_output():
    pages = {p.name: BeautifulSoup(p.read_text(encoding="utf-8"), "html.parser") for p in OUTPUT.glob("*.html")}
    if not pages or not (OUTPUT / "searchindex.js").is_file():
        raise ValueError("No HTML pages or search index")
    for name, doc in pages.items():
        languages = doc.select(".vba-languages a")
        if {a["hreflang"]: a["href"] for a in languages} != {code: f"/{code}/{VERSION}/{name}" for code in ("en", "de")}:
            raise ValueError(f"{name}: invalid language links")
        if [a["hreflang"] for a in languages if a.has_attr("aria-current")] != [LANGUAGE]:
            raise ValueError(f"{name}: invalid active language")
        for tag in doc.select("a[href], link[href], img[src], script[src]"):
            if tag in languages:
                continue
            href = tag.get("href", tag.get("src"))
            if re.match(r"^(?:[a-zA-Z][\w+.-]*:|//)", href):
                continue
            path, _, anchor = href.partition("#")
            path = path.partition("?")[0]
            target = (OUTPUT / path).resolve() if path else OUTPUT / name
            if not target.is_relative_to(OUTPUT) or not target.is_file():
                raise ValueError(f"{name}: invalid local link {href}")
            if anchor and target.name in pages and not pages[target.name].find(id=anchor):
                raise ValueError(f"{name}: missing anchor {href}")
    print(f"Checked {len(pages)} {LANGUAGE} pages and local links.")

if __name__ == "__main__":
    if LANGUAGE not in {"en", "de"}:
        raise ValueError(f"Unsupported language: {LANGUAGE}")
    check_sources()
    with tempfile.TemporaryDirectory() as work:
        subprocess.run([sys.executable, "-m", "sphinx", "-b", "html", "-W", "-q", "-c", str(HERE),
                        "-d", work, "-D", f"language={LANGUAGE}", "-D", "release=0.5.1",
                        "-D", f"html_favicon={HERE / '_static/favicon.png'}",
                        str(HERE / LANGUAGE), str(OUTPUT)], check=True)
    check_output()

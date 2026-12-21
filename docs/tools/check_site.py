"""Check links, explicit MyST targets, assets and recordings in both languages before building."""

from __future__ import annotations

import json
import re
import sys
from collections import Counter

from bs4 import BeautifulSoup
from sources import DOCS, LANGUAGES, pages


def check_language(language, casts):
    sources = {f"{slug}.html": page.read_text(encoding="utf-8") for slug, page in pages(language).items()}
    documents = {name: BeautifulSoup(text, "html.parser") for name, text in sources.items()}
    targets = {}
    problems = []
    recordings = Counter()
    for name, doc in documents.items():
        labels = re.findall(r"^\(([\w-]+)\)=$", sources[name], re.MULTILINE)
        ids = labels + [tag["id"] for tag in doc.select("[id]")]
        for target, count in Counter(ids).items():
            if count > 1:
                problems.append(f"{name}: duplicate target {target}")
        targets[name] = set(ids)

    for name, doc in documents.items():
        for tag in doc.select("a[href], img[src]"):
            href = tag.get("href", tag.get("src"))
            if href.startswith(("http://", "https://", "mailto:")):
                continue
            path, _, anchor = href.partition("#")
            target = path.partition("?")[0] or name
            if target.startswith("_static/"):
                if not (DOCS / target).is_file():
                    problems.append(f"{name}: missing asset {target}")
            elif target not in targets:
                problems.append(f"{name}: link to missing page {href}")
            elif anchor and anchor not in targets[target]:
                problems.append(f"{name}: link to missing target {href}")
        for term in doc.select("[data-cast]"):
            cast, steps = term["data-cast"], term.get("data-steps")
            recordings[name, cast, steps, term.has_attr("data-running")] += 1
            if cast not in casts:
                problems.append(f"{name}: unknown recording {cast}")
            elif steps:
                bounds = [int(part) for part in steps.split("-")]
                if bounds[0] >= len(casts[cast]) or bounds[-1] > len(casts[cast]):
                    problems.append(f"{name}: recording {cast} has no steps {steps}")
        if doc.select_one("style, script, [style]") or re.search(r'\son[a-z]+="', sources[name]):
            problems.append(f"{name}: keep scripts, event handlers and styles in _static/")
    print(
        f"{language}: {len(documents)} pages, {sum(map(len, targets.values()))} anchors, {len(casts)} recordings checked"
    )
    for problem in problems:
        print(f"{language}: {problem}")
    return recordings, problems


def main():
    text = (DOCS / "_static/casts.js").read_text(encoding="utf-8")
    casts = json.loads(text[text.index("{") : text.rindex("}") + 1])
    (en, english_errors), (de, german_errors) = [check_language(code, casts) for code in LANGUAGES]
    if en != de:
        print("Terminal recordings differ between translations:", list(en - de), list(de - en))
    return int(bool(english_errors or german_errors or en != de))


if __name__ == "__main__":
    sys.exit(main())

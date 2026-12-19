"""Build the checked-out handbook at the root of one Read the Docs version."""

import os
import re
import tempfile
from pathlib import Path

from preview import PUBLIC, build_edition, check, prepare


def main():
    # The public alias may be "stable". Display the version from the actual Git tag.
    ref = os.environ.get("READTHEDOCS_GIT_IDENTIFIER", "dev")
    tag = re.fullmatch(r"v?(\d+\.\d+\.\d+(?:(?:a|b|rc)\d+)?)", ref)
    edition = tag[1] if tag else "dev"
    dest = Path(os.environ["READTHEDOCS_OUTPUT"]) / "html"
    with tempfile.TemporaryDirectory() as work:
        source = Path(work) / "source"
        prepare(edition, PUBLIC, source)
        build_edition(edition, PUBLIC, source, dest)
        check(dest)
    print(f"Built {edition} documentation in {dest}")


if __name__ == "__main__":
    main()

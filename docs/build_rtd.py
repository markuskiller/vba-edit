"""Build the checked-out documentation at the root of one Read the Docs version."""

import argparse
import os
import tempfile
from pathlib import Path

from edition import resolve_edition
from preview import HERE, build_edition, check, prepare
from tools.sources import LANGUAGES


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--both", action="store_true", help="mirror both language paths for local tests")
    args = parser.parse_args()
    language = os.environ.get("READTHEDOCS_LANGUAGE", "en")
    version = os.environ.get("READTHEDOCS_VERSION", "latest")
    # The public alias may be "stable". Display the version from the actual Git tag.
    ref = os.environ.get("READTHEDOCS_GIT_IDENTIFIER", "dev")
    edition = resolve_edition(ref, version)
    dest = Path(os.environ["READTHEDOCS_OUTPUT"]) / "html"
    with tempfile.TemporaryDirectory() as work:
        for code in LANGUAGES if args.both else (language,):
            source = Path(work) / code
            output = dest / code / version if args.both else dest
            prepare(edition, source, code)
            build_edition(edition, HERE, source, output, language=code)
            check(output, version=version, edition=edition, language=code)
            print(f"Built {edition} documentation ({code}) in {output}")


if __name__ == "__main__":
    main()

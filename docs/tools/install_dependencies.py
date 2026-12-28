"""Install the handbook dependencies in the Python environment running this script."""

import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]


def main() -> None:
    # Read the Docs runs each command in a separate shell with asdf shims.
    # Keep the interpreter path and the age cutoff out of shell expansion.
    python = sys.executable
    subprocess.run(
        [python, "-m", "pip", "install", "--no-deps", "-r", ".github/uv/requirements.txt"], cwd=ROOT, check=True
    )
    subprocess.run(
        [
            python,
            "-m",
            "uv",
            "pip",
            "install",
            "--python",
            python,
            "--exclude-newer",
            "7 days",
            "-r",
            "docs/requirements.txt",
        ],
        cwd=ROOT,
        check=True,
    )


if __name__ == "__main__":
    main()

"""Check the committed lock before CI installs any project dependencies."""

import tomllib
from datetime import UTC, datetime, timedelta
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]


def check_lock(lock: dict, now: datetime) -> None:
    # A locked install reuses the resolution, so also check newly committed files.
    minimum_age = timedelta(days=7)
    cutoff = now - minimum_age
    for package in lock["package"]:
        if package["source"] == {"editable": "."}:
            continue
        artifacts = list(package.get("wheels", []))
        if "sdist" in package:
            artifacts.append(package["sdist"])
        label = f"{package['name']}=={package['version']}"
        if not artifacts:
            raise ValueError(f"{label} has no dated artifacts")
        for artifact in artifacts:
            uploaded = datetime.fromisoformat(artifact["upload-time"])
            if uploaded > cutoff:
                raise ValueError(f"{label} is too new. Retry after {uploaded + minimum_age}")


if __name__ == "__main__":
    with (ROOT / "uv.lock").open("rb") as stream:
        check_lock(tomllib.load(stream), datetime.now(UTC))

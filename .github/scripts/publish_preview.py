"""Point both Read the Docs latest editions at a published TestPyPI tag."""

import json
import os
import re
import time
from urllib.error import HTTPError
from urllib.request import Request, urlopen

from check_release import PRERELEASE

PROJECTS = ("vba-edit", "vba-edit-de")


def api(project, path="", *, method="GET", data=None):
    url = f"https://app.readthedocs.org/api/v3/projects/{project}/{path}"
    body = json.dumps(data).encode() if data is not None else None
    request = Request(url, data=body, method=method, headers={"Content-Type": "application/json"})
    request.add_unredirected_header("Authorization", "Token " + os.environ["READTHEDOCS_TOKEN"])
    with urlopen(request, timeout=30) as response:
        return json.load(response)


def preview_order(tag):
    # Compare numeric components numerically, with a < b < rc for the same release.
    if not re.fullmatch(PRERELEASE, tag):
        raise ValueError(f"Expected a pre-release tag, got {tag!r}")
    return tuple(int(part) if part.isdigit() else part for part in re.split(r"([0-9]+)", tag))


def check_source(project, tag, commit):
    # GitHub's release workflow and Read the Docs' tag webhook run independently.
    for attempt in range(12):
        try:
            source = api(project, f"versions/{tag}/")
            break
        except HTTPError as exc:
            if exc.code != 404 or attempt == 11:
                raise
            time.sleep(10)
    if source["type"] != "tag" or source["verbose_name"] != tag or source["identifier"] != commit:
        raise ValueError(f"{project}: {tag} does not match the published commit {commit}")
    latest = api(project, "versions/latest/")
    if not latest["active"]:
        raise ValueError(f"{project}: latest must be active")
    if latest["type"] == "tag" and preview_order(latest["identifier"]) > preview_order(tag):
        raise ValueError(f"{project}: refusing to replace a newer preview with {tag}")


def publish(tag, commit):
    if not os.environ.get("READTHEDOCS_TOKEN"):
        raise ValueError("Set the READTHEDOCS_TOKEN Actions secret and rerun the failed documentation job")
    preview_order(tag)
    # Check both projects before changing either one.
    for project in PROJECTS:
        check_source(project, tag, commit)
    for project in PROJECTS:
        # RTD calls the source of latest "default_branch" even when it is a tag.
        api(project, method="PATCH", data={"default_branch": tag})
        latest = api(project, "versions/latest/")
        if not latest["active"] or latest["type"] != "tag" or latest["identifier"] != tag:
            raise ValueError(f"{project}: latest did not resolve to {tag}")

    pending = {}
    for project in PROJECTS:
        response = api(project, "versions/latest/builds/", method="POST")
        if not response["triggered"]:
            raise RuntimeError(f"{project}: build was not triggered")
        pending[project] = response["build"]["id"]
        print(f"{project}: building {tag} in build {pending[project]}", flush=True)

    deadline = time.monotonic() + 600
    while pending:
        if time.monotonic() >= deadline:
            raise TimeoutError(f"Waiting for Read the Docs builds {pending}")
        time.sleep(10)
        for project, build_id in list(pending.items()):
            build = api(project, f"builds/{build_id}/")
            if build["state"]["code"] in ("finished", "cancelled"):
                if not build["success"] or build["commit"] != commit:
                    raise RuntimeError(f"{project}: build {build_id} did not publish {commit}")
                print(f"{project}: latest built successfully at {commit}")
                del pending[project]


if __name__ == "__main__":
    publish(os.environ["GITHUB_REF_NAME"], os.environ["GITHUB_SHA"])

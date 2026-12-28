"""Check release metadata against the commit that will actually be published."""

import json
import os
import re
import subprocess
import sys
import time
import tomllib
from pathlib import Path
from urllib.error import HTTPError
from urllib.request import urlopen

STABLE = r"v[0-9]+\.[0-9]+\.[0-9]+"
PRERELEASE = STABLE + r"(?:a|b|rc)[0-9]+"


def check_release(release, tag, version, commit):
    if release["draft"] or not release["published_at"] or release["tag_name"] != tag:
        raise ValueError("Expected a published release for this tag")
    preview = release["prerelease"]
    if not re.fullmatch(PRERELEASE if preview else STABLE, tag) or tag != "v" + version:
        raise ValueError("Release type, tag and package version must agree")
    branch = "dev" if preview else "main"
    # GitHub accepts either --target <branch> or --target <commit>.
    if release["target_commitish"] not in (branch, commit):
        raise ValueError(f"Release must target {branch} or its commit")


def remote_tip(branch):
    return subprocess.check_output(
        ["git", "ls-remote", "--exit-code", "origin", f"refs/heads/{branch}"], text=True
    ).split()[0]


def check_tag_commit(tag, commit):
    # An annotated tag has its own object ID. Compare HEAD with the peeled commit.
    ref = f"refs/tags/{tag}"
    tags = subprocess.check_output(["git", "ls-remote", "--exit-code", "origin", ref, ref + "^{}"], text=True)
    refs = {name: sha for sha, name in (line.split() for line in tags.splitlines())}
    if refs.get(ref + "^{}", refs.get(ref)) != commit:
        raise ValueError(f"Checked-out commit does not match tag {tag}")


def check_recovery(version, commit):
    # Manual dispatch repairs missing stable wrappers only, never the core.
    if not re.fullmatch(STABLE, "v" + version):
        raise ValueError("Recovery requires a stable version, e.g. 0.6.0")
    check_tag_commit("v" + version, commit)
    with urlopen(f"https://pypi.org/pypi/vba-edit/{version}/json", timeout=15) as response:
        metadata = json.load(response)
    if metadata["info"]["version"] != version or not any(not f["yanked"] for f in metadata["urls"]):
        raise ValueError("No published, non-yanked stable core package found")


def fetch_handbook_release(tag):
    url = f"https://api.github.com/repos/markuskiller/vba-edit/releases/tags/{tag}"
    for attempt in range(3):
        try:
            with urlopen(url, timeout=15) as response:
                return json.load(response)
        except HTTPError as exc:
            if exc.code not in (403, 429):
                raise
            if attempt == 2:
                sys.exit(f"Cannot verify {tag} (HTTP {exc.code}). Check the GitHub API rate limit and retry later.")
            time.sleep(5 * (attempt + 1))


def check_handbook(ref, version, commit):
    # Only the development handbook follows a branch without a published release.
    if ref == "dev" and os.environ.get("READTHEDOCS_VERSION") == "latest":
        return
    if ref == "v" + version and re.fullmatch(STABLE, ref) and os.environ["READTHEDOCS_VERSION_TYPE"] == "tag":
        return
    tag = "v" + version
    if ref != "prerelease" or not re.fullmatch(PRERELEASE, tag):
        sys.exit(183)  # Cancel unexpected refs on Read the Docs.
    # A hand-pushed branch or a bare tag must never publish an unapproved preview.
    release = fetch_handbook_release(tag)
    check_release(release, tag, version, commit)
    check_tag_commit(tag, commit)


def changelog_url(version):
    return f"https://github.com/markuskiller/vba-edit/blob/v{version}/CHANGELOG.md"


def sync_wrapper(path, version):
    """Keep the entry point, exact core pin and metadata on the same release."""
    content = path.read_text(encoding="utf-8")
    content = re.sub(r'^version = "[^"]*"', f'version = "{version}"', content, flags=re.MULTILINE)
    content = re.sub(r'"vba-edit(?:==[^"]+)?"', f'"vba-edit=={version}"', content)
    content = re.sub(r'^Changelog = "[^"]*"', f'Changelog = "{changelog_url(version)}"', content, flags=re.MULTILINE)
    project = tomllib.loads(content)["project"]
    if project["version"] != version or f"vba-edit=={version}" not in project["dependencies"]:
        raise ValueError(f"Could not synchronise {path}")
    if project["urls"].get("Changelog") != changelog_url(version):
        raise ValueError(f"Invalid Changelog URL in {path}")
    path.write_text(content, encoding="utf-8")


def main():
    project = tomllib.loads(Path("pyproject.toml").read_text(encoding="utf-8"))["project"]
    version = project["version"]
    if sys.argv[1:] == ["--sync-wrappers"]:
        tag = os.environ.get("RELEASE_TAG") or os.environ["RELEASE_VERSION"]
        if tag.removeprefix("v") != version or not re.fullmatch(PRERELEASE + "|" + STABLE, "v" + version):
            sys.exit("Wrapper release and core version must agree")
        for name in os.environ["SATELLITE_PKGS"].split():
            sync_wrapper(Path("packages") / name / "pyproject.toml", version)
        return
    commit = subprocess.check_output(["git", "rev-parse", "HEAD"], text=True).strip()
    if sys.argv[1:] == ["--handbook"]:
        check_handbook(os.environ["READTHEDOCS_GIT_IDENTIFIER"], version, commit)
        return
    if os.environ["GITHUB_EVENT_NAME"] == "workflow_dispatch":
        if os.environ["RELEASE_VERSION"].removeprefix("v") != version:
            sys.exit("Requested wrapper version and tagged package version must agree")
        check_recovery(version, commit)
        return
    event = json.loads(Path(os.environ["GITHUB_EVENT_PATH"]).read_text(encoding="utf-8"))
    if os.environ["GITHUB_EVENT_NAME"] != "release" or event["action"] != "published":
        sys.exit("Expected a published GitHub release")
    tag = os.environ["GITHUB_REF_NAME"]
    if os.environ["GITHUB_REF"] != f"refs/tags/{tag}" or commit != os.environ["GITHUB_SHA"]:
        sys.exit("Expected the exact release commit and tag")
    release = event["release"]
    check_release(release, tag, version, commit)
    if project.get("urls", {}).get("Changelog") != changelog_url(version):
        sys.exit(f"Changelog URL must reference tag {tag}")
    # Pin the decision once. Later jobs must still finish if the branch advances.
    branch = "dev" if release["prerelease"] else "main"
    if commit != remote_tip(branch):
        sys.exit(f"Release commit is not the current {branch} tip")


if __name__ == "__main__":
    main()

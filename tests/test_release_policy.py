"""Release and handbook gates. No live registries, releases or Git refs are touched."""

import io
import json
from importlib.util import module_from_spec, spec_from_file_location
import sys
from pathlib import Path
from unittest.mock import patch

import pytest

SCRIPT = Path(__file__).resolve().parents[1] / ".github" / "scripts" / "check_release.py"
SHA = "a" * 40
TAG = "v0.6.1a1"


def release(**changes):
    return {
        "draft": False,
        "published_at": "2026-12-19T12:00:00Z",
        "tag_name": TAG,
        "prerelease": True,
        "target_commitish": "dev",
        **changes,
    }


@pytest.fixture
def gate():
    spec = spec_from_file_location("release_gate", SCRIPT)
    module = module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


@pytest.mark.parametrize("suffix", ["a1", "b2", "rc3"])
@pytest.mark.parametrize("target", ["dev", SHA])
def test_prerelease(gate, suffix, target):
    version = "0.6.1" + suffix
    tag = "v" + version
    gate.check_release(release(tag_name=tag, target_commitish=target), tag, version, SHA)


@pytest.mark.parametrize(
    "changes",
    [
        {"draft": True},
        {"published_at": None},
        {"tag_name": "v0.6.1a2"},
        {"target_commitish": "main"},
        {"target_commitish": "feature/other"},
        {"prerelease": False},
    ],
)
def test_reject_mismatched_release(gate, changes):
    with pytest.raises(ValueError):
        gate.check_release(release(**changes), TAG, TAG[1:], SHA)


def test_stable_and_prerelease_are_distinct(gate):
    stable = release(tag_name="v0.6.1", prerelease=False, target_commitish="main")
    gate.check_release(stable, "v0.6.1", "0.6.1", SHA)
    with pytest.raises(ValueError):
        gate.check_release(release(tag_name="v0.6.1"), "v0.6.1", "0.6.1", SHA)
    with pytest.raises(ValueError):
        gate.check_release(release(), TAG, "0.6.1a2", SHA)


def test_release_requires_dev_tip_and_published_event(gate, monkeypatch, tmp_path):
    monkeypatch.chdir(tmp_path)
    Path("pyproject.toml").write_text('[project]\nversion = "0.6.1a1"\n')
    monkeypatch.setenv("GITHUB_EVENT_PATH", "event.json")
    monkeypatch.setenv("GITHUB_REF_NAME", TAG)
    monkeypatch.setenv("GITHUB_REF", "refs/tags/" + TAG)
    monkeypatch.setenv("GITHUB_SHA", SHA)
    monkeypatch.setattr(sys, "argv", [str(SCRIPT)])
    for event, action in [("push", ""), ("release", "created"), ("release", "published")]:
        monkeypatch.setenv("GITHUB_EVENT_NAME", event)
        Path("event.json").write_text(json.dumps({"action": action, "release": release()}))
        with patch("subprocess.check_output", side_effect=[SHA, "b" * 40]), pytest.raises(SystemExit):
            gate.main()
    with patch("subprocess.check_output", side_effect=[SHA, SHA]) as git:
        gate.main()
        assert git.call_args.args[0][-1] == "refs/heads/dev"


@pytest.mark.parametrize("ref", ["dev", "latest", "v0.6.1", TAG, "feature/docs"])
def test_branch_push_or_bare_tag_cannot_publish_preview(gate, ref):
    with pytest.raises(SystemExit) as cancelled:
        gate.check_handbook(ref, TAG[1:], SHA)
    assert cancelled.value.code == 183


def test_stable_handbook(gate, monkeypatch):
    monkeypatch.setenv("READTHEDOCS_VERSION_TYPE", "tag")
    gate.check_handbook("v0.6.1", "0.6.1", SHA)


@pytest.mark.parametrize("annotated", [False, True])
def test_handbook_checks_published_tag_and_peeled_commit(gate, annotated):
    def response(_url, timeout):
        return io.BytesIO(json.dumps(release()).encode())

    gate.urlopen = response
    refs = f"{SHA}\trefs/tags/{TAG}"
    if annotated:
        refs = f"{'b' * 40}\trefs/tags/{TAG}\n{refs}^{{}}"
    with patch("subprocess.check_output", return_value=refs):
        gate.check_handbook("prerelease", TAG[1:], SHA)
        with pytest.raises(ValueError, match="commit"):
            gate.check_handbook("prerelease", TAG[1:], "c" * 40)


def test_manual_recovery_excludes_prereleases_and_yanked_versions(gate):
    with pytest.raises(ValueError):
        gate.check_recovery(TAG[1:])
    for yanked in (True, False):
        body = {"info": {"version": "0.6.0"}, "urls": [{"yanked": yanked}]}
        gate.urlopen = lambda *a, **kw: io.BytesIO(json.dumps(body).encode())
        if yanked:
            with pytest.raises(ValueError):
                gate.check_recovery("0.6.0")
        else:
            gate.check_recovery("0.6.0")

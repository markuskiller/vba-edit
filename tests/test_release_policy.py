"""Release and handbook gates. No live registries, releases or Git refs are touched."""

import io
import json
import re
import runpy
import sys
import tomllib
from datetime import UTC, datetime, timedelta
from importlib.util import module_from_spec, spec_from_file_location
from pathlib import Path
from unittest.mock import Mock, patch
from urllib.error import HTTPError

import pytest
import yaml

GITHUB = Path(__file__).resolve().parents[1] / ".github"
SCRIPT = GITHUB / "scripts" / "check_release.py"
SHA = "a" * 40
TAG = "v0.6.1a1"


def workflow(name):
    return (GITHUB / "workflows" / name).read_text(encoding="utf-8")


def test_lock_age_checks_every_artifact_including_late_wheels():
    check_lock = runpy.run_path(str(GITHUB / "scripts" / "check_lock.py"))["check_lock"]
    now = datetime(2026, 12, 28, 12, tzinfo=UTC)
    cutoff = now - timedelta(days=7)
    package = {
        "name": "example",
        "version": "1.0",
        "source": {"registry": "https://pypi.org/simple"},
        "sdist": {"upload-time": cutoff.isoformat()},
        "wheels": [{"upload-time": cutoff.isoformat()}],
    }
    lock = {"package": [{"source": {"editable": "."}}, package]}
    check_lock(lock, now)
    package["wheels"].append({"upload-time": (cutoff + timedelta(seconds=1)).isoformat()})
    with pytest.raises(ValueError, match="example==1.0 is too new"):
        check_lock(lock, now)


def test_committed_lock_has_dated_artifacts():
    check_lock = runpy.run_path(str(GITHUB / "scripts" / "check_lock.py"))["check_lock"]
    with (GITHUB.parent / "uv.lock").open("rb") as stream:
        check_lock(tomllib.load(stream), datetime.now(UTC))


def commands(name, job):
    steps = yaml.safe_load(workflow(name))["jobs"][job]["steps"]
    return [
        line.strip()
        for step in steps
        if "if" not in step
        for line in step.get("run", "").splitlines()
        if line.strip() and not line.lstrip().startswith("#")
    ]


def test_binaries_use_the_audited_lock_without_resolving_again():
    tests = commands("test.yaml", "testing")
    sync = next(line for line in tests if line.startswith("uv sync --locked"))
    assert "--group binary" in sync
    assert (
        tests.index("python .github/scripts/check_lock.py")
        < tests.index(sync)
        < tests.index("uv run --no-sync pip-audit")
    )
    binaries = commands("build-binaries.yml", "build-binaries")
    install = next(line for line in binaries if line.startswith("uv sync --locked --group binary"))
    assert binaries.index(install) < binaries.index("uv run --no-sync python create_binaries.py")
    assert any(line.startswith("uv export --locked") for line in binaries)


@pytest.mark.parametrize("job", ["publish", "publish-satellites", "publish-satellites-manual"])
def test_release_builds_use_audited_backends(job):
    lines = commands("publish.yaml", job)
    sync = next(line for line in lines if line.startswith("uv sync --locked"))
    assert "group release" in sync
    build = next(line for line in lines if line.startswith("uv build "))
    assert "--no-build-isolation" in build and "--python" in build
    assert lines.index(sync) < lines.index("uv run --no-sync pip-audit") < lines.index(build)


def publish_job(name):
    body = workflow("publish.yaml").split(f"\n  {name}:\n", 1)[1]
    return re.split(r"^  [\w-]+:", body, maxsplit=1, flags=re.MULTILINE)[0]


def test_prerelease_handbook_can_fast_forward_existing_branch():
    job = publish_job("prerelease-handbook")
    assert "fetch-depth: 0" in job
    assert "run: git push origin HEAD:refs/heads/prerelease" in job
    assert "--force" not in job


def test_binary_releases_run_gate_before_building_and_attaching():
    job = workflow("build-binaries.yml").split("\n  build-binaries:\n", 1)[1]
    validation = next(step for step in job.split("\n    - name: ") if "check_release.py" in step)
    assert "if: github.event_name == 'release'" in validation
    assert "run: python .github/scripts/check_release.py" in validation
    assert job.index("actions/checkout@") < job.index(validation) < job.index("python create_binaries.py")
    assert (
        job.index(validation)
        < job.index("actions/attest-build-provenance@")
        < job.index("softprops/action-gh-release@")
    )


def test_manual_recovery_builds_tagged_sources_with_current_gate():
    job = publish_job("publish-satellites-manual")
    assert job.index("ref: refs/tags/") < job.index("../gate/.github/scripts/check_release.py") < job.index("uv build")
    assert "working-directory: release" in job
    assert "packages-dir: release/satellite-dist/" in job


@pytest.mark.parametrize("name", ["lint.yaml", "test.yaml"])
def test_release_script_and_uv_changes_trigger_ci(name):
    triggers = yaml.load(workflow(name), Loader=yaml.BaseLoader)["on"]
    for event in ("push", "pull_request"):
        assert "paths" not in triggers[event]
        assert all(".github" not in pattern for pattern in triggers[event]["paths-ignore"])


def test_handbook_checks_commands_on_windows():
    tests = workflow("test.yaml")
    assert "python docs/tools/check_commands.py" in tests
    assert "codex/sphinx-handbook-preview" not in workflow("handbook-preview.yml")


def test_format_check_covers_build_and_release_scripts():
    command = next(line for line in workflow("lint.yaml").splitlines() if "ruff format --check" in line)
    assert {".github/scripts", "docs", "create_binaries.py"} <= set(command.split())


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


@pytest.fixture
def checkout(monkeypatch, tmp_path):
    monkeypatch.chdir(tmp_path)
    Path("pyproject.toml").write_text(
        '[project]\nversion = "0.6.1a1"\n[project.urls]\nChangelog="https://github.com/markuskiller/vba-edit/blob/v0.6.1a1/CHANGELOG.md"\n'
    )
    monkeypatch.setenv("GITHUB_EVENT_PATH", "event.json")
    monkeypatch.setenv("GITHUB_REF_NAME", TAG)
    monkeypatch.setenv("GITHUB_REF", "refs/tags/" + TAG)
    monkeypatch.setenv("GITHUB_SHA", SHA)
    monkeypatch.setattr(sys, "argv", [str(SCRIPT)])


@pytest.mark.parametrize(("event", "action"), [("push", "published"), ("release", "created")])
def test_requires_published_release_event(gate, checkout, monkeypatch, event, action):
    monkeypatch.setenv("GITHUB_EVENT_NAME", event)
    Path("event.json").write_text(json.dumps({"action": action, "release": release()}))
    with patch("subprocess.check_output", return_value=SHA), pytest.raises(SystemExit, match="published"):
        gate.main()


def test_release_requires_dev_tip(gate, checkout, monkeypatch):
    monkeypatch.setenv("GITHUB_EVENT_NAME", "release")
    Path("event.json").write_text(json.dumps({"action": "published", "release": release()}))
    with patch("subprocess.check_output", side_effect=[SHA, "b" * 40]), pytest.raises(SystemExit, match="dev tip"):
        gate.main()
    with patch("subprocess.check_output", side_effect=[SHA, SHA]) as git:
        gate.main()
        assert git.call_args.args[0][-1] == "refs/heads/dev"


def test_handbook_entrypoint(gate, checkout, monkeypatch):
    monkeypatch.setattr(sys, "argv", [str(SCRIPT), "--handbook"])
    monkeypatch.setenv("READTHEDOCS_GIT_IDENTIFIER", "prerelease")
    with patch("subprocess.check_output", return_value=SHA), patch.object(gate, "check_handbook") as handbook:
        gate.main()
        handbook.assert_called_once_with("prerelease", TAG[1:], SHA)


def test_latest_handbook_follows_dev_without_a_release(gate, monkeypatch):
    monkeypatch.setenv("READTHEDOCS_VERSION", "latest")
    gate.check_handbook("dev", TAG[1:], SHA)
    with pytest.raises(SystemExit) as cancelled:
        gate.check_handbook("feature/docs", TAG[1:], SHA)
    assert cancelled.value.code == 183


@pytest.mark.parametrize("ref", ["dev", "latest", "v0.6.1", TAG, "feature/docs"])
def test_branch_push_or_bare_tag_cannot_publish_preview(gate, ref, monkeypatch):
    monkeypatch.setenv("READTHEDOCS_VERSION", "prerelease")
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


@pytest.mark.parametrize("status", [403, 429])
def test_handbook_rate_limit_is_retried_then_reported(gate, status):
    error = HTTPError("https://api.github.com", status, "limited", {}, None)
    gate.urlopen = Mock(side_effect=error)
    with patch("time.sleep") as sleep, pytest.raises(SystemExit, match="rate limit"):
        gate.check_handbook("prerelease", TAG[1:], SHA)
    assert 1 < gate.urlopen.call_count <= 4
    assert sleep.call_count == gate.urlopen.call_count - 1


def test_handbook_retry_still_checks_commit(gate):
    limited = HTTPError("https://api.github.com", 429, "limited", {}, None)
    gate.urlopen = Mock(side_effect=[limited, io.BytesIO(json.dumps(release()).encode())])
    with patch("time.sleep"), patch("subprocess.check_output", return_value=f"{SHA}\trefs/tags/{TAG}"):
        with pytest.raises(ValueError, match="commit"):
            gate.check_handbook("prerelease", TAG[1:], "c" * 40)


def test_handbook_does_not_retry_missing_release(gate):
    gate.urlopen = Mock(side_effect=HTTPError("https://api.github.com", 404, "missing", {}, None))
    with patch("time.sleep") as sleep, pytest.raises(HTTPError):
        gate.check_handbook("prerelease", TAG[1:], SHA)
    sleep.assert_not_called()


def test_manual_recovery_excludes_prereleases_and_yanked_versions(gate):
    with pytest.raises(ValueError):
        gate.check_recovery(TAG[1:], SHA)
    body = {"info": {"version": "0.6.0"}, "urls": [{"yanked": True}]}
    gate.urlopen = Mock(return_value=io.BytesIO(json.dumps(body).encode()))
    with patch("subprocess.check_output", return_value=f"{SHA}\trefs/tags/v0.6.0"):
        with pytest.raises(ValueError, match="non-yanked"):
            gate.check_recovery("0.6.0", SHA)


@pytest.mark.parametrize("version", ["v0.6.0", "0.6.0"])
def test_dispatch_requires_stable_tag_commit(gate, checkout, monkeypatch, version):
    monkeypatch.setenv("GITHUB_EVENT_NAME", "workflow_dispatch")
    monkeypatch.setenv("RELEASE_VERSION", version)
    Path("pyproject.toml").write_text('[project]\nversion = "0.6.0"\n')
    body = {"info": {"version": "0.6.0"}, "urls": [{"yanked": False}]}
    gate.urlopen = Mock(side_effect=lambda *a, **kw: io.BytesIO(json.dumps(body).encode()))
    refs = f"{'b' * 40}\trefs/tags/v0.6.0\n{SHA}\trefs/tags/v0.6.0^{{}}"
    with patch("subprocess.check_output", side_effect=[SHA, refs]) as git:
        gate.main()
        assert "refs/tags/v0.6.0" in git.call_args.args[0]
    with patch("subprocess.check_output", side_effect=["b" * 40, refs]), pytest.raises(ValueError, match="commit"):
        gate.main()


def test_dispatch_rejects_wrong_package_version(gate, checkout, monkeypatch):
    monkeypatch.setenv("GITHUB_EVENT_NAME", "workflow_dispatch")
    monkeypatch.setenv("RELEASE_VERSION", "0.6.0")
    with patch("subprocess.check_output", return_value=SHA), pytest.raises(SystemExit, match="version"):
        gate.main()


def test_stale_core_changelog_blocks_release(gate, checkout, monkeypatch):
    monkeypatch.setenv("GITHUB_EVENT_NAME", "release")
    Path("event.json").write_text(json.dumps({"action": "published", "release": release()}))
    Path("pyproject.toml").write_text(
        '[project]\nversion = "0.6.1a1"\n[project.urls]\nChangelog="https://github.com/markuskiller/vba-edit/blob/v0.6.0/CHANGELOG.md"\n'
    )
    with patch("subprocess.check_output", return_value=SHA), pytest.raises(SystemExit, match="Changelog"):
        gate.main()


@pytest.mark.parametrize("version", ["0.6.1", "0.6.1a2"])
def test_sync_wrapper_version_pin_and_changelog(gate, tmp_path, version):
    import tomllib

    source = GITHUB.parent / "packages" / "excel-vba" / "pyproject.toml"
    path = tmp_path / "pyproject.toml"
    path.write_bytes(source.read_bytes())
    gate.sync_wrapper(path, version)
    metadata = tomllib.loads(path.read_text(encoding="utf-8"))["project"]
    assert metadata["version"] == version
    assert metadata["dependencies"] == [f"vba-edit=={version}"]
    assert metadata["urls"]["Changelog"].endswith(f"/blob/v{version}/CHANGELOG.md")
    assert "check_release.py --sync-wrappers" in publish_job("publish-satellites")
    assert "../gate/.github/scripts/check_release.py --sync-wrappers" in publish_job("publish-satellites-manual")


@pytest.mark.parametrize(
    "ref,expected",
    [("dev", "dev"), ("v0.6.1", "0.6.1"), ("prerelease", "0.6.1a1"), ("0.6.1.dev1", None), ("stable", None)],
)
def test_build_edition_requires_recognised_ref(ref, expected):
    from docs.edition import resolve_edition

    if expected:
        assert resolve_edition(ref, "0.6.1a1") == expected
    else:
        with pytest.raises(ValueError):
            resolve_edition(ref, "0.6.1a1")

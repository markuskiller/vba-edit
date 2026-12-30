"""Exercise release publication without changing either Read the Docs project."""

import io
import json
from pathlib import Path
from unittest.mock import Mock
from urllib.error import HTTPError

import pytest

TAG = "v0.6.1rc2"
SHA = "a" * 40
SOURCE = {"type": "tag", "verbose_name": TAG, "identifier": SHA}
DEV = {"type": "branch", "active": True, "identifier": "dev"}
LATEST = {"type": "tag", "active": True, "identifier": TAG}
FINISHED = {"state": {"code": "finished"}, "success": True, "commit": SHA}


@pytest.fixture
def preview(monkeypatch):
    monkeypatch.syspath_prepend(str(Path(__file__).resolve().parents[1] / ".github" / "scripts"))
    import publish_preview

    monkeypatch.setenv("READTHEDOCS_TOKEN", "test-token")
    monkeypatch.setattr(publish_preview, "time", Mock(monotonic=lambda: 0))
    monkeypatch.setattr(publish_preview, "urlopen", Mock())
    return publish_preview


def responses(*items):
    return [item if isinstance(item, Exception) else io.BytesIO(json.dumps(item).encode()) for item in items]


def test_publish_both_previews_after_tag_sync(preview):
    preview.urlopen.side_effect = responses(
        HTTPError("url", 404, "not synced", {}, None),
        SOURCE,
        DEV,
        SOURCE,
        DEV,
        {},
        LATEST,
        {},
        LATEST,
        {"triggered": True, "build": {"id": 1}},
        {"triggered": True, "build": {"id": 2}},
        {"state": {"code": "building"}},
        FINISHED,
        FINISHED,
    )
    preview.publish(TAG, SHA)
    requests = [call.args[0] for call in preview.urlopen.call_args_list]
    assert all(req.get_header("Authorization") == "Token test-token" for req in requests)
    for project, build_id in (("vba-edit", 1), ("vba-edit-de", 2)):
        root = f"https://app.readthedocs.org/api/v3/projects/{project}/"
        writes = [req for req in requests if req.full_url.startswith(root) and req.method != "GET"]
        assert [(req.method, req.full_url) for req in writes] == [
            ("PATCH", root),
            ("POST", root + "versions/latest/builds/"),
        ]
        assert json.loads(writes[0].data) == {"default_branch": TAG}
        assert any(req.full_url == root + f"builds/{build_id}/" for req in requests)


@pytest.mark.parametrize(
    "source,latest",
    [
        ({**SOURCE, "identifier": "b" * 40}, DEV),
        ({**SOURCE, "type": "branch"}, DEV),
        (SOURCE, {**DEV, "active": False}),
        (SOURCE, {**LATEST, "identifier": "v0.6.1rc10"}),
        (SOURCE, {**LATEST, "identifier": "v0.6.2a1"}),
    ],
)
def test_check_both_projects_before_any_changes(preview, source, latest):
    preview.urlopen.side_effect = responses(SOURCE, DEV, source, latest)
    with pytest.raises(ValueError):
        preview.publish(TAG, SHA)
    assert all(call.args[0].method == "GET" for call in preview.urlopen.call_args_list)


def test_reject_branch_or_missing_token_before_contacting_rtd(preview, monkeypatch):
    for ref in ("dev", "v0.6.1"):
        with pytest.raises(ValueError, match="pre-release"):
            preview.publish(ref, SHA)
    monkeypatch.delenv("READTHEDOCS_TOKEN")
    with pytest.raises(ValueError, match="READTHEDOCS_TOKEN"):
        preview.publish(TAG, SHA)
    preview.urlopen.assert_not_called()


def test_refuse_to_build_a_moving_branch(preview):
    preview.urlopen.side_effect = responses(SOURCE, DEV, SOURCE, DEV, {}, DEV)
    with pytest.raises(ValueError, match="latest did not resolve"):
        preview.publish(TAG, SHA)
    assert all(call.args[0].method != "POST" for call in preview.urlopen.call_args_list)


@pytest.mark.parametrize(
    "changes", [{"success": False}, {"commit": "b" * 40}, {"state": {"code": "cancelled"}, "success": None}]
)
def test_require_success_at_release_commit(preview, changes):
    preview.urlopen.side_effect = responses(
        SOURCE,
        LATEST,
        SOURCE,
        LATEST,
        {},
        LATEST,
        {},
        LATEST,
        {"triggered": True, "build": {"id": 1}},
        {"triggered": True, "build": {"id": 2}},
        FINISHED,
        {**FINISHED, **changes},
    )
    with pytest.raises(RuntimeError, match="vba-edit-de: build 2"):
        preview.publish(TAG, SHA)

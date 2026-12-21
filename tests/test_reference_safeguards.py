"""Reference identity and ownership through the real manager and CLI."""

import tomllib
from pathlib import Path
from unittest.mock import MagicMock, Mock, patch

import pytest

from vba_edit.office_cli import OfficeVBACLI
from vba_edit.exceptions import VBAReferenceError
from vba_edit.reference_manager import ReferenceManager, _serialize_references_to_toml

GUID = "{AAAAAAAA-BBBB-CCCC-DDDD-EEEEEEEEEEEE}"
LEGACY_EMPTY = '[metadata]\ngenerated_by="vba-edit 0.6.0"\ntimestamp="2026-12-19T10:00:00Z"'


@pytest.mark.parametrize(
    "content",
    [
        "",
        '[general]\nfile="Book.xlsm"',
        "[references]",
        "[metadata]",
        '[metadata]\ngenerated_by="some other tool"',
        '[[references]]\nname="Only a name"',
        '[[references]]\nname="Missing"\npath=42',
        '[[references]]\nname=""\npath="missing.xlam"',
        f'[[references]]\nname="Tools"\nguid="{GUID}"\nmajor=true\nminor=0',
        LEGACY_EMPTY + "\nreferences = ['misplaced']",
        'references = ""',
    ],
)
def test_sync_refuses_wrong_file_before_changes(tmp_path, content):
    manager = manager_with_reference("", guid=GUID)
    file = tmp_path / "refs.toml"
    file.write_text(content)
    with pytest.raises(VBAReferenceError, match="references"):
        manager.sync_from_toml(file, force_overwrite=True)
    manager.vb_project.References.Remove.assert_not_called()


@pytest.mark.parametrize("content", ["references = []", LEGACY_EMPTY, _serialize_references_to_toml([])])
def test_sync_accepts_deliberate_empty_list(tmp_path, content):
    manager = manager_with_reference("", guid=GUID)
    file = tmp_path / "refs.toml"
    file.write_text(content)
    assert manager.sync_from_toml(file)["removed"] == 1
    manager.vb_project.References.Remove.assert_called_once()


def test_new_empty_export_round_trips(tmp_path):
    manager = manager_with_reference("", guid=GUID)
    file = tmp_path / "empty.toml"
    file.write_text(_serialize_references_to_toml([]))
    assert tomllib.loads(file.read_text())["references"] == []
    assert manager.import_from_toml(file) == {"added": 0, "skipped": 0, "failed": 0}


def test_sync_skips_removals_after_an_addition_failed(tmp_path, caplog):
    manager = manager_with_reference("", guid=GUID)
    file = tmp_path / "refs.toml"
    file.write_text(f"[[references]]\nname='Missing'\npath='{tmp_path / 'missing.xlam'}'")
    stats = manager.sync_from_toml(file, force_overwrite=True)
    assert stats["failed"] == 1 and stats["removed"] == 0
    manager.vb_project.References.Remove.assert_not_called()
    assert "removals" in caplog.text.lower()


def manager_with_reference(path, name="ToolsProject", guid="", major=1, minor=0):
    project = Mock()
    project.References.Count = 1
    project.References.Item.return_value = Mock(
        Name=name,
        FullPath=str(path),
        Guid=guid,
        Major=major,
        Minor=minor,
        BuiltIn=False,
        IsBroken=False,
        Description="Example",
    )
    return ReferenceManager(Mock(), vb_project=project)


def test_reference_round_trip_matches_path_even_if_stem_differs(tmp_path):
    lib = tmp_path / "My Tools.xlam"
    lib.touch()
    manager = manager_with_reference(lib, guid=None)
    file = tmp_path / "refs.toml"
    manager.document.Name = "Book.xlsm"
    manager.export_to_toml(file)
    assert manager.import_from_toml(file) == {"added": 0, "skipped": 1, "failed": 0}
    assert not manager.add_reference_by_path(str(lib).upper())
    manager.vb_project.References.AddFromFile.assert_not_called()


def test_unrelated_project_matching_file_stem_is_not_a_duplicate(tmp_path):
    lib = tmp_path / "ToolsProject.xlam"
    lib.touch()
    manager = manager_with_reference(tmp_path / "Other.xlam")
    assert manager.add_reference_by_path(lib)
    manager.vb_project.References.AddFromFile.assert_called_once_with(str(lib))


def test_import_matches_exported_project_name(tmp_path):
    lib = tmp_path / "My Tools.xlam"
    lib.touch()
    manager = manager_with_reference(tmp_path / "Other.xlam")
    assert manager._add_ref_from_entry({"path": str(lib), "name": "ToolsProject"}) == "skipped"
    manager.vb_project.References.AddFromFile.assert_not_called()


def test_sync_keeps_library_matched_by_path(tmp_path):
    lib = tmp_path / "My Tools.xlam"
    lib.touch()
    manager = manager_with_reference(lib, guid=GUID)
    file = tmp_path / "refs.toml"
    file.write_text(f"[[references]]\nname='OldProject'\npath='{lib}'")
    stats = manager.sync_from_toml(file)
    assert stats["skipped"] == 1 and not stats["removed"]
    manager.vb_project.References.Remove.assert_not_called()


def test_sync_reports_version_mismatch_without_removing_library(tmp_path, caplog):
    manager = manager_with_reference("", name="Lib", guid=GUID, major=3)
    file = tmp_path / "refs.toml"
    file.write_text(_serialize_references_to_toml([dict(name="Lib", guid=GUID, major=6, minor=0)]))
    stats = manager.sync_from_toml(file)
    assert stats["version_mismatches"] == 1 and not stats["skipped"]
    assert "3.0" in caplog.text and "6.0" in caplog.text
    manager.vb_project.References.Remove.assert_not_called()
    manager.vb_project.References.AddFromGuid.assert_not_called()


@pytest.mark.parametrize(
    "visible,count,quit_app", [(False, 0, True), (True, 0, False), (-1, 0, False), (False, 1, False)]
)
def test_noop_reference_add_and_application_ownership(tmp_path, visible, count, quit_app):
    cli = OfficeVBACLI("excel")
    app = MagicMock(Visible=visible)
    app.Workbooks.Count = 0
    doc = app.Workbooks.Open.return_value
    doc.Close.side_effect = lambda **kwargs: setattr(app.Workbooks, "Count", count)
    args = cli.create_cli_parser().parse_args(["references", "add", "lib.xlam", "-f", str(tmp_path / "Book.xlsm")])
    with (
        patch("win32com.client.Dispatch", return_value=app),
        patch("vba_edit.office_cli.ReferenceManager") as manager,
        patch("vba_edit.office_cli.setup_logging"),
    ):
        manager.return_value.add_reference_by_path.return_value = False
        cli._handle_references_command(args)
    doc.Save.assert_not_called()
    doc.Close.assert_called_once()
    assert app.Quit.called is quit_app


@pytest.mark.parametrize("force", [False, True])
def test_forced_version_warning_allows_removals_and_success(tmp_path, caplog, force):
    manager = manager_with_reference("", name="Lib", guid=GUID, major=3)
    file = tmp_path / "refs.toml"
    file.write_text(_serialize_references_to_toml([dict(name="Lib", guid=GUID, major=6, minor=0)]))
    cli = OfficeVBACLI("excel")
    args = cli.create_cli_parser().parse_args(
        ["references", "import", "--sync"] + (["--force-overwrite"] if force else [])
    )
    refs = manager.vb_project.References
    keep = refs.Item.return_value
    extra = manager_with_reference(
        "", name="Extra", guid="{12345678-1234-1234-1234-123456789ABC}"
    ).vb_project.References.Item.return_value
    installed = [keep, extra]
    refs.Count = len(installed)
    refs.Item.side_effect = lambda index: installed[index - 1]
    refs.Remove.side_effect = installed.remove
    failed, changed = cli._dispatch_refs_import(manager, args, str(file))
    assert failed == int(not force) and changed is force
    assert installed == ([keep] if force else [keep, extra])
    assert any(
        record.levelname == "WARNING" and "3.0" in record.message and "6.0" in record.message
        for record in caplog.records
    )
    refs.AddFromGuid.assert_not_called()

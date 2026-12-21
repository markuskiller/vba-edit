"""Export boundaries and data preservation, using fake VBA components only."""

from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock, Mock, patch

import pytest
import tempfile

from tests.test_bidirectional import Component, session, source
from tests.test_export_close import FakeApp, FakeDocument, FakePresentations, attach
from tests.test_failure_reporting import make_handler
from tests.test_rubberduck_forms import form_component
from vba_edit.cli_common import handle_export_with_warnings
from vba_edit.exceptions import VBAError
from vba_edit.module_filter import ModuleFilter
from vba_edit.office_vba import PowerPointVBAHandler


@pytest.mark.parametrize(
    "folder",
    [
        "C:/Users/Public/x",
        r"C:\Users\Public\x",
        "C:relative",
        "/Windows/Temp/x",
        "//server/share/x",
        "../../x",
        "a/../../../x",
        "A..B",
        "Aux.Tools",
    ],
)
def test_unsafe_folder_fails_only_that_component_before_mkdir(tmp_path, folder, caplog):
    handler = make_handler(tmp_path, use_rubberduck_folders=True)
    bad = Component("Unsafe", body=f'\'@Folder("{folder}")')
    good = Component("Safe")

    # Never attempt to create an unsafe directory, even if the check regresses.
    with patch.object(Path, "mkdir", autospec=True) as mkdir, patch.object(handler, "_write_component_files") as write:
        result = handler._export_components([bad, good], overwrite=True)

    assert handler._failed_exports == ["Unsafe"]
    assert set(result) == {"Safe"}
    assert "Unsafe" in caplog.text and folder in caplog.text
    mkdir.assert_not_called()
    write.assert_called_once()
    assert write.call_args.args[0] == "Safe"


@pytest.mark.parametrize("folder", ["Utils.Strings", "Aufträge 2026.Überblick.[Archiv]", "Test-1.Test___9"])
def test_safe_folder_exports_to_nested_directory(tmp_path, folder):
    handler = make_handler(tmp_path, use_rubberduck_folders=True)
    component = Component("Safe", body=f'\'@Folder("{folder}")\nOption Explicit')
    handler.export_component(component, handler.vba_dir)
    assert (handler.vba_dir / folder.replace(".", "/") / "Safe.bas").read_bytes().endswith(b"Option Explicit\r\n")


@pytest.mark.parametrize("exclude", [None, ["Unsafe"]])
def test_folder_filter_reports_bad_annotations_unless_explicitly_excluded(tmp_path, exclude):
    handler = make_handler(tmp_path, use_rubberduck_folders=True, include=["Utils/*"], exclude=exclude)
    bad = Component("Unsafe", body='\'@Folder("a/../b")')
    good = Component("Safe", body='\'@Folder("Utils.Strings")')
    result = handler._export_components([bad, good], overwrite=True)
    assert handler._failed_exports == ([] if exclude else ["Unsafe"])
    assert set(result) == {"Safe"}
    assert not list(handler.vba_dir.rglob("Unsafe.*"))


def test_unsafe_form_annotation_does_not_replace_existing_binary(tmp_path):
    handler = make_handler(tmp_path, use_rubberduck_folders=True, save_headers=True)
    binary = handler.vba_dir / "TestForm.frx"
    binary.write_bytes(b"existing layout")
    form = form_component()

    def export(path):
        Path(path).write_text('Attribute VB_Name = "TestForm"\n\'@Folder("a/../b")\n', encoding="cp1252")
        Path(path).with_suffix(".frx").write_bytes(b"new layout")

    form.Export = export
    with pytest.raises(VBAError, match="TestForm.*a/../b"):
        handler.export_component(form, handler.vba_dir)
    assert binary.read_bytes() == b"existing layout"
    assert list(handler.vba_dir.iterdir()) == [binary]


def test_resolved_folder_must_stay_under_export_directory(tmp_path, monkeypatch):
    handler = make_handler(tmp_path, use_rubberduck_folders=True)
    component = Component("Unsafe", body='\'@Folder("Redirected")')
    # Simulate a Windows junction without requiring permission to create symlinks.
    resolve = Path.resolve
    target = handler.vba_dir / "Redirected"
    monkeypatch.setattr(Path, "resolve", lambda path: tmp_path / "outside" if path == target else resolve(path))

    with pytest.raises(VBAError, match="Unsafe.*Redirected"):
        handler.export_component(component, handler.vba_dir)
    assert not target.exists()
    assert not (tmp_path / "outside").exists()


@pytest.mark.parametrize("encoding", ["uft-8", "ascii"])
@pytest.mark.parametrize("existing", [True, False])
def test_encoding_failure_does_not_truncate_or_create_source(tmp_path, encoding, existing):
    handler = make_handler(tmp_path, encoding=encoding)
    target = handler.vba_dir / "Module1.bas"
    if existing:
        target.write_bytes(b"previous source")
    with pytest.raises(VBAError):
        handler.export_component(Component(body="' Zürich"), handler.vba_dir)
    if existing:
        assert target.read_bytes() == b"previous source"
    else:
        assert not target.exists()


def test_unencodable_code_preserves_separate_header(tmp_path):
    handler = make_handler(tmp_path, encoding="ascii", save_headers=True)
    header = handler.vba_dir / "Module1.header"
    header.write_bytes(b"previous header")
    with pytest.raises(VBAError):
        handler.export_component(Component(body="' Zürich"), handler.vba_dir)
    assert header.read_bytes() == b"previous header"
    assert not (handler.vba_dir / "Module1.bas").exists()


def test_failed_mode_change_keeps_old_header_and_can_be_retried(tmp_path):
    handler = make_handler(tmp_path, encoding="ascii", in_file_headers=True)
    header = handler.vba_dir / "Module1.header"
    header.write_bytes(b"previous header")
    metadata = handler.vba_dir / "vba_metadata.json"
    metadata.write_text('{"header_mode":"separate"}')
    handler.doc = Mock(FullName=str(handler.doc_path), VBProject=_project(Component(body="' Zürich")))
    with pytest.raises(VBAError, match="Module1"):
        handler.export_vba(interactive=False, save_metadata=True, keep_open=True)
    assert header.read_bytes() == b"previous header"
    assert handler._check_header_mode_change()
    handler.encoding = "utf-8"
    handler.export_vba(interactive=False, save_metadata=True)
    assert not header.exists()
    assert not handler._check_header_mode_change()


@pytest.mark.parametrize("inline, separate", [(False, False), (False, True), (True, False)])
def test_bidirectional_source_keeps_indentation_and_windows_line_endings(session, inline, separate):
    handler = session.adapter.handler
    handler.in_file_headers = inline
    handler.save_headers = separate
    handler.get_vba_project().VBComponents("Module1").CodeModule.body = "    ' first line\nOption Explicit"
    session.startup()
    header = b'Attribute VB_Name = "Module1"\r\n'
    body = b"    ' first line\r\nOption Explicit\r\n"
    assert source(session).read_bytes() == (header if inline else b"") + body
    if separate:
        assert source(session).with_suffix(".header").read_bytes() == header
    assert not session.state["paused"]
    assert session.baseline("Module1").body.startswith("    ' first line")


def _project(*components):
    collection = MagicMock(Count=len(components))
    collection.__iter__.return_value = components
    return SimpleNamespace(Name="Project", VBComponents=collection)


@pytest.mark.parametrize("existing", [True, False])
def test_userforms_require_headers_before_any_files_are_changed(tmp_path, existing):
    handler = make_handler(tmp_path)
    if existing:
        (handler.vba_dir / "Old.frm").write_bytes(b"old form")
    original = {p: p.read_bytes() for p in handler.vba_dir.iterdir()}
    modules = [Component()] if existing else [Component(), form_component()]
    document = Mock(FullName=str(handler.doc_path), VBProject=_project(*modules))
    handler.doc = document
    with pytest.raises(VBAError, match="--in-file-headers.*--save-headers"):
        handler.export_vba(interactive=False)
    assert {p: p.read_bytes() for p in handler.vba_dir.iterdir()} == original
    document.Close.assert_called_once_with(SaveChanges=False)


def test_excluded_userform_does_not_block_headerless_export(tmp_path):
    handler = make_handler(tmp_path, exclude=["TestForm"])
    handler.doc = Mock(FullName=str(handler.doc_path), VBProject=_project(form_component(), Component()))
    handler.export_vba(interactive=False)
    assert (handler.vba_dir / "Module1.bas").exists()
    assert not (handler.vba_dir / "TestForm.frm").exists()


@pytest.mark.parametrize("keep_open", [True, False])
def test_empty_project_creates_resolved_watch_directory(tmp_path, keep_open):
    (tmp_path / "Deck.pptm").touch()
    handler = PowerPointVBAHandler(doc_path=str(tmp_path / "Deck.pptm"), vba_dir=str(tmp_path / "{file.vbaproject}"))
    handler.doc = Mock(FullName=str(handler.doc_path), VBProject=Mock(Name="DeckCode"))
    handler.doc.VBProject.VBComponents.Count = 0
    handler.app = Mock()
    handler.export_vba(overwrite=False, keep_open=keep_open)
    assert (tmp_path / "DeckCode").is_dir()


@pytest.mark.parametrize("keep_open", [True, False])
def test_export_with_no_components_respects_keep_open(tmp_path, keep_open):
    handler = make_handler(tmp_path)
    document = Mock(FullName=str(handler.doc_path), VBProject=_project())
    handler.doc = document
    handler.export_vba(keep_open=keep_open)
    assert document.Close.call_count == (0 if keep_open else 1)


@pytest.mark.parametrize("warning", ["existing_files", "header_mode_changed"])
def test_export_warning_keeps_our_document_until_confirmed(tmp_path, warning):
    handler = make_handler(tmp_path)
    source_file = handler.vba_dir / "Module1.bas"
    if warning == "existing_files":
        source_file.write_text("old")
    else:
        (handler.vba_dir / "vba_metadata.json").write_text('{"header_mode":"separate"}')
    first = Mock(FullName=str(handler.doc_path), VBProject=_project(Component()))
    second = Mock(FullName=str(handler.doc_path), VBProject=_project(Component()))
    app = MagicMock(Visible=True)
    app.Workbooks.Count = 0
    app.Workbooks.Open.side_effect = [first, second]

    def confirm(*args, **kwargs):
        first.Close.assert_not_called()
        if warning == "existing_files":
            assert source_file.read_text() == "old"
        else:
            assert not source_file.exists()
        return True

    with (
        patch("vba_edit.office_vba.win32com.client.Dispatch", return_value=app),
        patch("vba_edit.cli_common.confirm_action", side_effect=confirm) as prompt,
    ):
        handle_export_with_warnings(handler)
    prompt.assert_called_once()
    app.Workbooks.Open.assert_called_once()
    first.Close.assert_called_once_with(SaveChanges=False)
    second.Close.assert_not_called()
    app.Quit.assert_not_called()
    assert "Sub Example()" in source_file.read_text()
    assert not handler._check_header_mode_change()


@pytest.mark.parametrize("confirmed", [True, False])
def test_export_prompt_preserves_users_unsaved_document(tmp_path, confirmed):
    handler = make_handler(tmp_path)
    source_file = handler.vba_dir / "Module1.bas"
    source_file.write_text("old")
    document = FakeDocument(str(handler.doc_path), saved=False)
    document.VBProject = _project(Component())
    app = FakeApp(True, document)
    app.Workbooks.Open = Mock()
    with (
        patch("vba_edit.office_vba.win32com.client.Dispatch", return_value=app),
        patch("vba_edit.cli_common.confirm_action", return_value=confirmed),
    ):
        if confirmed:
            handle_export_with_warnings(handler)
            assert "Sub Example()" in source_file.read_text()
        else:
            with pytest.raises(SystemExit):
                handle_export_with_warnings(handler)
            assert source_file.read_text() == "old"
    app.Workbooks.Open.assert_not_called()
    assert document.closed_with is None and not document.Saved and not app.quit


def test_no_input_on_export_closes_document_and_application_we_started(tmp_path):
    handler = make_handler(tmp_path)
    source_file = handler.vba_dir / "Module1.bas"
    source_file.write_text("old")
    document = Mock(FullName=str(handler.doc_path), VBProject=_project(Component()))
    app = MagicMock(Visible=False)
    app.Workbooks.Count = 0
    app.Workbooks.Open.return_value = document
    with (
        patch("vba_edit.office_vba.win32com.client.Dispatch", return_value=app),
        patch("builtins.input", side_effect=EOFError),
        pytest.raises(SystemExit) as exc_info,
    ):
        handle_export_with_warnings(handler)
    assert exc_info.value.code != 0
    document.Close.assert_called_once_with(SaveChanges=False)
    app.Quit.assert_called_once()
    assert source_file.read_text() == "old"


def test_open_powerpoint_reports_visible_as_mso_true(tmp_path):
    deck = tmp_path / "Deck.pptm"
    deck.touch()
    handler = PowerPointVBAHandler(doc_path=str(deck))
    app = FakeApp(-1)
    app.Presentations = FakePresentations()
    attach(handler, app)
    handler.close_document()
    assert not app.quit


def test_import_does_not_create_a_missing_project_directory(tmp_path):
    handler = make_handler(tmp_path)
    handler.vba_dir /= "{file.vbaproject}"
    doc = handler.doc = Mock(FullName=str(handler.doc_path), VBProject=_project())
    with pytest.raises(VBAError, match="Project"):
        handler.import_vba()
    assert not (tmp_path / "src" / "Project").exists()
    doc.Save.assert_not_called()


@pytest.mark.parametrize(
    "include, exclude, folder, name, expected",
    [
        (None, ["Test*"], "Tests", "Module1", True),
        (["Util*"], None, "Utils", "Helper", False),
        (["Mod*"], None, "Modules", "Other", False),
        (["Tests/*"], ["Test*"], "Tests", "Module1", True),
    ],
)
def test_module_filter_agrees_on_export_and_import(tmp_path, include, exclude, folder, name, expected):
    selection = ModuleFilter(include, exclude)
    assert selection.allows_component(name, ".bas", folder if selection.needs_folder else "") is expected
    assert selection.allows_file(tmp_path / folder / f"{name}.bas", tmp_path) is expected


def test_staging_cleanup_error_does_not_undo_a_completed_export(tmp_path, caplog):
    handler = make_handler(tmp_path)
    original = tempfile.TemporaryDirectory.cleanup

    def blocked(directory):
        assert not Path(directory.name).is_relative_to(handler.vba_dir)
        original(directory)
        raise PermissionError("locked by another program")

    with (
        patch.object(tempfile.TemporaryDirectory, "cleanup", blocked),
        caplog.at_level("DEBUG", logger="vba_edit.office_vba"),
    ):
        handler._export_components([Component()], overwrite=True)
    assert not handler._failed_exports
    assert (handler.vba_dir / "Module1.bas").is_file()
    assert "locked by another program" in caplog.text


def test_missing_project_import_directory_closes_our_workbook(tmp_path):
    handler = make_handler(tmp_path)
    handler.vba_dir = tmp_path / "{file.vbaproject}"
    project = Mock(Name="Missing")
    doc = Mock(FullName=str(handler.doc_path), VBProject=project)
    app = MagicMock(Visible=True)
    app.Workbooks.Count = 0
    app.Workbooks.Open.return_value = doc
    with (
        patch("vba_edit.office_vba.win32com.client.Dispatch", return_value=app),
        pytest.raises(VBAError, match="directory"),
    ):
        handler.import_vba()
    doc.Close.assert_called_once_with(SaveChanges=False)
    assert not (tmp_path / "Missing").exists()

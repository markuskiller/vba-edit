"""Track the identity reported by Office while a document remains open."""

from pathlib import Path
from unittest.mock import MagicMock, Mock, patch
from vba_edit.cloud_paths import is_cloud_folder, onedrive_roots

import pytest

from tests.test_export_close import FakeApp, FakeDocument, attach
from tests.test_failure_reporting import make_handler
from vba_edit.exceptions import VBAError
from vba_edit.office_cli import OfficeVBACLI
from vba_edit.office_vba import AccessVBAHandler, ExcelVBAHandler, PowerPointVBAHandler, WordVBAHandler


def test_current_document_comparison_ignores_case(tmp_path):
    handler = make_handler(tmp_path)
    handler.doc = FakeDocument(str(handler.doc_path).swapcase())
    assert handler.is_document_open()


@pytest.mark.parametrize("references", [False, True])
def test_unverified_open_url_stops_instead_of_opening_or_attaching_by_name(tmp_path, references):
    path = tmp_path / "My Book.xlsm"
    path.touch()
    handler = ExcelVBAHandler(doc_path=str(path))
    document = FakeDocument("https://example.org/Documents/MY%20BOOK.xlsm?query=1", saved=False)
    app = FakeApp(True, document)
    app.Workbooks.Open = Mock()
    with pytest.raises(VBAError, match="Save and close.*--file"):
        if references:
            OfficeVBACLI("excel")._open_doc_for_references(app, str(path), str(path), "workbook")
        else:
            attach(handler, app)
    app.Workbooks.Open.assert_not_called()
    assert handler.doc is None
    assert document.closed_with is None and not document.Saved


def test_exact_local_match_wins_even_after_a_same_named_url(tmp_path):
    handler = make_handler(tmp_path)
    cloud = FakeDocument("https://example.org/Documents/Book.xlsm")
    local = FakeDocument(str(handler.doc_path))
    attach(handler, FakeApp(True, cloud, local))
    assert handler.doc is local


def test_unrelated_open_url_does_not_block_local_document(tmp_path):
    handler = make_handler(tmp_path)
    cloud = FakeDocument("https://example.org/Documents/Other.xlsm")
    attach(handler, FakeApp(True, cloud))
    assert handler.doc.FullName == str(handler.doc_path)


@pytest.mark.parametrize(
    "handler_type, collection, filename",
    [
        (ExcelVBAHandler, "Workbooks", "Book.xlsm"),
        (WordVBAHandler, "Documents", "Document.docm"),
        (PowerPointVBAHandler, "Presentations", "Slides.pptm"),
    ],
)
@pytest.mark.parametrize("folder", [r"Z:\Team\Documents", "https://example.org/Documents"])
def test_open_by_local_path_tracks_office_identity(tmp_path, handler_type, collection, filename, folder):
    path = tmp_path / filename
    path.touch()
    handler = handler_type(doc_path=str(path))
    app = MagicMock(Visible=True)
    documents = getattr(app, collection)
    documents.Count = 0
    document = FakeDocument(f"{folder}/{filename}")
    documents.Open.return_value = document

    attach(handler, app)
    documents.Open.assert_called_once_with(str(path))
    assert handler.is_document_open()
    document.FullName = f"{folder}/other/{filename}"
    assert not handler.is_document_open()


def test_access_recognizes_existing_database_with_different_case(tmp_path):
    path = tmp_path / "Database.accdb"
    path.touch()
    app = Mock()
    app.CurrentDb.return_value.Name = str(path).upper()
    with patch("win32com.client.GetActiveObject", return_value=app), patch("win32com.client.Dispatch") as dispatch:
        handler = AccessVBAHandler(doc_path=str(path))
    dispatch.assert_not_called()
    assert handler.is_document_open()
    handler.close_document()
    app.CloseCurrentDatabase.assert_not_called()
    app.Quit.assert_not_called()


def test_form_binary_uses_local_directory_even_when_office_reports_a_url(tmp_path):
    handler = make_handler(tmp_path)
    handler.doc = FakeDocument("https://example.org/Documents/Book.xlsm")
    (handler.vba_dir / "Form1.frx").write_bytes(b"layout")
    # Keep writes in tmp_path even if a URL is misinterpreted as a pathname.
    with patch("vba_edit.office_vba.shutil.copy2") as copy:
        handler._handle_form_binary_import("Form1")
    assert copy.call_args.args[1] == str(handler.doc_path.parent / "Form1.frx")


@pytest.mark.parametrize("references", [False, True])
def test_open_document_matches_verified_cloud_mapping(tmp_path, monkeypatch, references):
    from vba_edit import cloud_paths
    from vba_edit.utils import get_active_office_document

    url = "https://tenant.example.com/shared%20files/Team/My%20Book.xlsm?web=1"
    root = tmp_path / "Synced"
    local = root / "Team" / "My Book.xlsm"
    local.parent.mkdir(parents=True)
    local.touch()
    document = FakeDocument(url, saved=False)
    app = FakeApp(True, document)
    app.ActiveWorkbook = document
    app.Workbooks.Open = Mock()
    monkeypatch.setattr(cloud_paths, "onedrive_roots", lambda: [("https://tenant.example.com/Shared Files/", root)])
    with patch("win32com.client.GetObject", return_value=app):
        assert Path(get_active_office_document("excel")) == local
    if references:
        matched, opened = OfficeVBACLI("excel")._open_doc_for_references(app, str(local), str(local), "workbook")
        assert matched is document and not opened
    else:
        handler = ExcelVBAHandler(doc_path=str(local))
        attach(handler, app)
        assert handler.doc is document and handler.is_document_open()
        handler.close_document()
    assert document.closed_with is None
    app.Workbooks.Open.assert_not_called()


@pytest.mark.parametrize(
    "url",
    [
        "https://other.example/root/Book.xlsm",
        "https://tenant.example/root2/Book.xlsm",
        "https://tenant.example/root/%2e%2e/Book.xlsm",
        "https://tenant.example/root/a%2fb/Book.xlsm",
        "https://tenant.example/root/a%5cb/Book.xlsm",
        "https://tenant.example/root/Book.xlsm",
        "https://tenant.example/root/Unknown.xlsm",
    ],
)
def test_mapping_never_guesses_a_path(tmp_path, monkeypatch, url):
    from vba_edit import cloud_paths

    roots = []
    for folder in ("A", "B"):
        root = tmp_path / folder
        root.mkdir()
        (root / "Book.xlsm").touch()
        roots.append(("https://tenant.example/root", root))
    monkeypatch.setattr(cloud_paths, "onedrive_roots", lambda: roots)
    assert cloud_paths.local_cloud_file(url) is None


def test_sync_warning_once_for_project_folder(tmp_path, monkeypatch, caplog):
    from vba_edit import cloud_paths

    monkeypatch.setattr(cloud_paths, "is_cloud_folder", lambda path: path == tmp_path / "Demo")
    handler = make_handler(tmp_path)
    handler.vba_dir = tmp_path / "{file.vbaproject}"
    handler.doc = Mock(FullName=str(handler.doc_path), VBProject=Mock(Name="Demo"))
    handler.get_vba_project()
    handler.get_vba_project()
    assert caplog.text.count("Always keep on this device") == 1
    assert str(tmp_path / "Demo") in caplog.text


def test_cloud_file_prefers_the_most_specific_sync_root(tmp_path, monkeypatch):
    from vba_edit import cloud_paths

    tenant = "https://tenant.example"
    team = tmp_path / "Team"
    team.mkdir()
    book = team / "Book.xlsm"
    book.touch()
    roots = [(tenant, tmp_path), (tenant + "/Shared", team)]
    monkeypatch.setattr(cloud_paths, "onedrive_roots", lambda: roots)
    assert cloud_paths.local_cloud_file(tenant + "/Shared/Book.xlsm") == book
    assert cloud_paths.local_cloud_file(tenant + "/Team/Book.xlsm") == book
    assert cloud_paths.local_cloud_file(tenant + "/Shared/Missing.xlsm") is None


def test_ambiguous_open_cloud_documents_never_attach_by_collection_order(tmp_path, monkeypatch):
    from vba_edit import cloud_paths

    handler = make_handler(tmp_path)
    docs = [FakeDocument(f"https://tenant.example/{folder}/Book.xlsm") for folder in ("A", "B")]
    monkeypatch.setattr(cloud_paths, "local_cloud_file", lambda _: handler.doc_path)
    app = FakeApp(True, *docs)
    app.Workbooks.Open = Mock()
    with pytest.raises(VBAError, match="Save and close"):
        attach(handler, app)
    app.Workbooks.Open.assert_not_called()


def test_different_verified_cloud_document_does_not_block_word(tmp_path, monkeypatch):
    from vba_edit import cloud_paths
    from vba_edit.office_vba import find_open_document
    from tests.test_export_close import FakeCollection

    other = tmp_path / "Synced" / "Letter.docm"
    cloud = FakeDocument("https://tenant.example/root/Letter.docm")
    monkeypatch.setattr(cloud_paths, "local_cloud_file", lambda _: other)
    assert find_open_document(FakeCollection(cloud), "FullName", str(tmp_path / "Letter.docm")) is None


def test_cloud_files_provider_checks_existing_parent_before_project_creation(tmp_path, monkeypatch):
    from vba_edit import cloud_paths

    query = Mock(return_value=0)
    api = Mock(CfGetSyncRootInfoByPath=query)
    monkeypatch.setattr(cloud_paths.ctypes, "WinDLL", Mock(return_value=api))
    monkeypatch.setattr(cloud_paths, "onedrive_roots", lambda: [])
    directory = tmp_path / "new" / "VBA"
    assert is_cloud_folder(directory)
    assert Path(query.call_args.args[0]) == tmp_path
    query.return_value = -1
    assert not is_cloud_folder(directory)


def test_cloud_folder_uses_registered_mount_when_cloud_files_is_unavailable(tmp_path, monkeypatch):
    from vba_edit import cloud_paths

    monkeypatch.setattr(cloud_paths.ctypes, "WinDLL", Mock(side_effect=OSError))
    monkeypatch.setattr(cloud_paths, "onedrive_roots", lambda: [("https://tenant.example", tmp_path / "Sync")])
    assert is_cloud_folder(tmp_path / "local" / ".." / "SYNC" / "VBA")
    assert not is_cloud_folder(tmp_path / "Sync-local" / "VBA")


@pytest.mark.parametrize(
    "attributes, expected", [(0, True), (0x00080000, False), (0x00100000, True), (0x00180000, True)]
)
def test_cloud_hint_skips_only_pinned_folders(monkeypatch, caplog, attributes, expected):
    from vba_edit import cloud_paths

    monkeypatch.setattr(cloud_paths, "is_cloud_folder", lambda path: True)
    folder = Mock()
    folder.stat.return_value.st_file_attributes = attributes
    cloud_paths.warn_if_cloud_folder(folder)
    assert ("Always keep on this device" in caplog.text) is expected


def test_cloud_probe_failure_does_not_block_vba_access(monkeypatch, tmp_path):
    from vba_edit import cloud_paths
    import ctypes

    monkeypatch.setattr(cloud_paths, "is_cloud_folder", Mock(side_effect=ctypes.ArgumentError))
    handler = make_handler(tmp_path)
    handler.doc = Mock(FullName=str(handler.doc_path), VBProject=Mock(Name="Demo"))
    assert handler.get_vba_project() is handler.doc.VBProject


def test_onedrive_roots_only_accepts_local_absolute_mounts(tmp_path):
    providers = {
        "personal": ("https://sync.example/folder", str(tmp_path)),
        "unc": ("https://sync.example/other", r"\\host\share\Docs"),
        "relative": ("https://sync.example/rel", "local"),
        "empty": ("", str(tmp_path)),
    }
    with patch("vba_edit.cloud_paths.winreg") as registry:

        def open_key(parent, key):
            ctx = MagicMock()
            ctx.__enter__.return_value = key
            return ctx

        registry.OpenKey.side_effect = open_key
        registry.QueryInfoKey.return_value = (len(providers), 0, 0)
        registry.EnumKey.side_effect = lambda key, i: list(providers)[i]
        registry.QueryValueEx.side_effect = lambda key, name: (
            providers[key][{"UrlNamespace": 0, "MountPoint": 1}[name]],
            1,
        )
        assert onedrive_roots() == [("https://sync.example/folder", tmp_path)]
        assert registry.OpenKey.call_args_list[0].args == (
            registry.HKEY_CURRENT_USER,
            r"Software\SyncEngines\Providers\OneDrive",
        )
        registry.OpenKey.side_effect = FileNotFoundError
        assert onedrive_roots() == []

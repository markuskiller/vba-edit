"""Track the identity reported by Office while a document remains open."""

from unittest.mock import MagicMock, Mock, patch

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

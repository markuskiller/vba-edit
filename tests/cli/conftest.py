"""Run the actual CLI parser and path checks with an isolated Office boundary."""

import sys
from unittest.mock import Mock

import pytest

from vba_edit.office_cli import OfficeVBACLI
from vba_edit.office_vba import OFFICE_MACRO_EXTENSIONS

from .helpers import temp_office_doc as temp_office_doc


@pytest.fixture
def cli_document(vba_app, tmp_path):
    document = tmp_path / f"MyProject{OFFICE_MACRO_EXTENSIONS[vba_app]}"
    document.touch()
    return document


@pytest.fixture
def run_cli(vba_app, monkeypatch, tmp_path):
    """Capture the effective arguments without opening an Office application."""
    cli = OfficeVBACLI(vba_app)
    monkeypatch.setattr("vba_edit.office_cli.setup_logging", Mock())
    dispatch = Mock()
    monkeypatch.setattr(cli, "handle_office_vba_command", dispatch)
    monkeypatch.setattr(cli, "_handle_references_command", dispatch)
    monkeypatch.chdir(tmp_path)

    def run(*arguments):
        dispatch.reset_mock()
        monkeypatch.setattr(sys, "argv", [f"{vba_app}-vba", *map(str, arguments)])
        cli.main()
        dispatch.assert_called_once()
        return dispatch.call_args.args[0]

    return run

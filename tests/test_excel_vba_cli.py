"""Tests for Excel VBA CLI functionality."""

import subprocess
from pathlib import Path
from unittest.mock import patch

import pytest

from vba_edit.excel_vba import create_cli_parser, handle_excel_vba_command, handle_xlwings_command


def test_rubberduck_folders_option():
    """Test that the CLI parser includes Rubberduck folders option."""
    parser = create_cli_parser()

    # Test edit command with rubberduck folders
    args = parser.parse_args(["edit", "--rubberduck-folders"])
    assert args.rubberduck_folders is True

    # Test export command with rubberduck folders
    args = parser.parse_args(["export", "--rubberduck-folders"])
    assert args.rubberduck_folders is True

    # Test import command with rubberduck folders
    args = parser.parse_args(["import", "--rubberduck-folders"])
    assert args.rubberduck_folders is True

    # Test that check command doesn't have rubberduck option
    args = parser.parse_args(["check"])
    assert not hasattr(args, "rubberduck_folders")


def test_rubberduck_folders_passed_to_handler(tmp_path):
    workbook = tmp_path / "Book.xlsm"
    workbook.touch()
    args = create_cli_parser().parse_args(["export", "--rubberduck-folders", "--file", str(workbook)])
    with patch("vba_edit.office_cli.ExcelVBAHandler") as handler, patch("vba_edit.office_cli.setup_logging"):
        handle_excel_vba_command(args)
    handler.assert_called_once()
    assert handler.call_args.kwargs["use_rubberduck_folders"] is True


def test_xlwings_resolves_workbook_before_using_vba_directory(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    workbook = tmp_path / "Budget.xlsm"
    workbook.touch()
    args = create_cli_parser().parse_args(["export", "--xlwings", "-f", workbook.name, "--vba-directory", "source"])
    with patch("vba_edit.excel_vba.subprocess.run") as run, patch("vba_edit.cloud_paths.warn_if_cloud_folder") as warn:
        run.return_value.returncode = 0
        with pytest.raises(SystemExit) as exc:
            handle_xlwings_command(args)
    assert exc.value.code == 0
    assert Path.cwd() == tmp_path
    warn.assert_called_once_with(tmp_path / "source")
    run.assert_called_once_with(["xlwings", "vba", "export", "-f", str(workbook)], cwd=tmp_path / "source", check=True)


def test_excel_parser_leaves_shared_office_handler_unchanged():
    with patch("vba_edit.office_cli.ExcelVBAHandler") as handler:
        from vba_edit import office_cli

        create_cli_parser()
        assert office_cli.ExcelVBAHandler is handler


def test_xlwings_propagates_exit_code_without_changing_working_directory(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    args = create_cli_parser().parse_args(["export", "--xlwings", "--vba-directory", "source"])
    with patch("vba_edit.excel_vba.subprocess.run", side_effect=subprocess.CalledProcessError(5, "xlwings")):
        with pytest.raises(SystemExit) as exc:
            handle_xlwings_command(args)
    assert exc.value.code == 5
    assert Path.cwd() == tmp_path


@pytest.mark.parametrize("command", ["edit", "export"])
@pytest.mark.parametrize("option", [[], ["-m"], ["--save-metadata"]])
def test_save_metadata_passed_to_handler(tmp_path, command, option):
    workbook = tmp_path / "Book.xlsm"
    workbook.touch()
    args = create_cli_parser().parse_args([command, *option, "--file", str(workbook)])
    with (
        patch("vba_edit.office_cli.handle_export_with_warnings") as export,
        patch("vba_edit.office_cli.ExcelVBAHandler") as handler,
        patch("vba_edit.office_cli.setup_logging"),
    ):
        handle_excel_vba_command(args)

    export.assert_called_once_with(
        handler.return_value,
        save_metadata=bool(option),
        overwrite=command == "export",
        interactive=True,
        force_overwrite=False,
        keep_open=command == "edit",
    )
    assert handler.return_value.watch_changes.call_count == int(command == "edit")

"""Verify effective CLI options at the point where Office handlers are constructed."""

import sys
from pathlib import Path
from unittest.mock import Mock

import pytest

from vba_edit.office_cli import OfficeVBACLI

from .helpers import CLITester

pytestmark = pytest.mark.office


@pytest.fixture
def export_options(monkeypatch, tmp_path, vba_app):
    cli = OfficeVBACLI(vba_app)
    handler = Mock()
    monkeypatch.setattr(cli, "_handler_factory", lambda: handler)
    monkeypatch.setattr(cli, "_run_vba_command", Mock())
    monkeypatch.setattr("vba_edit.office_cli.setup_logging", Mock())
    monkeypatch.setattr("vba_edit.access_vba.check_multiple_databases", Mock())

    def run(*arguments, config=None):
        argv = [f"{vba_app}-vba", "export", *map(str, arguments)]
        if config is not None:
            path = tmp_path / "config" / "settings.toml"
            path.parent.mkdir()
            path.write_text("[general]\n" + config, encoding="utf-8")
            argv.extend(["--conf", str(path)])
        monkeypatch.setattr(sys, "argv", argv)
        cli.main()
        handler.assert_called_once()
        return handler.call_args.kwargs

    return run


def test_default_options_values(export_options, cli_document):
    options = export_options("-f", cli_document)
    assert Path(options["doc_path"]) == cli_document
    assert Path(options["vba_dir"]) == cli_document.parent
    assert options["verbose"] is False
    assert options["use_rubberduck_folders"] is False


def test_config_file_option_merging(export_options, cli_document, tmp_path):
    config = f"file = '{cli_document}'\nvba_directory = 'unused'\nverbose = true\nrubberduck_folders = false\n"
    dest = tmp_path / "overridden"
    options = export_options("--vba-directory", dest, "--rubberduck-folders", config=config)
    assert Path(options["vba_dir"]) == dest
    assert options["verbose"] is True
    assert options["use_rubberduck_folders"] is True


def test_placeholder_resolution(export_options, cli_document, tmp_path):
    options = export_options(
        config=f"file = '{cli_document}'\nvba_directory = '{{config.path}}/modules/{{file.name}}'\n"
    )
    assert Path(options["vba_dir"]) == tmp_path / "config" / "modules" / cli_document.stem


def test_command_line_precedence(export_options, cli_document, tmp_path):
    dest = tmp_path / "source"
    options = export_options(
        "-f",
        cli_document,
        "--vba-directory",
        dest,
        "--verbose",
        "--rubberduck-folders",
        config="file = 'missing.xlsm'\nvba_directory = 'unused'\nverbose = false\nrubberduck_folders = false\n",
    )
    assert Path(options["doc_path"]) == cli_document
    assert Path(options["vba_dir"]) == dest
    assert options["verbose"] is True
    assert options["use_rubberduck_folders"] is True


@pytest.mark.parametrize(
    "settings,expected",
    [
        ("verbose = true", {"verbose": True}),
        ("save_headers = true\nrubberduck_folders = true", {"save_headers": True, "use_rubberduck_folders": True}),
        ("detect_encoding = true", {"encoding": None}),
    ],
)
def test_effective_settings(settings, expected, export_options, cli_document):
    options = export_options("-f", cli_document, config=settings)
    for key, value in expected.items():
        assert options[key] == value


@pytest.mark.integration
@pytest.mark.com
def test_real_document_option_resolution(vba_app, temp_office_doc, tmp_path):
    cfg = tmp_path / "real-doc.toml"
    cfg.write_text(
        f"[general]\nfile = '{temp_office_doc}'\nvba_directory = '{{file.path}}/{{file.vbaproject}}-{{file.name}}'\n",
        encoding="utf-8",
    )
    result = CLITester(f"{vba_app}-vba").run(["export", "--conf", str(cfg)])
    assert result.returncode == 0, result.stdout + result.stderr
    outputs = list(temp_office_doc.parent.glob(f"*-{temp_office_doc.stem}/TestModule.bas"))
    assert len(outputs) == 1
    assert "{file." not in outputs[0].parent.name

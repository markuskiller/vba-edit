"""Exercise the public CLI through argument parsing, configuration and dispatch."""

import sys
from pathlib import Path
from unittest.mock import MagicMock, Mock, patch

import pytest

from vba_edit.access_vba import check_multiple_databases
from vba_edit.cli_common import OFFICE_CLI_CONFIGS, handle_export_with_warnings
from vba_edit.exceptions import VBAError, VBAExportWarning
from vba_edit.office_cli import OfficeVBACLI
from vba_edit.office_vba import ALL_VBA_EXTENSIONS
from vba_edit.utils import check_office_app


@pytest.fixture
def cli(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    Path("Book.xlsm").touch()
    instance = OfficeVBACLI("excel")
    instance._handler_factory = Mock(return_value=Mock())
    monkeypatch.setattr("vba_edit.office_cli.setup_logging", Mock())
    return instance


def invoke(cli, *argv):
    with patch.object(sys, "argv", ["excel-vba", *argv]):
        cli.main()


@pytest.mark.parametrize(
    "encoding", ["uft-8", "base64_codec", "idna", "punycode", "unicode_escape", "raw_unicode_escape"]
)
@pytest.mark.parametrize("source", ["cli", "config"])
def test_invalid_encoding_stops_before_io(cli, encoding, source):
    args = ["--encoding", encoding]
    if source == "config":
        Path("config.toml").write_text(f'[general]\nencoding = "{encoding}"')
        args = ["--conf", "config.toml"]
    with pytest.raises(SystemExit) as stop:
        invoke(cli, "export", "-f", "Book.xlsm", "--vba-directory", "vba", *args)
    assert stop.value.code in (1, 2)
    assert not Path("vba").exists()
    cli._handler_factory.assert_not_called()


@pytest.mark.parametrize("option", ["-e", "--encoding"])
def test_explicit_encoding_overrides_detection(cli, option):
    Path("config.toml").write_text("[general]\ndetect_encoding = true")
    invoke(cli, "export", "-f", "Book.xlsm", "--conf", "config.toml", option, "utf-8")
    assert cli._handler_factory.return_value.call_args.kwargs["encoding"] == "utf-8"


def test_active_document_resolved_before_log_and_directory_creation(cli):
    active = Path("Book.xlsm").resolve()
    with (
        patch("vba_edit.office_cli.get_active_office_document", return_value=str(active)) as lookup,
        patch("vba_edit.office_cli.setup_logging") as setup,
    ):
        invoke(cli, "export", "--vba-directory", "{file.path}/{file.name}-vba", "--logfile", "{file.fullname}.log")
    lookup.assert_called_once()
    assert all(call.kwargs["logfile"] == "Book.xlsm.log" for call in setup.call_args_list)
    assert Path("Book-vba").is_dir()
    assert not Path("{file.path}").exists()
    assert cli._handler_factory.return_value.call_args.kwargs["doc_path"] == str(active)


@pytest.mark.parametrize(
    "argv",
    [["export"], ["edit", "--logfile", "{file.name}.log"], ["references", "list", "--logfile", "{file.path}/log.txt"]],
)
def test_active_cloud_url_never_becomes_a_local_path(cli, argv, capsys, caplog):
    with patch("win32com.client.GetObject") as active, pytest.raises(SystemExit) as stop:
        active.return_value.ActiveWorkbook.FullName = "https://example.com/shared/Book.xlsm"
        invoke(cli, *argv)
    assert stop.value.code == 1
    output = capsys.readouterr().err + caplog.text
    assert "--file" in output and "local" in output
    cli._handler_factory.assert_not_called()


@pytest.mark.parametrize(
    "app,active", [("excel", "ActiveWorkbook"), ("word", "ActiveDocument"), ("powerpoint", "ActivePresentation")]
)
@pytest.mark.parametrize("command", ["list", "validate", "add", "remove", "export", "import"])
def test_cloud_references_use_active_object_without_local_path(cli, app, active, command):
    args = {"add": ["Lib.xlam"], "remove": ["Lib"], "export": ["-r", "my.toml"], "import": ["-r", "my.toml"]}
    Path("my.toml").touch()
    instance = OfficeVBACLI(app)
    doc = Mock(FullName="https://example.org/Documents/Book.xlsm")
    with patch("win32com.client.GetObject") as lookup, patch("vba_edit.office_cli.ReferenceManager") as manager:
        setattr(lookup.return_value, active, doc)
        manager.return_value.list_references.return_value = []
        manager.return_value.import_from_toml.return_value = {"added": 0, "failed": 0}
        if command == "list":
            with pytest.raises(SystemExit) as stop:
                invoke(instance, "references", command)
            assert stop.value.code == 0
        else:
            invoke(instance, "references", command, *args.get(command, []))
        manager.assert_called_once_with(doc, vb_project=None)
        doc.Close.assert_not_called()
        lookup.return_value.Quit.assert_not_called()
        if command == "export":
            assert manager.return_value.export_to_toml.call_args.args[0] == "my.toml"
        if command == "import":
            manager.return_value.import_from_toml.assert_called_once_with("my.toml")


@pytest.mark.parametrize("command", ["export", "import"])
def test_active_cloud_default_refs_request_explicit_path(cli, command, caplog):
    with patch("win32com.client.GetObject") as lookup, pytest.raises(SystemExit) as stop:
        lookup.return_value.ActiveWorkbook.FullName = "https://example.org/Documents/Book.xlsm"
        invoke(cli, "references", command)
    assert stop.value.code == 1 and "--refs-file" in caplog.text
    assert not Path("https").exists()


def test_config_path_requires_valid_config(cli):
    with pytest.raises(SystemExit) as stop:
        invoke(cli, "export", "-f", "Book.xlsm", "--vba-directory", "{config.path}/vba")
    assert stop.value.code == 1
    assert not Path("{config.path}").exists()
    Path("empty.toml").write_text("")
    with pytest.raises(SystemExit) as stop:
        invoke(cli, "export", "-f", "Book.xlsm", "--vba-directory", "{config.path}/vba", "--conf", "empty.toml")
    assert stop.value.code == 1 and not Path("vba").exists()
    Path("options.toml").write_text("[general]\nverbose = true")
    invoke(cli, "export", "-f", "Book.xlsm", "--vba-directory", "{config.path}/vba", "--conf", "options.toml")
    assert Path("vba").is_dir()


def test_missing_import_directory_is_an_error(cli):
    with pytest.raises(SystemExit) as stop:
        invoke(cli, "import", "-f", "Book.xlsm", "--vba-directory", "typo")
    assert stop.value.code == 1
    assert not Path("typo").exists()
    cli._handler_factory.assert_not_called()


@pytest.mark.parametrize("section,expected", [("general", False), ("references", True)])
def test_sync_force_is_scoped_to_references(cli, section, expected):
    Path("vba.toml").write_text(f"[{section}]\nforce_overwrite = true")
    with patch.object(cli, "_handle_references_command") as run:
        invoke(cli, "references", "import", "--sync", "--conf", "vba.toml")
    assert run.call_args.args[0].force_overwrite is expected


def test_reference_options_before_subcommand_survive(cli):
    args = cli.create_cli_parser().parse_args(["references", "--verbose", "--logfile", "x.log", "list"])
    assert args.verbose and args.logfile == "x.log"


@pytest.mark.parametrize("app", OFFICE_CLI_CONFIGS)
def test_references_help(app, capsys, isolated_logging):
    with pytest.raises(SystemExit) as stop:
        invoke(OfficeVBACLI(app), "references")
    assert stop.value.code == 0
    assert "references list" in capsys.readouterr().out


def test_resolve_project_before_importing_references(cli, tmp_path):
    handler = Mock(doc_path=Path("Book.xlsm"), vba_dir=tmp_path / "{file.vbaproject}")

    def get_project():
        handler.vba_dir = tmp_path
        return "project"

    handler.get_vba_project.side_effect = get_project
    refs_file = tmp_path / "Book_refs.toml"
    refs_file.touch()
    with patch("vba_edit.office_cli.ReferenceManager") as manager:
        manager.return_value.import_from_toml.return_value = {"added": 1}
        assert cli._auto_import_references(handler)
        manager.assert_called_once_with(handler.doc, vb_project="project")
        manager.return_value.import_from_toml.assert_called_once_with(str(refs_file))


def test_prompt_eof_fails_export():
    handler = Mock()
    handler.export_vba.side_effect = VBAExportWarning("existing_files", {"file_count": 1})
    with patch("builtins.input", side_effect=EOFError), pytest.raises(SystemExit) as stop:
        handle_export_with_warnings(handler)
    assert stop.value.code == 1


@pytest.mark.parametrize("tty,code", [(True, 0), (False, 1)])
@pytest.mark.parametrize("response", ["n", ""])
def test_declined_confirmation_status_depends_on_terminal(tty, code, response):
    handler = Mock()
    handler.export_vba.side_effect = VBAExportWarning("existing_files", {"file_count": 1})
    with (
        patch("sys.stdin.isatty", return_value=tty),
        patch("builtins.input", return_value=response),
        pytest.raises(SystemExit) as stop,
    ):
        handle_export_with_warnings(handler)
    assert stop.value.code == code


def test_absent_stdin_cancels_even_if_the_prompt_defaults_to_yes():
    handler = Mock()
    handler.export_vba.side_effect = VBAExportWarning(
        "header_mode_changed", {"old_mode": "none", "new_mode": "in_file"}
    )
    with patch("sys.stdin", None), pytest.raises(SystemExit) as stop:
        handle_export_with_warnings(handler)
    assert stop.value.code == 1
    handler.export_vba.assert_called_once()


@pytest.mark.parametrize(
    "value", ['verbose = "no"', 'force_overwrite = "false"', 'sync_resolve = "bogus"', "include = [1]"]
)
def test_invalid_config_values_never_reach_office(cli, value):
    Path("vba.toml").write_text(f"[general]\n{value}")
    with pytest.raises(SystemExit) as stop:
        invoke(cli, "edit", "-f", "Book.xlsm", "--conf", "vba.toml")
    assert stop.value.code == 1
    cli._handler_factory.assert_not_called()


def test_utf8_bom_config(cli):
    Path("vba.toml").write_text('[general]\nfile = "Book.xlsm"', encoding="utf-8-sig")
    invoke(cli, "export", "--conf", "vba.toml")
    assert Path(cli._handler_factory.return_value.call_args.kwargs["doc_path"]).name == "Book.xlsm"


@pytest.mark.parametrize(
    "body",
    [
        'file = "Book.xlsm"',
        '[General]\nfile = "Book.xlsm"',
        '[general]\nfilename = "Book.xlsm"',
        '[references]\nrefs_files = "wrong.toml"',
        "[unknown]",
        "",
        "# only comments",
        "[general]",
        "[general]\n[references]",
        *[
            f"[{table}]\nfile = 'Book.xlsm'"
            for table in ("excel", "office", "access", "powerpoint", "word", "advanced")
        ],
        '[general]\ncommand = "import"',
    ],
)
def test_unknown_config_option_stops_before_access(cli, body):
    Path("vba.toml").write_text(body)
    with patch.object(cli, "handle_office_vba_command") as run, pytest.raises(SystemExit) as stop:
        invoke(cli, "import", "--conf", "vba.toml")
    assert stop.value.code == 1
    run.assert_not_called()


def test_config_allows_options_for_other_commands(cli):
    Path("vba.toml").write_text('[general]\nfile="Book.xlsm"\nbidirectional=true')
    invoke(cli, "export", "--conf", "vba.toml")
    cli._handler_factory.assert_called_once()


def test_multiple_databases_requires_file():
    app = MagicMock()
    app.CurrentDb.return_value.Name = "Book.accdb"
    databases = app.DBEngine.Workspaces.return_value.Databases
    databases.Count = 1
    databases.return_value.Name = "Other.accdb"
    with patch("win32com.client.GetActiveObject", return_value=app):
        with pytest.raises(VBAError, match="Multiple Access databases"):
            check_multiple_databases()
        check_multiple_databases("Book.accdb")


@pytest.mark.parametrize("result,exit_code", [(True, 0), (False, 1), (RuntimeError("check failed"), 1)])
def test_check_exit_status(cli, result, exit_code):
    with patch("vba_edit.utils.check_vba_trust_access", side_effect=[result]), pytest.raises(SystemExit) as stop:
        invoke(cli, "check")
    assert stop.value.code == exit_code


def test_check_returns_access_denied():
    app = Mock(app_name="excel")
    app.get_vba_error.return_value = (Exception, "disabled", ())
    assert check_office_app(app) is False
    app.cleanup.assert_called_once()


@pytest.mark.parametrize(
    "argv,exit_code",
    [
        (["edit", "-f", "Book.xlsm"], 0),
        (["export", "-f", "Book.xlsm"], 130),
        (["import", "-f", "Book.xlsm"], 130),
        (["references", "list", "-f", "Book.xlsm"], 130),
        (["check"], 130),
    ],
)
def test_interrupt(cli, argv, exit_code):
    cli._run_vba_command = Mock(side_effect=KeyboardInterrupt)
    cli._handle_references_command = Mock(side_effect=KeyboardInterrupt)
    with (
        patch("vba_edit.utils.check_vba_trust_access", side_effect=KeyboardInterrupt),
        pytest.raises(SystemExit) as stop,
    ):
        try:
            invoke(cli, *argv)
        except KeyboardInterrupt:
            pytest.fail("unhandled interrupt")
    assert stop.value.code == exit_code


@pytest.mark.parametrize("app,config", OFFICE_CLI_CONFIGS.items())
def test_help_examples_are_macro_capable(app, config):
    assert ALL_VBA_EXTENSIONS[Path(config["example_filename"]).suffix] == app


def test_reference_file_before_subcommand(cli):
    with patch.object(cli, "_handle_references_command") as dispatch:
        invoke(cli, "references", "-f", "Book.xlsm", "list")
    assert dispatch.call_args.args[0].file == "Book.xlsm"


def test_refs_path_expansion(cli):
    with patch.object(cli, "_handle_references_command") as dispatch:
        invoke(cli, "references", "export", "-f", "Book.xlsm", "-r", "{file.name}_refs.toml")
    assert dispatch.call_args.args[0].refs_file == "Book_refs.toml"


@pytest.mark.parametrize(
    "name", ["foo.", "bad ", "dir/bad?", "a|b", "a<b", "a>b", "a*b", "x:alt", 'a"b', "aux.txt", "NUL/valid"]
)
def test_reserved_windows_names_on_older_python(name, monkeypatch):
    from vba_edit import source_io

    monkeypatch.delattr(source_io.ntpath, "isreserved", raising=False)
    assert source_io.is_reserved_path(name)
    assert not source_io.is_reserved_path("Data 2026/Helpers")

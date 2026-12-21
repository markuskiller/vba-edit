"""Configuration loading through the CLI entry point."""

from pathlib import Path

import pytest

from .helpers import CLITester

pytestmark = pytest.mark.office


def test_open_folder_default_behavior(run_cli, cli_document):
    args = run_cli("export", "-f", cli_document)
    assert args.open_folder is False


def test_config_file_basic(run_cli, cli_document, tmp_path):
    cfg = tmp_path / "test.toml"
    cfg.write_text("[general]\nverbose = true\nrubberduck_folders = true\n", encoding="utf-8")
    args = run_cli("export", "--conf", cfg, "-f", cli_document)
    assert args.verbose is True
    assert args.rubberduck_folders is True


@pytest.mark.parametrize("content", [None, "invalid = toml content ["])
def test_missing_or_malformed_config_stops_command(content, run_cli, tmp_path, capsys):
    cfg = tmp_path / "broken.toml"
    if content:
        cfg.write_text(content, encoding="utf-8")
    with pytest.raises(SystemExit) as exc:
        run_cli("export", "--conf", cfg)
    assert exc.value.code == 1
    assert "Error loading configuration file" in capsys.readouterr().err


def test_cli_args_override_config(run_cli, cli_document, tmp_path):
    cfg = tmp_path / "test.toml"
    cfg.write_text("[general]\nverbose = false\nfile = 'missing.xlsm'\n", encoding="utf-8")
    args = run_cli("export", "--conf", cfg, "-f", cli_document, "--verbose")
    assert args.file == str(cli_document)
    assert args.verbose is True


@pytest.mark.parametrize(
    "template, expected",
    [
        ("{config.path}/vba-modules", "config/vba-modules"),
        ("{file.path}/vba-{file.name}", "vba-MyProject"),
        ("{config.path}/{file.name}-modules", "config/MyProject-modules"),
        ("{file.path}/{file.vbaproject}-modules", "{file.vbaproject}-modules"),
    ],
)
def test_config_placeholders(template, expected, run_cli, cli_document, tmp_path):
    cfg = tmp_path / "config" / "test.toml"
    cfg.parent.mkdir()
    cfg.write_text(f"[general]\nfile = '{cli_document}'\nvba_directory = '{template}'\n", encoding="utf-8")
    args = run_cli("export", "--conf", cfg)
    destination = tmp_path / expected
    assert Path(args.vba_directory) == destination
    assert destination.is_dir() == ("{file.vbaproject}" not in template)


def test_config_relative_paths(run_cli, cli_document, tmp_path):
    """Relative paths are resolved from the current working directory."""
    cfg = tmp_path / "config" / "test.toml"
    cfg.parent.mkdir()
    cfg.write_text(f"[general]\nfile = '{cli_document.name}'\nvba_directory = 'vba'\n", encoding="utf-8")
    args = run_cli("export", "--conf", cfg)
    assert Path(args.file).resolve() == cli_document
    assert (tmp_path / "vba").is_dir()
    assert not (cfg.parent / "vba").exists()


def test_unsupported_tables_stop_the_command(run_cli, cli_document, tmp_path):
    cfg = tmp_path / "test.toml"
    cfg.write_text(
        f"[general]\nfile = '{cli_document}'\nvba_directory = '{{file.path}}/modules'\n"
        "[advanced]\nvba_directory = 'other'\n",
        encoding="utf-8",
    )
    with pytest.raises(SystemExit) as stop:
        run_cli("export", "--conf", cfg)
    assert stop.value.code == 1


@pytest.mark.integration
@pytest.mark.com
def test_config_file_with_real_document(vba_app, temp_office_doc, tmp_path):
    cfg = tmp_path / "test.toml"
    cfg.write_text(
        f"[general]\nfile = '{temp_office_doc}'\nvba_directory = '{{file.path}}/vba-{{file.name}}'\n"
        "verbose = true\nrubberduck_folders = true\n",
        encoding="utf-8",
    )
    result = CLITester(f"{vba_app}-vba").run(["export", "--conf", str(cfg)])
    assert result.returncode == 0, result.stdout + result.stderr
    destination = temp_office_doc.parent / f"vba-{temp_office_doc.stem}"
    assert (destination / "TestModule.bas").is_file()

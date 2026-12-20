"""Color control on a simulated terminal and isolation of console state between tests."""

import sys

import pytest
from rich.console import Console

import vba_edit.console as console_module
from vba_edit.office_cli import OfficeVBACLI


@pytest.fixture(autouse=True)
def color_terminal(monkeypatch):
    """Use a color-capable console on every platform and restore globals after each test."""
    monkeypatch.setattr(console_module, "_colors_disabled", False)
    for name in ("console", "error_console"):
        terminal = Console(
            stderr=name == "error_console",
            theme=console_module.custom_theme,
            force_terminal=True,
            legacy_windows=False,
            color_system="standard",
            no_color=False,
            width=120,
        )
        monkeypatch.setattr(console_module, name, terminal)


@pytest.fixture
def render_cli(monkeypatch, capsys):
    def render(app, *arguments):
        monkeypatch.setattr(sys, "argv", [f"{app}-vba", *arguments])
        with pytest.raises(SystemExit) as exit_info:
            OfficeVBACLI(app).main()
        captured = capsys.readouterr()
        assert exit_info.value.code == 0, captured.err
        assert captured.err == ""
        return captured.out

    return render


@pytest.mark.parametrize("app", ["excel", "word", "access", "powerpoint"])
@pytest.mark.parametrize("flag", ["--no-color", "--no-colour"])
@pytest.mark.parametrize("arguments", [["--help"], ["edit", "--help"], ["--diagram"], ["--how-it-works"]])
def test_color_flags_suppress_ansi_on_a_color_terminal(app, flag, arguments, render_cli):
    colored = render_cli(app, *arguments)
    assert "\x1b[" in colored

    plain = render_cli(app, *arguments, flag)
    assert "\x1b[" not in plain
    if "--help" in arguments:
        assert "usage:" in plain.lower()
        assert f"{app}-vba" in plain
    else:
        assert "vba-edit Workflow" in plain
        assert "[CTRL+S]" in plain
        assert "[bold]" not in plain


@pytest.mark.parametrize("command", ["export", "import", "check"])
def test_command_help(command, render_cli):
    assert "\x1b[" in render_cli("excel", command, "--help")
    plain = render_cli("excel", command, "--help", "--no-color")
    assert command in plain
    assert "\x1b[" not in plain


def test_no_color_on_invalid_file(monkeypatch, tmp_path, capsys):
    missing = tmp_path / "missing.xlsm"
    monkeypatch.setattr(sys, "argv", ["excel-vba", "export", "--no-color", "--file", str(missing)])
    monkeypatch.setattr("vba_edit.office_cli.setup_logging", lambda **kwargs: None)
    with pytest.raises(SystemExit) as exit_info:
        OfficeVBACLI("excel").main()
    assert exit_info.value.code == 1
    out, err = capsys.readouterr()
    assert "missing.xlsm" in err + out
    assert "\x1b[" not in err + out


def test_both_diagram_flags_produce_same_output(render_cli):
    diagram = render_cli("excel", "--diagram", "--no-color")
    assert diagram == render_cli("excel", "--how-it-works", "--no-color")
    assert all(label in diagram for label in ("Excel", "EDIT", "EXPORT", "IMPORT"))


def test_disable_colors_strips_rich_markup_and_preserves_brackets(capsys):
    message = "[bold]Press[/bold] [CTRL+S] to [cyan]save[/cyan] or [ALT+F4] to [dim]quit[/dim]"
    console_module.console.print(message)
    assert "\x1b[" in capsys.readouterr().out

    console_module.disable_colors()
    console_module.disable_colors()
    console_module.console.print(message)
    console_module.error_console.print(message)
    out, err = capsys.readouterr()
    assert out == err == "Press [CTRL+S] to save or [ALT+F4] to quit\n"


class TestNoColorFromConfig:
    """`no_color = true` in a config file switches colors off, like the --no-color flag."""

    @pytest.mark.parametrize("no_color, expected", [("true", True), ("false", False)])
    def test_no_color_key_in_config_file(self, no_color, expected, tmp_path, monkeypatch):
        workbook = tmp_path / "Book.xlsm"
        workbook.touch()
        config = tmp_path / "vba-config.toml"
        config.write_text(f"[general]\nfile = '{workbook}'\nno_color = {no_color}\n", encoding="utf-8")

        monkeypatch.setattr(sys, "argv", ["excel-vba", "export", "--conf", str(config)])
        monkeypatch.setattr("vba_edit.office_cli.setup_logging", lambda **_kwargs: None)
        seen = []
        monkeypatch.setattr(
            OfficeVBACLI,
            "handle_office_vba_command",
            lambda self, args: seen.append((args.file, console_module._colors_disabled)),
        )

        OfficeVBACLI("excel").main()

        assert seen == [(str(workbook), expected)]

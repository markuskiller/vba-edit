"""Basic CLI functionality tests."""

import pytest

from vba_edit.office_cli import OfficeVBACLI
from vba_edit.office_vba import OFFICE_MACRO_EXTENSIONS

from .helpers import CLITester


class TestCLIBasic:
    """Basic tests for all Office VBA CLIs."""

    @pytest.mark.office
    def test_color_spellings_are_equivalent(self, vba_app, monkeypatch, capsys, isolated_logging):
        import sys
        from rich.console import Console
        from vba_edit import console as output

        def render(*options):
            with monkeypatch.context() as patch:
                patch.setattr(sys, "argv", [f"{vba_app}-vba", "check", *options, "--help"])
                terminal = Console(
                    file=sys.stdout,
                    theme=output.custom_theme,
                    force_terminal=True,
                    no_color=False,
                    color_system="standard",
                    legacy_windows=False,
                    width=120,
                )
                patch.setattr(output, "console", terminal)
                patch.setattr(output, "error_console", terminal)
                patch.setattr(output, "_colors_disabled", False)
                with pytest.raises(SystemExit) as stop:
                    OfficeVBACLI(vba_app).main()
                assert stop.value.code == 0
                return capsys.readouterr().out

        assert "\x1b" in render()
        plain = render("--no-color")
        assert plain == render("--no-colour") and "[all]" in plain and "\x1b" not in plain

    def test_help(self, vba_app):
        """Test help text display."""
        cli = CLITester(f"{vba_app}-vba")
        cli.assert_success(["-h"])
        cli.assert_success(["--help"])

    @pytest.mark.office
    def test_commands_help(self, vba_app):
        """Test help text for each command."""
        cli = CLITester(f"{vba_app}-vba")
        for cmd in ["edit", "import", "export"]:
            cli.assert_success([cmd, "-h"])

    @pytest.mark.office
    def test_invalid_command(self, vba_app):
        """Test invalid command handling."""
        cli = CLITester(f"{vba_app}-vba")
        cli.assert_error(["invalid"], "invalid choice")

    @pytest.mark.office
    def test_missing_file(self, vba_app):
        """Test handling of missing file."""
        cli = CLITester(f"{vba_app}-vba")
        extension = OFFICE_MACRO_EXTENSIONS[vba_app]
        cli.assert_error(["import", "-f", f"nonexistent{extension}"], "not found")

    @pytest.mark.office
    def test_rubberduck_folders_option(self, vba_app):
        """Test that Rubberduck folders option works for all Office apps."""
        cli = CLITester(f"{vba_app}-vba")

        # Test that help shows the rubberduck option
        result = cli.run(["export", "--help"])
        assert "--rubberduck-folders" in result.stdout

        # Test that the option is accepted
        args = OfficeVBACLI(vba_app).create_cli_parser().parse_args(["export", "--rubberduck-folders"])
        assert args.rubberduck_folders is True

    @pytest.mark.office
    def test_config_option_available(self, vba_app):
        """Test that --conf option is available for all Office apps."""
        cli = CLITester(f"{vba_app}-vba")

        # Test that --conf option works in subcommands
        for cmd in ["export", "import", "edit"]:
            result = cli.run([cmd, "--help"])
            assert "--conf" in result.stdout or "--config" in result.stdout
            assert result.returncode == 0

    @pytest.mark.office
    @pytest.mark.parametrize("command", ["export", "import", "edit"])
    def test_config_option_with_commands(self, command, run_cli, cli_document, tmp_path):
        """Every VBA command loads the document and verbose flag from the config."""
        config = tmp_path / "test.toml"
        config.write_text(f"[general]\nfile = '{cli_document}'\nverbose = true\n", encoding="utf-8")
        args = run_cli(command, "--conf", config)
        assert args.command == command
        assert args.file == str(cli_document)
        assert args.verbose is True

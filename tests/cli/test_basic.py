"""Basic CLI functionality tests."""

import pytest

from vba_edit.office_cli import OfficeVBACLI
from vba_edit.office_vba import OFFICE_MACRO_EXTENSIONS

from .helpers import CLITester


class TestCLIBasic:
    """Basic tests for all Office VBA CLIs."""

    @pytest.mark.office
    def test_color_spellings_are_equivalent(self, vba_app):
        cli = CLITester(f"{vba_app}-vba")
        us = cli.run(["check", "--no-color", "--help"])
        uk = cli.run(["check", "--no-colour", "--help"])
        assert us.returncode == uk.returncode == 0
        assert us.stdout == uk.stdout and "[all]" in us.stdout and "\x1b" not in us.stdout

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

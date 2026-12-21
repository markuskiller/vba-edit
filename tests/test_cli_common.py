"""Tests for common CLI utilities."""

import argparse
from pathlib import Path
from unittest.mock import MagicMock, Mock, patch

import pytest

from vba_edit.cli_common import (
    add_export_arguments,
    handle_export_with_warnings,
)
from vba_edit.exceptions import VBAExportWarning


class TestAddExportArguments:
    """Tests for add_export_arguments function."""

    def test_adds_force_overwrite_flag(self):
        """Test that --force-overwrite flag is added to parser."""
        parser = argparse.ArgumentParser()
        add_export_arguments(parser)

        # Parse with the flag
        args = parser.parse_args(["--force-overwrite"])
        assert hasattr(args, "force_overwrite")
        assert args.force_overwrite is True

    def test_force_overwrite_default_false(self):
        """Test that --force-overwrite defaults to False."""
        parser = argparse.ArgumentParser()
        add_export_arguments(parser)

        # Parse without the flag
        args = parser.parse_args([])
        assert hasattr(args, "force_overwrite")
        assert args.force_overwrite is False

    def test_force_overwrite_no_short_option(self):
        """Test that -f is not used (reserved for --file)."""
        parser = argparse.ArgumentParser()
        add_export_arguments(parser)

        # -f should not work for force_overwrite
        with pytest.raises(SystemExit):
            parser.parse_args(["-f"])


class TestHandleExportWithWarnings:
    """Tests for handle_export_with_warnings helper function."""

    def test_successful_export_no_warnings(self):
        """Test successful export without any warnings."""
        mock_handler = Mock()
        mock_handler.export_vba = Mock()

        handle_export_with_warnings(
            mock_handler, save_metadata=True, overwrite=True, interactive=True, force_overwrite=False
        )

        # Should call export_vba once
        mock_handler.export_vba.assert_called_once_with(
            save_metadata=True, overwrite=True, interactive=True, keep_open=True
        )

    def test_existing_files_warning_user_confirms(self):
        """Test handling of existing_files warning when user confirms."""
        mock_handler = Mock()

        # First call raises warning, second call succeeds
        warning = VBAExportWarning("existing_files", {"file_count": 5, "files": ["Module1.bas", "Class1.cls"]})
        mock_handler.export_vba = Mock(side_effect=[warning, None])

        with patch("vba_edit.cli_common.confirm_action", return_value=True):
            handle_export_with_warnings(
                mock_handler, save_metadata=False, overwrite=True, interactive=True, force_overwrite=False
            )

        # Should call export_vba twice (first attempt + retry)
        assert mock_handler.export_vba.call_count == 2

        # Second call should have interactive=False
        second_call_kwargs = mock_handler.export_vba.call_args_list[1][1]
        assert second_call_kwargs["interactive"] is False

    def test_existing_files_warning_user_cancels(self):
        """Test handling of existing_files warning when user cancels."""
        mock_handler = Mock()

        warning = VBAExportWarning("existing_files", {"file_count": 5, "files": ["Module1.bas"]})
        mock_handler.export_vba = Mock(side_effect=warning)

        with patch("vba_edit.cli_common.confirm_action", return_value=False):
            with pytest.raises(SystemExit) as exc_info:
                handle_export_with_warnings(
                    mock_handler, save_metadata=False, overwrite=True, interactive=True, force_overwrite=False
                )

            # Should exit with code 0 (user cancellation, not error)
            assert exc_info.value.code == 0

        # Should only call export_vba once (no retry)
        mock_handler.export_vba.assert_called_once()

    def test_header_mode_changed_warning_user_confirms(self):
        """Test handling of header_mode_changed warning when user confirms."""
        mock_handler = Mock()

        warning = VBAExportWarning(
            "header_mode_changed", {"old_mode": "separate header files", "new_mode": "inline headers"}
        )
        mock_handler.export_vba = Mock(side_effect=[warning, None])

        with patch("vba_edit.cli_common.confirm_action", return_value=True):
            handle_export_with_warnings(
                mock_handler, save_metadata=True, overwrite=True, interactive=True, force_overwrite=False
            )

        # Should call export_vba twice
        assert mock_handler.export_vba.call_count == 2

        # Second call should have overwrite=True and interactive=False
        second_call_kwargs = mock_handler.export_vba.call_args_list[1][1]
        assert second_call_kwargs["overwrite"] is True
        assert second_call_kwargs["interactive"] is False

    def test_header_mode_changed_warning_user_cancels(self):
        """Test handling of header_mode_changed warning when user cancels."""
        mock_handler = Mock()

        warning = VBAExportWarning("header_mode_changed", {"old_mode": "inline", "new_mode": "separate"})
        mock_handler.export_vba = Mock(side_effect=warning)

        with patch("vba_edit.cli_common.confirm_action", return_value=False):
            with pytest.raises(SystemExit) as exc_info:
                handle_export_with_warnings(
                    mock_handler, save_metadata=False, overwrite=True, interactive=True, force_overwrite=False
                )

            assert exc_info.value.code == 0

        mock_handler.export_vba.assert_called_once()

    def test_force_overwrite_skips_prompts(self):
        """Test that force_overwrite=True skips all confirmation prompts."""
        mock_handler = Mock()
        mock_handler.export_vba = Mock()

        with patch("vba_edit.cli_common.confirm_action") as mock_confirm:
            handle_export_with_warnings(
                mock_handler, save_metadata=True, overwrite=True, interactive=True, force_overwrite=True
            )

        # confirm_action should never be called
        mock_confirm.assert_not_called()

        # The helper owns final cleanup.
        mock_handler.export_vba.assert_called_once_with(
            save_metadata=True, overwrite=True, interactive=False, keep_open=True
        )

    def test_force_overwrite_logs_usage(self):
        """Test that using force_overwrite is logged."""
        mock_handler = Mock()
        mock_handler.export_vba = Mock()

        with patch("vba_edit.cli_common.logger") as mock_logger:
            handle_export_with_warnings(
                mock_handler, save_metadata=False, overwrite=True, interactive=True, force_overwrite=True
            )

            # Should log that force_overwrite is being used
            mock_logger.info.assert_called_once()
            log_message = mock_logger.info.call_args[0][0]
            assert "force-overwrite" in log_message.lower()

    def test_force_overwrite_with_warning_no_prompt(self):
        """Test force_overwrite bypasses warnings without prompting."""
        mock_handler = Mock()
        mock_handler.export_vba = Mock()  # No warning raised when interactive=False

        with patch("vba_edit.cli_common.confirm_action") as mock_confirm:
            handle_export_with_warnings(
                mock_handler, save_metadata=True, overwrite=True, interactive=True, force_overwrite=True
            )

        # No confirmation should be requested
        mock_confirm.assert_not_called()

        # Should call with interactive=False (due to force_overwrite)
        call_kwargs = mock_handler.export_vba.call_args[1]
        assert call_kwargs["interactive"] is False

    def test_unknown_warning_type_does_not_claim_success(self):
        handler = Mock()
        handler.export_vba.side_effect = VBAExportWarning("unknown_type", {})
        with pytest.raises(VBAExportWarning):
            handle_export_with_warnings(handler)
        handler.export_vba.assert_called_once()
        handler.close_document.assert_called_once()

    def test_output_messages_for_existing_files(self, capsys):
        """Test that appropriate messages are printed for existing_files warning."""
        mock_handler = Mock()

        warning = VBAExportWarning(
            "existing_files", {"file_count": 3, "files": ["Module1.bas", "Class1.cls", "Form1.frm"]}
        )
        mock_handler.export_vba = Mock(side_effect=[warning, None])

        with patch("vba_edit.cli_common.confirm_action", return_value=True):
            handle_export_with_warnings(
                mock_handler, save_metadata=False, overwrite=True, interactive=True, force_overwrite=False
            )

        output = capsys.readouterr().out
        assert "⚠" in output  # warning symbol
        assert "3" in output  # file count
        assert "existing VBA file" in output

    def test_output_messages_for_header_mode_change(self, capsys):
        """Test that appropriate messages are printed for header_mode_changed warning."""
        mock_handler = Mock()

        warning = VBAExportWarning(
            "header_mode_changed", {"old_mode": "separate header files", "new_mode": "inline headers"}
        )
        mock_handler.export_vba = Mock(side_effect=[warning, None])

        with patch("vba_edit.cli_common.confirm_action", return_value=True):
            handle_export_with_warnings(
                mock_handler, save_metadata=True, overwrite=True, interactive=True, force_overwrite=False
            )

        output = capsys.readouterr().out
        assert "⚠" in output  # warning symbol
        assert "Header storage mode" in output
        assert "separate header files" in output
        assert "inline headers" in output

    def test_cancellation_message_printed(self, capsys):
        """Test that cancellation message is printed when user cancels."""
        mock_handler = Mock()

        warning = VBAExportWarning("existing_files", {"file_count": 1})
        mock_handler.export_vba = Mock(side_effect=warning)

        with patch("vba_edit.cli_common.confirm_action", return_value=False):
            with pytest.raises(SystemExit):
                handle_export_with_warnings(
                    mock_handler, save_metadata=False, overwrite=True, interactive=True, force_overwrite=False
                )

        output = capsys.readouterr().out.lower()
        assert "cancelled" in output


class TestHeaderMutexConfigOverride:
    """Tests that CLI header flags are not overridden by conflicting config file defaults.

    Covers the edge case described in issue #61: if a config file sets one side of
    the mutually-exclusive --save-headers / --in-file-headers pair, but the user
    explicitly provides the other side on the CLI, validate_header_options must not
    raise a conflict error.
    """

    def _make_config_toml(self, tmp_path: Path, key: str) -> Path:
        """Write a minimal TOML config that sets one header flag."""
        cfg = tmp_path / "vba-config.toml"
        cfg.write_text(f"[general]\n{key} = true\n")
        return cfg

    @pytest.mark.parametrize(
        "cli_flag, config_key",
        [
            ("--save-headers", "in-file-headers"),
            ("--in-file-headers", "save-headers"),
        ],
    )
    def test_cli_header_flag_wins_over_conflicting_config(self, tmp_path, cli_flag, config_key):
        """CLI header flag must not conflict with the opposite flag set in config."""
        from vba_edit.office_cli import OfficeVBACLI
        from vba_edit.cli_common import validate_header_options

        cfg = self._make_config_toml(tmp_path, config_key)
        cli = OfficeVBACLI("word")
        parser = cli.create_cli_parser()
        argv = ["export", "--conf", str(cfg), cli_flag]
        pre_args, _ = parser.parse_known_args(argv)
        _, failed = cli._load_cli_config(parser, pre_args)
        assert not failed

        args = parser.parse_args(argv)
        assert args.save_headers is (cli_flag == "--save-headers")
        assert args.in_file_headers is (cli_flag == "--in-file-headers")
        validate_header_options(args)

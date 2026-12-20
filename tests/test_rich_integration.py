"""Tests for Rich library integration and formatter behavior.

These unit tests validate that the Rich library integration doesn't cause
markup errors when processing file paths, log messages, or exception text.

Related: Issue #43, Issue #46 (xlsb-specific manifestation)
Fixed in v0.4.2
"""

import logging

import pytest
from rich.markup import MarkupError


@pytest.fixture
def isolated_logging(monkeypatch):
    """Keep setup_logging from replacing pytest's handlers for later tests."""
    root = logging.getLogger()
    monkeypatch.setattr(root, "handlers", [])
    monkeypatch.setattr(root, "level", root.level)


class TestRichIntegration:
    """Test Rich library integration and formatter behavior."""

    def test_console_has_help_text_highlighter(self):
        """Verify main console has HelpTextHighlighter for help text."""
        from vba_edit.console import console

        from vba_edit.console import HelpTextHighlighter

        assert isinstance(console.highlighter, HelpTextHighlighter)

    def test_logging_setup_creates_handler(self, isolated_logging):
        """Verify setup_logging creates logging handler."""
        from vba_edit.utils import setup_logging

        # Setup logging (creates internal logging_console and handlers)
        setup_logging(verbose=False)

        # Get the root logger
        root_logger = logging.getLogger()

        # Should have at least one handler
        assert len(root_logger.handlers) > 0, "Should have logging handlers after setup_logging"

        # Find RichHandler if present (may be StreamHandler in CI/non-TTY)
        has_rich_handler = any(h.__class__.__name__ == "RichHandler" for h in root_logger.handlers)
        has_stream_handler = any(h.__class__.__name__ == "StreamHandler" for h in root_logger.handlers)

        # In TTY environments, we use RichHandler; in CI/non-TTY, StreamHandler
        assert has_rich_handler or has_stream_handler, (
            "Should have RichHandler (TTY) or StreamHandler (non-TTY) for console output"
        )

    def test_logging_with_problematic_extensions(self, isolated_logging):
        """Test logging with extensions that could trigger MarkupError."""
        from vba_edit.utils import setup_logging

        # Setup logging
        setup_logging(verbose=False)
        logger = logging.getLogger("test_extensions")

        # Messages that could trigger MarkupError (Issue #43, #46)
        test_messages = [
            "Processing file.xlsb",
            "Path: C:\\test[bracket].xlsm",
            "Error with [/bold] in path",
            "File [test]file.xls opened",
        ]

        # Should not raise MarkupError
        for msg in test_messages:
            try:
                logger.info(msg)
            except MarkupError:
                pytest.fail(f"MarkupError raised for message: {msg}")

    @pytest.mark.parametrize(
        "exception",
        [
            ValueError("File [bold]test.xlsb[/bold] not found"),
            RuntimeError("Path contains [/test] brackets"),
            OSError("Cannot open file[test].xls"),
        ],
    )
    def test_print_exception_disables_markup_parsing(self, exception, capsys):
        """Exception output preserves bracketed text literally."""
        from vba_edit.console import print_exception

        print_exception(exception)
        assert capsys.readouterr().err.strip() == str(exception)

    def test_console_messages_preserve_literal_brackets(self, capsys):
        """Verify console messages preserve literal brackets like [CTRL+S]."""
        from vba_edit.console import console

        # Messages with literal brackets
        test_messages = [
            "Press [CTRL+S] to save",
            "File path: C:\\test[1].xlsm",
            "Extension: [.xlsb]",
        ]

        for msg in test_messages:
            console.print(msg, markup=False)  # Print without markup parsing

        output = capsys.readouterr().out

        # Literal brackets should be preserved
        assert "[CTRL+S]" in output, "Literal [CTRL+S] should be preserved"
        assert "[1]" in output, "Brackets in paths should be preserved"
        assert "[.xlsb]" in output, "Extension brackets should be preserved"

    def test_xlsb_extension_safe_in_console_output(self, capsys):
        """Specifically test .xlsb extension that caused Issue #46."""
        from vba_edit.console import console

        # The problematic case from Issue #46
        xlsb_messages = [
            "Exporting file.xlsb",
            "Processing test.xlsb",
            "Path: C:\\Users\\test\\file.xlsb",
            "Error with file.xlsb[temp]",
        ]

        for msg in xlsb_messages:
            try:
                # Print without markup to avoid interpretation
                console.print(msg, markup=False)
            except MarkupError:
                pytest.fail(f"MarkupError on .xlsb message: {msg}")

        output = capsys.readouterr().out

        # Should contain .xlsb references
        assert ".xlsb" in output, "Output should contain .xlsb references"

    def test_all_excel_extensions_safe_in_console(self, capsys):
        """Test all Excel extensions are safe in console output."""
        from vba_edit.console import console

        # All Excel macro-enabled formats
        extensions = [".xlsm", ".xlsb", ".xls", ".xltm", ".xlt", ".xlam", ".xla"]

        for ext in extensions:
            msg = f"Processing file{ext}"
            try:
                console.print(msg, markup=False)
            except MarkupError:
                pytest.fail(f"MarkupError on extension: {ext}")

        output = capsys.readouterr().out

        # All extensions should appear in output
        for ext in extensions:
            assert ext in output, f"Extension {ext} should appear in output"

    def test_semantic_log_formatter_handles_paths(self):
        """Test SemanticLogFormatter handles file paths correctly."""
        from vba_edit.utils import SemanticLogFormatter

        # Create formatter
        formatter = SemanticLogFormatter()

        # Create log record with problematic path
        record = logging.LogRecord(
            name="test",
            level=logging.INFO,
            pathname="test.py",
            lineno=1,
            msg="Processing: %s",
            args=("C:\\test\\file.xlsb",),
            exc_info=None,
        )

        # Should not raise MarkupError
        try:
            formatted = formatter.format(record)
            assert "file.xlsb" in formatted, "Path should be in formatted output"
        except MarkupError:
            pytest.fail("SemanticLogFormatter raised MarkupError on file path")

    def test_error_messages_with_brackets_dont_crash(self):
        """Test error messages containing brackets are handled safely."""
        from vba_edit.console import error

        # Error messages with markup-like content
        error_messages = [
            "File [test.xlsb] not found",
            "Invalid path: C:\\test[1]\\file.xls",
            "Cannot process [bold]file[/bold]",
        ]

        # Should not raise MarkupError
        for msg in error_messages:
            try:
                error(msg)
                # If we get here, no MarkupError was raised
            except MarkupError:
                pytest.fail(f"MarkupError in error message: {msg}")


class TestConsoleOutputStability:
    """Test console output functions handle edge cases gracefully."""

    def test_info_with_special_chars(self, capsys):
        """Test info() handles special characters safely."""
        from vba_edit.console import info

        # Info messages with special characters
        test_messages = [
            "File: test.xlsb",
            "Path: [C:\\test]",
            "Extension: [.xls]",
            "Processing [file].xlsm",
        ]

        for msg in test_messages:
            try:
                info(msg)
            except Exception as e:
                pytest.fail(f"info() raised {type(e).__name__} on message: {msg}")

        output = capsys.readouterr().out
        for message in test_messages:
            assert message in output

    def test_success_with_file_paths(self, capsys):
        """Test success() handles file paths correctly."""
        from vba_edit.console import success

        # Success messages with file paths
        paths = [
            "Exported: file.xlsb",
            "Saved: C:\\test[1].xls",
            "Imported: test.xlsm successfully",
        ]

        for path in paths:
            try:
                success(path)
            except Exception as e:
                pytest.fail(f"success() raised {type(e).__name__} on path: {path}")

        output = capsys.readouterr().out

        # Success indicator should be present
        assert "✓" in output or "SUCCESS" in output.upper(), "Success output should contain success indicator"

    def test_warning_with_brackets(self, capsys):
        """Test warning() handles bracket characters safely."""
        from vba_edit.console import warning

        # Warning messages with brackets
        warnings = [
            "File [test.xlsb] may be corrupted",
            "Path contains brackets: [C:\\test]",
            "Invalid format: [.xls]",
        ]

        for msg in warnings:
            try:
                warning(msg)
            except Exception as e:
                pytest.fail(f"warning() raised {type(e).__name__} on message: {msg}")

        output = capsys.readouterr().out

        # Warning indicator should be present
        assert "⚠" in output or "WARNING" in output.upper(), "Warning output should contain warning indicator"

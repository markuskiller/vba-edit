import io
import logging

import pytest
from rich.console import Console
from rich.text import Text

from vba_edit import console as output
from vba_edit.exceptions import check_rpc_error
from vba_edit.office_cli import OfficeVBACLI
from vba_edit.utils import SemanticLogFormatter, StripRichMarkupFormatter


@pytest.fixture
def rich_stream(monkeypatch):
    stream = io.StringIO()
    console = Console(file=stream, theme=output.custom_theme, width=140, color_system=None)
    monkeypatch.setattr(output, "_colors_disabled", False)
    monkeypatch.setattr(output, "console", console)
    monkeypatch.setattr(output, "error_console", console)
    return stream


@pytest.mark.parametrize("command,expected", [(["check"], "[all]"), (["references", "list"], "[options]")])
def test_usage_error_preserves_literal_brackets(command, expected, capsys):
    with pytest.raises(SystemExit) as stop:
        OfficeVBACLI("excel").create_cli_parser().parse_args(
            [*command, "invalid"] if command == ["check"] else [*command, "--file"]
        )
    text = capsys.readouterr().err
    assert stop.value.code == 2 and expected in text and "\\[" not in text


@pytest.mark.parametrize("command,expected", [(["check"], "[all]"), (["references", "list"], "[options]")])
def test_help_preserves_usage_brackets(command, expected, rich_stream):
    with pytest.raises(SystemExit) as stop:
        OfficeVBACLI("excel").create_cli_parser().parse_args([*command, "--help"])
    assert stop.value.code == 0
    assert expected in rich_stream.getvalue()
    assert "[heading]" not in rich_stream.getvalue()


@pytest.mark.parametrize("printer", [output.info, output.success, output.error, output.warning, output.print_path])
def test_console_data_is_literal(printer, rich_stream):
    message = r"C:\src\[draft]\book [bold] [/] [/x].toml"
    printer(message)
    assert message in rich_stream.getvalue()


@pytest.mark.parametrize(
    "message", ["[Errno 13] Permission denied", "[WinError 32] Busy", r"C:\data\[draft]\book.xlsm"]
)
def test_log_data_is_literal(message):
    record = logging.LogRecord("log", logging.INFO, "", 0, "[warning]NOTE[/warning] %s", (message,), None)
    assert StripRichMarkupFormatter().format(record) == "NOTE " + message
    assert Text.from_markup(SemanticLogFormatter().format(record)).plain == "NOTE " + message


@pytest.mark.parametrize(
    "message", ["0x800706BA", "-2147417848", "0x80010108", "-2147023170, Der Remoteprozeduraufruf ist fehlgeschlagen."]
)
def test_rpc_error_codes_are_locale_independent(message):
    assert check_rpc_error(Exception(message))
    assert not check_rpc_error(ValueError("invalid path"))

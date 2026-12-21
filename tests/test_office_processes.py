"""Tests for Office isolation, opt-in collection and document ownership."""

import shlex
from pathlib import Path
from unittest.mock import Mock

import pytest
import win32com.client

from tests import (
    conftest,
    office_processes,
    test_reference_manager_integration,
    test_reference_manager_word_integration,
)
from tests.cli import helpers, test_excel_integration


def test_lists_only_office_processes_of_the_own_windows_session(monkeypatch):
    monkeypatch.setattr(office_processes.win32ts, "ProcessIdToSessionId", lambda _pid: 2)
    monkeypatch.setattr(
        office_processes.win32ts,
        "WTSEnumerateProcesses",
        lambda _server: [
            (2, 100, "EXCEL.EXE", None),
            (2, 101, "winword.exe", None),
            (2, 102, "OUTLOOK.EXE", None),
            (2, 103, "python.exe", None),
            (3, 104, "EXCEL.EXE", None),  # Another user's session
        ],
    )

    assert office_processes.running_office_pids() == {100: "EXCEL.EXE", 101: "WINWORD.EXE"}


def test_default_marker_selection_excludes_live_tests(pytestconfig):
    opts = pytestconfig.getini("addopts")
    assert opts[opts.index("-m") + 1] == "not integration and not gui"


def test_agent_test_commands_explicitly_use_the_ci_selection():
    instructions = Path(__file__).parents[1] / ".github" / "copilot-instructions.md"
    commands = []
    for block in instructions.read_text(encoding="utf-8").split("```")[1::2]:
        for line in block.splitlines():
            if "pytest" in line.split():
                commands.append(shlex.split(line))

    assert commands
    for command in commands:
        args = command[command.index("pytest") + 1 :]
        assert args[args.index("-m") + 1] == "not integration and not gui"
        assert "|" not in args


def test_only_selected_integration_items_require_office_check(monkeypatch):
    check = Mock(return_value=(False, "Excel running"))
    monkeypatch.setattr(helpers, "check_office_apps_are_safe_to_use", check)
    config = Mock()
    config.option.collectonly = False
    config.getoption.return_value = "all"
    item = Mock()
    item.get_closest_marker.return_value = None
    conftest.pytest_collection_modifyitems(config, [item])
    check.assert_not_called()

    item.get_closest_marker.side_effect = lambda name: name == "integration"
    with pytest.raises(pytest.exit.Exception, match="Excel running"):
        conftest.pytest_collection_modifyitems(config, [item])
    check.assert_called_once_with()


@pytest.mark.parametrize("process", ["EXCEL.EXE", "WINWORD.EXE", "POWERPNT.EXE", "MSACCESS.EXE"])
def test_blocks_integration_with_running_office(monkeypatch, process):
    monkeypatch.setenv("PYTEST_ALLOW_OFFICE_FORCE_QUIT", "1")
    monkeypatch.setattr(office_processes, "running_office_pids", lambda: {123: process})
    safe, message = helpers.check_office_apps_are_safe_to_use()
    assert not safe
    assert process in message


def test_blocks_integration_when_processes_cannot_be_listed(monkeypatch):
    monkeypatch.setenv("PYTEST_ALLOW_OFFICE_FORCE_QUIT", "1")
    monkeypatch.setattr(office_processes, "running_office_pids", Mock(side_effect=OSError("enumeration failed")))
    safe, message = helpers.check_office_apps_are_safe_to_use()
    assert not safe
    assert "enumeration failed" in message


@pytest.mark.parametrize(
    "fixture, progid, collection",
    [
        (test_reference_manager_integration.excel_app, "Excel.Application", "Workbooks"),
        (test_reference_manager_word_integration.word_app, "Word.Application", "Documents"),
    ],
)
@pytest.mark.parametrize("other_documents", [0, 1])
def test_reference_fixtures_quit_only_empty_private_instances(
    monkeypatch, fixture, progid, collection, other_documents
):
    private = Mock()
    monkeypatch.setattr(win32com.client, "DispatchEx", private)
    documents = getattr(private.return_value, collection)
    documents.Count = other_documents
    instance = fixture.__wrapped__()
    assert getattr(next(instance), collection) is documents
    private.assert_called_once_with(progid)
    instance.close()
    documents.assert_not_called()
    assert private.return_value.Quit.call_count == (0 if other_documents else 1)


def test_cleanup_leaves_unrelated_documents_alone(monkeypatch):
    app = Mock()
    app.Workbooks.Count = 1
    # Prevent a loop even if cleanup tries to close every workbook.
    app.Workbooks.return_value.Close.side_effect = RuntimeError("unexpected close")
    monkeypatch.setattr(helpers, "_owned_pids", {})
    monkeypatch.setattr(helpers, "_app_instances", {"excel": app})
    helpers.cleanup_all_apps()
    app.Workbooks.assert_not_called()
    app.Quit.assert_not_called()
    assert not helpers._app_instances


def test_cli_fixture_closes_only_its_own_document(tmp_path):
    target_path = tmp_path / "test.docm"
    unrelated = Mock(FullName=str(tmp_path / "other.docm"))
    target = Mock(FullName=str(target_path))
    app = Mock(Documents=[unrelated, target])

    helpers._close_test_document(app, "word", target_path)

    unrelated.Close.assert_not_called()
    target.Close.assert_called_once_with(SaveChanges=False)


def test_cli_fixture_leaves_another_access_database_open(tmp_path):
    app = Mock()
    app.CurrentDb.return_value.Name = str(tmp_path / "other.accdb")
    helpers._close_test_document(app, "access", tmp_path / "test.accdb")
    app.CloseCurrentDatabase.assert_not_called()


def test_cli_cleanup_quits_only_cached_empty_instances(monkeypatch):
    excel = Mock()
    excel.Workbooks.Count = 0
    monkeypatch.setattr(helpers, "_owned_pids", {})
    monkeypatch.setattr(helpers, "_app_instances", {"excel": excel})
    monkeypatch.setattr(office_processes, "running_office_pids", Mock(side_effect=AssertionError("No PID sweeps")))
    helpers.cleanup_all_apps()
    excel.Quit.assert_called_once_with()


def test_private_excel_does_not_run_workbook_event_macros():
    excel = Mock()
    helpers._configure_app(excel, "excel")
    assert excel.EnableEvents is False


def test_generated_workbook_events_do_not_require_an_interactive_response():
    code = test_excel_integration.TestExcelDataFidelity().generate_test_code_thisworkbook()
    assert "Workbook_BeforeClose" in code
    assert "msgbox" not in code.lower()


def test_private_access_keeps_macro_security():
    app = Mock(AutomationSecurity=3)
    helpers._configure_app(app, "access")
    assert app.AutomationSecurity == 3


def test_cli_uses_checkout_when_console_scripts_are_missing(monkeypatch):
    import sys

    monkeypatch.setenv("PATH", "")
    run = Mock()
    monkeypatch.setattr(helpers.subprocess, "run", run)
    helpers.CLITester("access-vba").run(["--help"])
    assert run.call_args.args[0] == [sys.executable, "-m", "vba_edit.access_vba", "--help"]
    assert Path(run.call_args.kwargs["env"]["PYTHONPATH"].split(";")[0]) == Path(__file__).resolve().parents[1] / "src"


def test_default_cli_unit_matrix_includes_access():
    metafunc = Mock(fixturenames=["vba_app"])
    metafunc.config.getoption.side_effect = {"--apps": "all", "--include-access-interactive": False}.get
    metafunc.definition.get_closest_marker.return_value = None
    conftest.pytest_generate_tests(metafunc)
    assert set(metafunc.parametrize.call_args.args[1]) == {"excel", "word", "powerpoint", "access"}


def test_live_tests_disable_abrupt_thread_timeout(monkeypatch):
    monkeypatch.setattr(helpers, "check_office_apps_are_safe_to_use", lambda: (True, ""))
    config = Mock()
    config.option.collectonly = False
    config.getoption.return_value = "all"
    item = Mock()
    item.get_closest_marker.side_effect = lambda name: name == "integration"
    conftest.pytest_collection_modifyitems(config, [item])
    item.add_marker.assert_called_once_with(pytest.mark.timeout(0), append=False)


def test_unit_com_guard_covers_aliases_and_gencache():
    for method in (
        win32com.client.Dispatch,
        win32com.client.DispatchEx,
        win32com.client.GetObject,
        win32com.client.GetActiveObject,
        win32com.client.gencache.EnsureDispatch,
    ):
        # Check the guard's identity before calling it. Never call a real factory.
        assert method.__name__ == "unexpected_com"
        with pytest.raises(pytest.fail.Exception, match="Mock win32com"):
            method("NoSuch.Application")


def test_live_cli_stops_if_another_process_appears(monkeypatch):
    monkeypatch.setattr(office_processes, "running_office_pids", lambda: {101: "POWERPNT.EXE"})
    monkeypatch.setattr(helpers, "_app_instances", {})
    with pytest.raises(pytest.fail.Exception, match="POWERPNT"):
        helpers.get_or_create_app("powerpoint")


def test_powerpoint_keeps_display_alerts():
    app = Mock(DisplayAlerts=2)
    helpers._configure_app(app, "powerpoint")
    assert app.DisplayAlerts == 2


def test_cli_stops_if_unrelated_document_enters_a_test_instance(monkeypatch, tmp_path):
    app = Mock(Workbooks=[Mock(FullName=str(tmp_path / "personal.xlsm"))])
    monkeypatch.setattr(helpers, "_app_instances", {"excel": app})
    monkeypatch.setattr(helpers, "_owned_pids", {50: "EXCEL.EXE"})
    monkeypatch.setattr(office_processes, "running_office_pids", lambda: {50: "EXCEL.EXE"})
    execute = Mock()
    monkeypatch.setattr(helpers.subprocess, "run", execute)
    with pytest.raises(pytest.fail.Exception, match="Unexpected document"):
        helpers.CLITester("excel-vba").run(["export", "-f", str(tmp_path / "test.xlsm")])
    execute.assert_not_called()
    app.Quit.assert_not_called()

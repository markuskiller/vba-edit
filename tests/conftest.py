"""Pytest configuration file."""

import logging
import sys

import pytest
import win32com.client


def pytest_addoption(parser):
    parser.addoption(
        "--apps",
        action="store",
        default="all",
        help="Comma-separated list of apps to test (excel,word,access,powerpoint) or 'all' for all available apps. "
        "Access integration tests require --include-access-interactive.",
    )
    parser.addoption(
        "--include-access-interactive",
        action="store_true",
        default=False,
        help="Include Access tests that require user interaction (clicking OK on Save As dialogs). "
        "This flag does not affect unit tests.",
    )


def pytest_configure(config):
    """Register custom marks."""
    markers = [
        "excel: mark test as Excel-specific",
        "word: mark test as Word-specific",
        "access: mark test as Access-specific",
        "powerpoint: mark test as PowerPoint-specific",
        "office: mark test as general Office test",
        "com: marks tests that require COM initialization",
        "integration: mark test as integration test",
        "skip_access: skip Access variants of parameterized tests (requires user interaction)",
        "gui: mark test as requiring an interactive display (skipped in CI)",
    ]
    for marker in markers:
        config.addinivalue_line("markers", marker)


def pytest_generate_tests(metafunc):
    """Dynamically parametrize vba_app based on command line options."""
    if "vba_app" not in metafunc.fixturenames:
        return
    from vba_edit.cli_common import OFFICE_CLI_CONFIGS

    selected = metafunc.config.getoption("--apps").lower()
    apps = list(OFFICE_CLI_CONFIGS) if selected == "all" else [app.strip() for app in selected.split(",")]
    unknown = set(apps) - OFFICE_CLI_CONFIGS.keys()
    if unknown:
        raise pytest.UsageError(f"Invalid Office applications: {sorted(unknown)}")
    if metafunc.definition.get_closest_marker("integration") and not metafunc.config.getoption(
        "--include-access-interactive"
    ):
        apps = [app for app in apps if app != "access"]
    metafunc.parametrize("vba_app", apps, ids=lambda x: f"{x}-vba")


@pytest.hookimpl(trylast=True)
def pytest_collection_modifyitems(config, items):
    """Run the safety check after -m and -k deselection, independent of file names."""
    live = [item for item in items if item.get_closest_marker("integration")]
    # A thread timeout anywhere in a mixed run would also bypass live fixture teardown.
    for item in items if live else []:
        item.add_marker(pytest.mark.timeout(0), append=False)
    if not config.option.collectonly and live:
        from tests.cli.helpers import check_office_apps_are_safe_to_use

        is_safe, message = check_office_apps_are_safe_to_use()
        if not is_safe:
            pytest.exit(f"Integration tests aborted. {message}", returncode=1)

    apps_option = config.getoption("--apps")
    include_access_interactive = config.getoption("--include-access-interactive")

    if apps_option.lower() == "all":
        selected_apps = ["excel", "word", "access", "powerpoint"]
    else:
        selected_apps = [app.strip().lower() for app in apps_option.split(",")]

    # Skip tests that don't match selected apps
    for item in items:
        # Skip Access tests if they have the skip_access marker and flag is not set
        if item.get_closest_marker("skip_access") and not include_access_interactive:
            # Check if this is an Access test variant (via parametrization)
            if hasattr(item, "callspec") and "vba_app" in item.callspec.params:
                if item.callspec.params["vba_app"] == "access":
                    item.add_marker(
                        pytest.mark.skip(
                            reason="Access requires user interaction (use --include-access-interactive to enable)"
                        )
                    )
                    continue

        # Check if test has app-specific markers
        test_apps = []
        if item.get_closest_marker("excel"):
            test_apps.append("excel")
        if item.get_closest_marker("word"):
            test_apps.append("word")
        if item.get_closest_marker("access"):
            test_apps.append("access")
        if item.get_closest_marker("powerpoint"):
            test_apps.append("powerpoint")

        # If test has app-specific markers and none match selected apps, skip it
        if test_apps and not any(app in selected_apps for app in test_apps):
            item.add_marker(pytest.mark.skip(reason=f"Test requires {test_apps} but only {selected_apps} selected"))


@pytest.fixture
def vba_app():
    """VBA application fixture - will be parametrized by pytest_generate_tests."""
    # This fixture body will never execute because pytest_generate_tests
    # will parametrize it with actual values
    pass


@pytest.fixture
def selected_apps(request):
    """Get the list of apps selected for testing."""
    apps_option = request.config.getoption("--apps")
    if apps_option.lower() == "all":
        return ["excel", "word", "access", "powerpoint"]
    else:
        # Parse comma-separated list and validate
        apps = [app.strip().lower() for app in apps_option.split(",")]
        valid_apps = ["excel", "word", "access", "powerpoint"]
        invalid_apps = [app for app in apps if app not in valid_apps]
        if invalid_apps:
            raise ValueError(f"Invalid apps: {invalid_apps}. Valid options: {valid_apps}")
        return apps


@pytest.fixture
def excel_only(request):
    """Check if running in Excel-only mode."""
    selected = request.getfixturevalue("selected_apps")
    return selected == ["excel"]


@pytest.fixture
def word_only(request):
    """Check if running in Word-only mode."""
    selected = request.getfixturevalue("selected_apps")
    return selected == ["word"]


@pytest.fixture
def access_only(request):
    """Check if running in Access-only mode."""
    selected = request.getfixturevalue("selected_apps")
    return selected == ["access"]


@pytest.fixture
def powerpoint_only(request):
    """Check if running in PowerPoint-only mode."""
    selected = request.getfixturevalue("selected_apps")
    return selected == ["powerpoint"]


@pytest.fixture(scope="session", autouse=True)
def live_office_session(request, tmp_path_factory):
    """Write process IDs outside pytest capture for recovery during a live run."""
    if not any(item.get_closest_marker("integration") for item in request.session.items):
        return
    from tests.cli import helpers

    log = tmp_path_factory.getbasetemp() / "office-pids.log"
    log.touch()
    reporter = request.config.pluginmanager.get_plugin("terminalreporter")
    if reporter:
        reporter.write_line(f"Office test PIDs will be recorded in {log}")
    helpers._pid_log = log


@pytest.hookimpl(trylast=True)
def pytest_unconfigure(config):
    # Cached applications belong to the runner. Shut them down after pytest
    # has released the final test's arguments, reports and plugin resources.
    from tests.cli import helpers

    if helpers._pid_log is not None:
        try:
            helpers.cleanup_all_apps()
        finally:
            helpers._pid_log = None


@pytest.fixture(autouse=True)
def block_live_office_in_unit_tests(request, monkeypatch):
    """Fail if a unit test attempts COM automation without mocking it."""
    if request.node.get_closest_marker("integration"):
        return

    from tests.cli import helpers
    from vba_edit import cloud_paths

    # Unit tests supply their own mounts and sync provider.
    monkeypatch.setattr(cloud_paths, "onedrive_roots", lambda: [])
    monkeypatch.setattr(cloud_paths, "is_cloud_folder", lambda folder: False)

    # In mixed runs, unit tests must not inspect or clean up cached live instances.
    monkeypatch.setattr(helpers, "_app_instances", {})
    monkeypatch.setattr(helpers, "_owned_pids", {})

    def unexpected_com(*args, **kwargs):
        pytest.fail("Mock win32com.client or mark the test as integration")

    methods = ("GetActiveObject", "GetObject", "Dispatch", "DispatchEx")
    factories = [getattr(win32com.client, method) for method in methods]
    factories.append(win32com.client.gencache.EnsureDispatch)
    for name, module in list(sys.modules.items()):
        if name.startswith("vba_edit.") and module is not None:
            for key, value in list(vars(module).items()):
                if any(value is factory for factory in factories):
                    monkeypatch.setattr(module, key, unexpected_com)
    for method in methods:
        monkeypatch.setattr(win32com.client, method, unexpected_com)
    monkeypatch.setattr(win32com.client.gencache, "EnsureDispatch", unexpected_com)


@pytest.fixture
def isolated_logging(monkeypatch):
    """Keep setup_logging from replacing pytest's handlers for later tests."""
    root = logging.getLogger()
    monkeypatch.setattr(root, "handlers", [])
    saved_level = root.level
    try:
        yield
    finally:
        root.setLevel(saved_level)

"""Test helpers for CLI interface testing."""

import atexit
import os
import subprocess
import sys
import time
from pathlib import Path
from typing import List, Optional

import pytest
import pythoncom
import win32com.client

from tests import office_processes
from vba_edit.exceptions import VBAError
from vba_edit.office_vba import OFFICE_MACRO_EXTENSIONS

# Global application instances
_app_instances = {}
_owned_pids = {}
_PROCESS_NAMES = {"excel": "EXCEL.EXE", "word": "WINWORD.EXE", "powerpoint": "POWERPNT.EXE", "access": "MSACCESS.EXE"}
_initialized = False


def check_office_apps_are_safe_to_use():
    """Check for running Office applications without touching their COM objects."""
    try:
        running = office_processes.running_office_pids()
    except Exception as exc:
        return False, f"Could not check running Office applications: {exc}"

    if running:
        apps = ", ".join(sorted(set(running.values())))
        return False, f"Office is running ({apps}). Save your work and close all Office windows first."
    return True, "Office applications are closed."


def _check_session_ownership(allowed_document=None):
    """Recheck for unrelated applications and documents before automated operations."""
    running = office_processes.running_office_pids()
    unexpected = [name for pid, name in running.items() if _owned_pids.get(pid) != name]
    if unexpected:
        pytest.fail(f"Unexpected Office process during integration run: {', '.join(unexpected)}")
    for kind, instance in _app_instances.items():
        if kind == "access":
            database = instance.CurrentDb()
            names = [database.Name] if database else []
        else:
            names = [doc.FullName for doc in getattr(instance, _COLLECTIONS[kind])]
        if any(allowed_document is None or Path(name) != allowed_document for name in names):
            pytest.fail(f"Unexpected document in the {kind} test instance. Save your work and close Office.")
    return running


def get_or_create_app(app_name: str):
    """Get existing session application instance or create new one."""
    global _app_instances, _initialized

    if not _initialized:
        # Register cleanup on exit
        atexit.register(cleanup_all_apps)
        _initialized = True

    app_type = app_name.lower()
    before = _check_session_ownership()

    # Check if we have a cached instance
    if app_type in _app_instances:
        print(f"Reusing existing {app_type} instance for test session...")
        return _app_instances[app_type]

    # Create new instance
    print(f"Creating {app_type} instance for test session...")

    # Application configurations
    app_configs = {
        "excel": "Excel.Application",
        "word": "Word.Application",
        "powerpoint": "PowerPoint.Application",
        "access": "Access.Application",
    }

    if app_type not in app_configs:
        raise ValueError(f"Unsupported application type: {app_type}")

    try:
        # Initialize COM
        pythoncom.CoInitialize()

        # Create application instance
        app = win32com.client.DispatchEx(app_configs[app_type])

        # Wait for application to be ready
        _wait_for_app_ready(app, app_type)

        # DispatchEx can reuse a running PowerPoint. Check again before setting
        # any application properties, and never claim a process present beforehand.
        current = office_processes.running_office_pids()
        new = {pid: name for pid, name in current.items() if pid not in before}
        if list(new.values()) != [_PROCESS_NAMES[app_type]]:
            pytest.fail(f"Cannot identify a new private {app_type} instance")
        if app_type != "access" and getattr(app, _COLLECTIONS[app_type]).Count:
            pytest.fail(f"An unexpected document is open in {app_type}")
        print(f"Private {app_type} test PID {next(iter(new))}", flush=True)
        _owned_pids.update(new)
        _app_instances[app_type] = app
        _configure_app(app, app_type)
        print(f"{app_type.title()} instance ready for testing")

    except Exception as e:
        print(f"Failed to create {app_type} instance: {e}")
        raise

    return _app_instances[app_type]


def _wait_for_app_ready(app, app_type, timeout=15.0):
    """Wait for application to be ready for operations."""
    start_time = time.time()

    while time.time() - start_time < timeout:
        try:
            # Test basic property access to ensure app is ready
            _ = app.Name
            time.sleep(0.2)  # Small additional delay
            return
        except Exception:
            time.sleep(0.1)

    raise RuntimeError(f"{app_type} application not ready within {timeout} seconds")


def _configure_app(app, app_type):
    """Configure application properties for testing."""
    config_attempts = 3

    # Common properties to set
    properties = [("Visible", True)]
    # PowerPoint is shared across the desktop session. Keep its alerts enabled.
    if app_type != "powerpoint":
        properties.append(("DisplayAlerts", False))

    # App-specific properties
    if app_type == "excel":
        properties.extend(
            [
                ("ScreenUpdating", True),
                # A test module can contain Workbook_BeforeClose or BeforeSave
                # with a MsgBox. DisplayAlerts alone cannot suppress VBA prompts.
                ("EnableEvents", False),
            ]
        )
    elif app_type == "word":
        properties.extend(
            [
                ("ShowAnimation", False),
            ]
        )

    # Set properties with retry logic
    for prop_name, prop_value in properties:
        for attempt in range(config_attempts):
            try:
                setattr(app, prop_name, prop_value)
                break
            except Exception as e:
                if attempt == config_attempts - 1:
                    print(f"Warning: Could not set {app_type}.{prop_name}: {e}")
                else:
                    time.sleep(0.1)


_COLLECTIONS = {"excel": "Workbooks", "word": "Documents", "powerpoint": "Presentations"}


def cleanup_all_apps():
    """Quit cached test instances only when they have no open documents."""
    for app_type, app in _app_instances.items():
        try:
            if app_type == "access":
                empty = app.CurrentDb() is None
            else:
                empty = getattr(app, _COLLECTIONS[app_type]).Count == 0
            if empty:
                app.Quit()
            else:
                if app_type != "powerpoint":
                    app.DisplayAlerts = True
                if app_type == "excel":
                    app.EnableEvents = True
                print(f"Leaving {app_type} open because it still has documents")
        except Exception as e:
            print(f"Warning: Could not quit {app_type}: {e}")
    _app_instances.clear()
    _owned_pids.clear()


def _close_test_document(app, app_type, path):
    """Close a test document left open by a CLI command, never unrelated documents."""
    if app_type == "access":
        db = app.CurrentDb()
        if db and Path(db.Name) == path:
            app.CloseCurrentDatabase()
        return
    for doc in getattr(app, _COLLECTIONS[app_type]):
        if Path(doc.FullName) == path:
            if app_type == "powerpoint":
                doc.Close()
            else:
                doc.Close(SaveChanges=False)
            return


class ReferenceDocuments:
    """Context manager for handling Office reference documents for testing purposes."""

    def __init__(self, path: Path, app_type: str):
        self.path = path
        self.app_type = app_type.lower()
        self.app = None
        self.doc = None

    def __enter__(self):
        """Open the document and create a basic VBA project."""
        try:
            app_configs = {
                "word": {
                    "doc_method": lambda app: app.Documents.Add(),
                    "save_format": 13,  # wdFormatDocumentMacroEnabled
                },
                "excel": {
                    "doc_method": lambda app: app.Workbooks.Add(),
                    "save_format": 52,  # xlOpenXMLWorkbookMacroEnabled
                },
                "powerpoint": {
                    "doc_method": lambda app: app.Presentations.Add(WithWindow=True),
                    "save_format": 25,  # ppSaveAsOpenXMLPresentationMacroEnabled
                },
                "access": {
                    "doc_method": lambda app, path: app.NewCurrentDatabase(str(path)),
                    "save_format": None,  # Access doesn't use SaveAs format parameter
                },
            }

            if self.app_type not in app_configs:
                raise ValueError(f"Unsupported application type: {self.app_type}")

            config = app_configs[self.app_type]

            # Use the session-wide application instance
            self.app = get_or_create_app(self.app_type)

            # Access handles document creation differently (must provide path upfront)
            if self.app_type == "access":
                print(f"Creating new {self.app_type} document...")
                config["doc_method"](self.app, self.path)
                # Access doesn't return a document object, we work with CurrentDb
                self.doc = None

                # Now that database is open, disable warnings
                try:
                    self.app.DoCmd.SetWarnings(False)
                    print("Disabled Access warnings for open database")
                except Exception as e:
                    print(f"Warning: Could not disable Access database warnings: {e}")
            else:
                # Create new document
                print(f"Creating new {self.app_type} document...")
                self.doc = config["doc_method"](self.app)

            try:
                # Get VBA project (Access uses different property)
                if self.app_type == "access":
                    vba_project = self.app.VBE.ActiveVBProject
                else:
                    vba_project = self.doc.VBProject

                # Add standard module with simple test code
                module = vba_project.VBComponents.Add(1)  # 1 = standard module
                module.Name = "TestModule"
                code = 'Sub Test()\n    Debug.Print "Test"\nEnd Sub'
                module.CodeModule.AddFromString(code)

                # Add class module with Rubberduck folder annotation
                class_module = vba_project.VBComponents.Add(2)  # 2 = class module
                class_module.Name = "TestClass"
                class_code = (
                    '\'@Folder("Business.Domain")\n'
                    "Option Explicit\n\n"
                    "Private m_name As String\n\n"
                    "Public Property Get Name() As String\n"
                    "    Name = m_name\n"
                    "End Property\n\n"
                    "Public Property Let Name(ByVal value As String)\n"
                    "    m_name = value\n"
                    "End Property\n\n"
                    "Public Sub Initialize()\n"
                    '    Debug.Print "TestClass initialized"\n'
                    "End Sub"
                )
                class_module.CodeModule.AddFromString(class_code)

            except Exception as ve:
                raise VBAError(
                    "Cannot access VBA project. Please ensure 'Trust access to the "
                    "VBA project object model' is enabled in Trust Center Settings."
                ) from ve

            # Save document (Access already created with path)
            if self.app_type == "access":
                # Access database already saved during NewCurrentDatabase
                pass
            else:
                self.doc.SaveAs(str(self.path), config["save_format"])

            print(f"Created and saved {self.app_type} document: {self.path}")
            return self.path

        except Exception as e:
            self._cleanup()
            raise VBAError(f"Failed to create test document: {e}") from e

    def _cleanup(self):
        """Clean up resources."""
        if hasattr(self, "doc") and self.doc:
            try:
                if self.app_type == "powerpoint":
                    self.doc.Close()
                else:
                    self.doc.Close(SaveChanges=False)
            except Exception:
                pass
            self.doc = None
        elif self.app_type == "access" and hasattr(self, "app") and self.app:
            # Access doesn't have a doc object, close the database directly
            try:
                _close_test_document(self.app, self.app_type, self.path)
            except Exception:
                pass

    def __exit__(self, exc_type, exc_val, exc_tb):
        """Close the document but keep the application open."""
        self._cleanup()


@pytest.fixture
def temp_office_doc(tmp_path, vba_app, request):
    """Fixture providing a temporary Office document for testing."""
    extension = OFFICE_MACRO_EXTENSIONS[vba_app]

    # Use test node name to create unique filename for each test
    test_name = request.node.name.replace("[", "_").replace("]", "").replace("::", "_")
    doc_path = tmp_path / f"test_doc_{test_name}{extension}"

    # Create document, then close it before yielding
    with ReferenceDocuments(doc_path, vba_app) as _:
        pass  # Document is created and saved, will be closed on __exit__

    # Now yield the path to the closed document
    try:
        yield doc_path
    finally:
        _close_test_document(_app_instances[vba_app], vba_app, doc_path)


class CLITester:
    """Helper class for testing CLI interfaces."""

    def __init__(self, command: str):
        """Initialize with base command.

        Args:
            command: CLI command (e.g., 'word-vba', 'excel-vba')
        """
        self.command = command
        self.app_name = command.replace("-vba", "")

    def run(self, args: List[str], input_text: Optional[str] = None) -> subprocess.CompletedProcess:
        """Run CLI command with given arguments.

        Args:
            args: List of command arguments
            input_text: Optional input to provide to command

        Returns:
            CompletedProcess instance with command results
        """
        cmd = [sys.executable, "-m", f"vba_edit.{self.app_name}_vba", *args]
        env = os.environ.copy()
        env["PYTHONPATH"] = str(Path(__file__).resolve().parents[2] / "src")
        if self.app_name in _app_instances and not {"-h", "--help"}.intersection(args):
            target = next(
                (Path(args[i + 1]).resolve() for i, arg in enumerate(args[:-1]) if arg in ("-f", "--file")), None
            )
            _check_session_ownership(target)
        return subprocess.run(
            cmd,
            input=input_text,
            capture_output=True,
            text=True,
            env=env,
            timeout=120 if self.app_name in _app_instances else 10,
        )

    def assert_success(self, args: List[str], expected_output: Optional[str] = None) -> None:
        """Assert command succeeds and optionally check output.

        Args:
            args: Command arguments
            expected_output: Optional string to check in output
        """
        result = self.run(args)
        full_output = result.stdout + result.stderr
        assert result.returncode == 0, f"Command failed with output: {full_output}"
        if expected_output:
            assert expected_output in full_output, f"Expected '{expected_output}' in output"

    def assert_error(self, args: List[str], expected_error: str) -> None:
        """Assert command fails with expected error message.

        Args:
            args: Command arguments
            expected_error: Error message to check for
        """
        result = self.run(args)
        assert result.returncode != 0, "Command should have failed"
        full_output = result.stdout + result.stderr
        assert expected_error in full_output, f"Expected error '{expected_error}' not found in output"

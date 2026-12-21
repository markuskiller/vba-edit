import argparse
import subprocess
import sys
from pathlib import Path

from vba_edit.office_cli import OfficeVBACLI, create_office_main
from vba_edit.office_vba import ExcelVBAHandler as ExcelVBAHandler

MODULE_NAME = "excel"


def validate_paths(args: argparse.Namespace) -> None:
    """Backwards-compatible wrapper for path validation."""
    OfficeVBACLI(MODULE_NAME).validate_paths(args)


def handle_excel_vba_command(args: argparse.Namespace) -> None:
    """Backwards-compatible wrapper for command handling."""
    OfficeVBACLI(MODULE_NAME).handle_office_vba_command(args)


def create_cli_parser() -> argparse.ArgumentParser:
    """Backwards-compatible wrapper.

    NOTE: The CLI is now centralized in OfficeVBACLI (office_cli.py). This function
    remains to preserve the historical excel_vba module API and entry-point tests.
    """
    return OfficeVBACLI(MODULE_NAME).create_cli_parser()


def handle_xlwings_command(args):
    """Handle command execution using xlwings wrapper."""

    # Convert our args to xlwings command format
    cmd = ["xlwings", "vba", args.command]

    if args.file:
        cmd.extend(["-f", str(Path(args.file).resolve())])
    if args.verbose:
        cmd.extend(["-v"])

    target_dir = Path(args.vba_directory).resolve() if args.vba_directory else None
    from vba_edit.cloud_paths import warn_if_cloud_folder

    warn_if_cloud_folder(target_dir or Path.cwd())
    if target_dir and args.command != "import":
        target_dir.mkdir(parents=True, exist_ok=True)

    try:
        result = subprocess.run(cmd, cwd=target_dir, check=True)
        sys.exit(result.returncode)
    except subprocess.CalledProcessError as e:
        sys.exit(e.returncode)


# If xlwings option is used, check dependency before proceeding
def excel_xlwings_handler(cli_instance, args: argparse.Namespace) -> bool:
    """Handle Excel xlwings functionality. Returns True if handled, exits otherwise."""
    if not getattr(args, "xlwings", False):
        return False

    try:
        import xlwings  # type: ignore[import-not-found]

        cli_instance.logger.info(f"Using xlwings {xlwings.__version__}")
        if getattr(args, "include", None) or getattr(args, "exclude", None):
            cli_instance.logger.warning("--include/--exclude are not supported by the xlwings wrapper and are ignored")
        handle_xlwings_command(args)
        return True

    except ImportError:
        sys.exit("xlwings is not installed. Please install it with: pip install xlwings")

    except Exception as e:
        from vba_edit.console import print_exception

        # Use print_exception to properly render Rich markup in exception messages
        print_exception(e)
        sys.exit(1)


# Create the main function for Excel
main = create_office_main(MODULE_NAME)

if __name__ == "__main__":
    main()

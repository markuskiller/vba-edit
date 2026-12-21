"""Generic Office VBA CLI factory for creating standardized CLI interfaces.

This module provides a centralized, generic CLI factory for all Office VBA command-line tools (Excel, Word, Access, PowerPoint).

## Key Benefits
- **Consistent Behavior**: All Office tools behave identically with unified error handling
- **Easy Maintenance**: Bug fixes and new features automatically apply to all Office apps
- **Extensibility**: Adding new Office applications requires minimal effort
- **Clean Special Handling**: Office-specific features (xlwings, Access multi-DB) are isolated

## Architecture

The `OfficeVBACLI` class provides a generic implementation that can be configured for any
Office application. Special handling for unique features is managed through:

- **Hook Functions**: Pre-command processing (e.g., Access multi-database checks)
- **Handler Functions**: Special command processing (e.g., Excel xlwings integration)
- **Configuration**: Office-specific settings and arguments

## Usage

```python
# Create simplified Office modules
from vba_edit.office_cli import create_office_main

# Word VBA module becomes just:
main = create_office_main("word")

if __name__ == "__main__":
    main()
```

Other modules with special handling (like Excel) can still implement their unique features without affecting the overall structure or other Office applications.

## Supported Office Applications

- **Excel**: Full support including xlwings integration
- **Word**: Standard VBA operations
- **Access**: Standard operations with multi-database handling
- **PowerPoint**: Standard VBA operations

## Special Handling

### Excel-Specific Features
- xlwings wrapper integration (`--xlwings` flag)
- Excel-specific argument handling

### Access-Specific Features
- Multi-database detection and handling
- Database-specific warning messages

### Standard Features (Word, PowerPoint)
- No special handling required
"""

import argparse
import logging

import sys
from pathlib import Path

from vba_edit import __name__ as package_name
from vba_edit import __version__ as package_version
from vba_edit.cli_common import (
    CONFIG_KEY_VBA_DIRECTORY,
    CONFIG_KEY_PLACEHOLDERS,
    CONFIG_SECTION_GENERAL,
    CONFIG_SECTION_REFERENCES,
    PLACEHOLDER_FILE_VBAPROJECT,
    add_after_export_arguments,
    add_common_option_group,
    add_config_arguments,
    get_placeholders_for_config_key,
    handle_export_with_warnings,
    load_config_file,
    validate_encoding,
    resolve_all_placeholders,
    validate_header_options,
    get_command_usage,
    get_command_description,
    add_command_arguments,
    add_vba_files_arguments,
    add_exporting_arguments,
    add_importing_arguments,
    add_bidirectional_arguments,
    validate_bidirectional_options,
    add_filter_arguments,
    add_excel_specific_arguments,
    add_references_file_arguments,
    add_references_filter_arguments,
    add_references_output_arguments,
    get_references_command_description,
    get_references_command_usage,
    create_office_cli_description,
    create_office_cli_examples,
    get_help_string,
    get_office_config,
)
from vba_edit.exceptions import (
    DocumentClosedError,
    DocumentNotFoundError,
    PathError,
    RPCError,
    VBAAccessError,
    VBAError,
)
from vba_edit.reference_manager import ReferenceManager, classify_reference, filter_references
from vba_edit.exceptions import VBAReferenceError
from vba_edit.help_formatter import ColorizedArgumentParser, EnhancedHelpFormatter
from vba_edit.office_vba import (
    ExcelVBAHandler,
    WordVBAHandler,
    AccessVBAHandler,
    PowerPointVBAHandler,
    find_open_document,
    open_refused_message,
)
from vba_edit.path_utils import get_document_paths
from vba_edit.cloud_paths import local_cloud_file
from vba_edit.utils import get_active_office_document, setup_logging
from vba_edit.console import error

from typing import Any, Callable, Optional, Tuple, Type


# Eager mapping (backwards-compatible; values are classes)
OFFICE_HANDLERS: dict[str, Type] = {
    "excel": ExcelVBAHandler,
    "word": WordVBAHandler,
    "access": AccessVBAHandler,
    "powerpoint": PowerPointVBAHandler,
}

# Lazy mapping of Office applications to their handler *factories*
# NOTE: Factories are used so tests can patch vba_edit.office_cli.ExcelVBAHandler
# and have it take effect without needing to patch a pre-built dict.
OFFICE_HANDLER_FACTORIES: dict[str, Callable[[], Type]] = {
    "excel": lambda: ExcelVBAHandler,
    "word": lambda: WordVBAHandler,
    "access": lambda: AccessVBAHandler,
    "powerpoint": lambda: PowerPointVBAHandler,
}

# Configure module logger
logger = logging.getLogger(__name__)


def _get_office_function(office_app: str, function_name: str):
    """Dynamically import and return an office-specific function.

    Args:
        office_app: Office application name (excel, word, access, powerpoint)
        function_name: Name of the function to import

    Returns:
        The requested function, or None if not found
    """
    try:
        if office_app == "excel":
            from vba_edit import excel_vba

            return getattr(excel_vba, function_name, None)
        elif office_app == "word":
            from vba_edit import word_vba

            return getattr(word_vba, function_name, None)
        elif office_app == "access":
            from vba_edit import access_vba

            return getattr(access_vba, function_name, None)
        elif office_app == "powerpoint":
            from vba_edit import powerpoint_vba

            return getattr(powerpoint_vba, function_name, None)
    except (ImportError, AttributeError):
        return None

    return None


# Office-specific configuration with dynamic function names
OFFICE_SPECIAL_HANDLING = {
    "access": {
        "pre_command_hook": "access_pre_command_hook",
        "extra_notes": ["NOTE: The database will remain open - close it manually when finished."],
    },
    "excel": {"xlwings_handler": "excel_xlwings_handler", "extra_arguments": add_excel_specific_arguments},
    "word": {},
    "powerpoint": {},
}


class _ReferenceCommands(argparse._SubParsersAction):
    """Validate a parent -r once the references subcommand is known."""

    def __call__(self, parser, namespace, values, option_string=None):
        if getattr(namespace, "refs_file", None) is not None and values[0] not in ("import", "export"):
            parser.error("--refs-file (-r) applies only to references export and import")
        super().__call__(parser, namespace, values, option_string)


class OfficeVBACLI:
    """Generic Office VBA CLI that can be configured for any Office application."""

    def __init__(self, office_app: str):
        """Initialize CLI for specific Office application.

        Args:
            office_app: Office application name (excel, word, access, powerpoint)
        """
        self.office_app = office_app
        self.config = get_office_config(office_app)

        # Store a factory, not the class
        self._handler_factory = OFFICE_HANDLER_FACTORIES[office_app]

        self.special_config = OFFICE_SPECIAL_HANDLING.get(office_app, {})
        self.logger = logging.getLogger(f"{__name__}.{office_app}")

    def _get_special_function(self, function_key: str):
        """Get a special function for this office app."""
        function_name = self.special_config.get(function_key)
        if isinstance(function_name, str):
            return _get_office_function(self.office_app, function_name)
        return function_name

    def _collect_parser_dests(self, parser: argparse.ArgumentParser) -> set:
        dests = set()
        for action in parser._actions:
            if action.dest and action.dest is not argparse.SUPPRESS:
                dests.add(action.dest)
            if isinstance(action, argparse._SubParsersAction):
                for subparser in action.choices.values():
                    dests.update(self._collect_parser_dests(subparser))
        return dests

    def _get_subparser(self, parser: argparse.ArgumentParser, command: str) -> argparse.ArgumentParser | None:
        return next(
            (
                action.choices.get(command)
                for action in parser._actions
                if isinstance(action, argparse._SubParsersAction)
            ),
            None,
        )

    def _get_config_defaults(self, parser: argparse.ArgumentParser, config: dict, *, references=False) -> dict:
        defaults = {}
        known_dests = self._collect_parser_dests(parser)

        # Read [general] section
        general_config = config.get(CONFIG_SECTION_GENERAL, {})
        if isinstance(general_config, dict):
            for key, value in general_config.items():
                arg_key = key.replace("-", "_")
                if references and arg_key == "force_overwrite":
                    # Export permission never authorizes a destructive references sync.
                    continue
                if arg_key in known_dests:
                    defaults[arg_key] = value

        # Reference options must never redirect a source operation to another document.
        refs_config = config.get(CONFIG_SECTION_REFERENCES, {})
        if references and isinstance(refs_config, dict):
            for key, value in refs_config.items():
                arg_key = key.replace("-", "_")
                if arg_key in known_dests:
                    defaults[arg_key] = value

        return defaults

    def create_cli_parser(self) -> argparse.ArgumentParser:
        """Create the command-line interface parser."""
        entry_point_name = self.config["entry_point"]
        package_name_formatted = package_name.replace("_", "-")

        # Create streamlined main help description
        main_description = create_office_cli_description(self.office_app, package_name_formatted, package_version)

        # Create streamlined examples for main help
        main_examples = create_office_cli_examples(self.office_app, package_name_formatted, package_version)

        parser = ColorizedArgumentParser(
            prog=entry_point_name,
            usage=f"{entry_point_name} [--help] [--version] <command> [<args>]",
            description=main_description,
            epilog=main_examples,
            formatter_class=EnhancedHelpFormatter,
        )

        # Add --version argument to the main parser
        parser.add_argument(
            "--version",
            "-V",
            action="version",
            version=f"{package_name_formatted} v{package_version} ({entry_point_name})",
        )

        # Add hidden easter egg flags (not shown in help)
        parser.add_argument("--diagram", action="store_true", help=argparse.SUPPRESS)
        parser.add_argument("--how-it-works", action="store_true", help=argparse.SUPPRESS)

        subparsers = parser.add_subparsers(
            dest="command",
            required=True,
            title="Commands",
            metavar="<command>",
        )

        # Import command
        import_parser = subparsers.add_parser(
            "import",
            usage=get_command_usage("import", self.office_app),
            help=get_help_string("import", self.office_app),
            description=get_command_description("import", self.office_app),
            formatter_class=EnhancedHelpFormatter,
            add_help=False,
        )
        add_command_arguments(import_parser)
        add_vba_files_arguments(import_parser)
        add_filter_arguments(import_parser)
        add_importing_arguments(import_parser)
        add_config_arguments(import_parser)  # Add config file options to import command
        add_common_option_group(import_parser)  # Add common options to import command

        # Export command
        export_parser = subparsers.add_parser(
            "export",
            usage=get_command_usage("export", self.office_app),
            help=get_help_string("export", self.office_app),
            description=get_command_description("export", self.office_app),
            formatter_class=EnhancedHelpFormatter,
            add_help=False,
        )
        add_command_arguments(export_parser)
        add_exporting_arguments(export_parser)
        export_parser.add_argument(
            "--skip-empty",
            dest="skip_empty",
            action="store_true",
            help="Skip modules with no code (e.g. empty worksheet modules)",
        )
        add_after_export_arguments(export_parser)
        add_vba_files_arguments(export_parser)
        add_filter_arguments(export_parser)
        add_config_arguments(export_parser)  # Add config file options to export command
        add_common_option_group(export_parser)  # Add common options to export command

        # Edit command
        edit_parser = subparsers.add_parser(
            "edit",
            usage=get_command_usage("edit", self.office_app),
            help=get_help_string("edit", self.office_app),
            description=get_command_description("edit", self.office_app),
            formatter_class=EnhancedHelpFormatter,
            add_help=False,  # Suppress default help to add it manually in Common Options
        )
        add_command_arguments(edit_parser)
        add_exporting_arguments(edit_parser)
        add_bidirectional_arguments(edit_parser)
        add_vba_files_arguments(edit_parser)
        add_filter_arguments(edit_parser)
        add_config_arguments(edit_parser)  # Add config file options to edit command
        add_common_option_group(edit_parser)  # Add common options to edit command

        # Check command
        check_parser = subparsers.add_parser(
            "check",
            usage=get_command_usage("check", self.office_app),
            help=get_help_string("check", self.office_app),
            description=get_command_description("check", self.office_app),
            formatter_class=EnhancedHelpFormatter,
            add_help=False,
        )
        check_parser.add_argument(
            "subcommand",
            nargs="?",
            choices=["all"],
            default=None,
            metavar="all",
            help="Check installed Office applications. Missing apps are skipped. Fails if none are installed or a check fails.",
        )
        add_common_option_group(check_parser)  # Add common options to check command

        if extra_args_func := self._get_special_function("extra_arguments"):
            extra_args_func(edit_parser)
            extra_args_func(import_parser)
            extra_args_func(export_parser)

        # Config-gen command
        config_gen_parser = subparsers.add_parser(
            "config-gen",
            help="Open GUI config file generator",
            description=f"Launch the graphical config file generator for {self.config['app_name']} VBA projects.",
            formatter_class=EnhancedHelpFormatter,
            add_help=False,
        )
        add_common_option_group(config_gen_parser)

        # References command
        references_parser = subparsers.add_parser(
            "references",
            usage=get_references_command_usage(self.office_app),
            help=get_help_string("references", self.office_app),
            description=f"""Manage VBA library references in {self.config["file_type"]}s

VBA references are links to external type libraries (COM objects, DLLs, other Office documents).

Simple usage:
  {self.config["entry_point"]} references list                    # List refs in active {self.config["file_type"]}
  {self.config["entry_point"]} references export                  # Export to {{document}}_refs.toml
  {self.config["entry_point"]} references import -r refs.toml     # Import from TOML file""",
            epilog=f"""Use '{self.config["entry_point"]} references <sub-command> --help' for more information on a specific sub-command.

IMPORTANT: Requires "Trust access to the VBA project object model" enabled in {self.config["app_name"]}.
           Beta software: back up important files before use.""",
            formatter_class=EnhancedHelpFormatter,
            add_help=False,
        )
        add_references_file_arguments(references_parser)
        add_references_output_arguments(references_parser)
        add_common_option_group(references_parser)

        refs_subparsers = references_parser.add_subparsers(
            action=_ReferenceCommands,
            dest="refs_subcommand",
            required=False,
            title="Commands",
            metavar="<command>",
        )

        # references list
        list_refs_parser = refs_subparsers.add_parser(
            "list",
            usage=f"{self.config['entry_point']} references list [--file FILE] [options]",
            help="List all references in document",
            description=get_references_command_description("list", self.office_app),
            formatter_class=EnhancedHelpFormatter,
            add_help=False,
        )
        add_references_file_arguments(list_refs_parser)
        add_references_filter_arguments(list_refs_parser)
        add_config_arguments(list_refs_parser)
        add_common_option_group(list_refs_parser)

        # references export
        export_refs_parser = refs_subparsers.add_parser(
            "export",
            usage=f"{self.config['entry_point']} references export [--file FILE] [--refs-file FILE] [options]",
            help="Export references to TOML file",
            description=get_references_command_description("export", self.office_app),
            formatter_class=EnhancedHelpFormatter,
            add_help=False,
        )
        add_references_file_arguments(export_refs_parser)
        add_references_output_arguments(export_refs_parser)
        add_references_filter_arguments(export_refs_parser)
        add_config_arguments(export_refs_parser)
        add_common_option_group(export_refs_parser)

        # references import
        import_refs_parser = refs_subparsers.add_parser(
            "import",
            usage=f"{self.config['entry_point']} references import --refs-file FILE [--file FILE] [options]",
            help="Import references from TOML file",
            description=get_references_command_description("import", self.office_app),
            formatter_class=EnhancedHelpFormatter,
            add_help=False,
        )
        add_references_file_arguments(import_refs_parser)
        add_references_output_arguments(import_refs_parser)
        sync_group = import_refs_parser.add_argument_group("Sync Options")
        sync_group.add_argument(
            "--sync",
            dest="sync",
            action="store_true",
            help="Add missing and remove extra references. A version mismatch normally blocks removals.",
        )
        sync_group.add_argument(
            "--force-overwrite",
            dest="force_overwrite",
            action="store_true",
            help="Allow removing default references, syncing filtered exports and proceeding after version warnings",
        )
        add_config_arguments(import_refs_parser)
        add_common_option_group(import_refs_parser)

        # references validate
        validate_refs_parser = refs_subparsers.add_parser(
            "validate",
            usage=f"{self.config['entry_point']} references validate [--file FILE] [options]",
            help="Check for broken references",
            description=get_references_command_description("validate", self.office_app),
            formatter_class=EnhancedHelpFormatter,
            add_help=False,
        )
        add_references_file_arguments(validate_refs_parser)
        add_config_arguments(validate_refs_parser)
        add_common_option_group(validate_refs_parser)

        # references add
        add_ref_parser = refs_subparsers.add_parser(
            "add",
            usage=f"{self.config['entry_point']} references add LIBRARY [--file FILE] [options]",
            help="Add a reference by file path",
            description=get_references_command_description("add", self.office_app),
            formatter_class=EnhancedHelpFormatter,
            add_help=False,
        )
        add_ref_parser.add_argument(
            "library",
            metavar="LIBRARY",
            help="Path to library file (.dotm, .xlam, .dll, .olb, etc.)",
        )
        add_references_file_arguments(add_ref_parser)
        add_config_arguments(add_ref_parser)
        add_common_option_group(add_ref_parser)

        # references remove
        remove_ref_parser = refs_subparsers.add_parser(
            "remove",
            usage=f"{self.config['entry_point']} references remove NAME [--file FILE] [options]",
            help="Remove a reference by name",
            description=get_references_command_description("remove", self.office_app),
            formatter_class=EnhancedHelpFormatter,
            add_help=False,
        )
        remove_ref_parser.add_argument(
            "ref_name",
            metavar="NAME",
            help="Name of the reference to remove (as shown in 'references list')",
        )
        add_references_file_arguments(remove_ref_parser)
        add_config_arguments(remove_ref_parser)
        add_common_option_group(remove_ref_parser)

        # Common options can appear on either side of the references subcommand.
        # Only the parent supplies their defaults, so absent child options cannot
        # overwrite values explicitly supplied on the parent.
        common = {"verbose", "no_color", "logfile", "file", "refs_file"}
        for child in refs_subparsers.choices.values():
            for action in child._actions:
                if action.dest in common:
                    action.default = argparse.SUPPRESS

        return parser

    def validate_paths(self, args: argparse.Namespace) -> None:
        """Validate file and directory paths from command line arguments.

        Only validates paths for commands that actually use them (edit, import, export).
        The 'check' command doesn't use file/vba_directory arguments.
        """
        # Skip validation for commands that don't use file paths
        if args.command in ("check", "config-gen"):
            return

        if getattr(args, "file", None) and not Path(args.file).exists():
            file_type = self.config["file_type"]
            raise FileNotFoundError(f"{file_type.title()} not found: {args.file}")

        # The references command uses --file but not --vba-directory
        if args.command == "references":
            return

        if args.vba_directory and not any(
            token in args.vba_directory for token in get_placeholders_for_config_key(CONFIG_KEY_VBA_DIRECTORY)
        ):
            vba_dir = Path(args.vba_directory)
            if args.command == "import" and not vba_dir.is_dir():
                raise FileNotFoundError(f"VBA directory not found: {vba_dir}")
            if not vba_dir.exists():
                self.logger.info(f"Creating VBA directory: {vba_dir}")
                vba_dir.mkdir(parents=True, exist_ok=True)

    def _get_refs_file(self, handler) -> Path:
        """Derive the refs.toml path from the handler's document path."""
        return handler.vba_dir / f"{handler.doc_path.stem}_refs.toml"

    def _auto_export_references(self, handler) -> bool:
        """Export VBA references alongside VBA code. Returns False if that failed."""
        from vba_edit.console import info

        try:
            refs_file = self._get_refs_file(handler)
            manager = ReferenceManager(handler.doc, vb_project=handler.get_vba_project())
            manager.export_to_toml(str(refs_file))
            info(f"References exported to: {refs_file.name}")
            return True
        except Exception as e:
            self.logger.warning(f"Could not export references: {e}")
            return False

    def _auto_import_references(self, handler) -> bool:
        """Import VBA references from refs.toml if it exists. Returns False if any reference failed."""
        from vba_edit.console import info, warning

        try:
            project = handler.get_vba_project()  # Also resolves {file.vbaproject} in vba_dir.
            refs_file = self._get_refs_file(handler)
            if not refs_file.exists():
                self.logger.warning(f"No references file found at {refs_file}, skipping")
                return True
            manager = ReferenceManager(handler.doc, vb_project=project)
            stats = manager.import_from_toml(str(refs_file))
            added = stats.get("added", 0)
            skipped = stats.get("skipped", 0)
            failed = stats.get("failed", 0)
            info(f"References imported: {added} added, {skipped} skipped, {failed} failed")
            if failed:
                warning(f"{failed} reference(s) could not be added — check log for details")
            return not failed
        except Exception as e:
            self.logger.warning(f"Could not import references: {e}")
            return False

    def _run_vba_command(self, handler: Any, args: argparse.Namespace) -> None:
        """Execute the VBA edit/import/export command with error handling."""
        try:
            if args.command == "edit":
                if getattr(args, "bidirectional", False):
                    from vba_edit.bidirectional import run_bidirectional

                    validate_bidirectional_options(args)
                    print("NOTE: File deletion pauses the component for review; it does not delete Office code.")
                    run_bidirectional(
                        handler,
                        save_metadata=getattr(args, "save_metadata", False),
                        resolve=getattr(args, "sync_resolve", None),
                        component=getattr(args, "sync_component", None),
                    )
                    return
                print("NOTE: Deleting a VBA module file will also delete it in the VBA editor!")

                # Add office-specific notes
                extra_notes = self.special_config.get("extra_notes", [])
                for note in extra_notes:
                    print(note)
                handle_export_with_warnings(
                    handler,
                    save_metadata=getattr(args, "save_metadata", False),
                    overwrite=False,
                    interactive=True,
                    force_overwrite=getattr(args, "force_overwrite", False),
                    keep_open=True,  # CRITICAL: Must keep document open for edit mode
                )
                # Auto-export references for edit mode initial export
                if getattr(args, "with_references", False):
                    self._auto_export_references(handler)
                try:
                    handler.watch_changes(
                        watch_references=getattr(args, "with_references", False),
                    )
                except (DocumentClosedError, RPCError) as e:
                    self.logger.error(str(e))
                    app_name = self.config["app_name"]
                    self.logger.info(
                        f"Edit session terminated. Please restart {app_name} and this tool to continue editing."
                    )
                    sys.exit(1)
            elif args.command == "import":
                # Auto-import references before VBA import
                references_ok = True
                if getattr(args, "with_references", False):
                    # The references are written into the open document; import_vba() would open it only later.
                    handler.open_document()
                    references_ok = self._auto_import_references(handler)
                handler.import_vba()
                if not references_ok:
                    # The code was imported all the same; the exit code still has to say that something failed.
                    raise VBAError("The VBA files were imported, but not all references could be restored.")
            elif args.command == "export":
                with_references = getattr(args, "with_references", False)
                keep_open = getattr(args, "keep_open", False)
                references_ok = True
                try:
                    handle_export_with_warnings(
                        handler,
                        save_metadata=getattr(args, "save_metadata", False),
                        overwrite=True,
                        interactive=True,
                        force_overwrite=getattr(args, "force_overwrite", False),
                        # The references are read from the open document, so it is closed after them.
                        keep_open=keep_open or with_references,
                    )
                    if with_references:
                        references_ok = self._auto_export_references(handler)
                finally:
                    if with_references and not keep_open:
                        handler.close_document()
                if not references_ok:
                    raise VBAError("The VBA modules were exported, but the references could not be.")
        except (DocumentClosedError, RPCError) as e:
            self.logger.error(str(e))
            sys.exit(1)
        except VBAAccessError as e:
            self.logger.error(str(e))
            app_name = self.config["app_name"]
            self.logger.error(f"Please check {app_name} Trust Center Settings and try again.")
            sys.exit(1)
        except VBAError as e:
            self.logger.error(f"VBA operation failed: {str(e)}")
            sys.exit(1)
        except Exception as e:
            self.logger.error(f"Unexpected error: {str(e)}")
            if getattr(args, "verbose", False):
                self.logger.exception("Detailed error information:")
            sys.exit(1)

    def handle_office_vba_command(self, args: argparse.Namespace) -> None:
        """Handle the office-vba command execution."""
        try:
            validate_encoding(args.encoding)
            # Initialize logging
            setup_logging(verbose=getattr(args, "verbose", False), logfile=getattr(args, "logfile", None))
            self.logger.debug(f"Starting {self.office_app}-vba command: {args.command}")
            self.logger.debug(f"Command arguments: {vars(args)}")

            # Ensure paths exist early (creates vba_directory if provided)
            validate_bidirectional_options(args)
            self.validate_paths(args)

            if pre_hook := self._get_special_function("pre_command_hook"):
                pre_hook(args)

            # Handle xlwings option if present (Excel only)
            xlwings_handler = self._get_special_function("xlwings_handler")
            if xlwings_handler and xlwings_handler(self, args):
                return  # xlwings handled the command

            # Get document path and active document path
            active_file = getattr(args, "_active_file", None)
            if not args.file and not active_file:
                active_file = get_active_office_document(self.office_app)

            try:
                file_path, vba_dir = get_document_paths(
                    args.file,
                    active_file,
                    args.vba_directory,
                    get_placeholders_for_config_key(CONFIG_KEY_VBA_DIRECTORY),
                )
                file_type = self.config["file_type"]
                self.logger.info(f"Using {file_type}: {file_path}")
                self.logger.debug(f"Using VBA directory: {vba_dir}")
            except (DocumentNotFoundError, PathError) as e:
                self.logger.error(f"Failed to resolve paths: {str(e)}")
                sys.exit(1)

            # Encoding of the source files: fixed, or (None) detected for each file by the handler
            encoding = None if getattr(args, "detect_encoding", False) else args.encoding
            self.logger.debug(f"Source file encoding: {encoding or 'detected per file'}")

            # Validate header options
            validate_header_options(args)

            # Create handler instance
            try:
                handler_class = self._handler_factory()
                handler = handler_class(
                    doc_path=str(file_path),
                    vba_dir=str(vba_dir),
                    encoding=encoding,
                    verbose=getattr(args, "verbose", False),
                    save_headers=getattr(args, "save_headers", False),
                    use_rubberduck_folders=getattr(args, "rubberduck_folders", False),
                    open_folder=getattr(args, "open_folder", False),
                    in_file_headers=getattr(args, "in_file_headers", True),
                    skip_empty=getattr(args, "skip_empty", False),
                    include=getattr(args, "include", None),
                    exclude=getattr(args, "exclude", None),
                )
            except VBAError as e:
                app_name = self.config["app_name"]
                self.logger.error(f"Failed to initialize {app_name} VBA handler: {str(e)}")
                sys.exit(1)

            # Execute requested command
            self.logger.info(f"Executing command: {args.command}")
            self._run_vba_command(handler, args)

        except KeyboardInterrupt:
            self.logger.info("\nOperation interrupted by user")
            sys.exit(0 if args.command == "edit" else 130)
        except Exception as e:
            self.logger.error(f"Critical error: {str(e)}")
            if getattr(args, "verbose", False):
                self.logger.exception("Detailed error information:")
            sys.exit(1)
        finally:
            self.logger.debug("Command execution completed")

    def _open_doc_for_references(
        self, app: Any, file_arg: Optional[str], doc_path: str, file_type: str
    ) -> Tuple[Any, bool]:
        """Open or get the active document for reference operations.

        Returns:
            Tuple of (doc, opened_doc) where opened_doc is True if this method opened it.
        """
        opened_doc = False
        doc = None

        if self.office_app == "access":
            if file_arg and not self._is_current_database(app, doc_path):
                app.OpenCurrentDatabase(doc_path)
                opened_doc = True
            doc = app.CurrentDb()
        else:
            collection_name, active_name = {
                "excel": ("Workbooks", "ActiveWorkbook"),
                "word": ("Documents", "ActiveDocument"),
                "powerpoint": ("Presentations", "ActivePresentation"),
            }[self.office_app]
            if file_arg:
                collection = getattr(app, collection_name)
                # A document the user already has open is used as it is and left open afterwards.
                doc = find_open_document(collection, "FullName", doc_path)
                if doc is None:
                    doc = collection.Open(doc_path)
                    if doc is None:
                        message = open_refused_message(collection, self.config["app_name"], file_type, Path(doc_path))
                        self.logger.error(message)
                        sys.exit(1)
                    opened_doc = True
            else:
                doc = getattr(app, active_name)

        if doc is None:
            self.logger.error(f"No active {file_type} found. Open a {file_type} first.")
            sys.exit(1)

        return doc, opened_doc

    @staticmethod
    def _is_current_database(app: Any, doc_path: str) -> bool:
        """True if Access already has this database open."""
        try:
            current = app.CurrentDb()
            return current is not None and str(current.Name).casefold() == doc_path.casefold()
        except Exception:
            return False

    def _access_vb_project(self, app: Any, doc_path: str) -> Any:
        """The VBA project of the open database.

        Access keeps the project on the application, not on the database object. Besides the
        database's own project, the editor can hold projects of library databases and add-ins.
        """
        try:
            projects = app.VBE.VBProjects
            for index in range(1, int(projects.Count) + 1):
                project = projects(index)
                if str(project.FileName).casefold() == doc_path.casefold():
                    return project
        except Exception as e:
            self.logger.debug(f"Could not match the VBA project by file name: {e}")
        return app.VBE.ActiveVBProject

    def _dispatch_refs_subcommand(
        self,
        manager: Any,
        subcommand: str,
        args: argparse.Namespace,
        doc_path: str,
        refs_file: Optional[str],
    ) -> tuple[int, bool]:
        """Execute the specific references subcommand against the given manager.

        Return the failure count and whether the document changed.
        """
        from vba_edit.console import info, success

        no_default = getattr(args, "no_default", False)
        no_installed = getattr(args, "no_installed", False)
        no_custom = getattr(args, "no_custom", False)
        changed = False

        if subcommand == "add":
            library_path = args.library
            changed = manager.add_reference_by_path(library_path)
            if changed:
                success(f"Added reference: {Path(library_path).stem}")
            else:
                info(f"Reference already exists: {Path(library_path).stem}")

        elif subcommand == "export":
            skipped = manager.export_to_toml(
                refs_file, no_default=no_default, no_installed=no_installed, no_custom=no_custom
            )
            success(f"References exported to: {refs_file}")
            if skipped:
                info(f"NOTE: Skipped {len(skipped)} reference(s) without GUID: {', '.join(skipped)}")

        elif subcommand == "import":
            return self._dispatch_refs_import(manager, args, refs_file)

        elif subcommand == "list":
            self._dispatch_refs_list(manager, doc_path, no_default, no_installed, no_custom)

        elif subcommand == "remove":
            ref_name = args.ref_name
            changed = manager.remove_reference(name=ref_name, skip_if_missing=False)
            if changed:
                success(f"Removed reference: {ref_name}")

        elif subcommand == "validate":
            self._dispatch_refs_validate(manager, doc_path)

        return 0, changed

    def _dispatch_refs_import(
        self, manager: Any, args: argparse.Namespace, refs_file: Optional[str]
    ) -> tuple[int, bool]:
        """Return failures and whether any references were added or removed."""
        from vba_edit.console import success, warning

        if not refs_file or not Path(refs_file).exists():
            self.logger.error(f"References file not found: {refs_file}")
            self.logger.error("Use --refs-file to specify the TOML file.")
            sys.exit(1)

        sync_mode = getattr(args, "sync", False)
        force_overwrite = getattr(args, "force_overwrite", False)

        if sync_mode:
            stats = manager.sync_from_toml(refs_file, force_overwrite=force_overwrite)
            added = stats.get("added", 0)
            skipped = stats.get("skipped", 0)
            removed = stats.get("removed", 0)
            protected = stats.get("protected", 0)
            mismatches = stats.get("version_mismatches", 0)
            failed = stats.get("failed", 0)
            summary = (
                f"References synced: {added} added, {skipped} unchanged, "
                f"{removed} removed, {protected} protected, {failed} failed"
            )
            if mismatches:
                summary += f", {mismatches} version mismatch(es)"
            if failed or mismatches:
                warning(summary)
                if failed:
                    warning(f"{failed} reference(s) could not be processed — check log for details")
                if not force_overwrite:
                    failed += mismatches
            else:
                success(summary)
        else:
            stats = manager.import_from_toml(refs_file)
            added = stats.get("added", 0)
            skipped = stats.get("skipped", 0)
            failed = stats.get("failed", 0)
            summary = f"References imported: {added} added, {skipped} skipped, {failed} failed"
            if failed:
                warning(summary)
                warning(f"{failed} reference(s) could not be added — check log for details")
            else:
                success(summary)
        return failed, bool(added or stats.get("removed"))

    def _dispatch_refs_list(
        self,
        manager: Any,
        doc_path: str,
        no_default: bool,
        no_installed: bool,
        no_custom: bool,
    ) -> None:
        """Handle the 'references list' subcommand."""
        from vba_edit.console import info

        refs = manager.list_references()
        total_count = len(refs)
        refs = filter_references(refs, no_default=no_default, no_installed=no_installed, no_custom=no_custom)
        active_filters = [
            name
            for name, active in [
                ("--no-default", no_default),
                ("--no-installed", no_installed),
                ("--no-custom", no_custom),
            ]
            if active
        ]
        if not refs:
            if active_filters:
                info(f"No VBA references match the active filters ({total_count} total in document).")
                info(f"Active filters: {', '.join(active_filters)}")
            else:
                info("No VBA references found.")
            sys.exit(0)
        if active_filters:
            info(
                f"VBA references in {Path(doc_path).name} ({len(refs)} of {total_count} shown, filters: {', '.join(active_filters)}):\n"
            )
        else:
            info(f"VBA references in {Path(doc_path).name} ({len(refs)} total):\n")
        for ref in refs:
            category = classify_reference(ref)
            if ref["broken"]:
                status = "[BROKEN]   "
            elif category == "default":
                status = "[DEFAULT]  "
            elif category == "installed":
                status = "[INSTALLED]"
            else:
                status = "[CUSTOM]   "
            path_str = f"\n      Path: {ref['path']}" if ref.get("path") else ""
            desc_str = f"\n      Desc: {ref['description']}" if ref.get("description") else ""
            print(
                f"  {status}  {ref['name']} v{ref['major']}.{ref['minor']}\n"
                f"      GUID: {ref['guid']}{path_str}{desc_str}"
            )

    def _dispatch_refs_validate(self, manager: Any, doc_path: str) -> None:
        """Handle the 'references validate' subcommand."""
        from vba_edit.console import success, warning

        refs = manager.list_references()
        total = len(refs)
        if broken := [ref for ref in refs if ref["broken"]]:
            warning(f"Found {len(broken)} broken reference(s) in {Path(doc_path).name} ({total} total):\n")
            for ref in broken:
                path_str = f"  Path: {ref['path']}" if ref.get("path") else ""
                print(f"  ✗ {ref['name']} v{ref['major']}.{ref['minor']}")
                if path_str:
                    print(f"    {path_str}")
            sys.exit(1)
        else:
            success(f"All references are valid ({total} references checked)")

    def _close_refs_doc(self, opened_doc: bool, doc: Any, app: Any) -> None:
        """Close the document opened for a references operation, if we opened it."""
        if not opened_doc or doc is None:
            return
        try:
            if self.office_app == "excel":
                doc.Close(SaveChanges=False)
            elif self.office_app == "word":
                doc.Close(SaveChanges=False)
            elif self.office_app == "access":
                if app is not None:
                    app.CloseCurrentDatabase()
            elif self.office_app == "powerpoint":
                doc.Close()
        except Exception as close_err:
            self.logger.debug(f"Could not close document after references operation: {close_err}")

    def _handle_references_command(self, args: argparse.Namespace) -> None:
        """Handle the 'references' subcommand (list / export / import)."""
        import win32com.client

        setup_logging(verbose=getattr(args, "verbose", False), logfile=getattr(args, "logfile", None))

        subcommand = args.refs_subcommand
        if not subcommand:
            # User ran 'references' or 'references -h' without a subcommand
            self.create_cli_parser().parse_args(["references", "--help"])
            return  # pragma: no cover — parse_args(--help) exits
        file_arg = getattr(args, "file", None)

        doc_path = str(Path(file_arg).resolve()) if file_arg else ""
        app_name = self.config["app_name"]
        file_type = self.config["file_type"]
        refs_file = getattr(args, "refs_file", None)

        opened_doc = False
        app = None
        doc = None
        started_app = False

        try:
            office_dispatch_ids = {
                "excel": "Excel.Application",
                "word": "Word.Application",
                "access": "Access.Application",
                "powerpoint": "PowerPoint.Application",
            }
            dispatch_id = office_dispatch_ids[self.office_app]
            if file_arg:
                app = win32com.client.Dispatch(dispatch_id)
                started_app = not bool(app.Visible)
                app.Visible = True
            else:
                # Use the same running instance for the active object and its identity.
                try:
                    app = win32com.client.GetObject(Class=dispatch_id)
                except Exception as exc:
                    raise VBAError(f"Open a {file_type} in {app_name} first or specify --file.") from exc
            doc, opened_doc = self._open_doc_for_references(app, file_arg, doc_path, file_type)
            if not file_arg:
                doc_path = str(doc.Name if self.office_app == "access" else doc.FullName)
                if doc_path.casefold().startswith(("https://", "http://")):
                    doc_path = str(local_cloud_file(doc_path) or doc_path)
                if (active := getattr(args, "_active_file", None)) and active.casefold() != doc_path.casefold():
                    raise VBAError("The active document changed while resolving paths. Run the command again.")
            if not refs_file and subcommand in ("export", "import"):
                if doc_path.casefold().startswith(("https://", "http://")):
                    raise VBAError(
                        "Office reports a cloud URL for the active document. "
                        "Specify a local references file with --refs-file (-r)."
                    )
                path = Path(doc_path)
                refs_file = str(path.with_name(f"{path.stem}_refs.toml"))
            self.logger.info(f"References command '{subcommand}' on {file_type}: {doc_path}")
            vb_project = self._access_vb_project(app, doc_path) if self.office_app == "access" else None
            manager = ReferenceManager(doc, vb_project=vb_project)
            failed, changed = self._dispatch_refs_subcommand(manager, subcommand, args, doc_path, refs_file)

            # Persist reference changes to disk for mutating subcommands.
            # Must happen here (before finally/_close_refs_doc) because
            # _close_refs_doc uses SaveChanges=False to avoid prompts.
            if changed and doc is not None and self.office_app in ("excel", "word", "powerpoint"):
                try:
                    doc.Save()
                    self.logger.debug(f"Document saved after references '{subcommand}' operation")
                except Exception as save_err:
                    self.logger.warning(f"Could not save document after references '{subcommand}': {save_err}")
                    failed += 1

            # The references that could be processed are saved above; the exit code reports the rest.
            if failed:
                sys.exit(1)

        except VBAReferenceError as e:
            self.logger.error(f"Reference error: {e}")
            sys.exit(1)
        except VBAAccessError as e:
            self.logger.error(str(e))
            self.logger.error(f'Please enable "Trust access to the VBA project object model" in {app_name}.')
            sys.exit(1)
        except VBAError as e:
            self.logger.error(f"VBA error: {e}")
            sys.exit(1)
        except Exception as e:
            self.logger.error(f"Unexpected error: {e}")
            if getattr(args, "verbose", False):
                self.logger.exception("Detailed error information:")
            sys.exit(1)
        finally:
            self._close_refs_doc(opened_doc, doc, app)
            if started_app and (opened_doc or doc is None):
                try:
                    if self.office_app == "access":
                        empty = app.CurrentDb() is None
                    else:
                        collection = {"excel": "Workbooks", "word": "Documents", "powerpoint": "Presentations"}
                        empty = getattr(app, collection[self.office_app]).Count == 0
                    if empty:
                        app.Quit()
                except Exception as exc:
                    self.logger.debug(f"Could not quit {app_name} after references operation: {exc}")

    def _validate_config(self, parser: argparse.ArgumentParser, config: dict) -> None:
        """Validate the types argparse would require, including options for other commands."""
        if not config or all(values == {} for values in config.values()):
            raise ValueError("Empty configuration. Supply options under [general] or [references].")
        for section, values in config.items():
            if not isinstance(values, dict):
                raise ValueError(f"Place {section!r} inside [general] or [references]")
            if section not in (CONFIG_SECTION_GENERAL, CONFIG_SECTION_REFERENCES):
                raise ValueError(f"Unknown configuration table [{section}]. Use [general] or [references].")
        actions = {}

        def collect(current):
            for action in current._actions:
                if isinstance(action, argparse._SubParsersAction):
                    for sub in action.choices.values():
                        collect(sub)
                elif action.option_strings and action.dest not in {
                    "conf",
                    "help",
                    "version",
                    "diagram",
                    "how_it_works",
                }:
                    actions[action.dest] = action

        # One config can serve every app. Excel has all common options plus xlwings.
        collect(parser if self.office_app == "excel" else OfficeVBACLI("excel").create_cli_parser())
        for section in (CONFIG_SECTION_GENERAL, CONFIG_SECTION_REFERENCES):
            values = config.get(section, {})
            for key, value in values.items():
                action = actions.get(key.replace("-", "_"))
                if action is None:
                    raise ValueError(f"Unknown configuration key {key!r} in [{section}]")
                if isinstance(action, argparse._StoreTrueAction):
                    valid = isinstance(value, bool)
                elif action.nargs == "+":
                    valid = isinstance(value, list) and all(isinstance(pattern, str) for pattern in value)
                else:
                    valid = isinstance(value, str) and (action.choices is None or value in action.choices)
                if not valid:
                    raise ValueError(f"Invalid configuration value for [{section}] {key}: {value!r}")

    def _resolve_cli_paths(self, args: argparse.Namespace) -> argparse.Namespace:
        """Resolve paths before logging or mkdir, deferring only the VBA project name."""
        config_path = getattr(args, "conf", None)
        args = resolve_all_placeholders(args, config_path)
        if not getattr(args, "file", None) and args.command in ("edit", "import", "export", "references"):
            if any("{file." in (getattr(args, key, None) or "") for key in ("vba_directory", "logfile", "refs_file")):
                args._active_file = get_active_office_document(self.office_app)
                args = resolve_all_placeholders(args, config_path, args._active_file)
        for key in CONFIG_KEY_PLACEHOLDERS:
            path = getattr(args, key, None) or ""
            if key == CONFIG_KEY_VBA_DIRECTORY and not getattr(args, "xlwings", False):
                path = path.replace(PLACEHOLDER_FILE_VBAPROJECT, "")
            if "{file." in path or "{config.path}" in path:
                raise ValueError(f"Unresolved placeholder in {key}: {path}")
        return args

    def _load_cli_config(self, parser: argparse.ArgumentParser, pre_args: argparse.Namespace) -> Tuple[Any, bool]:
        """Load config file and apply defaults to the parser.

        Returns:
            Tuple of (config, config_load_failed).
        """
        config = None
        config_load_failed = False
        command = getattr(pre_args, "command", None)
        config_path = getattr(pre_args, "conf", None)
        if command in {"edit", "import", "export", "references"} and config_path:
            try:
                config = load_config_file(config_path)
                self._validate_config(parser, config)
            except Exception as e:
                error(f"Error loading configuration file: {e}")
                config_load_failed = True
            else:
                subparser = self._get_subparser(parser, command)
                target_parser = subparser or parser
                if config_defaults := self._get_config_defaults(
                    target_parser, config, references=command == "references"
                ):
                    if command == "references" and pre_args.refs_subcommand not in ("export", "import"):
                        config_defaults.pop("refs_file", None)
                    # Don't let the config file silently set the other side of a mutually
                    # exclusive header pair when the user already specified one on the CLI.
                    if getattr(pre_args, "save_headers", False):
                        config_defaults.pop("in_file_headers", None)
                    if getattr(pre_args, "in_file_headers", False):
                        config_defaults.pop("save_headers", None)
                    for sub in (
                        target_parser,
                        self._get_subparser(target_parser, getattr(pre_args, "refs_subcommand", None)),
                    ):
                        if sub is not None:
                            dests = {
                                a.dest for a in sub._actions if a.option_strings and a.default != argparse.SUPPRESS
                            }
                            sub.set_defaults(**{k: v for k, v in config_defaults.items() if k in dests})
        return config, config_load_failed

    def main(self) -> None:
        """Main entry point for the Office VBA CLI."""
        try:
            # Redirected output uses the ANSI code page on Windows, which has no "✓" or "⚠".
            # Print a replacement character there instead of failing with a UnicodeEncodeError.
            for stream in (sys.stdout, sys.stderr):
                try:
                    stream.reconfigure(errors="replace")
                except Exception:
                    pass

            # Check for --no-color flag BEFORE creating parser
            # This ensures help messages honor the flag
            if "--no-color" in sys.argv or "--no-colour" in sys.argv:
                from vba_edit.console import disable_colors

                disable_colors()

            # Handle easter egg flags first (before argparse validation)
            # This allows them to work without requiring a command
            if "--diagram" in sys.argv or "--how-it-works" in sys.argv:
                from vba_edit.utils import show_workflow_diagram

                show_workflow_diagram()

            parser = self.create_cli_parser()
            pre_args, _ = parser.parse_known_args()
            _, config_load_failed = self._load_cli_config(parser, pre_args)

            # A config file that cannot be read stops the command. Carrying on with the defaults
            # would run it without the file and folder the config names, on whatever document
            # happens to be active. (The reason was printed by _load_cli_config.)
            if config_load_failed:
                error("Nothing was done. Correct the configuration file or run the command without --conf.")
                sys.exit(1)

            # Parser defaults carry configuration values. Parsing again gives
            # explicit options precedence without merging stale defaults back in.
            args = parser.parse_args()
            if hasattr(args, "encoding"):
                validate_encoding(args.encoding)
            args = self._resolve_cli_paths(args)

            # no_color from a config file is only known now (the --no-color flag was handled above)
            if getattr(args, "no_color", False):
                from vba_edit.console import disable_colors

                disable_colors()

            # Set up logging first
            setup_logging(verbose=getattr(args, "verbose", False), logfile=getattr(args, "logfile", None))

            # Create target directories and validate inputs early
            self.validate_paths(args)

            # Run 'check' command (Check if VBA project model is accessible)
            if args.command == "check":
                from vba_edit.utils import check_vba_trust_access

                try:
                    if getattr(args, "subcommand", None) == "all":
                        passed = check_vba_trust_access()  # Check all supported Office applications
                    else:
                        passed = check_vba_trust_access(self.office_app)  # Check specific Office app only
                except Exception as e:
                    self.logger.error(f"Failed to check Trust Access to VBA project object model: {str(e)}")
                    sys.exit(1)
                sys.exit(0 if passed else 1)
            elif args.command == "config-gen":
                from vba_edit.config_gen import config_gen_main

                config_gen_main(app=self.office_app)
                sys.exit(0)
            elif args.command == "references":
                self._handle_references_command(args)
            else:
                self.handle_office_vba_command(args)

        except KeyboardInterrupt:
            self.logger.info("\nOperation interrupted by user")
            sys.exit(130)
        except Exception as e:
            from vba_edit.console import print_exception

            # Use print_exception to properly render Rich markup in exception messages
            print_exception(e)
            sys.exit(1)


def create_office_main(office_app: str):
    """Create a main function for a specific Office application.

    Args:
        office_app: Office application name (excel, word, access, powerpoint)

    Returns:
        Main function for the Office application
    """

    def main():
        cli = OfficeVBACLI(office_app)
        cli.main()

    return main

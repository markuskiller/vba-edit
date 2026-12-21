import datetime
import json
import logging
import os
import re
import shutil
import tempfile
import time
from abc import ABC, abstractmethod
from enum import Enum, auto
from pathlib import Path, PureWindowsPath
from typing import Any, Callable, Dict, Optional, Sequence, Tuple
from urllib.parse import unquote, urlsplit

# Third-party imports
import win32com.client
from watchfiles import Change, watch

from vba_edit.exceptions import (
    DocumentClosedError,
    DocumentNotFoundError,
    PathError,
    RPCError,
    VBAAccessError,
    VBAError,
    VBAExportError,
    VBAExportWarning,
    check_rpc_error,
)

# Updated local imports
from vba_edit.path_utils import (
    get_document_paths,
    resolve_path,
)
from vba_edit.utils import (
    detect_vba_encoding,
    get_vba_error_details,
    get_windows_ansi_codepage,
    is_vba_access_error,
)
from vba_edit import cloud_paths
from vba_edit.console import console
from vba_edit.module_filter import ModuleFilter
from vba_edit.source_io import atomic_bytes, is_reserved_path, write_source_files

from vba_edit.cli_common import (
    get_placeholders_for_config_key,
    CONFIG_KEY_VBA_DIRECTORY,
    PLACEHOLDER_FILE_VBAPROJECT,
)


def _filter_attributes(code: str) -> str:
    """Filter out hidden member-level Attribute lines from the given code.

    Attribute directives are exported for WithEvents fields and other hidden members,
    but are illegal when put in Module code verbatim (via AddFromString).

    These are "hidden member attributes" that:
    - Are legal in exported VBA files (.cls, .bas, .frm)
    - Are illegal when written directly into a VBA module
    - Cause syntax errors if they appear in the VBE after import

    Examples of hidden member attributes that need filtering (note the dot before VB_*):
    - Attribute MyCtrl.VB_VarHelpID = -1 (WithEvents controls)
    - Attribute mField.VB_VarDescription = "..." (member descriptions)
    - Attribute Prop.VB_UserMemId = 0 (default member at field level)

    Module-level attributes (without dots) are preserved:
    - Attribute VB_Name = "MyModule" (module name)
    - Attribute VB_Exposed = True (class exposure)
    - Attribute VB_GlobalNameSpace = False (module global namespace)

    The key difference: hidden member attributes contain a dot (.) before the VB_* name,
    while module-level attributes do not.

    Reference: https://vbaplanet.com/attributes.php
    Issue: https://github.com/markuskiller/vba-edit/issues/16

    Args:
        code: VBA code that may contain illegal hidden member Attribute lines

    Returns:
        Code with hidden member Attribute lines filtered out, module-level attributes preserved
    """
    if not code:
        return code

    lines = code.split("\n")
    filtered_lines = []
    for line in lines:
        # Member attributes like "Attribute MyCtrl.VB_VarHelpID = -1" are dropped,
        # module-level attributes like "Attribute VB_Exposed = False" are kept
        if _is_member_attribute(line):
            continue  # Skip this line (it's a hidden member attribute)
        filtered_lines.append(line)
    return "\n".join(filtered_lines)


def _is_member_attribute(line: str) -> bool:
    """True for a hidden member-level attribute line such as ``Attribute Prop.VB_UserMemId = 0``."""
    stripped = line.strip().lower()
    return stripped.startswith("attribute ") and "." in stripped.split("=")[0]


def _has_member_attributes(code: str) -> bool:
    """True if the code carries member-level attributes, which only VBComponents.Import can apply."""
    return any(_is_member_attribute(line) for line in code.splitlines())


def _normalized_header(header: str) -> str:
    """Header text without blank lines and surrounding whitespace, for comparing two headers."""
    return "\n".join(line.strip() for line in header.splitlines() if line.strip())


"""
The VBA import/export/edit functionality is based on the excellent work done by the xlwings project
(https://github.com/xlwings/xlwings) which is distributed under the BSD 3-Clause License:

Copyright (c) 2014-present, Zoomer Analytics GmbH.
All rights reserved.

Redistribution and use in source and binary forms, with or without
modification, are permitted provided that the following conditions are met:

* Redistributions of source code must retain the above copyright notice, this
  list of conditions and the following disclaimer.

* Redistributions in binary form must reproduce the above copyright notice,
  this list of conditions and the following disclaimer in the documentation
  and/or other materials provided with the distribution.

* Neither the name of the copyright holder nor the names of its
  contributors may be used to endorse or promote products derived from
  this software without specific prior written permission.

This module extends the original xlwings VBA interaction concept to provide a consistent 
interface for interacting with VBA code across different Microsoft Office applications.
"""


# Configure module logger
logger = logging.getLogger(__name__)


def _same_document(first: str | Path, second: str | Path) -> bool:
    """Compare Office paths without relying on the case or separator spelling."""
    return str(first).replace("\\", "/").casefold() == str(second).replace("\\", "/").casefold()


def find_open_document(collection: Any, attribute: str, wanted: str) -> Any:
    """Return the open document whose Name or FullName equals `wanted` (ignoring case), otherwise None.

    `collection` is an application's Workbooks, Documents or Presentations collection, or None.
    A same-named URL cannot establish the identity of a local file. Refuse to
    open it a second time unless an exact local match is found in the collection.
    """
    uncertain_url = False
    mapped = []
    filename = Path(wanted).name
    try:
        if collection is None:
            return None
        for index in range(1, int(collection.Count) + 1):
            document = collection(index)
            value = str(getattr(document, attribute))
            if _same_document(value, wanted):
                return document
            if attribute == "FullName" and value.lower().startswith(("https://", "http://")):
                local = cloud_paths.local_cloud_file(value)
                if local is not None:
                    if _same_document(local, wanted):
                        mapped.append(document)
                    continue
                url_name = Path(unquote(urlsplit(value).path)).name
                if _same_document(url_name, filename) or _same_document(getattr(document, "Name", ""), filename):
                    uncertain_url = True
    except Exception as e:
        logger.debug(f"Could not look for an open document: {e}")
    if len(mapped) == 1:
        return mapped[0]
    if uncertain_url or mapped:
        raise VBAError(
            f"Office reports a URL for an open document named '{filename}'. "
            "Its local path cannot be verified. Save and close it, then run the command "
            "again with --file and the local path."
        )
    return None


def open_refused_message(collection: Any, app_name: str, document_type: str, doc_path: Path) -> str:
    """Explain why an application returned no document instead of opening `doc_path`.

    Excel does that, without an error, when another workbook with the same file name is open.
    """
    other = find_open_document(collection, "Name", Path(doc_path).name)
    if other is not None:
        return (
            f"{app_name} already has a {document_type} named '{other.Name}' open ({other.FullName}) "
            f"and cannot open a second one with the same name. Close it and run the command again."
        )
    return f"{app_name} did not open the {document_type}."


# Office app configuration
# Primary macro-enabled extensions (used in examples/docs)
OFFICE_MACRO_EXTENSIONS: Dict[str, str] = {
    "word": ".docm",
    "excel": ".xlsm",
    "access": ".accdb",
    "powerpoint": ".pptm",
    # Potential future support
    # "outlook": ".otm",
    # "project": ".mpp",
    # "visio": ".vsdm",
}

# All file extensions that can contain VBA macros (for file type detection)
# Maps file extension to Office application type
ALL_VBA_EXTENSIONS: Dict[str, str] = {
    # Word formats
    ".docm": "word",  # Word macro-enabled document (2007+)
    ".doc": "word",  # Word 97-2003 document (legacy, supports macros)
    ".dotm": "word",  # Word macro-enabled template (2007+)
    ".dot": "word",  # Word 97-2003 template (legacy, supports macros)
    # Excel formats
    ".xlsm": "excel",  # Excel macro-enabled workbook (2007+)
    ".xlsb": "excel",  # Excel binary workbook (2007+, supports macros)
    ".xls": "excel",  # Excel 97-2003 workbook (legacy, supports macros)
    ".xltm": "excel",  # Excel macro-enabled template (2007+)
    ".xlt": "excel",  # Excel 97-2003 template (legacy, supports macros)
    ".xlam": "excel",  # Excel add-in (macro-enabled)
    ".xla": "excel",  # Excel 97-2003 add-in (legacy, supports macros)
    # PowerPoint formats
    ".pptm": "powerpoint",  # PowerPoint macro-enabled presentation (2007+)
    ".ppt": "powerpoint",  # PowerPoint 97-2003 presentation (legacy, supports macros)
    ".potm": "powerpoint",  # PowerPoint macro-enabled template (2007+)
    ".pot": "powerpoint",  # PowerPoint 97-2003 template (legacy, supports macros)
    ".ppam": "powerpoint",  # PowerPoint add-in (macro-enabled)
    ".ppa": "powerpoint",  # PowerPoint 97-2003 add-in (legacy, supports macros)
    # Access formats
    ".accdb": "access",  # Access database (2007+)
    ".mdb": "access",  # Access 97-2003 database (legacy)
    ".accde": "access",  # Access execute-only database (compiled)
    ".mde": "access",  # Access 97-2003 execute-only database (legacy, compiled)
}

# Command-line entry points for different Office applications
OFFICE_CLI_NAMES = {app: f"{app}-vba" for app in OFFICE_MACRO_EXTENSIONS}

# Regex pattern for Rubberduck @Folder annotations
RUBBERDUCK_FOLDER_PATTERN = re.compile(r"'\s*@folder\s*(?:\(\s*)?[\"']([^\"']+)[\"']\s*(?:\))?\s*$", re.IGNORECASE)

# Currently supported apps in vba-edit
# "access" is only partially supported at this stage and will be included
# in list as soon as tests are adapted to handle it
SUPPORTED_APPS = [
    "word",
    "excel",
    "powerpoint",
    "access",
]


class VBADocumentNames:
    """Document module names across different languages."""

    # Excel document module names
    EXCEL_WORKBOOK_NAMES = {
        "ThisWorkbook",  # English
        "DieseArbeitsmappe",  # German
        "CeClasseur",  # French
        "EstaLista",  # Spanish/Portuguese (unverified)
        "QuestoFoglio",  # Italian
        "このブック",  # Japanese
        "本工作簿",  # Chinese Simplified
        "本活頁簿",  # Chinese Traditional
        "이통합문서",  # Korean
        "ЭтаКнига",  # Russian
    }

    # Excel worksheet module prefixes
    EXCEL_SHEET_PREFIXES = {
        "Sheet",  # English
        "Tabelle",  # German
        "Feuil",  # French
        "Hoja",  # Spanish
        "Foglio",  # Italian
        "Planilha",  # Portuguese
        "シート",  # Japanese
        "工作表",  # Chinese Simplified/Traditional
        "시트",  # Korean
        "Лист",  # Russian
    }

    # Word document module names
    WORD_DOCUMENT_NAMES = {
        "ThisDocument",  # English
        "DiesesDokument",  # German
        "CeDocument",  # French
        "EsteDocumento",  # Spanish/Portuguese
        "QuestoDocumento",  # Italian
        "この文書",  # Japanese
        "本文檔",  # Chinese Traditional
        "本文档",  # Chinese Simplified
        "이문서",  # Korean
        "ЭтотДокумент",  # Russian
    }

    # PowerPoint slide module prefixes
    POWERPOINT_SLIDE_PREFIXES = {
        "Slide",  # English/Portuguese
        "Folie",  # German
        "Diapo",  # French
        "Diapositiva",  # Spanish/Italian
        "スライド",  # Japanese
        "投影片",  # Chinese Traditional
        "幻灯片",  # Chinese Simplified
        "슬라이드",  # Korean
        "Слайд",  # Russian
    }

    # Access form and report module prefixes. Unlike the names above, these are not
    # localized: a German Access calls the modules of "Formular1" and "Bericht1"
    # Form_Formular1 and Report_Bericht1 (checked with Access 16, UI language 1031).
    ACCESS_FORM_PREFIXES = {"Form"}
    ACCESS_REPORT_PREFIXES = {"Report"}

    @classmethod
    def is_access_object_module(cls, name: str) -> bool:
        """Check if a name looks like the code module of an Access form or report.

        Access also accepts these names for ordinary modules, so the name alone
        does not prove it.
        """
        return any(name.startswith(prefix + "_") for prefix in cls.ACCESS_FORM_PREFIXES | cls.ACCESS_REPORT_PREFIXES)

    @classmethod
    def is_document_module(cls, name: str, app_name: Optional[str] = None) -> bool:
        """Check if a name matches any known document module name.

        Args:
            name: Module name
            app_name: Office application the module belongs to ("Excel", "Word",
                "PowerPoint" or "Access"). Sheet and slide names only count in
                their own application, form and report names only in Access.
                Without it, sheet and slide names count everywhere and Access
                names are not considered, as before detection became
                application-aware.
        """
        # Handle standard document modules (Excel/Word)
        if name in cls.EXCEL_WORKBOOK_NAMES or name in cls.WORD_DOCUMENT_NAMES:
            return True

        # Handle Excel sheets
        if app_name in (None, "Excel") and any(
            name.startswith(prefix) and name[len(prefix) :].isdigit() for prefix in cls.EXCEL_SHEET_PREFIXES
        ):
            return True

        # Handle Access forms and reports
        if app_name == "Access" and cls.is_access_object_module(name):
            return True

        # Handle PowerPoint slides
        return app_name in (None, "PowerPoint") and any(
            name.startswith(prefix) and name[len(prefix) :].isdigit() for prefix in cls.POWERPOINT_SLIDE_PREFIXES
        )


# VBA type definitions and constants
class VBAModuleType(Enum):
    """VBA module types"""

    DOCUMENT = auto()  # ThisWorkbook/ThisDocument modules
    CLASS = auto()  # Regular class modules
    STANDARD = auto()  # Standard modules (.bas)
    FORM = auto()  # UserForm modules


class VBATypes:
    """Constants for VBA component types"""

    VBEXT_CT_DOCUMENT = 100  # Document module type
    VBEXT_CT_MSFORM = 3  # UserForm type
    VBEXT_CT_STDMODULE = 1  # Standard module type
    VBEXT_CT_CLASSMODULE = 2  # Class module type

    # Application specific constants
    XL_WORKSHEET = -4167  # xlWorksheet type for Excel

    # Map module types to file extensions and metadata
    TYPE_TO_EXT = {
        VBEXT_CT_STDMODULE: ".bas",  # Standard Module
        VBEXT_CT_CLASSMODULE: ".cls",  # Class Module
        VBEXT_CT_MSFORM: ".frm",  # MSForm
        VBEXT_CT_DOCUMENT: ".cls",  # Document Module
    }

    TYPE_INFO = {
        VBEXT_CT_STDMODULE: {
            "type_name": "Standard Module",
            "extension": ".bas",
            "cls_header": False,
        },
        VBEXT_CT_CLASSMODULE: {
            "type_name": "Class Module",
            "extension": ".cls",
            "cls_header": True,
        },
        VBEXT_CT_MSFORM: {
            "type_name": "UserForm",
            "extension": ".frm",
            "cls_header": True,
        },
        VBEXT_CT_DOCUMENT: {
            "type_name": "Document Module",
            "extension": ".cls",
            "cls_header": True,
        },
    }


class VBAComponentHandler:
    """Handles VBA component operations independent of Office application type.

    This class provides core functionality for managing VBA components, including
    analyzing module types, handling headers, and preparing content for import/export
    operations. It serves as a utility class for the main Office-specific handlers.
    """

    def __init__(self, use_rubberduck_folders: bool = False, app_name: Optional[str] = None):
        """Initialize the component handler.

        Args:
            use_rubberduck_folders: Whether to process Rubberduck folder annotations
            app_name: The name of the Office application; without it, document
                module names are matched for every application except Access
        """
        self.use_rubberduck_folders = use_rubberduck_folders
        self.app_name = app_name

    def get_component_info(self, component: Any) -> Dict[str, Any]:
        """Get detailed information about a VBA component.

        Analyzes a VBA component and returns metadata including its type,
        line count, and appropriate file extension.

        Args:
            component: A VBA component object from any Office application

        Returns:
            Dict containing component metadata with the following keys:
                - name: Component name
                - type: VBA type code
                - type_name: Human-readable type name
                - extension: Appropriate file extension
                - code_lines: Number of lines of code
                - has_cls_header: Whether component requires a class header

        Raises:
            VBAError: If component information cannot be retrieved
        """
        try:
            # Get code line count safely
            code_lines = component.CodeModule.CountOfLines if hasattr(component, "CodeModule") else 0

            # Get type info or use defaults for unknown types
            type_data = VBATypes.TYPE_INFO.get(
                component.Type, {"type_name": "Unknown", "extension": ".txt", "cls_header": False}
            )

            return {
                "name": component.Name,
                "type": component.Type,
                "type_name": type_data["type_name"],
                "extension": type_data["extension"],
                "code_lines": code_lines,
                "has_cls_header": type_data["cls_header"],
            }
        except Exception as e:
            logger.error(f"Failed to get component info for {component.Name}: {str(e)}")
            raise VBAError(f"Failed to analyze component {component.Name}") from e

    def determine_cls_type(self, header: str) -> VBAModuleType:
        """Determine if a .cls file is a document module or regular class module.

        Analyzes the VBA component header to determine its exact type based on
        the presence and values of specific attributes.

        Args:
            header: Content of the VBA component header

        Returns:
            VBAModuleType.DOCUMENT or VBAModuleType.CLASS based on header analysis
        """
        # Extract key attributes
        predeclared = re.search(r"Attribute VB_PredeclaredId = (\w+)", header)
        exposed = re.search(r"Attribute VB_Exposed = (\w+)", header)

        # Document modules have both attributes set to True
        if predeclared and exposed and predeclared[1].lower() == "true" and exposed[1].lower() == "true":
            return VBAModuleType.DOCUMENT

        return VBAModuleType.CLASS

    def get_module_type(
        self,
        file_path: Path,
        in_file_headers: bool = False,
        encoding: str = "utf-8",
        header_encoding: Optional[str] = None,
    ) -> VBAModuleType:
        """Determine VBA module type from file extension and content.

        Args:
            file_path: Path to the VBA module file
            in_file_headers: Whether headers are embedded in files
            encoding: Character encoding for reading files
            header_encoding: Encoding of the separate .header file, if it differs

        Returns:
            Appropriate VBAModuleType

        Raises:
            ValueError: If file extension is unknown
        """
        suffix = file_path.suffix.lower()
        name = file_path.stem

        # Check if it's a known document module name in any language
        if VBADocumentNames.is_document_module(name, self.app_name):
            # Access form and report modules are class files; Form_Utils.bas is a standard module.
            is_access_name = self.app_name == "Access" and VBADocumentNames.is_access_object_module(name)
            if suffix == ".cls" or not is_access_name:
                return VBAModuleType.DOCUMENT

        if suffix == ".bas":
            return VBAModuleType.STANDARD
        elif suffix == ".frm":
            return VBAModuleType.FORM
        elif suffix == ".cls":
            # For .cls files, check the header if available
            if in_file_headers:
                # When using in-file headers, check the file content directly
                try:
                    with open(file_path, "r", encoding=encoding) as f:
                        content = f.read()
                    header, _ = self.split_vba_content(content)
                    if header:
                        return self.determine_cls_type(header)
                except Exception:
                    logger.debug(f"Could not read content from {file_path}, treating as regular class module")
            # Use separate header file (also when the file was expected to carry its own header but does not)
            header_file = file_path.with_suffix(".header")
            if header_file.exists():
                with open(header_file, "r", encoding=header_encoding or encoding) as f:
                    return self.determine_cls_type(f.read())

            logger.debug(f"No header file found for {file_path}, treating as regular class module")
            return VBAModuleType.CLASS

        raise ValueError(f"Unknown file extension: {suffix}")

    @staticmethod
    def _without_bom(text: str) -> str:
        return text.removeprefix("\ufeff").removeprefix("\u00ef\u00bb\u00bf")

    @staticmethod
    def _preamble_line(text: str) -> bool:
        line = text.strip()
        return not line or line.startswith("'") or bool(re.match(r"rem(?:\s|$)", line, re.IGNORECASE))

    def split_vba_content(self, content: str) -> Tuple[str, str]:
        """Split VBA content into header and code sections.

        Args:
            content: Complete VBA component content

        Returns:
            Tuple of (header, code)

        Note:
            Headers include VERSION, BEGIN/END blocks, and module-level Attribute VB_ lines.
            Only module-level attributes (VB_Name, VB_GlobalNameSpace, VB_Creatable,
            VB_PredeclaredId, VB_Exposed) are considered part of the header.
            Procedure-level attributes are considered part of the code.
        """
        content = self._without_bom(content)
        if not content.strip():
            return "", ""

        lines = content.splitlines()
        # A licence comment before the exported header belongs in the VBA body.
        # Stop at the first code line so a later enum member cannot start a header.
        start = 0
        while start < len(lines):
            if not self._preamble_line(lines[start]):
                break
            start += 1

        end = start
        depth = 0
        for line in lines[start:]:
            stripped = line.strip().upper()
            if stripped == "BEGIN" or stripped.startswith("BEGIN "):
                depth += 1
            elif depth:
                if stripped == "END":
                    depth -= 1
            elif not (re.match(r"VERSION\s+\d", stripped) or stripped.startswith("ATTRIBUTE VB_")):
                break
            end += 1

        if end == start:
            return "", content

        header = "\n".join(lines[start:end])
        code = "\n".join(lines[:start] + lines[end:])
        return header.strip(), code.strip("\n")

    def has_inline_headers(self, file_path: Path, encoding: str = "utf-8") -> bool:
        """Use the same preamble and header rules for detection and import."""
        try:
            with file_path.open(encoding=encoding) as source:
                for i, line in enumerate(source):
                    if i == 0:
                        line = self._without_bom(line)
                    if not self._preamble_line(line):
                        header, _ = self.split_vba_content(line)
                        return bool(header)
            return False
        except Exception as e:
            logger.debug(f"Error checking for inline headers in {file_path}: {e}", exc_info=True)
            return False

    def create_minimal_header(self, name: str, module_type: VBAModuleType) -> str:
        """Create a minimal header for a VBA component.

        Args:
            name: Name of the VBA component
            module_type: Type of the VBA module

        Returns:
            Minimal valid header for the component type
        """
        if module_type == VBAModuleType.CLASS:
            # Class modules need the class declaration and standard attributes
            header = [
                "VERSION 1.0 CLASS",
                "BEGIN",
                "  MultiUse = -1  'True",
                "END",
                f'Attribute VB_Name = "{name}"',
                "Attribute VB_GlobalNameSpace = False",
                "Attribute VB_Creatable = False",
                "Attribute VB_PredeclaredId = False",
                "Attribute VB_Exposed = False",
            ]
        elif module_type == VBAModuleType.FORM:
            # UserForm requires specific form structure and GUID
            # {C62A69F0-16DC-11CE-9E98-00AA00574A4F} is the standard UserForm GUID
            header = [
                "VERSION 5.00",
                "Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} " + name,
                f'   Caption         =   "{name}"',
                "   ClientHeight    =   3000",
                "   ClientLeft      =   100",
                "   ClientTop       =   400",
                "   ClientWidth     =   4000",
                f'   OleObjectBlob   =   "{name}.frx":0000',
                "   StartUpPosition =   1  'CenterOwner",
                "End",
                f'Attribute VB_Name = "{name}"',
                "Attribute VB_GlobalNameSpace = False",
                "Attribute VB_Creatable = False",
                "Attribute VB_PredeclaredId = True",
                "Attribute VB_Exposed = False",
            ]
            logger.info(
                f"Created minimal header for UserForm: {name} \n"
                "Consider using the command-line option --save-headers "
                "in order not to lose previously specified form structure and GUID."
            )
        else:
            # Standard modules only need the name
            header = [f'Attribute VB_Name = "{name}"']

        return "\n".join(header)

    def prepare_import_content(
        self, name: str, module_type: VBAModuleType, header: str, code: str, in_file_headers: bool = False
    ) -> str:
        """Prepare content for VBA component import.

        Args:
            name: Name of the VBA component
            module_type: Type of the VBA module
            header: Header content (may be empty)
            code: Code content
            in_file_headers: Whether headers are embedded in files

        Returns:
            Properly formatted content for import
        """
        if in_file_headers:
            # When in_file_headers is True, return only the code part for AddFromString
            # The header handling will be done differently (via COM properties, not AddFromString)
            return code
        if not header and module_type == VBAModuleType.STANDARD:
            header = self.create_minimal_header(name, module_type)

        return f"{header}\n{code}\n" if header else f"{code}\n"

    def validate_component_header(self, header: str, expected_type: VBAModuleType) -> bool:
        """Validate that a component's header matches its expected type.

        Args:
            header: Header content to validate
            expected_type: Expected module type

        Returns:
            True if header is valid for the expected type
        """
        if not header:
            return expected_type == VBAModuleType.STANDARD

        actual_type = self.determine_cls_type(header)

        if expected_type == VBAModuleType.DOCUMENT:
            return actual_type == VBAModuleType.DOCUMENT

        return True  # Other types are less strict about headers

    def get_rubberduck_folder(self, code: str, *, root: Path | None = None) -> Tuple[str, str]:
        """Find Rubberduck @Folder in VBA code.

        Supports various Rubberduck annotation syntaxes:
        - '@Folder "MyFolder"
        - '@Folder("MyFolder")
        - '@folder "My.Nested.Folder"
        - Case insensitive matching

        Only scans leading comment lines, stopping at the first non-comment/non-whitespace line,
        or after finding the first folder annotation, just as RubberDuckVBA does.
        Returns the folder path and the original code (unmodified).

        Args:
            code: VBA code content
            root: When exporting, also check that the folder resolves inside this directory.

        Returns:
            Tuple of (folder_path, code)
        """
        if not self.use_rubberduck_folders:
            return "", code

        lines = code.splitlines()
        folder_path = ""

        for line in lines:
            stripped = line.strip()
            if not stripped or stripped.startswith("'"):
                if match := RUBBERDUCK_FOLDER_PATTERN.match(stripped):
                    # Reject anchors before resolving anything (especially UNC paths).
                    # Check ".." before converting Rubberduck's dot notation to separators.
                    annotation = match.group(1)
                    folder_path = annotation.replace(".", os.sep)
                    if (
                        ".." in annotation
                        or ":" in annotation
                        or PureWindowsPath(folder_path).anchor
                        or is_reserved_path(folder_path)
                    ):
                        raise VBAError(f"Unsafe @Folder annotation: {annotation}")
                    if root is not None and not (root / folder_path).resolve().is_relative_to(root.resolve()):
                        raise VBAError(f"@Folder resolves outside the VBA directory: {annotation}")
                    # Found the folder annotation, no need to continue
                    break
                continue
            # Stop at first non-comment/non-whitespace line
            break

        # Return the folder path and the original code
        return folder_path, code

    def add_rubberduck_folder(self, code: str, folder_path: str) -> str:
        """Add Rubberduck @Folder annotation to VBA code.

        If a @Folder annotation already exists, it will be updated with the new path.
        If no annotation exists, a new one will be added.

        Args:
            code: VBA code content
            folder_path: Folder path to add

        Returns:
            Code with @Folder annotation added or updated
        """
        if not self.use_rubberduck_folders or not folder_path:
            return code

        # Convert filesystem path to Rubberduck notation
        rubberduck_path = folder_path.replace(os.sep, ".")
        folder_annotation = f'\'@Folder("{rubberduck_path}")'

        lines = code.splitlines()

        # Find insertion point (after attributes, before actual code) and check for existing @Folder annotations
        insert_index = 0
        existing_folder_line = -1

        for i, line in enumerate(lines):
            stripped = line.strip()

            # Skip empty lines at the beginning
            if not stripped:
                continue

            # Check if we're still in attributes section
            if stripped.startswith("Attribute ") or stripped.startswith("VERSION ") or stripped.startswith("BEGIN"):
                insert_index = i + 1
                continue

            # Check for existing @Folder annotation
            if RUBBERDUCK_FOLDER_PATTERN.match(stripped):
                existing_folder_line = i
                continue

            # This is where we want to insert if no existing annotation
            if existing_folder_line == -1:
                insert_index = i
            break

        # Update existing annotation or add new one
        if existing_folder_line >= 0:
            # Replace existing annotation
            lines[existing_folder_line] = folder_annotation
        else:
            # Insert new annotation
            lines.insert(insert_index, folder_annotation)

        return "\n".join(lines)

    def get_folder_from_file_path(self, file_path: Path, vba_base_dir: Path) -> str:
        """Extract folder path from file system location.

        Args:
            file_path: Path to the VBA file
            vba_base_dir: Base VBA directory

        Returns:
            Relative folder path
        """
        if not self.use_rubberduck_folders:
            return ""

        try:
            relative_path = file_path.relative_to(vba_base_dir)
            folder_path = str(relative_path.parent)

            # Return empty string for root directory
            return "" if folder_path == "." else folder_path
        except ValueError:
            # File is not under vba_base_dir
            return ""


class OfficeVBAHandler(ABC):
    """Abstract base class for handling VBA operations across Office applications.

    This class provides the foundation for application-specific VBA handlers,
    implementing common functionality while requiring specific implementations
    for application-dependent operations.

    Args:
        doc_path: Path to the Office document
        vba_dir: Directory for VBA files (defaults to current directory)
        encoding: Character encoding for VBA files (default: cp1252)
        verbose: Enable verbose logging (default: False)
        save_headers: Save VBA headers to separate .header files (default: False)
        use_rubberduck_folders: Organize by RubberduckVBA @Folder annotations (default: False)
        in_file_headers: Embed headers in code files instead of separate files (default: False)
        open_folder: Open VBA directory after export (default: False)

    Attributes:
        app: Office application COM object
        doc: Office document COM object
        component_handler: Utility handler for VBA components
    """

    def __init__(
        self,
        doc_path: str,
        vba_dir: Optional[str] = None,
        encoding: str = "cp1252",
        verbose: bool = False,
        save_headers: bool = False,
        use_rubberduck_folders: bool = False,
        open_folder: bool = False,
        in_file_headers: bool = False,
        skip_empty: bool = False,
        include: Optional[Sequence[str]] = None,
        exclude: Optional[Sequence[str]] = None,
    ):
        """Initialize the VBA handler."""
        try:
            # Let DocumentNotFoundError propagate as is - it's more fundamental than VBA errors
            self.doc_path, self.vba_dir = get_document_paths(
                doc_path, None, vba_dir, get_placeholders_for_config_key(CONFIG_KEY_VBA_DIRECTORY)
            )
            # Encoding of the source files in the VBA directory; None means "detect it for each file".
            self.encoding = encoding
            # Encoding of the files the VBA editor itself reads and writes (VBComponent.Export,
            # VBComponents.Import): always the Windows ANSI code page, whatever the source files use.
            self.office_encoding = get_windows_ansi_codepage() or "cp1252"
            self._failed_exports: list[str] = []
            self.verbose = verbose
            self.save_headers = save_headers
            self.use_rubberduck_folders = use_rubberduck_folders
            self.open_folder = open_folder
            self.in_file_headers = in_file_headers
            self.skip_empty = skip_empty
            self.module_filter = ModuleFilter(include, exclude)
            self.app = None
            self.doc = None
            # Set while attaching: was the application running, was the document open, before vba-edit came?
            self._app_was_running = False
            self._document_was_open = False
            self._checked_cloud_folder = False
            self._attached_full_name: str | None = None
            self.component_handler = VBAComponentHandler(use_rubberduck_folders, app_name=self.app_name)

            # Configure logging
            log_level = logging.DEBUG if verbose else logging.INFO
            logger.setLevel(log_level)

            logger.debug(f"Initialized {self.__class__.__name__} with document: {doc_path}")
            logger.debug(f"VBA directory: {self.vba_dir}")
            logger.debug(f"Source file encoding: {encoding or 'detected per file'}")
            logger.debug(f"VBA editor encoding: {self.office_encoding}")
            logger.debug(f"Save headers: {save_headers}")
            logger.debug(f"In-file headers: {in_file_headers}")
            logger.debug(f"Rubberduck folders: {use_rubberduck_folders}")
            logger.debug(f"Open folder after export: {open_folder}")
            logger.debug(f"Skip empty modules: {skip_empty}")
            if self.module_filter.active:
                logger.debug(f"Module filter: {self.module_filter.describe()}")

        except DocumentNotFoundError:
            raise  # Let it propagate
        except Exception as e:
            raise VBAError(f"Failed to initialize VBA handler: {str(e)}") from e

    @property
    @abstractmethod
    def app_name(self) -> str:
        """Name of the Office application."""
        pass

    @property
    @abstractmethod
    def app_progid(self) -> str:
        """ProgID for COM automation."""
        pass

    @property
    def document_type(self) -> str:
        """Get the document type string for error messages."""
        return "workbook" if self.app_name == "Excel" else "document"

    def _file_encoding(self, path: Path) -> str:
        """Encoding of a source file: the one given with --encoding, or detected for this file.

        With --detect-encoding an existing file keeps the encoding it has; a file that does
        not exist yet (or is empty) gets the Windows code page, like every file by default.
        """
        if self.encoding:
            return self.encoding
        try:
            if Path(path).stat().st_size:
                detected, _confidence = detect_vba_encoding(str(path))
                # "utf-16" reads the byte order mark instead of leaving it in the text
                return "utf-16" if detected.startswith("utf-16") else detected
        except Exception as e:
            logger.debug(f"Could not detect the encoding of {path}: {e}")
        return self.office_encoding

    def _read_source_file(self, path: Path, errors: str = "strict") -> str:
        """Read a file from the VBA directory in its own encoding."""
        with open(path, "r", encoding=self._file_encoding(path), errors=errors) as f:
            return f.read()

    def _write_source_file(self, path: Path, text: str, *, header: str = "") -> str:
        """Write code and an optional separate header. Return the code file's encoding."""
        encoding = self._file_encoding(path)
        files = []
        if header:
            header_path = path.with_suffix(".header")
            files.append((header_path, header + "\n", self._file_encoding(header_path)))
        files.append((path, text, encoding))
        write_source_files(*files)
        return encoding

    def _check_office_encoding(self, name: str, text: str) -> None:
        """Refuse text that cannot be written for VBComponents.Import, before anything is changed."""
        try:
            text.encode(self.office_encoding)
        except UnicodeEncodeError as e:
            raise VBAError(
                f"{name} contains a character the VBA editor cannot store in its code page "
                f"({self.office_encoding}): {text[e.start : e.end]!r}"
            ) from e

    def _write_office_file(self, path: Path, text: str) -> None:
        """Write a file for VBComponents.Import, which reads the Windows code page only."""
        self._check_office_encoding(path.stem, text)
        with open(path, "w", encoding=self.office_encoding) as f:
            f.write(text)

    def _vbe_reads_file_as(self, path: Path, content: str) -> bool:
        """True if the VBA editor, importing ``path`` as it is, would get exactly ``content``."""
        try:
            as_office = Path(path).read_bytes().decode(self.office_encoding)
        except (OSError, UnicodeError):
            return False
        return as_office.replace("\r\n", "\n").strip() == content.replace("\r\n", "\n").strip()

    def _resolve_vbaproject_placeholder(self, vba_project_name: str) -> None:
        """Resolve {vbaproject} placeholder in vba_dir after VBA project name is known."""
        vba_dir_str = str(self.vba_dir)
        if PLACEHOLDER_FILE_VBAPROJECT in vba_dir_str:
            resolved_path = vba_dir_str.replace(PLACEHOLDER_FILE_VBAPROJECT, vba_project_name)
            self.vba_dir = Path(resolved_path)
            logger.debug(f"Resolved {PLACEHOLDER_FILE_VBAPROJECT} placeholder in vba_dir: {self.vba_dir}")

    def get_vba_project(self) -> Any:
        """Get VBA project based on application type."""
        logger.debug("Getting VBA project...")
        try:
            if self.app_name == "Access":
                vba_project = self.app.VBE.ActiveVBProject
            else:
                try:
                    vba_project = self.doc.VBProject
                except Exception as e:
                    if is_vba_access_error(e):
                        details = get_vba_error_details(e)

                        # Available details:
                        # details['hresult']
                        # details['message']
                        # details['source']
                        # details['description']
                        # details['scode']

                        raise VBAAccessError(
                            f"Cannot access VBA project in {details['source']}. "
                            f"Error: {details['description']}\n"
                            f"Please ensure 'Trust access to the VBA project object model' "
                            f"is enabled in Trust Center Settings."
                        ) from e
                    raise

            if vba_project is None:
                raise VBAAccessError(
                    f"Cannot access VBA project in {self.app_name}. "
                    "Please ensure 'Trust access to the VBA project object model' "
                    "is enabled in Trust Center Settings."
                )

            logger.debug("VBA project accessed successfully")
            self._resolve_vbaproject_placeholder(vba_project.Name)
            if not self._checked_cloud_folder:
                self._checked_cloud_folder = True
                cloud_paths.warn_if_cloud_folder(self.vba_dir)
            return vba_project

        except Exception as e:
            if check_rpc_error(e):
                raise RPCError(self.app_name) from e

            if isinstance(e, VBAAccessError):
                raise

            logger.error(f"Failed to access VBA project: {str(e)}")
            raise VBAError(f"Failed to access VBA project in {self.app_name}: {str(e)}") from e

    @abstractmethod
    def get_document_module_name(self) -> str:
        """Get the name of the document module (e.g., ThisDocument, ThisWorkbook)."""
        pass

    def is_document_open(self) -> bool:
        """Check if the document is still open and accessible."""
        try:
            if self.doc is None:
                return False

            # Try to access document name
            name = self.doc.Name
            if callable(name):  # Handle Mock case in tests
                name = name()

            # Office can report a URL or mapped drive after opening a local file.
            expected = getattr(self, "_attached_full_name", None) or self.doc_path
            return _same_document(self.doc.FullName, expected)

        except Exception as e:
            if check_rpc_error(e):
                raise RPCError(self.app_name) from e
            raise DocumentClosedError(self.document_type) from e

    def initialize_app(self) -> None:
        """Initialize the Office application."""
        try:
            if self.app is None:
                logger.debug(f"Initializing {self.app_name} application")
                self.app = win32com.client.Dispatch(self.app_progid)
                # Dispatch attaches to a running instance when there is one. A freshly started
                # automation instance is invisible, the user's own instance is visible.
                visible = self.app.Visible
                # PowerPoint returns MsoTriState (msoTrue = -1).
                self._app_was_running = bool(visible) if self.app_name == "PowerPoint" else visible is True
                if self.app_name != "Access":
                    self.app.Visible = True
        except Exception as e:
            error_msg = f"Failed to initialize {self.app_name} application"
            logger.error(f"{error_msg}: {str(e)}")
            raise VBAError(error_msg) from e

    def _check_form_safety(self, vba_dir: Path, components: Sequence[Any]) -> None:
        """Fail before overwriting files if existing or selected UserForms would lose their headers."""
        if self.save_headers or self.in_file_headers:
            return
        forms = {path.stem for path in self._find_vba_files("*.frm", vba_dir)}
        for component in components:
            if component.Type != VBATypes.VBEXT_CT_MSFORM:
                continue
            info = self.component_handler.get_component_info(component)
            if self.skip_empty and info["code_lines"] == 0:
                continue
            if self._component_passes_filter(component, info):
                forms.add(info["name"])
        if forms:
            raise VBAError(
                f"Found UserForm files ({', '.join(sorted(forms))}). UserForms require their full header information. "
                "Please re-run the command with --in-file-headers or --save-headers to preserve form settings."
            )

    def _check_file_extension_mismatch(self) -> None:
        """Check if the file extension matches the Office application type.

        Raises:
            VBAError: If the file extension doesn't match the expected type for this application.
        """
        file_ext = self.doc_path.suffix.lower()

        # Check if this extension belongs to a different Office app
        # Use ALL_VBA_EXTENSIONS for comprehensive coverage (includes legacy formats)
        if file_ext in ALL_VBA_EXTENSIONS:
            correct_app = ALL_VBA_EXTENSIONS[file_ext]

            # Only raise error if it's a mismatch (not the current app)
            if correct_app != self.app_name.lower():
                correct_cli = OFFICE_CLI_NAMES[correct_app]
                current_cli = OFFICE_CLI_NAMES[self.app_name.lower()]

                # Use proper article (a/an) based on first letter
                article = "an" if correct_app[0].lower() in "aeiou" else "a"

                # Build colorized error message using Rich markup
                error_lines = [
                    "",
                    f"File extension mismatch: '[option]{file_ext}[/option]' files cannot be opened with {self.app_name}.",
                    f"The file '[path]{self.doc_path.name}[/path]' appears to be {article} [tech]{correct_app.capitalize()}[/tech] file.",
                    "",
                    "Please use the correct entry point:",
                    f"  [error]✗[/error] Current:  [dim]{current_cli}.exe[/dim]",
                    f"  [success]✓[/success] Correct:  [command]{correct_cli}.exe[/command]",
                    "",
                    "Example:",
                    f'  [command]{correct_cli}.exe[/command] export -f [path]"{self.doc_path.name}"[/path] --vba-directory src',
                ]

                # Render the colorized message to a string
                with console.capture() as capture:
                    for line in error_lines:
                        console.print(line, highlight=False)

                raise VBAError(capture.get())

    def open_document(self) -> None:
        """Open the Office document."""
        try:
            if self.doc is None:
                # Check for file extension mismatch before attempting to open
                self._check_file_extension_mismatch()

                self.initialize_app()
                already_open = self._already_open_document()
                if already_open is not None:
                    logger.debug(f"Document is already open, attaching: {self.doc_path}")
                    self.doc = already_open
                    self._document_was_open = True
                else:
                    logger.debug(f"Opening document: {self.doc_path}")
                    self._document_was_open = False
                    self.doc = self._open_document_impl()
                    if self.doc is None:
                        raise VBAError(self._open_refused_message())
                if self.app_name != "Access":
                    self._attached_full_name = self.doc.FullName
        except Exception as e:
            error_msg = f"Failed to open document: {self.doc_path}"
            logger.error(f"{error_msg}: {str(e)}")
            if isinstance(e, VBAError):
                raise
            raise VBAError(error_msg) from e

    def _open_refused_message(self) -> str:
        """Explain why the application returned no document instead of opening it."""
        return open_refused_message(self._open_documents(), self.app_name, self.document_type, self.doc_path)

    @abstractmethod
    def _open_document_impl(self) -> Any:
        """Implementation-specific document opening logic."""
        pass

    def _open_documents(self) -> Any:
        """The application's collection of open documents, or None if it has no such collection."""
        collections = {"Excel": "Workbooks", "Word": "Documents", "PowerPoint": "Presentations"}
        attribute = collections.get(self.app_name)
        return getattr(self.app, attribute) if attribute and self.app is not None else None

    def _already_open_document(self) -> Any:
        """Return the document if the application already has it open, otherwise None."""
        return find_open_document(self._open_documents(), "FullName", str(self.doc_path))

    def save_document(self) -> None:
        """Save the document if it's open."""
        if self.doc is not None:
            try:
                self.doc.Save()
                logger.info("Document has been saved and left open for further editing")
            except Exception as e:
                raise VBAError("Failed to save document") from e

    def close_document(self) -> None:
        """Close the document vba-edit opened, and the application vba-edit started.

        A document that was already open when vba-edit attached to it is left
        open, together with the application: closing it would discard the
        user's unsaved changes. Used after export to clean up what the export
        itself opened.
        """
        if self.doc is None:
            return
        if self._document_was_open:
            logger.info(f"The {self.document_type} was already open and is left open.")
            self.doc = None
            return
        try:
            # Check document count BEFORE closing to decide if we should close app
            # We need to check if count will be 0 after closing this document
            should_close_app = False
            if self.app is not None:
                try:
                    if self.app_name == "Access":
                        # Access: will close app after closing database
                        should_close_app = True  # Always close Access after closing database
                    elif self.app_name == "Excel":
                        # Excel: close app if this is the only workbook (count == 1)
                        should_close_app = self.app.Workbooks.Count <= 1
                    elif self.app_name == "PowerPoint":
                        # PowerPoint: close app if this is the only presentation (count == 1)
                        should_close_app = self.app.Presentations.Count <= 1

                    elif self.app_name == "Word":
                        # Word: close app if this is the only document (count == 1)
                        should_close_app = self.app.Documents.Count <= 1
                    # Log the document count
                    if self.app_name == "Word":
                        logger.debug(f"Document count before closing: {self.app.Documents.Count}")
                    elif self.app_name == "Excel":
                        logger.debug(f"Workbook count before closing: {self.app.Workbooks.Count}")
                    elif self.app_name == "PowerPoint":
                        logger.debug(f"Presentation count before closing: {self.app.Presentations.Count}")
                except Exception as e:
                    logger.debug(f"Could not check document count: {str(e)}")
                    # Default to not closing app if we can't determine count
                    should_close_app = False

            logger.debug(f"Closing {self.document_type}: {self.doc_path}")
            # Close without saving (SaveChanges=False / wdDoNotSaveChanges=0)
            if self.app_name == "Access":
                # Access handles close differently
                self.app.CloseCurrentDatabase()
            elif self.app_name == "PowerPoint":
                # Presentation.Close takes no arguments; marked as saved, it closes without asking
                self.doc.Saved = True
                self.doc.Close()
            else:
                # Excel and Word
                self.doc.Close(SaveChanges=False)
            self.doc = None
            logger.info(f"{self.document_type.capitalize()} closed successfully")

            # Now close the application if appropriate: only one that vba-edit started itself
            if should_close_app and self._app_was_running:
                logger.debug(f"{self.app_name} was already running, leaving it open")
                should_close_app = False
            if should_close_app and self.app is not None:
                try:
                    logger.debug(f"No other documents open, closing {self.app_name} application")
                    self.app.Quit()
                    self.app = None
                    logger.info(f"{self.app_name} application closed successfully")
                except Exception as e:
                    logger.warning(f"Failed to close {self.app_name} application: {str(e)}")
                    # Don't raise - closing app is not critical
            elif not should_close_app:
                logger.debug(f"Other documents are open, keeping {self.app_name} application running")

        except Exception as e:
            logger.warning(f"Failed to close {self.document_type}: {str(e)}")
            # Don't raise exception - closing is not critical
            # Set to None anyway to avoid stale references
            self.doc = None

    def _check_header_mode_change(self) -> bool:
        """Check if the header storage mode has changed since last export.

        Returns:
            bool: True if header mode has changed or no metadata exists
        """
        metadata_path = self.vba_dir / "vba_metadata.json"
        if not metadata_path.exists():
            return False  # No metadata, first export

        try:
            with open(metadata_path, "r", encoding="utf-8") as f:
                metadata = json.load(f)

            old_mode = metadata.get("header_mode", "none")
            new_mode = "inline" if self.in_file_headers else ("separate" if self.save_headers else "none")

            if old_mode != new_mode:
                logger.debug(f"Header mode changed: {old_mode} -> {new_mode}")
                return True

            return False

        except Exception as e:
            logger.warning(f"Could not read metadata: {str(e)}")
            return False  # If we can't read metadata, don't force overwrite

    def _get_header_modes(self) -> Tuple[str, str]:
        """Get old and new header modes for display.

        Returns:
            Tuple: (old_mode_description, new_mode_description)
        """
        metadata_path = self.vba_dir / "vba_metadata.json"
        old_mode = "none (code only)"

        if metadata_path.exists():
            try:
                with open(metadata_path, "r", encoding="utf-8") as f:
                    metadata = json.load(f)
                mode = metadata.get("header_mode", "none")
                if mode == "inline":
                    old_mode = "inline (headers embedded in code files)"
                elif mode == "separate":
                    old_mode = "separate (headers in .header files)"
                else:
                    old_mode = "none (code only, no headers saved)"
            except Exception:
                pass

        # Determine new mode
        if self.in_file_headers:
            new_mode = "inline (headers embedded in code files)"
        elif self.save_headers:
            new_mode = "separate (headers in .header files)"
        else:
            new_mode = "none (code only, no headers saved)"

        return old_mode, new_mode

    def _cleanup_old_header_files(self) -> None:
        """Clean up old .header files when switching header storage modes.

        This prevents orphaned .header files from remaining when switching
        from --save-headers to --in-file-headers or no headers.
        """
        try:
            # Find all .header files (in the Rubberduck subfolders too)
            header_files = self._find_vba_files("*.header")

            # --include / --exclude: the header of a module this run does not touch stays,
            # otherwise its code file would be left without the header it needs for import.
            if self.module_filter.active:
                in_scope = [f for f in header_files if self._header_file_in_scope(f)]
                if kept := len(header_files) - len(in_scope):
                    logger.info(f"Keeping {kept} .header file(s) of modules outside the module filter.")
                header_files = in_scope

            if header_files:
                logger.info(f"Cleaning up {len(header_files)} old .header file(s)...")
                for header_file in header_files:
                    try:
                        header_file.unlink()
                        logger.debug(f"Removed old header file: {header_file.name}")
                    except OSError as e:
                        logger.warning(f"Could not remove {header_file.name}: {e}")
        except Exception as e:
            logger.warning(f"Error during header file cleanup: {e}")
            # Don't fail the export if cleanup fails

    def _header_file_in_scope(self, header_file: Path) -> bool:
        """True if a .header file belongs to a module the active filter selects.

        A header follows its code file. One without a code file cannot be matched
        against file-name patterns and is left alone while a filter is active.
        """
        code_files = [f for ext in (".bas", ".cls", ".frm") if (f := header_file.with_suffix(ext)).exists()]
        return bool(code_files) and all(self.module_filter.allows_file(f, self.vba_dir) for f in code_files)

    def _check_existing_vba_files(self) -> list:
        """Check if VBA files already exist in the export directory.

        Returns:
            list: List of existing VBA file paths
        """
        existing_files = []
        vba_extensions = [".bas", ".cls", ".frm"]

        try:
            for ext in vba_extensions:
                existing_files.extend(self._find_vba_files(f"*{ext}"))

            # Only files the current filter would actually touch count as "existing"
            if self.module_filter.active:
                existing_files = [f for f in existing_files if self.module_filter.allows_file(f, self.vba_dir)]

            return existing_files
        except Exception as e:
            logger.debug(f"Error checking for existing files: {e}")
            return []

    def _find_vba_files(self, pattern: str, base_dir: Optional[Path] = None) -> list[Path]:
        """Return the files matching ``pattern`` in the VBA directory.

        With --rubberduck-folders the Rubberduck subfolders are searched too. Hidden
        folders (the ``.vba-edit`` state of bidirectional mode, import staging) are skipped.
        """
        base_dir = Path(base_dir) if base_dir is not None else self.vba_dir
        if not self.use_rubberduck_folders:
            return sorted(base_dir.glob(pattern))
        return sorted(p for p in base_dir.rglob(pattern) if not self._is_hidden_path(p, base_dir))

    @staticmethod
    def _is_hidden_path(path: Path, base_dir: Path) -> bool:
        """True when ``path`` lies in a dot-folder below ``base_dir``."""
        try:
            relative = Path(path).relative_to(base_dir)
        except ValueError:
            return False
        return any(part.startswith(".") for part in relative.parts[:-1])

    def _component_files_exist(self, base_name: str, extension: str) -> bool:
        """True when the files a component would export to are already present.

        That is the code file, plus the ``.header`` file in --save-headers mode. With
        --rubberduck-folders the files may sit in any subfolder.
        """
        file_names = [f"{base_name}{extension}"]
        if self.save_headers and not self.in_file_headers:
            file_names.append(f"{base_name}.header")
        return all(self._find_vba_files(file_name) for file_name in file_names)

    def _save_metadata(self, encodings: Dict[str, Dict[str, Any]]) -> None:
        """Save metadata including encoding information.

        Args:
            encodings: Dictionary mapping module names to their encoding information

        Raises:
            VBAError: If metadata cannot be saved
        """
        try:
            metadata = {
                "source_document": str(self.doc_path),
                "export_date": datetime.datetime.now().isoformat(),
                "encoding_mode": "fixed" if self.encoding else "detect",
                "header_mode": "inline" if self.in_file_headers else ("separate" if self.save_headers else "none"),
                "encodings": encodings,
            }

            metadata_path = self.vba_dir / "vba_metadata.json"
            with open(metadata_path, "w", encoding="utf-8") as f:
                json.dump(metadata, f, indent=2)

            logger.info(f"Metadata saved to {metadata_path}")

        except Exception as e:
            error_msg = "Failed to save metadata"
            logger.error(f"{error_msg}: {str(e)}")
            raise VBAError(error_msg) from e

    def export_component(self, component: Any, directory: Path) -> str:
        """Export a single VBA component and return the encoding its code file was written in."""
        try:
            logger.debug(f"Starting component export for {component.Name}")
            info = self.component_handler.get_component_info(component)
            name = info["name"]
            if not name or PureWindowsPath(name).name != name or name == ".." or ":" in name or is_reserved_path(name):
                raise VBAError(f"Unsafe component name: {name!r}")

            # VBComponent.Export also writes a form's .frx. Stage both files until the
            # annotation in the exported code has been validated and the code encoded.
            # Keep interrupted exports out of the watched, often synced source tree.
            temporary = tempfile.TemporaryDirectory(prefix="vba-edit-export-", ignore_cleanup_errors=True)
            staging = Path(temporary.name)
            try:
                temp_file = staging / f"{name}.tmp"
                component.Export(str(temp_file))
                content = temp_file.read_text(encoding=self.office_encoding)
                header, code = self.component_handler.split_vba_content(content)
                folder_path, code = self.component_handler.get_rubberduck_folder(code, root=directory)
                target_directory = directory / folder_path
                if folder_path:
                    target_directory.mkdir(parents=True, exist_ok=True)
                used_encoding = self._write_component_files(name, header, code, info, target_directory)
                if info["type"] == VBATypes.VBEXT_CT_MSFORM:
                    self._handle_form_binary_export(name, staging, target_directory)
            finally:
                try:
                    temporary.cleanup()
                except OSError as exc:
                    logger.debug("Could not remove export staging directory %s: %s", staging, exc)
                else:
                    if staging.exists():
                        logger.debug("Export staging directory is still in use: %s", staging)

            logger.info(f"Exported: {name}" + (f" (folder: {folder_path})" if folder_path else ""))
            return used_encoding

        except Exception as e:
            raise VBAExportError(f"Failed to export component {component.Name}: {e}") from e

    def import_component(self, file_path: Path, components: Any) -> None:
        """Import a VBA component with automatic header format detection.

        This method automatically detects whether headers are embedded in the code file
        or stored in separate .header files, eliminating the need for user flags.

        Detection logic:
        1. Check if file contains inline headers (VERSION/BEGIN/Attribute at start)
        2. If not, look for separate .header file
        3. If neither, create minimal headers as needed

        Args:
            file_path: Path to the code file
            components: VBA components collection

        Raises:
            VBAError: If component import fails
        """
        try:
            name = file_path.stem

            # Auto-detect header format
            file_encoding = self._file_encoding(file_path)
            has_inline_headers = self.component_handler.has_inline_headers(file_path, encoding=file_encoding)

            # Check for separate header file (<Name>.header, as written by export --save-headers)
            header_file = file_path.with_suffix(".header")
            has_separate_header = header_file.exists()

            # Warn if both formats exist (conflicting headers)
            if has_inline_headers and has_separate_header:
                logger.warning(
                    f"Both inline headers and separate header file found for {file_path.name}. "
                    f"Using inline headers (separate .header file will be ignored)."
                )

            # Pass detected format to get_module_type
            module_type = self.component_handler.get_module_type(
                file_path,
                in_file_headers=has_inline_headers,
                encoding=file_encoding,
                header_encoding=self._file_encoding(header_file),
            )
            module_type = self._module_type_for_existing_component(name, module_type, components)

            if module_type == VBAModuleType.FORM and not (has_inline_headers or self._read_header_file(file_path)):
                # Without its header a UserForm cannot be imported; trying would delete the form
                # and leave an empty UserForm1 behind.
                raise VBAError(
                    f"{file_path.name} has no header section, which a UserForm needs. Export the form again "
                    f"with --in-file-headers or --save-headers. The form in the {self.document_type} was left unchanged."
                )

            logger.debug(f"Processing module: {name} (Type: {module_type}, Inline headers: {has_inline_headers})")

            # Route to appropriate import handler based on detection
            # Precedence: inline > separate > minimal
            if has_inline_headers:
                self._import_with_in_file_headers(file_path, components, module_type)
            else:
                # Existing logic for separate header files (or no headers)
                self._import_with_separate_headers(file_path, components, module_type)

            # Handle any form binaries if needed
            if module_type == VBAModuleType.FORM:
                self._handle_form_binary_import(name, file_path)

            logger.info(f"Successfully processed: {file_path.name}")

            # NOTE: Don't save here - import_vba() saves once at the end (after all files imported)
            # Edit mode uses import_single_file() which has its own save call
            # Saving after each file is redundant and causes multiple "Document has been saved" messages
            # if self.app_name != "Access":
            #     self.save_document()

        except Exception as e:
            logger.error(f"Failed to handle {file_path.name}: {str(e)}")
            raise VBAError(f"Failed to handle {file_path.name}") from e

    def _module_type_for_existing_component(
        self, name: str, module_type: VBAModuleType, components: Any
    ) -> VBAModuleType:
        """Correct a module type derived from the file with what the project actually holds.

        File name and header only suggest whether a module is a document module;
        an existing component settles it. Document modules can only be updated
        in place, never removed or imported.

        Args:
            name: Component name
            module_type: Module type derived from the file
            components: VBA components collection

        Returns:
            The module type to import the file as
        """
        try:
            component_type = int(components(name).Type)
        except Exception:
            return module_type  # No such component yet: the file decides.

        if component_type == VBATypes.VBEXT_CT_DOCUMENT:
            return VBAModuleType.DOCUMENT

        if self.app_name == "Access" and module_type == VBAModuleType.DOCUMENT:
            # An ordinary module that only carries a Form_ or Report_ name.
            ordinary_types = {
                VBATypes.VBEXT_CT_STDMODULE: VBAModuleType.STANDARD,
                VBATypes.VBEXT_CT_CLASSMODULE: VBAModuleType.CLASS,
            }
            return ordinary_types.get(component_type, module_type)

        return module_type

    def _import_with_in_file_headers(self, file_path: Path, components: Any, module_type: VBAModuleType) -> None:
        """Import VBA component when headers are embedded in files."""
        name = file_path.stem

        # Read the complete file content
        full_content = self._read_source_file(file_path)

        # Split into header and code
        header, code = self.component_handler.split_vba_content(full_content)
        full_content = f"{header}\n{code}" if header else code

        # Add Rubberduck folder annotation if enabled
        if self.use_rubberduck_folders:
            if folder_path := self.component_handler.get_folder_from_file_path(file_path, self.vba_dir):
                annotated = self.component_handler.add_rubberduck_folder(code, folder_path)
                if annotated != code:
                    # A complete import (new classes, re-imported classes, UserForms) has to
                    # carry the annotation too, not only the code-only updates further down.
                    code = annotated
                    full_content = f"{header}\n{code}" if header else code

        # Handle based on module type
        if module_type == VBAModuleType.DOCUMENT:
            self._update_document_module(name, code, components)
            return

        full_import = module_type == VBAModuleType.FORM or (module_type == VBAModuleType.CLASS and header)
        component = self._existing_component(name, components)

        def import_complete_module() -> None:
            self._import_via_temp_file(name, full_content, components, file_path.suffix, original_file=file_path)

        if component is None:
            if full_import:
                logger.debug(f"Creating new {module_type.name.lower()} with headers via import: {name}")
                import_complete_module()
            else:
                logger.debug(f"Creating new component: {name}")
                self._create_new_component(name, code, module_type, components)
        elif module_type == VBAModuleType.FORM or (
            full_import and self._class_needs_full_import(component, header, code)
        ):
            # UserForms always, class modules only when the header or member attributes changed
            logger.debug(f"Using full import for {module_type.name.lower()} with headers: {name}")
            self._check_office_encoding(name, full_content)
            self._replace_component(name, component, components, file_path.suffix, import_complete_module)
            self._after_full_import(name)
        else:
            # Standard modules, and class modules whose header is unchanged: just update the code
            logger.debug(f"Updating existing component: {name}")
            self._update_module_content(component, code)

    @staticmethod
    def _existing_component(name: str, components: Any) -> Any:
        """Return the component of that name, or None if the project has none.

        Only a missing component justifies creating one; any failure while
        updating an existing component must surface instead of producing a
        second, differently named module.
        """
        try:
            return components(name)
        except Exception:
            return None

    def _import_via_temp_file(
        self, name: str, full_content: str, components: Any, file_extension: str = ".cls", original_file: Path = None
    ) -> None:
        """Import UserForm or Class module with headers using VBA's Import method.

        This method handles both UserForms and Class modules that have header attributes
        that need to be preserved during import.

        Args:
            name: Component name
            full_content: Complete file content including headers
            components: VBA components collection
            file_extension: Original file extension (.frm, .cls, or .bas) - crucial for VBA to detect type!
            original_file: Optional path to original file (to avoid temp file issues with UserForms)
        """
        # A UserForm needs its .frx next to the .frm, under the same base name. The original
        # file is imported as it is when that gives the VBA editor exactly this content: same
        # code page, no annotation added by vba-edit, .frx beside it. Otherwise a copy is staged.
        if original_file and file_extension == ".frm":
            frx_source = self._form_binary_source(original_file)
            frx_beside = frx_source is None or frx_source.parent == original_file.parent
            if frx_beside and self._vbe_reads_file_as(original_file, full_content):
                try:
                    logger.debug(f"Importing UserForm directly from original file: {original_file}")
                    components.Import(str(original_file))
                    logger.info(f"Imported UserForm with embedded headers: {name}")
                    return
                except Exception as e:
                    logger.warning(f"Direct import failed for {name}, falling back to a staged copy: {e}")
            self._import_staged_form(name, full_content + "\n", frx_source, components)
            logger.info(f"Imported UserForm with embedded headers: {name}")
            return

        # Class modules go through a temporary file in the VBA editor's code page
        temp_file = self.vba_dir / f"{name}_temp{file_extension}"
        try:
            self._write_office_file(temp_file, full_content)

            # Import the complete module using VBA's built-in import
            # This preserves all header attributes including VB_PredeclaredId
            # NOTE: The file extension is critical - VBA uses it to determine component type!
            components.Import(str(temp_file))

            logger.info(f"Imported module with embedded headers via temporary file: {name}")

        finally:
            # Clean up temp file
            if temp_file.exists():
                temp_file.unlink()

    def _replace_component(
        self, name: str, component: Any, components: Any, extension: str, import_replacement: Callable[[], None]
    ) -> None:
        """Remove a component and import its replacement; put the original back if that fails.

        Office applies a removal at once, so a failed import would leave the project
        without the class module or UserForm. The original is therefore exported first
        (a UserForm together with its .frx) and imported again when the replacement
        cannot be imported.
        """
        backup_dir = Path(tempfile.mkdtemp(prefix="vba-edit-backup-"))
        backup_file = backup_dir / f"{name}{extension}"
        try:
            component.Export(str(backup_file))
            if not backup_file.exists():
                raise VBAError("the VBA editor wrote no export file")
        except Exception as e:
            shutil.rmtree(backup_dir, ignore_errors=True)
            raise VBAError(
                f"Could not make a safety copy of {name} before replacing it: {e}. "
                f"The {self.document_type} was left unchanged."
            ) from e

        names_before = self._component_names(components)
        components.Remove(component)
        try:
            import_replacement()
        except Exception:
            self._restore_component(name, components, backup_file, names_before)
            raise
        shutil.rmtree(backup_dir, ignore_errors=True)

    @staticmethod
    def _component_names(components: Any) -> Optional[set]:
        """Names of all components, or None when the collection cannot be listed.

        Right after a removal the VBA editor can still enumerate the removed component,
        as an entry whose properties fail with "invalid handle"; such entries are skipped.
        """
        try:
            listed = list(components)
        except Exception:
            return None
        names = set()
        for component in listed:
            try:
                names.add(str(component.Name))
            except Exception:
                continue
        return names

    def _restore_component(self, name: str, components: Any, backup_file: Path, names_before: Optional[set]) -> None:
        """Import the safety copy of a component whose replacement could not be imported."""
        try:
            # A failed import can leave something behind: a half-built module, an empty UserForm1
            names_now = self._component_names(components)
            if names_before is not None and names_now is not None:
                for leftover in sorted(names_now - (names_before - {name})):
                    components.Remove(components(leftover))
            components.Import(str(backup_file))
            self._after_full_import(name)
        except Exception as e:
            logger.error(
                f"Import of {name} failed and the original could not be put back: {e}. A copy of the "
                f"original is in {backup_file.parent}; import it in the VBA editor with File > Import File."
            )
            return
        logger.warning(f"Import of {name} failed; the original {name} was put back.")
        shutil.rmtree(backup_file.parent, ignore_errors=True)

    def _create_new_component(self, name: str, code: str, module_type: VBAModuleType, components: Any) -> None:
        """Create a new VBA component with just the code portion."""
        if module_type == VBAModuleType.CLASS:
            component = components.Add(VBATypes.VBEXT_CT_CLASSMODULE)
        elif module_type == VBAModuleType.FORM:
            component = components.Add(VBATypes.VBEXT_CT_MSFORM)
        else:
            component = components.Add(VBATypes.VBEXT_CT_STDMODULE)

        component.Name = name

        # Add only the code portion - headers are auto-generated
        # Filter out hidden member attributes (Issue #16)
        if code.strip():
            component.CodeModule.AddFromString(_filter_attributes(code))

    def _import_with_separate_headers(self, file_path: Path, components: Any, module_type: VBAModuleType) -> None:
        """Import VBA component using separate header files (existing logic)."""
        name = file_path.stem

        # Read code file
        code = self._read_code_file(file_path)

        # Add Rubberduck folder annotation if enabled
        if self.use_rubberduck_folders:
            if folder_path := self.component_handler.get_folder_from_file_path(file_path, self.vba_dir):
                code = self.component_handler.add_rubberduck_folder(code, folder_path)
                logger.debug(f"Added @Folder annotation: {folder_path}")

        # Handle based on module type
        if module_type == VBAModuleType.DOCUMENT:
            logger.debug(f"Updating document module: {name}")
            self._update_document_module(name, code, components)
            return

        component = self._existing_component(name, components)
        if component is not None:
            header = self._read_header_file(file_path) if module_type == VBAModuleType.CLASS else ""
            if module_type == VBAModuleType.CLASS and self._class_needs_full_import(component, header, code):
                # The header (or member attributes) changed: only VBComponents.Import can apply that
                logger.debug(f"Header changed, full import for class module: {name}")
                content = self.component_handler.prepare_import_content(name, module_type, header, code)
                self._check_office_encoding(name, content)
                self._replace_component(
                    name,
                    component,
                    components,
                    file_path.suffix,
                    lambda: self._import_via_temp_file(name, content, components, file_path.suffix),
                )
                self._after_full_import(name)
            elif module_type == VBAModuleType.FORM:
                # A UserForm needs its header and .frx: only a real Import can apply them
                logger.debug(f"Full import for UserForm: {name}")
                self._import_form_with_separate_header(name, file_path, code, components, existing=component)
            else:
                # Update existing module content in-place
                logger.debug(f"Updating existing component: {name}")
                self._update_module_content(component, code)
        else:
            # Component doesn't exist, create new
            logger.debug(f"Creating new module: {name}")
            if module_type == VBAModuleType.FORM:
                self._import_form_with_separate_header(name, file_path, code, components)
                return
            # For new modules, we need header information
            header = self._read_header_file(file_path)
            if header and module_type == VBAModuleType.CLASS:
                # Module attributes from the .header file (VB_PredeclaredId, VB_Exposed, ...) only
                # arrive with a real import, exactly as with in-file headers.
                logger.debug(f"Creating new class module with its header via import: {name}")
                content = self.component_handler.prepare_import_content(name, module_type, header, code)
                self._import_via_temp_file(name, content, components, file_path.suffix)
                return
            if not header and module_type == VBAModuleType.CLASS:
                header = self.component_handler.create_minimal_header(name, module_type)
                logger.debug(f"Created minimal header for new module: {name}")

            # Prepare content for new module
            content = self.component_handler.prepare_import_content(name, module_type, header, code)
            self._import_new_module(name, content, module_type, components)

    def _class_needs_full_import(self, component: Any, header: str, code: str) -> bool:
        """Decide whether an existing class module must be removed and imported again.

        CodeModule.AddFromString cannot change module attributes (VB_PredeclaredId,
        VB_Exposed, ...) and rejects member attributes (VB_UserMemId, ...); only
        VBComponents.Import applies them. Re-importing has side effects, though: in
        Access the module becomes a new, unsaved object that asks for a name on the
        next save (issue #122). So re-import only when it buys something.

        Args:
            component: The existing component
            header: Header section of the file being imported (may be empty)
            code: Code section of the file being imported

        Returns:
            True when the header differs from the component's current header or the
            code carries member attributes; False when replacing the code is enough
        """
        if _has_member_attributes(code):
            logger.debug(f"{component.Name}: member attributes present, full import needed")
            return True
        if not header:
            return False  # Nothing to apply; the module keeps its attributes
        current_header = self._current_component_header(component)
        if current_header is None:
            return True  # Cannot compare: behave as before
        changed = _normalized_header(current_header) != _normalized_header(header)
        if changed:
            logger.debug(f"{component.Name}: header changed, full import needed")
        return changed

    def _current_component_header(self, component: Any) -> Optional[str]:
        """Export the component to a temporary file and return its header, or None on failure."""
        temp_file = self.vba_dir / f"{component.Name}_current.tmp"
        try:
            component.Export(str(temp_file))
            with open(temp_file, "r", encoding=self.office_encoding, errors="replace") as f:
                header, _code = self.component_handler.split_vba_content(f.read())
            return header
        except Exception as e:
            logger.debug(f"Could not read the current header of {component.Name}: {e}")
            return None
        finally:
            try:
                if temp_file.exists():
                    temp_file.unlink()
            except OSError:
                pass

    def _after_full_import(self, name: str) -> None:
        """Hook for application-specific follow-up after a remove-and-import (Access saves the module)."""

    def _import_form_with_separate_header(
        self, name: str, file_path: Path, code: str, components: Any, existing: Any = None
    ) -> None:
        """Import a UserForm whose header lives in <Name>.header.

        VBComponents.Import needs one .frm file with the header and the code, and
        the .frx next to it under the same base name. Both are prepared in a
        temporary folder before an existing form is removed, so a failure while
        preparing leaves the form untouched.
        """
        header = self._read_header_file(file_path)
        if not header:
            raise VBAError(f"UserForm {name} has no header; export it with --save-headers or --in-file-headers first.")
        self._import_staged_form(name, f"{header}\n{code}\n", self._form_binary_source(file_path), components, existing)
        logger.info(f"Imported UserForm with separate header: {name}")

    def _import_staged_form(
        self, name: str, frm_content: str, frx_source: Optional[Path], components: Any, existing: Any = None
    ) -> None:
        """Import a UserForm from a staging folder holding ``<name>.frm`` and its ``.frx``.

        ``VBComponents.Import`` needs one .frm with header and code, and the .frx next
        to it under the same base name. Both are prepared before an existing form is
        removed, so a failure while preparing leaves the form untouched; if the import
        itself fails, the removed form is put back.
        """
        temp_dir = self.vba_dir / f".{name}_import_tmp"
        try:
            temp_dir.mkdir(exist_ok=True)
            temp_frm = temp_dir / f"{name}.frm"
            self._write_office_file(temp_frm, frm_content)
            if frx_source is not None:
                shutil.copy2(str(frx_source), str(temp_dir / f"{name}.frx"))
            if existing is not None:
                self._replace_component(name, existing, components, ".frm", lambda: components.Import(str(temp_frm)))
            else:
                components.Import(str(temp_frm))
        finally:
            shutil.rmtree(temp_dir, ignore_errors=True)

    def _should_force_import(self, module_type: VBAModuleType) -> bool:
        """Determine if a module type requires full import instead of content update.

        Override in app-specific handlers if needed.

        Args:
            module_type: Type of the VBA module

        Returns:
            bool: True if module should be removed and reimported
        """
        # Force import for forms (always) and class modules (when they have headers)
        return module_type in [VBAModuleType.FORM, VBAModuleType.CLASS]

    def _import_new_module(
        self, name: str, content: str, module_type: VBAModuleType, components: Any, in_file_headers: bool = True
    ) -> None:
        """Create and import a new module.

        Args:
            name: Name of the module
            content: Module content
            module_type: Type of the VBA module
            components: VBA components collection
            in_file_headers: Whether content includes embedded headers
        """
        # Create appropriate module type
        if module_type == VBAModuleType.CLASS:
            component = components.Add(VBATypes.VBEXT_CT_CLASSMODULE)
        elif module_type == VBAModuleType.FORM:
            component = components.Add(VBATypes.VBEXT_CT_MSFORM)
        else:  # Standard module
            component = components.Add(VBATypes.VBEXT_CT_STDMODULE)

        component.Name = name

        if in_file_headers:
            # Split the content into header and code
            header, code = self.component_handler.split_vba_content(content)

            # Set header attributes via COM properties (if any special handling needed)
            self._apply_header_attributes(component, header)

            # Add only the code portion
            # Filter out hidden member attributes (Issue #16)
            if code.strip():
                component.CodeModule.AddFromString(_filter_attributes(code))
        else:
            self._update_module_content(component, content)

    def _apply_header_attributes(self, component: Any, header: str) -> None:
        """Apply header attributes to a VBA component via COM properties.

        Args:
            component: VBA component to configure
            header: Header content with attributes
        """
        if not header:
            return

        # For most modules, the basic attributes are automatically handled
        # when you create the component and set its name

        # Special handling for specific attributes if needed
        lines = header.splitlines()
        for line in lines:
            line = line.strip()
            if line.startswith("Attribute VB_") and "VB_Description" in line:
                if match := re.search(r'Attribute VB_Description = "([^"]*)"', line):
                    try:
                        component.Description = match[1]
                    except Exception:
                        pass  # Not all components support description

    def _update_module_content(self, component: Any, content: str) -> None:
        """Update the content of an existing module.

        When updating content directly in the VBA editor (without full import),
        we must not include header information as it can't be processed by
        the VBA project.

        Args:
            component: VBA component to update
            content: New content to set
        """
        # For direct updates, we want just the code without any header
        # manipulation - the existing module already has its header
        name = str(component.Name)
        self._replace_module_code(name, component, content)
        logger.debug(f"Updated content for: {name}")

    def _handle_form_binary_export(
        self, name: str, export_directory: Optional[Path] = None, target_directory: Optional[Path] = None
    ) -> None:
        """Place a UserForm's .frx next to its exported .frm and make it read-only.

        ``VBComponent.Export`` writes ``<name>.frx`` beside the file it was given, i.e. into
        ``export_directory`` (a staging directory). With --rubberduck-folders the .frm is then
        written to ``target_directory``, the module's @Folder, and the .frx has to move there
        too: ``VBComponents.Import`` only finds the binary next to the .frm.

        A .frx in a Rubberduck folder is set read-only because editing it corrupts the UserForm,
        which the VBA project then deletes. On re-export the flag is lifted before overwriting.
        """
        export_directory = export_directory or self.vba_dir
        target_directory = target_directory or export_directory
        try:
            frx_target = resolve_path(f"{name}.frx", target_directory)
            if frx_target.parent != target_directory.resolve():
                raise VBAError(f"Form binary path escapes its target directory: {name}.frx")
            candidates = [
                resolve_path(f"{name}.frx", export_directory),
                resolve_path(f"{name}.frx", self.doc_path.parent),
            ]
            frx_source = next((p for p in candidates if p.exists()), None)
            if frx_source is None:
                return
            try:
                if frx_source.resolve() == frx_target.resolve():
                    logger.debug(f"Form binary already in place: {frx_target}")
                    return
                self._make_writable(frx_target)
                if frx_source.parent.resolve() == Path(export_directory).resolve():
                    # The system temp directory may be on another drive.
                    atomic_bytes(frx_target, frx_source.read_bytes())
                else:
                    shutil.copy2(str(frx_source), str(frx_target))
                if target_directory != self.vba_dir:
                    self._make_read_only(frx_target)
                logger.debug(f"Exported form binary: {frx_target}")
            except (OSError, shutil.Error) as e:
                logger.error(f"Failed to copy form binary {name}.frx: {e}")
                raise VBAError(f"Failed to export form binary {name}.frx") from e
        except PathError as e:
            raise VBAError(f"Failed to handle form binary path: {str(e)}") from e

    @staticmethod
    def _make_writable(path: Path) -> None:
        """Lift the read-only flag from ``path`` if it exists and is read-only."""
        if path.exists():
            import stat

            current_mode = os.stat(str(path)).st_mode
            if not (current_mode & stat.S_IWRITE):
                os.chmod(str(path), current_mode | stat.S_IWRITE)
                logger.debug(f"Temporarily removed read-only flag from {path.name}")

    @staticmethod
    def _make_read_only(path: Path) -> None:
        """Set the read-only flag on ``path``."""
        import stat

        current_mode = os.stat(str(path)).st_mode
        os.chmod(str(path), current_mode & ~stat.S_IWRITE)

    def _form_binary_source(self, frm_path: Path) -> Optional[Path]:
        """Return the .frx that belongs to a .frm file, or None when there is none.

        The binary is expected next to the form file. Exports made with
        --rubberduck-folders before 0.6.0 left it in the VBA directory root while
        the .frm went into its @Folder, so the root is checked as a fallback.
        """
        beside = frm_path.with_suffix(".frx")
        if beside.exists():
            return beside
        in_root = self.vba_dir / f"{frm_path.stem}.frx"
        if in_root.exists():
            return in_root
        return None

    def _handle_form_binary_import(self, name: str, frm_path: Optional[Path] = None) -> None:
        """Handle form binary (.frx) import.

        Temporarily removes read-only flag if needed to allow copying.
        """
        try:
            frx_source = self._form_binary_source(frm_path) if frm_path else resolve_path(f"{name}.frx", self.vba_dir)
            if frx_source is not None and frx_source.exists():
                frx_target = resolve_path(f"{name}.frx", self.doc_path.parent)
                # Skip copy when source and target are the same file (vba_dir == workbook dir)
                if frx_source.resolve() == frx_target.resolve():
                    logger.debug(f"Skipping form binary copy for {name}.frx: source and target are the same file")
                    return
                try:
                    # If target exists and is read-only, make it writable temporarily
                    if frx_target.exists():
                        import stat

                        current_mode = os.stat(str(frx_target)).st_mode
                        if not (current_mode & stat.S_IWRITE):
                            # File is read-only, make it writable
                            os.chmod(str(frx_target), current_mode | stat.S_IWRITE)

                    shutil.copy2(str(frx_source), str(frx_target))
                    logger.debug(f"Imported form binary: {frx_target}")
                except (OSError, shutil.Error) as e:
                    logger.error(f"Failed to copy form binary {name}.frx: {e}")
                    raise VBAError(f"Failed to import form binary {name}.frx") from e
        except PathError as e:
            raise VBAError(f"Failed to handle form binary path: {str(e)}") from e

    def _update_document_module(self, name: str, code: str, components: Any) -> None:
        """Replace the code of an existing document module in place.

        Document modules (ThisWorkbook, sheets, ThisDocument, slides, Access forms and
        reports) belong to their host object and cannot be removed or imported.

        Args:
            name: Name of the module
            code: New code to insert
            components: VBA components collection

        Raises:
            VBAError: If the module does not exist or the update fails
        """
        try:
            component = components(name)
        except Exception as e:
            raise VBAError(self._missing_document_module_message(name)) from e

        self._replace_module_code(name, component, code)
        logger.info(f"Updated document module: {name}")

    def _missing_document_module_message(self, name: str) -> str:
        """Explain that a document module is not in the project (overridden per application)."""
        return f"Document module {name} does not exist in the {self.document_type}."

    def _replace_module_code(self, name: str, component: Any, code: str) -> None:
        """Replace a module's code; put the previous code back if that fails.

        Office keeps module changes immediately, so a failed update must not leave
        the module empty.
        """
        try:
            module = component.CodeModule
            previous_code = module.Lines(1, module.CountOfLines) if module.CountOfLines > 0 else ""

            try:
                # Clear existing code
                if module.CountOfLines > 0:
                    module.DeleteLines(1, module.CountOfLines)

                # Add new code if not empty (filter hidden member attributes - Issue #16)
                if code.strip():
                    module.AddFromString(_filter_attributes(code))
            except Exception:
                self._restore_module_code(name, module, previous_code)
                raise

        except Exception as e:
            raise VBAError(f"Failed to update module {name}") from e

    @staticmethod
    def _restore_module_code(name: str, module: Any, previous_code: str) -> None:
        """Put back the code a module had before a failed update (best effort)."""
        try:
            if module.CountOfLines > 0:
                module.DeleteLines(1, module.CountOfLines)
            if previous_code.strip():
                module.AddFromString(previous_code)
            logger.warning(f"Update of {name} failed; its previous code was restored.")
        except Exception as restore_error:
            logger.error(f"Update of {name} failed and its previous code could not be restored: {restore_error}")

    def _read_header_file(self, code_file: Path) -> str:
        """Return the header for a code file: embedded in the file, or from its <Name>.header file.

        Import detects the header format automatically, so both places are
        checked whatever --in-file-headers / --save-headers say.
        """
        try:
            content = self._read_source_file(code_file).strip()
            header, _ = self.component_handler.split_vba_content(content)
            if header:
                return header
        except Exception as e:
            logger.debug(f"Could not read header from code file {code_file}: {e}")

        header_file = code_file.with_suffix(".header")
        if header_file.exists():
            try:
                return self._read_source_file(header_file).strip()
            except Exception as e:
                logger.debug(f"Could not read header file {header_file}: {e}")
        return ""

    def _read_code_file(self, code_file: Path) -> str:
        """Read the code file."""
        try:
            content = self._read_source_file(code_file).strip("\n")

            if not self.in_file_headers:
                return content
            # Split content to extract only the code part
            _, code = self.component_handler.split_vba_content(content)
            return code
        except Exception as e:
            logger.error(f"Failed to read code file {code_file}: {str(e)}")
            raise VBAError(f"Failed to read VBA code file: {code_file}") from e

    def _write_component_files(self, name: str, header: str, code: str, info: Dict[str, Any], directory: Path) -> str:
        """Write component files and return the encoding of the code file.

        Args:
            name: Name of the VBA component
            header: Header content (may be empty)
            code: Code content
            info: Component information dictionary
            directory: Target directory
        """
        code_file = directory / f"{name}{info['extension']}"
        if self.in_file_headers and header:
            return self._write_source_file(code_file, f"{header}\n{code}\n")
        return self._write_source_file(code_file, code + "\n", header=header if self.save_headers else "")

    def _handle_toml_change(self, toml_path: str) -> None:
        """Re-import VBA references when a refs.toml file changes."""
        try:
            from vba_edit.reference_manager import ReferenceManager

            manager = ReferenceManager(self.doc, vb_project=self.get_vba_project())
            stats = manager.import_from_toml(toml_path)
            added = stats.get("added", 0)
            skipped = stats.get("skipped", 0)
            failed = stats.get("failed", 0)
            summary = f"References re-imported: {added} added, {skipped} skipped, {failed} failed"
            if failed:
                logger.warning(f"{summary} - see the messages above")
            else:
                logger.info(summary)
            if added:
                # Like a synced code change: without a save the new references are gone
                # when the document is closed without saving.
                self.save_document()
        except Exception as e:
            logger.warning(f"Could not re-import references: {e}")

    def _handle_vba_change(self, change_type: Any, path: Path) -> None:
        """Handle a single VBA file change (added, modified, or deleted)."""
        if change_type == Change.deleted:
            logger.info(f"Detected deletion of {path.name}")
            if not self.is_document_open():
                raise DocumentClosedError(self.document_type)
            vba_project = self.get_vba_project()
            components = vba_project.VBComponents
            try:
                component = components(path.stem)
                components.Remove(component)
                logger.info(f"Removed component: {path.stem}")
                self.doc.Save()
            except Exception:
                logger.debug(f"Component {path.stem} already removed or not found")
        elif change_type in (Change.added, Change.modified):
            action = "addition" if change_type == Change.added else "modification"
            logger.debug(f"Processing {action} in {path}")
            self.import_single_file(path)

    def _process_changes_batch(
        self,
        changes: Any,
        refs_toml_name: str,
        watch_references: bool,
        last_check_time: float,
        check_interval: int,
        vba_extensions: set,
    ) -> float:
        """Process one batch of file-system changes from the watcher.

        Returns the (possibly updated) last_check_time.
        """
        current_time = time.time()
        if current_time - last_check_time >= check_interval:
            if not self.is_document_open():
                raise DocumentClosedError(self.document_type)
            last_check_time = current_time
            logger.debug("Connection check passed")

        vba_changes = []
        toml_changes = []
        for change_type, file_path in changes:
            path = Path(file_path)
            # Only include files with VBA extensions, but exclude temp files
            # Temp files have pattern: *_temp.{bas,cls,frm}
            if path.suffix.lower() in vba_extensions and not path.stem.endswith("_temp"):
                if self._is_hidden_path(path, self.vba_dir):
                    continue  # import staging folders and .vba-edit state, seen with --rubberduck-folders
                # --include / --exclude apply to every watcher event, deletions included
                if self.module_filter.active and not self.module_filter.allows_file(path, self.vba_dir):
                    logger.debug(f"Ignoring change to filtered-out file: {path.name}")
                    continue
                vba_changes.append((change_type, file_path))
            elif watch_references and path.name == refs_toml_name and change_type == Change.modified:
                toml_changes.append((change_type, file_path))

        if vba_changes:
            logger.debug(f"Watchfiles detected VBA changes: {vba_changes}")
        if toml_changes:
            logger.debug(f"Watchfiles detected refs.toml change: {toml_changes}")

        for _change_type, toml_path in toml_changes:
            self._handle_toml_change(toml_path)

        for change_type, path in vba_changes:
            try:
                self._handle_vba_change(change_type, Path(path))
            except (DocumentClosedError, RPCError) as e:
                raise e
            except Exception as e:
                logger.warning(f"Error handling changes (will retry): {str(e)}")
                continue

        return last_check_time

    def watch_changes(self, *, watch_references: bool = False) -> None:
        """Watch for changes in VBA files and update the document.

        Args:
            watch_references: If True, also watch refs.toml for changes and re-import.
        """
        try:
            logger.info(f"Watching for changes in {self.vba_dir}...")
            if self.module_filter.active:
                logger.info(f"Module filter active ({self.module_filter.describe()})")
            last_check_time = time.time()
            check_interval = 5  # Check connection every 5 seconds

            recursive = self.use_rubberduck_folders
            watch_path = self.vba_dir
            vba_extensions = {".bas", ".cls", ".frm"}
            refs_toml_name = f"{self.doc_path.stem}_refs.toml"

            for changes in watch(
                watch_path,
                recursive=recursive,
                rust_timeout=check_interval * 1000,  # Convert seconds to milliseconds
                yield_on_timeout=True,
            ):
                try:
                    last_check_time = self._process_changes_batch(
                        changes, refs_toml_name, watch_references, last_check_time, check_interval, vba_extensions
                    )
                except (DocumentClosedError, RPCError) as error:
                    raise error
                except Exception as error:
                    logger.warning(f"Error in watch loop (will continue): {str(error)}")

                # Prevent excessive CPU usage but stay responsive
                time.sleep(0.5)

        except KeyboardInterrupt:
            logger.info("\nStopping VBA editor...")
        except (DocumentClosedError, RPCError) as error:
            raise error
        finally:
            logger.info("VBA editor stopped.")

    def _is_empty_vba_file(self, vba_file: Path) -> bool:
        """Check if a VBA file contains no code (only a module header).

        Returns True if the file's code section is empty after stripping the header.
        Used by import_vba to skip empty module files when skip_empty is set.
        """
        try:
            content = self._read_source_file(vba_file, errors="replace")
            _, code = self.component_handler.split_vba_content(content)
            return not code.strip()
        except Exception:
            return False

    def import_vba(self) -> None:
        """Import VBA content into the Office document."""
        try:
            # First check if document is accessible
            if self.doc is None:
                self.open_document()
            _ = self.doc.Name  # Check connection

            vba_project = self.get_vba_project()
            components = vba_project.VBComponents

            # A project-dependent path can be checked only after opening the document.
            if not self.vba_dir.is_dir():
                self.close_document()
                raise VBAError(f"VBA directory does not exist: {self.vba_dir}")

            # Find all VBA files, recursively if Rubberduck folders are enabled
            vba_files = []
            for ext in [".cls", ".bas", ".frm"]:
                vba_files.extend(self._find_vba_files(f"*{ext}"))

            if not vba_files:
                logger.info("No VBA files found to import.")
                return

            # Apply --include / --exclude patterns (relative to the VBA directory)
            if self.module_filter.active:
                total = len(vba_files)
                vba_files = [f for f in vba_files if self.module_filter.allows_file(f, self.vba_dir)]
                logger.info(
                    f"Module filter ({self.module_filter.describe()}): "
                    f"{len(vba_files)} of {total} VBA files selected for import"
                )
                if not vba_files:
                    logger.warning("No VBA files matched the module filter. Nothing to import.")
                    return

            logger.info(f"\nFound {len(vba_files)} VBA files to import:")
            for vba_file in vba_files:
                relative_path = vba_file.relative_to(self.vba_dir)
                logger.info(f"  - {relative_path}")

            # Import components
            failed = []
            skipped = 0
            for vba_file in vba_files:
                try:
                    if self.skip_empty and self._is_empty_vba_file(vba_file):
                        logger.info(f"Skipping empty VBA file: {vba_file.name}")
                        skipped += 1
                        continue
                    self.import_component(vba_file, components)
                except Exception as e:
                    logger.error(f"Failed to import {vba_file.name}: {str(e)}")
                    failed.append(vba_file.name)
                    continue

            # Save what was imported, even if some files failed
            self.save_document()

            imported = len(vba_files) - len(failed) - skipped
            summary = f"Imported {imported} of {len(vba_files)} VBA files"
            if skipped:
                summary += f" ({skipped} empty file(s) skipped)"
            if failed:
                raise VBAError(f"{summary}; {len(failed)} failed: {', '.join(failed)}")
            logger.info(summary)

        except Exception as e:
            if check_rpc_error(e):
                raise DocumentClosedError(self.document_type) from e
            raise VBAError(str(e)) from e

    def import_single_file(self, file_path: Path) -> None:
        """Import a single VBA file that has changed.

        Args:
            file_path: Path to the changed VBA file
        """
        logger.info(f"Processing changes in {file_path.name}")

        try:
            # Check if document is still open
            if not self.is_document_open():
                raise DocumentClosedError(self.document_type)

            vba_project = self.get_vba_project()
            components = vba_project.VBComponents

            # Import the component
            self.import_component(file_path, components)

            # Only try to save for non-Access applications
            if self.app_name != "Access":
                self.doc.Save()

        except (DocumentClosedError, RPCError):
            raise
        except Exception as e:
            logger.error(f"Failed to process {file_path.name}: {str(e)}")
            raise VBAError(f"Failed to import {file_path.name}") from e

    def _check_export_warnings(self, interactive: bool, overwrite: bool) -> None:
        """Raise VBAExportWarning if user confirmation is needed before export.

        Args:
            interactive: Whether to prompt the user for confirmation.
            overwrite: Whether overwriting existing files is intended.

        Raises:
            VBAExportWarning: When user confirmation is needed.
        """
        if interactive:
            if overwrite:
                if existing_files := self._check_existing_vba_files():
                    raise VBAExportWarning(
                        "existing_files", {"file_count": len(existing_files), "files": existing_files}
                    )
            if self._check_header_mode_change():
                old_mode, new_mode = self._get_header_modes()
                raise VBAExportWarning("header_mode_changed", {"old_mode": old_mode, "new_mode": new_mode})

    def _export_components(self, components: Any, overwrite: bool) -> Dict[str, Any]:
        """Export all VBA components to the VBA directory.

        Args:
            components: VBA components collection.
            overwrite: Whether to overwrite existing files.

        Returns:
            Dictionary mapping component names to encoding metadata. Components that
            could not be exported are collected in ``self._failed_exports``.
        """
        encoding_data: Dict[str, Any] = {}
        self._failed_exports = []
        filtered_out = 0
        considered = 0
        for component in components:
            try:
                info = self.component_handler.get_component_info(component)
                base_name = info["name"]
                considered += 1

                if not self._component_passes_filter(component, info):
                    logger.debug(f"Skipping filtered-out module: {base_name}")
                    filtered_out += 1
                    continue

                if self.skip_empty and info["code_lines"] == 0:
                    logger.info(f"Skipping empty module: {base_name}")
                    continue

                if overwrite or not self._component_files_exist(base_name, info["extension"]):
                    used_encoding = self.export_component(component, self.vba_dir)
                    if not isinstance(used_encoding, str):
                        used_encoding = self.encoding or self.office_encoding
                    encoding_data[info["name"]] = {"encoding": used_encoding, "type": info["type_name"]}
                else:
                    logger.debug(f"Skipping existing file: {base_name}{info['extension']}")

            except Exception as e:
                logger.error(
                    str(e) if isinstance(e, VBAExportError) else f"Failed to export component {component.Name}: {e}"
                )
                self._failed_exports.append(str(component.Name))
                continue

        if self.module_filter.active:
            selected = considered - filtered_out
            logger.info(
                f"Module filter ({self.module_filter.describe()}): "
                f"{selected} of {considered} VBA components selected for export"
            )
            if considered and not selected:
                logger.warning("No VBA components matched the module filter. Nothing was exported.")
        return encoding_data

    def _component_passes_filter(self, component: Any, info: Dict[str, Any]) -> bool:
        """Apply --include / --exclude to an in-document component.

        The RubberduckVBA folder is only read (one extra COM call) when a
        pattern actually contains a path separator.
        """
        if not self.module_filter.active:
            return True
        folder = ""
        if self.use_rubberduck_folders and self.module_filter.needs_folder_for(info["name"], info["extension"]):
            folder = self._get_component_folder(component)
        return self.module_filter.allows_component(info["name"], info["extension"], folder)

    def _get_component_folder(self, component: Any) -> str:
        """Return the RubberduckVBA @Folder path of a component ("" if none)."""
        try:
            code_module = component.CodeModule
            count = int(code_module.CountOfLines)
            code = str(code_module.Lines(1, count)) if count else ""
            folder, _ = self.component_handler.get_rubberduck_folder(code, root=self.vba_dir)
            return folder.replace(os.sep, "/")
        except VBAError:
            raise  # Invalid annotations must be reported, never interpreted as the root folder.
        except Exception as e:
            logger.debug(f"Could not determine folder for {getattr(component, 'Name', '?')}: {e}")
            return ""

    def export_vba(
        self, save_metadata: bool = False, overwrite: bool = True, interactive: bool = True, keep_open: bool = False
    ) -> None:
        """Export VBA modules to files.

        Args:
            save_metadata: Whether to save metadata file
            overwrite: Whether to overwrite existing files
            interactive: Whether to prompt for confirmation on warnings (set False to skip prompts)
            keep_open: Whether to keep document open after export (default: False = close after export)

        Raises:
            VBAExportWarning: When user confirmation is needed (only if interactive=True)
            VBAError: When the export fails, or when some components could not be exported
                (the others are written first, and the document is closed as usual)
        """
        logger.debug("Starting export_vba operation")
        self._failed_exports = []
        exported = 0
        try:
            # Ensure document is open
            if not self.is_document_open():
                logger.debug("Document not open, opening...")
                self.open_document()

            vba_project = self.get_vba_project()

            components = vba_project.VBComponents
            if not components.Count:
                self.vba_dir.mkdir(parents=True, exist_ok=True)
                logger.info(f"No VBA components found in the {self.document_type}.")
                return

            # Raise warnings if user confirmation is needed
            self._check_export_warnings(interactive, overwrite)

            # Enumerate the COM collection once, including for this preflight.
            components = list(components)
            self._check_form_safety(self.vba_dir, components)
            self.vba_dir.mkdir(parents=True, exist_ok=True)

            # Do not remove the old headers or commit a new mode until all exports
            # succeed. A failed component must remain importable and retryable.
            mode_changed = self._check_header_mode_change()
            encoding_data = self._export_components(components, overwrite or mode_changed)
            exported = len(encoding_data)
            if mode_changed and not self.save_headers and not self._failed_exports:
                self._cleanup_old_header_files()

            # Check if we have any UserForms (in exported data or existing files)
            has_forms = any(info.get("type") == "UserForm" for info in encoding_data.values()) or bool(
                self._find_vba_files("*.frm")
            )

            # Warn about .frx files if forms were exported
            if has_forms:
                logger.info("NOTE: UserForm binary files (.frx) in Rubberduck subfolders are set read-only.")
                logger.info("      Modifying .frx files will corrupt the UserForm and cause deletion from VBA project.")
                logger.info("      Only edit .frm files - .frx files are handled automatically.")

            # Keep existing mode metadata current even when no UserForms remain.
            if mode_changed and self._failed_exports:
                logger.warning("Keeping the previous header mode in metadata until all components export successfully.")
            elif save_metadata or has_forms or mode_changed:
                logger.debug("Saving metadata...")
                self._save_metadata(encoding_data)
                logger.debug("Metadata saved")
            else:
                logger.debug("Skipping metadata save (no forms and not requested)")

            if self.open_folder:
                logger.debug("Opening export directory...")
                os.startfile(str(self.vba_dir))
            else:
                logger.info(f"VBA modules exported to: {self.vba_dir}")

        except (VBAExportWarning, VBAError):
            raise
        except Exception as e:
            error_msg = "Failed to export VBA content"
            logger.error(f"{error_msg}: {str(e)}")
            raise VBAError(error_msg) from e
        finally:
            if not keep_open:
                self.close_document()

        if failed := list(self._failed_exports):
            raise VBAError(
                f"{len(failed)} of {exported + len(failed)} VBA components could not be exported: "
                f"{', '.join(failed)}. The others were written. Fix the cause and export again, "
                f"or leave these modules out with --exclude."
            )


class WordVBAHandler(OfficeVBAHandler):
    """Microsoft Word specific implementation of VBA operations.

    Provides Word-specific implementations of abstract methods from OfficeVBAHandler
    and any additional functionality specific to Word VBA projects.

    The handler manages operations like:
    - Importing/exporting VBA modules
    - Handling UserForm binaries (.frx files)
    - Managing ThisDocument module
    - Monitoring file changes
    """

    @property
    def app_name(self) -> str:
        """Name of the Office application."""
        return "Word"

    @property
    def app_progid(self) -> str:
        """ProgID for COM automation."""
        return "Word.Application"

    def get_document_module_name(self) -> str:
        """Get the name of the document module."""
        return "ThisDocument"

    def _open_document_impl(self) -> Any:
        """Implementation-specific document opening logic."""
        return self.app.Documents.Open(str(self.doc_path))


class ExcelVBAHandler(OfficeVBAHandler):
    """Microsoft Excel specific implementation of VBA operations.

    Provides Excel-specific implementations of abstract methods from OfficeVBAHandler
    and any additional functionality specific to Excel VBA projects.

    The handler manages operations like:
    - Importing/exporting VBA modules
    - Handling UserForm binaries (.frx files)
    - Managing ThisWorkbook and Sheet modules
    - Monitoring file changes
    """

    @property
    def app_name(self) -> str:
        """Name of the Office application."""
        return "Excel"

    @property
    def app_progid(self) -> str:
        """ProgID for COM automation."""
        return "Excel.Application"

    def get_document_module_name(self) -> str:
        """Get the name of the document module."""
        return "ThisWorkbook"

    def _open_document_impl(self) -> Any:
        """Implementation-specific document opening logic."""
        return self.app.Workbooks.Open(str(self.doc_path))


class AccessVBAHandler(OfficeVBAHandler):
    """Microsoft Access specific implementation of VBA operations.

    Handles Access-specific implementations for VBA module management, with special
    consideration for Access's unique behaviors around database and VBA project handling.

    Access differs from Word/Excel in several ways:
    - Uses VBE.ActiveVBProject instead of doc.VBProject
    - No document module equivalent (like ThisDocument/ThisWorkbook)
    - Different handling of database connections and saving
    - Forms handled differently (not supported in VBA editing)
    """

    def __init__(
        self,
        doc_path: str,
        vba_dir: Optional[str] = None,
        encoding: str = "cp1252",
        verbose: bool = False,
        save_headers: bool = False,
        use_rubberduck_folders: bool = False,
        open_folder: bool = False,
        in_file_headers: bool = False,
        skip_empty: bool = False,
        include: Optional[Sequence[str]] = None,
        exclude: Optional[Sequence[str]] = None,
    ):
        """Initialize the Access VBA handler.

        Args:
            doc_path: Path to the Access database
            vba_dir: Directory for VBA files (defaults to current directory)
            encoding: Character encoding for VBA files (default: cp1252)
            verbose: Enable verbose logging
            save_headers: Whether to save VBA component headers to separate files
            use_rubberduck_folders: Whether to use Rubberduck folder structure
            open_folder: Whether to open the VBA directory after export
            in_file_headers: Whether to include headers directly in code files
        """
        try:
            # Let parent handle path resolution
            super().__init__(
                doc_path=doc_path,
                vba_dir=vba_dir,
                encoding=encoding,
                verbose=verbose,
                save_headers=save_headers,
                use_rubberduck_folders=use_rubberduck_folders,
                open_folder=open_folder,
                in_file_headers=in_file_headers,
                skip_empty=skip_empty,
                include=include,
                exclude=exclude,
            )

            # Handle Access-specific initialization
            try:
                # Try to get running instance first
                app = win32com.client.GetActiveObject("Access.Application")
                try:
                    current_db = app.CurrentDb()
                    if current_db and _same_document(self.doc_path, current_db.Name):
                        logger.debug("Using already open database")
                        self.app = app
                        self.doc = current_db
                        self._app_was_running = True
                        self._document_was_open = True
                        return
                except Exception:
                    pass
            except Exception:
                pass

            # If we get here, we need to initialize a new instance
            logger.debug("No existing database connection found, initializing new instance")
            self.initialize_app()
            self.doc = self._open_document_impl()
            logger.debug("Database opened successfully")

        except VBAError:
            raise
        except Exception as e:
            raise VBAError(f"Failed to initialize Access VBA handler: {str(e)}") from e

    @property
    def app_name(self) -> str:
        """Name of the Office application."""
        return "Access"

    @property
    def app_progid(self) -> str:
        """ProgID for COM automation."""
        return "Access.Application"

    @property
    def document_type(self) -> str:
        """Document type string for error messages."""
        return "database"

    def _open_document_impl(self) -> Any:
        """Open database in Access with proper error handling.

        Returns:
            The current database object

        Raises:
            RPCError: If connection to Access is lost
            VBAError: For other database access errors
        """
        try:
            # Check if database is already open
            try:
                current_db = self.app.CurrentDb()
                if current_db and _same_document(self.doc_path, current_db.Name):
                    logger.debug("Using already open database")
                    self._document_was_open = True
                    return current_db
            except Exception:
                pass  # Handle case where no database is open

            logger.debug(f"Opening database: {self.doc_path}")
            self.app.OpenCurrentDatabase(str(self.doc_path))
            return self.app.CurrentDb()

        except Exception as e:
            if check_rpc_error(e):
                raise RPCError(
                    "\nLost connection to Access. The operation will be terminated.\n"
                    "This typically happens if Access was closed via the UI.\n"
                    "To continue:\n"
                    "1. Start Access\n"
                    "2. Run the access-vba command again"
                ) from e
            raise VBAError(f"Failed to open database: {str(e)}") from e

    def get_document_module_name(self) -> str:
        """Get the name of the document module.

        Access databases don't have an equivalent to Word's ThisDocument
        or Excel's ThisWorkbook, so this returns an empty string.
        """
        return ""

    def _after_full_import(self, name: str) -> None:
        """Save the freshly imported module as an Access object (acModule = 5).

        Without this, Access treats the module as a new, unsaved object and asks for
        a name on the next save (issue #122).
        """
        try:
            self.app.DoCmd.Save(5, name)
            logger.debug(f"Saved re-imported module in Access: {name}")
        except Exception as e:
            logger.debug(f"Could not save re-imported module {name} in Access: {e}")

    def _missing_document_module_message(self, name: str) -> str:
        return (
            f"Access has no module named {name}. The code of a form or report cannot be created by "
            f"import: create the form or report in Access and set its 'Has Module' property, then "
            f"import again. An ordinary module needs a name that does not start with Form_ or Report_."
        )

    def save_document(self) -> None:
        """Handle saving in Access.

        Access VBA projects save automatically when modules are modified.
        We only verify the database is still accessible and log appropriately.
        """
        try:
            if self.doc is not None:
                # Just verify database is still open/accessible
                _ = self.app.CurrentDb()
                logger.debug("Database verified accessible - Access auto-saves changes")
        except Exception as e:
            if check_rpc_error(e):
                raise RPCError(self.app_name) from e
            # Don't raise other errors - Access handles saving automatically

    def is_document_open(self) -> bool:
        """Check if the database is still open and accessible.

        Returns:
            bool: True if database is open and accessible

        Raises:
            RPCError: If connection to Access is lost
            DocumentClosedError: If database is closed
        """
        try:
            if self.doc is None:
                return False

            current_db = self.app.CurrentDb()
            return current_db and _same_document(self.doc_path, current_db.Name)

        except Exception as e:
            if check_rpc_error(e):
                raise RPCError(self.app_name) from e
            raise DocumentClosedError(self.document_type) from e


class PowerPointVBAHandler(OfficeVBAHandler):
    """Microsoft PowerPoint specific implementation of VBA operations.

    PowerPoint has a unique VBA project structure:
    - No document-level module (unlike Word's ThisDocument or Excel's ThisWorkbook)
    - Each slide has its own module (e.g., "Slide1", "Slide2")
    - Standard modules, class modules, and forms work the same as other Office apps
    """

    @property
    def app_name(self) -> str:
        """Name of the Office application."""
        return "PowerPoint"

    @property
    def app_progid(self) -> str:
        """ProgID for COM automation."""
        return "PowerPoint.Application"

    def get_document_module_name(self) -> str:
        """Get the name of the presentation module.

        PowerPoint has no document-level module, so return empty string.
        """
        return ""

    def document_is_read_only(self) -> bool:
        """Check if the PowerPoint presentation is read-only.

        PowerPoint doesn't have a direct read-only flag, so we check if the
        presentation is protected for editing.

        Returns:
            bool: True if the presentation is read-only
        """
        try:
            # Check if presentation is read-only
            if self.doc.ReadOnly:
                logger.warning("\nPresentation is opened in read-only mode!")
            return True
        except Exception as e:
            raise VBAError("Failed to check if presentation is read-only") from e

    def _open_document_impl(self) -> Any:
        """Implementation-specific presentation opening logic."""
        try:
            # Check if presentation is already open in app
            for pres in self.app.Presentations:
                if _same_document(self.doc_path, pres.FullName):
                    logger.debug("Using already open presentation")
                    self._document_was_open = True
                    return pres

            # If not found, open it
            logger.debug(f"Opening presentation: {self.doc_path}")
            return self.app.Presentations.Open(str(self.doc_path))

        except Exception as e:
            raise VBAError(f"Failed to open presentation: {str(e)}") from e

    def save_document(self) -> None:
        """Save the presentation if it's open.

        PowerPoint requires specific save handling different from Word/Excel.
        """
        if self.doc is not None:
            try:
                # PowerPoint uses Save() not SaveAs()
                self.doc.Save()
                logger.info("Presentation has been saved and left open for further editing")
            except Exception as e:
                if check_rpc_error(e):
                    raise RPCError(self.app_name) from e
                raise VBAError("Failed to save presentation") from e

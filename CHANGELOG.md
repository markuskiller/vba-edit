# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

**Current pre-release** · [0.6.1a5](https://github.com/markuskiller/vba-edit/releases/tag/v0.6.1a5) · 2026-12-28

This section covers all changes since [0.6.0](https://github.com/markuskiller/vba-edit/releases/tag/v0.6.0).

### Changed

- **Config Generator** uses Tkinter with a dark theme and standard checkboxes. Fresh installations no longer pull in Pillow or ttkbootstrap.

- **Review saved filters before importing or editing with Rubberduck folders.** Patterns without a slash now match only module and file names. In 0.6.0, `--exclude "Vendor*"` could also skip `Vendor/Parser.bas`. Use `--exclude "Vendor*" "Vendor/*"` to keep both the name and folder exclusions. Likewise, `--include "Util*"` could select files under `Utils` during import or watching. Use `--include "Utils/*"` for that folder.
- Ctrl+C during `export` or `import` now returns 130 instead of 0. Interrupting `references` or `check` also returns 130. Stopping a clean `edit` session still returns 0. Bidirectional sessions with unresolved changes return 1. A declined interactive export still returns 0. A missing or declined non-interactive confirmation returns 1.
- `check` returns 1 on failure. `check all` lists missing applications as skipped and returns 1 if none are installed or any installed application fails.
- Commands now stop before opening a document if the TOML file is empty or contains unsupported sections, unknown keys or values of the wrong type. UTF-8 files with a byte order mark are accepted.
- `references import --sync` requires a references list or a recognisable empty vba-edit export. Use `references = []` to explicitly request removal of all non-default references. Sync validates every entry before changing references. A version difference keeps the installed library, reports both versions and blocks removals with exit code 1. With `--force-overwrite` or `force_overwrite = true` under `[references]`, sync warns and proceeds. This also allows removals of default references and sync from filtered exports. A failed addition always prevents removals.
- The English and German upgrade guides cover changes since 0.5.1, including migration examples for filters and script exit codes. Installation instructions distinguish pre-releases on TestPyPI from stable versions on PyPI. The verification guide explains SmartScreen warnings for unsigned executables, when to stop and how to verify a release. The security contact has been corrected.

### Fixed

- Invalid encodings are rejected before export or editing. Source files are encoded before replacement so a failed conversion preserves the original. An explicit `--encoding` takes precedence over configured encoding detection.
- Edit sessions recognise local paths with different capitalisation and keep tracking documents opened from a local path when Office returns a cloud URL. A later command can reuse an open file when OneDrive identifies the same local copy. Synced VBA folders prompt you to select **Always keep on this device** unless Windows already marks the folder as pinned. Reference commands work on the active cloud document with an explicit local TOML path where needed.
- Headerless modules retain code that resembles header metadata. Inline headers are recognised after leading comments or a UTF-8 byte order mark, even on systems using a different Windows code page. Bidirectional editing supports non-ASCII VBA identifiers, preserves first-line indentation and writes the same CRLF line endings as one-way export.
- UserForm header requirements are checked before writing files. Export reuses the open document during confirmation and reports successful writes even if temporary file cleanup is delayed.
- A cancelled or failed export closes documents opened for that operation. An existing PowerPoint session stays open.
- Reference imports recognise existing libraries by path. Plain import skips an existing GUID regardless of version. Empty exports now contain an explicit list.
- Settings under `[references]` apply only to reference commands. These commands avoid unnecessary saves and release applications they started. `--with-references` resolves `{file.vbaproject}` before locating the references file.
- Active-document placeholders resolve before directories and logs are created. Reference filenames also support placeholders. Editing an empty project creates its watch directory. Import rejects a missing source directory and closes a document it opened to resolve the project name. Relative workbook paths work with `--xlwings`, and Config Generator correctly quotes paths containing apostrophes.
- Access detects multiple open databases. Office disconnects are recognised by error code across Windows languages.
- `references` shows help when invoked alone and accepts common options before its subcommand, including `-r` for export and import. Help, console output and logs preserve literal brackets in options, paths and Windows errors. Word and PowerPoint examples use macro-enabled formats.
- Corrected handbook guidance on xlwings, configuration and UserForm headers, and pinned README images to a specific commit.

### Security

- Windows builds use a committed `uv.lock`. CI checks distribution ages against a seven-day minimum and audits installed dependencies. Package builds and wrapper recovery use audited build tools. Dependabot proposes weekly updates with a seven-day cooldown for routine Python version updates.
- pip and uvx continue to resolve compatible dependencies in the user's environment. Only the documentation screenshot tool uses Pillow.

### Maintenance

- The English and German handbooks share a Python installation script in CI and on Read the Docs. The `latest` edition follows `dev` independently of the published preview.

- Package and Windows binary builds share release checks. Manual wrapper recovery uses the published tag. Successive pre-releases can update the handbook branch, and handbook builds report GitHub verification failures.
- Aligned changelog links with release tags and shipped licence files in each wrapper. Source archives omit the incomplete test suite. The wheel ships security and author documents separately from licences. Binary builds require a project version and leave the licence file unchanged.
- Unit tests no longer start Office. Integration tests check running applications before execution and limit cleanup to test documents and instances. CLI tests exercise the checkout across all four applications. Live Office tests no longer use a timeout that terminates the test runner before cleanup.
- CI now checks release scripts, handbook commands and more Python files for formatting. Removed unused helpers.

## [0.6.0] - 2026-12-19

### Added

- **[Interactive handbook](https://vba-edit.readthedocs.io/)** in English and Swiss Standard German. Switch between Office applications and between `uvx`, installed commands and Windows executables. Replay recorded sessions and switch languages on the same page.

- **Experimental Bidirectional Editing** (`edit --bidirectional`): Keeps the source files and the live VBA project in sync in both directions: saved file edits reach Office, and code edited in the VBA editor is written back to the source files
  - Available in all four apps (`excel-vba`, `word-vba`, `powerpoint-vba`, `access-vba`); one-way `edit` remains the default
  - Supports standard modules and Excel workbook/worksheet and Word `ThisDocument` code; classes, UserForms, Access form/report code and references are not synchronized
  - A change is only applied when the other side is unchanged since the last sync; conflicts, renames, moves and deletions are paused instead of overwritten, with both versions preserved under `<vba-directory>/.vba-edit/conflicts/`
  - Paused modules are resolved one at a time on restart with `--sync-resolve office|files --sync-component NAME`
  - Also available as `bidirectional = true` in the `[general]` section of TOML config files
  - Cannot be combined with `--xlwings`, `--with-references` or `--detect-encoding`

- **Focus-Loss Trigger for Experimental Bidirectional Editing** (`edit --bidirectional`): VBE code edits are written to the source files as soon as the Office application loses focus, instead of only after settling for about five seconds ([PR #123](https://github.com/markuskiller/vba-edit/pull/123), thank you @russ-who!)
  - Only exports are sped up; source file changes and conflicts are still handled after settling, and the per-module baselines keep deciding what is safe to write
  - Falls back to the polling scans alone when the focus monitor cannot be started
  - The polling scans in between no longer re-read code that Excel, Word or PowerPoint report as unchanged since the last save (`VBProject.Saved` / `VBComponent.Saved`), which keeps large projects responsive; every module is still read when Office loses focus and about every 30 seconds. Access modules are always read (idea from @russ-who's two-way editing branch)
  - Plain `edit` without `--bidirectional` remains one-way

- **Module Filtering** (`--include` / `--exclude`): Control exactly which VBA modules `edit`, `export` and `import` touch ([Issue #77](https://github.com/markuskiller/vba-edit/issues/77))
  - Patterns are case-insensitive shell globs matched against the module name (`Module1`), the file name (`Helpers_*.cls`) and the path relative to `--vba-directory` (`Utils/*` with `--rubberduck-folders`)
  - `--include` keeps only matching modules; `--exclude` drops matching modules and is applied after `--include`; both accept several patterns and can be repeated
  - On `import`: re-import only the files you changed (`excel-vba import --include "mod_10*.bas" helper.cls`), e.g. after an intensive editing session in VS Code
  - On `edit`: exclusions apply to the initial export and to every watcher event, including file deletions, so third-party modules and locked forms stay untouched; also honoured by the experimental `--bidirectional` mode
  - A UserForm's `.frx` binary always follows the decision made for its `.frm` file
  - Available as `include = [...]` / `exclude = [...]` in the `[general]` section of TOML config files and as text fields in the Config Generator GUI; command-line patterns override config patterns
  - Not supported by the `--xlwings` wrapper (a warning is shown and the patterns are ignored)

- **Python 3.15 Support**: Python 3.15 is fully supported; the test suite runs against the final 3.15 release in CI, and vba-edit and all satellite packages (`excel-vba`, `word-vba`, ...) declare it in their classifiers

### Changed

- **`export` leaves open documents open**: a document that was already open when `export` ran is attached to and left open afterwards, and an Office application that was already running is no longer quit. Previously the document was closed without saving, which discarded unsaved changes. Only documents and applications that `export` opened itself are closed (`--keep-open` still keeps those open too)

- **Class modules are re-imported only when needed** ([Issue #122](https://github.com/markuskiller/vba-edit/issues/122)): `import` and `edit` compare the header of a class module file with the module's current header and replace the code in place when they match and the code carries no member attributes. Only a changed header or member attributes (`VB_UserMemId`, `VB_VarHelpID`, ...) trigger the remove-and-import, which only `VBComponents.Import` can apply. In Access the re-imported module is saved (`DoCmd.Save acModule`) so the next save no longer asks for a module name; thank you @russ-who for the analysis

- **`import` reports failures**: the command ends with a summary (`Imported 4 of 5 VBA files; 1 failed: ...`) and a non-zero exit code when a file could not be imported, instead of exiting 0 while the error scrolled past

- **Help text**: the "early release" warning became "Beta software: back up important files before use", and the usage synopses list `--skip-empty` and `--with-references`

- **Python 3.10 is no longer supported**: Python 3.10 reached end of life on 2026-10-01; the minimum supported version is now Python 3.11
  - The fixed Pillow and `filelock` releases (see Security) require Python 3.11 or later, so Python 3.10 could no longer pass the security audit
  - The `tomli` backport is no longer a dependency; configuration and reference files are read with the standard library's `tomllib`

- **Config Generator requires `ttkbootstrap` 2.2.4 or later** (previously 1.10.0): it remains part of the standard install

- **Config Generator Version Display**: The Config Generator now shows the active vba-edit version in the window title, header, TOML preview, and saved configuration files

### Fixed

- **UserForms Lost on Import**: importing a `.frm` whose header was not available (exported without a header option, or with `--save-headers`) removed the form and left an empty `UserForm1` behind while reporting success. UserForms are now imported with a real `Import` in both header modes, and a `.frm` without any header is refused with a clear message

- **Separate `.header` Files Ignored on Import**: `import` looked for `<Name>.bas.header` while `export --save-headers` writes `<Name>.header`, so headers were never applied and class modules were re-created with default attributes. Import now finds the files export writes, in both header modes

- **UserForms in Rubberduck Folders**: with `--rubberduck-folders`, `export` wrote a UserForm's `.frm` (and `.header`) into its `@Folder` subfolder but left the `.frx` binary in the VBA directory root, where `import` never looked for it. The `.frx` now follows the `.frm` into its folder; trees exported by earlier versions still import, because the root is checked as a fallback
  - `edit` with `--rubberduck-folders` re-exported every module on start (the existence check only looked in the root) and the header-mode cleanup tried to delete each `.header` file twice; both look into the subfolders now
  - Files in dot-folders below the VBA directory (`.vba-edit/` state of bidirectional mode, import staging) are ignored by `import` and the `edit` watcher

- **Failed Updates No Longer Empty a Module**: when replacing a module's code fails half-way, the previous code is put back (previously the module could be left empty)

- **Import Errors No Longer Create Stray Modules**: a failure while updating an existing module surfaces as an error; previously it fell through to "create a new module", which added `Class1`/`Module1` duplicates

- **Access "Multiple Databases Open" Check**: the check used a call that always failed silently (`GetObject("Access.Application")`) and therefore never ran; it now uses `GetActiveObject`

- **Access Form and Report Code Not Imported**: `import` and `edit` now update the code of Access forms and reports (`Form_<name>.cls`, `Report_<name>.cls`) in place ([PR #117](https://github.com/markuskiller/vba-edit/pull/117), thank you @russ-who!)
  - Previously these files were treated as class modules: the form code stayed unchanged, a stray class module (`Class1`) was added to the database, and the import still reported success
  - The existing module decides how a file is imported, so ordinary modules that merely carry a `Form_` or `Report_` name keep working, and document modules in Excel, Word and PowerPoint are recognized even without a header or a default name
  - Importing code for a form or report that does not exist now fails with a clear message; create the form or report in Access first (property "Has Module")
  - A failed update restores the previous code of the form or report module

- **`access-vba references` Did Not Work**: every `references` subcommand, and `--with-references` on `export`, `import` and `edit`, ended with "Document object does not support VBA projects" in Access, because an Access database object has no VBA project of its own. The project is now taken from the Access application
  - A database that is already open in Access is used as it is and left open
  - The `document` entry in an exported references file is the file name of the database, not its full path

- **`references -f FILE` Closed an Open Document Without Saving**: when the document named with `--file` was already open in Excel, Word or PowerPoint, the `references` commands closed it afterwards and discarded unsaved changes. An open document is now used as it is and left open

- **`--with-references` Did Nothing on `export` and `import`**: `export --with-references` closed the document before reading its references, and `import --with-references` tried to restore them before the document was open. Both ended with a "Could not export/import references" warning and exit code 0, without a references file being written or applied (Access `import` excepted). The references are now handled while the document is open

- **`powerpoint-vba export` Left the Presentation Open**: closing failed with "Close() got an unexpected keyword argument 'SaveChanges'", so the presentation, and a PowerPoint that vba-edit had started, stayed open after every export

- **`no_color` in Config Files Had No Effect**: `no_color = true` in the `[general]` section now switches colors off like `--no-color`

- **Config File Paths**: the document path and the `{file.path}` placeholder could point to different folders
  - `{config.path}` can now be used in `file` (`file = "{config.path}/MyWorkbook.xlsm"`), so a config file works from any directory
  - With a relative `file`, `{file.path}` was derived from the folder of the config file although the document is opened relative to the current directory; both now refer to the same location
  - Relative paths remain relative to the directory the command is run in

- **Second Excel Workbook With the Same Name**: Excel cannot open two workbooks with the same file name and returns nothing when asked to. The commands failed with `'NoneType' object has no attribute 'VBProject'` (or "No active workbook found" for `references`); they now name the workbook that is in the way

- **`check` Could Delete Files in the Current Directory**: the check created its scratch file as `test.accdb`, `test.xlsm`, `test.docm` or `test.pptm` in the current directory, deleted an existing `test.accdb` first, removed the file of that name afterwards, and quit the application even when the user had it open
  - The scratch file is now created in a temporary folder that only this check uses, and the folder is removed afterwards
  - An application that was already running is left running; only the scratch document is closed
  - If Access already has a database open, the check reads that database's VBA project and creates nothing

- **Unreadable Config File Did Not Stop the Command**: a `--conf` file that was missing or not valid TOML printed an error, after which the command ran on default settings, that is on the active document and the folder next to it. The command now stops with exit code 1 before any document is touched

- **Class Modules and UserForms Could Be Lost When a Re-Import Failed**: a UserForm, or a class module whose header changed, is replaced by removing it and importing the file. If that import failed, the component was gone, and a batch `import` then saved the document in that state
  - The component is exported to a temporary folder first (a UserForm with its `.frx`) and imported again if the replacement cannot be imported; the file is reported as failed and the document keeps the original
  - Anything the failed import left behind (such as an empty `UserForm1`) is removed before the original is put back
  - If the original cannot be put back either, the message names the folder that holds the copy
  - A component that cannot be exported is not replaced at all

- **Header Cleanup Ignored `--include` / `--exclude`**: switching the header mode deleted every `.header` file in the VBA directory, including those of modules outside the module filter, which left their code files without the header they need for import. Headers of filtered-out modules are kept now

- **`--encoding` Did Not Convert, `--detect-encoding` Did Not Detect**: the encoding given with `--encoding` was also used for the files the VBA editor itself writes and reads, which are always in the Windows code page. With `--encoding utf-8`, a module containing a non-ASCII character failed to export or was garbled, and a class or UserForm was handed to Office as UTF-8. `--detect-encoding` read every file in the system's default encoding
  - `--encoding` now names the encoding of the files in the VBA directory only; code is converted between it and the code page of the VBA editor in both directions
  - `--detect-encoding` detects the encoding of each file (byte order mark, valid UTF-8, otherwise the code page). On export, an existing file keeps its encoding and a new file is written in the code page
  - A UserForm file that the VBA editor could not read correctly as it is (another encoding) is imported from a converted copy
  - A character that the code page cannot represent stops the import of a class module or UserForm with a message that names it, before the existing component is removed
  - `vba_metadata.json` records the encoding each file was written in, and `"encoding_mode": "detect"` for `--detect-encoding`
  - Bidirectional editing reads Office's exports in the code page as well

- **Failures Were Reported as Success**: several commands ended with exit code 0 although part of the work had failed
  - `export` (and the first export of `edit`): if components cannot be exported, the others are still written, then the command ends with "N of M VBA components could not be exported: ..." and exit code 1. Previously the errors were only logged, even when no component could be exported
  - `references import` (with or without `--sync`): exit code 1 if a reference could not be processed, after the document was saved with the references that could
  - `export --with-references` and `import --with-references`: exit code 1 if the references could not be written or restored; the code is still transferred, and `export` closes the document it opened

- **New Class Modules Lost Their Attributes With `--save-headers`**: a class that was new to the document and had a separate `.header` file was created empty and filled with the code, so attributes such as `VB_PredeclaredId = True` were not applied (they were with `--in-file-headers`). It is now imported together with its header in both modes

- **Rubberduck Folder Not Applied on Complete Imports**: with `--rubberduck-folders`, a UserForm, a new class and a re-imported class with in-file headers were imported with the `@Folder` annotation from the file instead of the folder the file is in. Moving such a file to another folder now moves the module, as it already did for standard modules

- **References Added During an Edit Session Were Not Saved**: with `edit --with-references`, saving the references file added the new references to the document but did not save it, so they were lost if the document was closed without a later code change. The document is saved after references were added. (As before, removing an entry from the file does not remove the reference; use `references import --sync`.)

- **Bidirectional Pause Message**: the message for a paused component suggested that `--sync-resolve` settles every pause. It now says that a moved, renamed or deleted component needs a step by the user first; the steps are in the guide and pinned by tests

- **Symbols in Redirected Output**: messages containing `✓` or `⚠` made a command fail with a `UnicodeEncodeError` (reported as "Unexpected error", exit code 1) when its output was piped or redirected to a file on a system with an ANSI code page, for example `excel-vba references validate > result.txt`. Characters the output encoding cannot represent are now replaced

### Security

- **Pillow advisories via `ttkbootstrap`**: Pillow 12.x is affected by advisories fixed only in Pillow 13.0.0 (released 2026-10-16), which older `ttkbootstrap` releases excluded with a `pillow<13` pin
  - `ttkbootstrap` 2.2.4 lifted the pin ([ttkbootstrap#1350](https://github.com/israel-dryer/ttkbootstrap/pull/1350)); vba-edit now requires `ttkbootstrap>=2.2.4` and `pillow>=13.0.0`, so an upgrade always brings in the fixed Pillow
  - vba-edit never opens user-supplied images; Pillow is only used by `ttkbootstrap` for its own bundled theme assets, so the practical exposure was low

- **`filelock` advisories (development dependency)**: the minimum is raised to `filelock` 4.2.1, the first release with the fixes

## [0.5.1] - 2026-05-17

### Added

- **Config Generator GUI** (`config-gen`): New interactive form for generating vba-edit TOML configuration files without manually editing text
  - Available as a subcommand on all four apps: `excel-vba config-gen`, `word-vba config-gen`, `access-vba config-gen`, `powerpoint-vba config-gen`
  - App-aware form: file picker filters, xlwings toggle (Excel only), UserForms notice (Access)
  - Live TOML preview updates as you fill in the form, with a draggable divider to resize the preview area
  - Open and edit an existing config file directly in the form
  - Save the generated config as a `.toml` file ready to use with `--conf`
  - GUI framework (`ttkbootstrap`) is included in the standard install — no extras required

### Changed

- **App-Specific Icons**: Windows executables and Config Generator windows now use distinct icons for Excel, Word, PowerPoint, and Access
  - The generic `vba-edit` icon remains the fallback for shared/package contexts
  - Makes downloaded `.exe` files easier to distinguish in File Explorer, the taskbar, and window lists

### Fixed

- **References Not Saved to Disk**: `references add`, `references import`, and `references remove` now save the document after making changes, so reference updates survive the next time the file is opened ([Issue #99](https://github.com/markuskiller/vba-edit/issues/99))
  - Previously the document was closed with `SaveChanges=False`, silently discarding every reference change

- **UserForm Export Error on Same-Directory Workbooks**: Fixed `[WinError 32]` crash when exporting from a workbook located in the same folder as the VBA output directory ([Issue #93](https://github.com/markuskiller/vba-edit/issues/93), related: [#83](https://github.com/markuskiller/vba-edit/issues/83))
  - The v0.4.4 fix only covered the import path; export had the same problem when `vba-dir` equals the workbook directory
  - Export now detects when source and target `.frx` are the same file and skips the redundant copy

## [0.5.0] - 2026-04-05

### Added

- **VBA Reference Manager**: New `references` command to manage VBA library references across all Office apps
  - `references list` — Display all references with name, GUID, version, path, and status
  - `references export` — Save references to a shareable TOML file (default: `{document}_refs.toml`)
  - `references import` — Add references from a TOML file to replicate setups across documents or machines
  - Supports both GUID-based references (installed COM libraries) and file-path references (custom templates, add-ins)
  - Default references without a GUID (like Word's Normal) are automatically excluded from export with a clear note
  - Use `--refs-file / -r` to specify a custom TOML file path
  - Works with all four Office apps: Excel, Word, PowerPoint, and Access
  - Makes reference dependencies trackable in version control alongside VBA code
- **Reference Classification & Filtering**: References are now classified as `default`, `installed`, or `custom` with composable filters
  - `--no-default` — Hide default references (VBA, host app, stdole, Office, Normal)
  - `--no-installed` — Hide installed COM library references (registered on the system)
  - `--no-custom` — Hide custom file-path references (e.g. `.docm`/`.dotm` templates)
  - Category tags displayed next to each reference in `references list` output
  - When filters are active, output shows which filters are applied and how many references are hidden (e.g. "5 of 7 shown, filters: --no-default")
- **Reference Validation**: New `references validate` subcommand to check for broken or missing references
- **Add & Remove References**: New subcommands for direct reference management
  - `references add LIBRARY` — Add a reference by file path (e.g. `.xlam`, `.dotm`, `.dll`)
  - `references remove NAME` — Remove a reference by name
- **Automatic Reference Sync** (`--with-references`): Opt-in flag to include VBA references alongside code during `export`, `import`, and `edit` operations
  - On `export`: saves references to a TOML file alongside your VBA code files
  - On `import`: restores references from the TOML file before importing code
  - On `edit`: watches the TOML file for changes and syncs references back to Office on save
  - TOML file includes metadata (version, timestamp, source document, active filters) for traceability
- **Reference Sync Mode** (`--sync` on `references import`): Make a document's references match a TOML file exactly — adds missing references and removes extras
  - Default references (VBA, host app, stdole) are protected and never removed unless `--force-overwrite` is also specified
  - Refuses to sync from a filtered TOML export unless `--force-overwrite` is used, preventing accidental removal of excluded categories
- **Skip Empty Modules** (`--skip-empty`): New flag for `export` and `import` commands to skip modules with no code ([Issue #63](https://github.com/markuskiller/vba-edit/issues/63))
  - Particularly useful for Excel workbooks where every worksheet creates a module — even empty ones
  - On `export`: modules with no code (e.g. `Sheet2`, `Sheet3`) are not written to files
  - On `import`: files that contain only a module header and no actual code are skipped
  - Has no effect on `edit` mode
- **Configuration File Support for References**: Reference filter options (`--refs-file`, `--no-default`, `--no-installed`, `--no-custom`) can now be set in configuration files using a new `[references]` section
- **Extended Configuration Keys**: Added `skip_empty`, `force_overwrite`, `save_metadata`, `detect_encoding`, and `with_references` to the `[general]` section of configuration files

### Changed

- **Development Status**: Project classifier updated from Alpha to Beta on PyPI, reflecting growing stability and adoption
- **Robust Config Merging**: Command-line arguments now reliably override configuration file settings for all option types, including boolean flags like `--verbose` and `--rubberduck-folders`

### Removed

- **Legacy Configuration Placeholders**: Removed deprecated placeholders `{general.file.name}`, `{general.file.fullname}`, `{general.file.path}`, and `{vbaproject}` — use `{file.name}`, `{file.fullname}`, `{file.path}`, and `{file.vbaproject}` instead (deprecated since v0.4.1)

### Fixed

- **Encoding Detection**: ASCII-only VBA files are no longer misidentified as UTF-8
  - Files containing only ASCII characters (the majority of English-language VBA code) now correctly report the Windows system code page (e.g. `cp1252`) rather than `utf-8`
  - Prevents potential encoding mismatches when files are shared or re-imported

### Security

- **Trusted Publishers**: PyPI and TestPyPI uploads use OpenID Connect (OIDC) authentication
- **PEP 740 Attestations**: Every published package includes cryptographically signed provenance, proving it was built by the official GitHub Actions workflow
- **Supply Chain Hardening**: Added `pip-audit` security scan to the publish pipeline and `--no-upx` to binary builds to reduce antivirus false positives

## [0.4.4] - 2026-03-13

### Added

- **`uvx` Support via Satellite Entry-Point Packages**: All four tools are now available on PyPI as standalone packages — `excel-vba`, `word-vba`, `powerpoint-vba`, `access-vba`
  - Run any tool instantly without installing: `uvx excel-vba edit`, `uvx word-vba edit`, etc.
  - Each package automatically pulls in the `vba-edit` core — no separate install step needed
  - Ideal for one-off use, scripts, and CI/CD pipelines
- **VS Code Settings Guidance**: Added recommended VS Code configuration to README
  - Correct encoding (`windows1252`) and file-type associations for `.bas`, `.cls`, `.frm` files

### Fixed

- **UserForm Import Error on Same-Directory Workbooks**: Fixed `[WinError 32]` crash when importing from a workbook located in the same folder as the executable (or when `vba-dir` equals the workbook directory) ([Issue #83](https://github.com/markuskiller/vba-edit/issues/83))
  - Excel locks `.frx` binary files while open; the tool now detects when source and target are the same file and skips the redundant copy
  - Thanks to [@erikvanhimbergen](https://github.com/erikvanhimbergen) for the report and fix ([PR #84](https://github.com/markuskiller/vba-edit/pull/84))

## [0.4.3] - 2026-03-07

### Changed

- **Python 3.9 Support Dropped**: Python 3.9 reached end-of-life in October 2025 and is no longer supported
  - Minimum supported version is now Python 3.10
- **Improved CLI Consistency**: All four Office tools (Excel, Word, PowerPoint, Access) now share a unified command-line handling layer
  - Commands, options, and their behaviour are more consistent across tools
  - Improves code maintainability and simplifies future cli feature enhancements
  - Many thanks to [@onderhold](https://github.com/onderhold)

### Fixed

- **Configuration File Precedence**: Config file values are no longer silently ignored when CLI arguments have defaults ([Issue #61](https://github.com/markuskiller/vba-edit/issues/61))
  - Settings in a config file (e.g. `in-file-headers = true`) now take effect as expected when not overridden on the command line
  - Explicitly passing a conflicting flag on the command line still correctly takes precedence over the config file

### Security

- **Dependency Update**: Updated `filelock` to resolve a known vulnerability ([GHSA-w853-jp5j-5j7f](https://github.com/advisories/GHSA-w853-jp5j-5j7f))

## [0.4.2] - 2025-11-27

### Fixed

- **Rich Markup Error**: Fixed crash when processing file paths containing brackets ([Issue #43](https://github.com/markuskiller/vba-edit/issues/43), [Issue #46](https://github.com/markuskiller/vba-edit/issues/46))
  - Application no longer crashes with Rich markup errors during file operations
  - Excel binary workbook format (.xlsb) now works correctly ([Issue #46](https://github.com/markuskiller/vba-edit/issues/46) specific case)
  - All macro-enabled formats (.xlsm, .xlsb, .xls) function properly
  - Thanks to [@DjunaPix](https://github.com/DjunaPix) for reporting [Issue #46](https://github.com/markuskiller/vba-edit/issues/46)
- **Import Messages**: Reduced duplicate "Document has been saved" messages
  - Now displays once instead of three times during import operations
  - Makes import output cleaner and less confusing

## [0.4.1] - 2025-10-17

### Added

- **Support for Python 3.14**: Full compatibility with the latest Python release ([Issue #23](https://github.com/markuskiller/vba-edit/issues/23))
- **Windows Binaries**: Pre-built executables for instant use without Python
  - Four separate tools: `excel-vba.exe`, `word-vba.exe`, `access-vba.exe`, `powerpoint-vba.exe`
  - SHA256 checksums and GitHub Attestations for security verification
  - Software Bill of Materials (SBOM) included with each release
  - See **[Issue #24](https://github.com/markuskiller/vba-edit/issues/24)** about expected antivirus warnings for unsigned binaries
- **Colorized Terminal Output**: Professional CLI appearance with uv/ruff-style colors
  - Success messages in green with checkmarks (✓)
  - Error messages in red with X marks (✗)
  - Warning messages in yellow with warning symbols (⚠)
  - Syntax highlighting in help text for better readability
  - Technical terms (TOML, JSON, VBA) highlighted in cyan
  - Example commands shown in dim gray for easy scanning
  - Automatically disabled when piped or redirected
  - Use `--no-color` flag to disable manually
  - Works reasonably well for `--help` texts but is still experimental for console logging output (`RichFormatter` presets interfere with custom color pattern)
- **Automatic Header Detection**: Import command now works without manual header flags
  - Automatically detects VBA headers in code files (VERSION/BEGIN/Attribute lines)
  - Falls back to separate `.header` files when needed
  - Creates minimal headers automatically if neither format exists
  - Warns about conflicting configurations when both formats present
- **Improved Help Display**: Redesigned help output for better usability
  - Options organized into clear groups (File Options, Configuration, Encoding, etc.)
  - Design by [@onderhold](https://github.com/onderhold)
  - Main help shows concise overview with practical examples
  - Command-specific help displays only relevant options
- **UserForm Protection**: Automatic safeguards prevent accidental corruption of UserForm binary files
  - Exported `.frx` files are marked read-only to prevent accidental modification
  - Clear warnings displayed when UserForms are exported
  - Edit mode ignores `.frx` files during file watching
  - Seamless re-export workflow when forms are modified in Office VBA editor
  - Prevents permanent UserForm deletion caused by corrupted binary files
- **Security Documentation**: Comprehensive guides for secure usage
  - Binary verification instructions with multiple methods
  - Vulnerability reporting process documented
  - Best practices for secure usage included

### Changed

- **Export Behavior**: Documents now close automatically after export completes
  - Prevents accumulation of open Office windows during batch operations
  - Use `--keep-open` flag to keep document open for VBA editor inspection
  - Only affects `export` command (edit/import commands keep documents open as before)
  - Makes export workflow cleaner and more CI/CD friendly
- **Metadata Saving**: `-m/--save-metadata` option now available in both `edit` and `export` commands
  - Previously only available in `edit` mode
  - Makes workflows more consistent across commands
- **Configuration Placeholders**: Simplified placeholder names for config files
  - Use `{file.name}`, `{file.fullname}`, `{file.path}` instead of `{general.file.*}`
  - Use `{file.vbaproject}` instead of `{vbaproject}`
  - Old placeholders still work (will be removed in v0.5.0)
- **Option Visibility**: Options now only appear on commands where they're actually used
  - Folder options (`--rubberduck-folders`, `--open-folder`) only show on relevant commands
  - `--open-folder` now works with `edit`, `import`, and `export` commands
  - Reduces clutter and confusion in help output

### Fixed

- **[Issue #20](https://github.com/markuskiller/vba-edit/issues/20)**: Fixed crash when running `check` command
  - All entry points now handle `check` command correctly
- **[Issue #21](https://github.com/markuskiller/vba-edit/issues/21)**: Commands no longer show irrelevant options
  - Each command displays only options that work with it
- **CI/CD Reliability**: Improved test stability on GitHub Actions
  - Added subprocess timeouts to prevent intermittent hangs
  - Increased test timeouts for slower CI runners

### Security

- **Automated Dependency Updates**: Dependabot monitors for security issues
  - Weekly checks for outdated dependencies
  - Automatic pull requests for security updates
- **GitHub Actions Security**: Workflows use minimal required permissions
  - Follows principle of least privilege
  - Reduces risk if workflow is compromised
- **Binary Verification**: Multiple methods to verify download authenticity
  - SHA256 checksums included with releases
  - GitHub Attestations prove binaries built by official workflow
  - SBOM documents all included dependencies
- **Vulnerability Reporting**: Clear process for security issues
  - Response within 48 hours
  - Private disclosure via GitHub Security Advisories
  - Documented timeline for fixes

## [0.4.0] - 2025-10-06

### Added
- new option `--in-file-headers`: embedding VBA headers in code files ([@onderhold](https://github.com/onderhold))
- new option `--rubberduck-folders`: support for RubberduckVBA-style `@Folder` annotations and folder organization ([Issue #9](https://github.com/markuskiller/vba-edit/issues/9)) ([@onderhold](https://github.com/onderhold))
- new option `--conf`: support for config files  ([@onderhold](https://github.com/onderhold))
- new option `--force-overwrite`: skip safety prompts for automated exports (CI/CD friendly)
- Automatic warnings before overwriting existing VBA files
- Detection and warning when header storage mode changes between exports
- Automatic cleanup of orphaned `.header` files when switching modes
- Enhanced UserForm validation - prevents export without proper header handling (`--in-file-headers` or `--save-headers`)
- Better support for VBA class modules with custom attributes ([@onderhold](https://github.com/onderhold))
- Enhanced `VB_PredeclaredId` handling for class modules ([@onderhold](https://github.com/onderhold))
- Support for macro-enabled MS PowerPoint documents
- `check all` subcommand for cli entry points, which processes all suported MS Office apps in a single call (replaces calling `python -m vba_edit.utils`)
- Option to show program's version number and exit added to all cli interfaces (`--version`)
- Metadata tracking: exports now save `header_mode` to detect configuration changes between runs
- **Build**: Added version file generation support to `create_binaries.py` for Windows executables

### Changed
- Improved version control compatibility with embedded headers ([@onderhold](https://github.com/onderhold))
- Streamlined project setup by extending pyproject.toml and .gitignore, while reducing requirements.txt to the bare minimum that VS Code needs. Thus setup.cfg became superfluous. ([@onderhold](https://github.com/onderhold))
- Some refactoring: handling common cli options now in separate module cli_common.py ([@onderhold](https://github.com/onderhold))
- Refactored warning handling logic into centralized helper function (`handle_export_with_warnings()` in `cli_common.py`)
- Core logic (`office_vba.py`) now raises `VBAExportWarning` exceptions instead of handling user interaction
- CLI layer handles all user prompts via shared helper, eliminating code duplication across entry points
- **[Issue #14](https://github.com/markuskiller/vba-edit/issues/14)**: The watchgod library is no longer actively developed and has been superseded by watchfiles. The dependency has been replaced with watchfiles ([@onderhold](https://github.com/onderhold))

### Fixed
- **[Issue #16](https://github.com/markuskiller/vba-edit/issues/16)**: Hidden member attributes (VB_VarHelpID, VB_VarDescription, VB_UserMemId) no longer appear in VBA editor after import. These attributes are legal in exported VBA files but cause syntax errors when written directly into modules. Solution: filter all member-level Attribute lines from code sections before calling AddFromString(). (Reported by [@takutta](https://github.com/takutta), [@loehnertj](https://github.com/loehnertj))
- **[Issue #11](https://github.com/markuskiller/vba-edit/issues/11)**: Verified `--in-file-headers` feature works correctly for LSP tool compatibility (VBA Pro extension support)
- **UserForm parsing**: Fixed case-sensitive BEGIN block matching - now handles both "BEGIN" (class modules) and "Begin {GUID} FormName" (UserForms) correctly
- fix check for form safety on `export` (if edit command is run without `--save-headers` option, forms cannot be processed correctly -> check for forms and abort if `--save-headers` is not enabled)
- fix header file handling (`--save-headers`) in already populated `--vba-directory` (only 1 header file was created rather than one per *.cls, *.bas or *.frm file) - calling it on empty `--vba-directory` worked as expected
- `--in-file-headers` validation now correctly allows UserForm exports (was incorrectly rejected even when flag was set)
- Boolean logic error in `_check_form_safety()` that caused false rejections

### Data loss prevention
- Export operations now require explicit user confirmation when:
  - Overwriting existing VBA files (prevents accidental data loss)
  - Changing header storage modes (prevents configuration drift and orphaned files)
- Confirmation prompts can be bypassed with `--force-overwrite` flag for automation or for backward compatibility scenarios with `vba-edit<0.4.0` or `xlwings vba edit`

## [0.3.0] - 2025-01-19

### Added

- new command ``check``: e.g. ``word-vba check`` detects if 'Trust Access to Word VBA project object model' is enabled (available for all entry points)
- ACCESS: basic support for MS Access databases (standard modules ``*.bas`` and class modules ``*.cls`` are supported)
- ``--save-headers`` command-line option, supporting a comprehensive handling of headers ([Issue #11](https://github.com/markuskiller/vba-edit/issues/11))
- new files created in ``--vba-directory`` are now automatically synced back to MS Office VBA editor in ``*-vba edit`` mode (previously, only file deletions were monitored and synced)
- better tests for utils.py and office_vba.py

### Fixed

- Bug Fix for [Issue #10](https://github.com/markuskiller/vba-edit/issues/10): Different VBA types are now properly recognised and minimal header sections generated before importing code back into the MS Office VBA editor ensures correct placement of 'Document modules' and 'Class modules' which are all exported as ``.cls`` files. (thanks to [@takutta](https://github.com/takutta) for testing and reporting)
- In previous versions ``.frm`` were exported and code could be edited, however, when imported back to MS Office VBA editor, forms were not processed correctly due to a lack of header handling

## [0.2.1] - 2024-12-09

### Fixed

- WORD: fixed removing of headers before saving exported file to disk and making sure that there is no attempt at removing headers when changed file is reimported`
- While ``excel-vba`` edit does not overwrite files in ``edit`` mode (>=v0.2.0), ``word-vba edit`` still did. That's fixed now.
- WORD & EXCEL: when files are deleted from ``--vba-directory`` in ``edit`` mode those files are now also deleted in VBA editor of the respective office application (which aligns with ``xlwings vba edit`` implementation)
- improved credit to original ``xlwings`` project by adding an inline comment closer to OfficeVBAHandler, which contains the core VBA interaction logic that was inspired by ``xlwings``

## [0.2.0] - 2024-12-08

### Added

- basic tests for entry points ``word-vba`` & ``excel-vba``
- introducing binary distribution cli tools on Windows
- ``excel-vba`` no longer relies on xlwings being installed
- ``xlwings`` is now an optional import
- ``--xlwings|-x`` command-line option to be able to use ``xlwings`` if installed

### Fixed

- on ``*-vba edit`` files are no longer overwritten if ``vba-directory`` is
  already populated (trying to achieve similar behaviour compared to ``xlwings``;
  TODO: files which are deleted from  ``vba-directory`` are not
  automatically deleted in Office VBA editor just yet.)

## [0.1.2] - 2024-12-05

### Added

- Initial release (``word-vba edit|export|import`` & ``excel-vba edit|export|import``: wrapper for ``xlwings vba edit|export|import``)
- Providing semantically consistent entry points for future integration of other MS Office applications (e.g. ``access-vba``, ``powerpoint-vba``, ...)
- (0.1.1) -> (0.1.2) Fix badges and 1 dependency (``chardet``)

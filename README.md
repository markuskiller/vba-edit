# <picture><source media="(prefers-reduced-motion: no-preference)" srcset="https://raw.githubusercontent.com/markuskiller/vba-edit/1db07793f8e6e80a374b82571fb21d02342eb9f2/website/handbook/_static/vba-edit.gif"><img src="https://raw.githubusercontent.com/markuskiller/vba-edit/1db07793f8e6e80a374b82571fb21d02342eb9f2/website/public/favicon.png" width="48" height="48" align="absmiddle" alt=""></picture> vba-edit

[![PyPI](https://img.shields.io/pypi/v/vba-edit.svg)](https://pypi.org/project/vba-edit/)
[![Python versions](https://img.shields.io/pypi/pyversions/vba-edit.svg)](https://pypi.org/project/vba-edit/)
[![CI](https://github.com/markuskiller/vba-edit/actions/workflows/test.yaml/badge.svg)](https://github.com/markuskiller/vba-edit/actions/workflows/test.yaml)

**Edit VBA in VS Code or any text editor.** vba-edit exports your Excel, Word, PowerPoint or Access modules as text files. During an edit session, saving a file updates its module in Office. Review the diff in Git.

**[Documentation](https://vba-edit.readthedocs.io/)** · [Five-minute quickstart](https://vba-edit.readthedocs.io/en/stable/quickstart.html) · [Deutsche Dokumentation](https://vba-edit.readthedocs.io/de/stable/) · [Latest release](https://github.com/markuskiller/vba-edit/releases/latest)

<a href="https://vba-edit.readthedocs.io/en/stable/#an-excel-session">
  <picture>
    <source media="(prefers-reduced-motion: reduce)" srcset="https://raw.githubusercontent.com/markuskiller/vba-edit/1db07793f8e6e80a374b82571fb21d02342eb9f2/website/public/assets/img/excel-edit.png">
    <source media="(prefers-reduced-motion: no-preference)" srcset="https://raw.githubusercontent.com/markuskiller/vba-edit/1db07793f8e6e80a374b82571fb21d02342eb9f2/website/public/assets/img/excel-edit.gif">
    <img src="https://raw.githubusercontent.com/markuskiller/vba-edit/1db07793f8e6e80a374b82571fb21d02342eb9f2/website/public/assets/img/excel-edit.gif" width="760" alt="Excel terminal session updating Reporting.bas and adding Forecast.bas to Budget.xlsm on save">
  </picture>
</a>

[Replay the full Excel session](https://vba-edit.readthedocs.io/en/stable/#an-excel-session). The documentation adapts its examples to your Office app and installation method.

## Install or upgrade

You need **Windows and desktop Microsoft Office**. Both `uvx` and pip use Python 3.11 or later.

- **[uv](https://docs.astral.sh/uv/)** provides `uvx`, used below. It downloads and reuses each tool. Run `uvx excel-vba@latest --version` to fetch the latest stable release.
- **pip** installs all four commands with `pip install -U vba-edit`. Run them directly, for example `excel-vba check`.
- **Without Python**, download your app's unsigned executable from the [release assets](https://github.com/markuskiller/vba-edit/releases/latest), [verify it](https://github.com/markuskiller/vba-edit/blob/main/SECURITY_VERIFICATION.md) and run it from its folder, for example `.\excel-vba.exe --help`.

Already installed? [Upgrade](https://vba-edit.readthedocs.io/en/stable/install.html) to 0.6.0 or later before running [`check`](https://vba-edit.readthedocs.io/en/stable/check.html). Older versions can overwrite a file in the current folder.

## Excel quickstart

1. **Work on a copy.** Back up your macro-enabled workbook. Open PowerShell in a fresh folder containing only your trusted copy.
2. **Allow VBA access.** In Excel, go to **File → Options → Trust Center → Trust Center Settings → Macro Settings** and select **Trust access to the VBA project object model**. This also gives other programs access. Run `uvx excel-vba@latest check` and look for `enabled`.
3. **Start editing.** Replace `Budget.xlsm` with your filename. For [UserForms or custom class attributes](https://vba-edit.readthedocs.io/en/stable/headers.html), add `--in-file-headers` to `edit` and `export` from the first run.

   ```powershell
   uvx excel-vba edit -f Budget.xlsm --vba-directory src
   ```

   vba-edit opens the workbook, writes the modules to `src` and watches that folder. Keep each UserForm's `.frx` file unchanged beside its `.frm`.

4. **Verify a save.** Add a comment to a `.bas` or `.cls` file in `src` and save. When PowerShell reports `Successfully processed`, press **Alt+F11** in Excel to see the comment.
5. **Stop with Ctrl+C** in PowerShell. The workbook stays open.

For OneDrive or SharePoint, use the local synced path. In File Explorer, right-click the VBA folder and choose **Always keep on this device**. If a later command cannot verify the open workbook’s local path, save and close it, then rerun with `--file`.

> Saving a source file also saves pending workbook changes. **Deleting a watched file can delete its module in Office.** Stop `edit` before switching Git branches.

### Other Office apps

Word and PowerPoint use the same Trust Center setting. Access needs a [trusted database](https://vba-edit.readthedocs.io/en/stable/trust.html?app=access). Give each document its own source folder.

| Quickstart | PowerShell example |
| --- | --- |
| [Word](https://vba-edit.readthedocs.io/en/stable/quickstart.html?app=word) | `uvx word-vba edit -f Letter.docm --vba-directory src` |
| [PowerPoint](https://vba-edit.readthedocs.io/en/stable/quickstart.html?app=powerpoint) | `uvx powerpoint-vba edit -f Deck.pptm --vba-directory src` |
| [Access](https://vba-edit.readthedocs.io/en/stable/quickstart.html?app=access) | `uvx access-vba edit -f Orders.accdb --vba-directory src` |

[Access form and report code](https://vba-edit.readthedocs.io/en/stable/uc-access.html) updates in place when the object already has a module. Layouts stay in Access.

## Which copy is newer?

By default, [`edit`](https://vba-edit.readthedocs.io/en/stable/edit.html) sends saved changes **from files to Office**. Restarting with the same header settings exports missing files and leaves existing files alone.

| Where you made changes | Run once before restarting `edit` |
| --- | --- |
| [In Office](https://vba-edit.readthedocs.io/en/stable/export.html) | `uvx excel-vba export -f Budget.xlsm --vba-directory src` |
| [In your source files](https://vba-edit.readthedocs.io/en/stable/import.html) | `uvx excel-vba import -f Budget.xlsm --vba-directory src` |

**If both copies changed**, export to a fresh folder and compare them first.

`import` reads all matching files, detects headers automatically and saves successful updates even if another file fails. To update just one module, add `--include Reporting.bas`. [Module filters](https://vba-edit.readthedocs.io/en/stable/filter.html) also work with `export` and `edit`.

**[Experimental two-way editing](https://vba-edit.readthedocs.io/en/stable/bidirectional.html)** brings VBA editor changes back to your files. Add `--bidirectional --in-file-headers` to `edit` for standard modules, Excel workbook and worksheet code, or Word's `ThisDocument`. Conflicts pause the affected module. Keep the recovery folder `.vba-edit/` on disk and out of Git.

## Reuse your settings

Run `uvx excel-vba config-gen` to open the [Config Generator](https://vba-edit.readthedocs.io/en/stable/config-gen.html). Choose your workbook, source folder, header mode and module filters. The **TOML Preview** updates as you go.

<a href="https://raw.githubusercontent.com/markuskiller/vba-edit/088ae8117a6aacfaece09565a0e86fd9b797c517/docs/_static/img/config-gen.png">
  <picture>
    <source srcset="https://raw.githubusercontent.com/markuskiller/vba-edit/088ae8117a6aacfaece09565a0e86fd9b797c517/docs/_static/img/config-gen.png">
    <img src="https://raw.githubusercontent.com/markuskiller/vba-edit/088ae8117a6aacfaece09565a0e86fd9b797c517/docs/_static/img/config-gen.png" width="760" alt="Excel Config Generator for Budget.xlsm showing embedded headers, module filters and the resulting TOML preview">
  </picture>
</a>

Click **Save Config** and save the [TOML configuration](https://vba-edit.readthedocs.io/en/stable/config.html) as `excel-vba.toml`. From the same folder, start your next session with the saved settings.

```powershell
uvx excel-vba edit --conf excel-vba.toml
```

## More guides

- [Set up your editor](https://vba-edit.readthedocs.io/en/stable/editor-setup.html) to match the Windows code page that vba-edit uses by default.
- [Track VBA in Git](https://vba-edit.readthedocs.io/en/stable/uc-git.html) and [organize modules with Rubberduck folders](https://vba-edit.readthedocs.io/en/stable/folders.html).
- [Manage VBA references](https://vba-edit.readthedocs.io/en/stable/references.html) or add `--with-references` to export them alongside your code.
- [Troubleshoot a session](https://vba-edit.readthedocs.io/en/stable/troubleshooting.html) or run `uvx excel-vba edit --help` for the available flags.

## Project

Pull requests are welcome. **Start from [`dev`](https://github.com/markuskiller/vba-edit/tree/dev) and target `dev`, never `main`.** See [how to contribute](https://github.com/markuskiller/vba-edit/blob/dev/CONTRIBUTING.md).

[Source](https://github.com/markuskiller/vba-edit) · [Development changelog](https://github.com/markuskiller/vba-edit/blob/dev/CHANGELOG.md) · [Issues](https://github.com/markuskiller/vba-edit/issues) · [Security policy](https://github.com/markuskiller/vba-edit/security/policy) · [BSD 3-Clause license](https://github.com/markuskiller/vba-edit/blob/main/LICENSE)

Inspired by [xlwings](https://www.xlwings.org/). Thanks to [onderhold, russ-who and the other contributors](https://github.com/markuskiller/vba-edit/blob/main/AUTHORS.md).

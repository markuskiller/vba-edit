# excel-vba

Use [vba-edit](https://pypi.org/project/vba-edit/) to edit Excel macros in your own editor and track VBA changes in Git.

[Excel quickstart](https://vba-edit.readthedocs.io/en/stable/quickstart.html?app=excel) · [Handbook](https://vba-edit.readthedocs.io/) · [Deutsches Handbuch](https://vba-edit.readthedocs.io/de/stable/quickstart.html?app=excel)

## Try it on a copy

You need desktop Excel on Windows and Python 3.11 or later. Back up your workbook and work on a copy from a trusted source.

In Excel, go to **File → Options → Trust Center → Trust Center Settings → Macro Settings** and select **Trust access to the VBA project object model**. This also gives other programs access.

For [UserForms or custom class attributes](https://vba-edit.readthedocs.io/en/stable/headers.html?app=excel), add `--in-file-headers` to `edit` and `export` from the start. Keep each `.frx` file unchanged beside its `.frm`.

With [uv](https://docs.astral.sh/uv/) installed, open PowerShell in the folder containing the copy. Run `uvx excel-vba@latest check` and look for `enabled`. Use a fresh `src` folder and replace `Budget.xlsm` with the name of your copy.

```powershell
uvx excel-vba edit -f Budget.xlsm --vba-directory src
```

Prefer pip? Run `pip install -U excel-vba`, then `excel-vba check` and the command above without `uvx`.

`edit` exports modules that have no file yet and watches `src` for changes. Look for `ThisWorkbook` and the worksheet modules in the `.cls` files.

Open `src` in your editor and save a change to a `.bas` or `.cls` file. Excel updates the module and saves the workbook. Press **Ctrl+C** in PowerShell to stop. The workbook stays open.

By default, changes flow only from files to Excel. **Deleting a watched file can delete its module in Excel.** Stop `edit` before switching Git branches.

If you changed code in Excel, run [`export`](https://vba-edit.readthedocs.io/en/stable/export.html?app=excel) to refresh your files. If you edited files while the session was stopped, run [`import`](https://vba-edit.readthedocs.io/en/stable/import.html?app=excel) before restarting `edit`. Use the same filename and source folder. Omit header flags for `import`, which detects headers automatically.

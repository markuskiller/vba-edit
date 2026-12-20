# word-vba

Use [vba-edit](https://pypi.org/project/vba-edit/) to edit Word macros in your own editor and track VBA changes in Git.

[Word quickstart](https://vba-edit.readthedocs.io/en/stable/quickstart.html?app=word) · [Handbook](https://vba-edit.readthedocs.io/) · [Deutsches Handbuch](https://vba-edit.readthedocs.io/de/stable/quickstart.html?app=word)

## Try it on a copy

You need desktop Word on Windows and Python 3.11 or later. Back up your document and work on a copy from a trusted source.

In Word, go to **File → Options → Trust Center → Trust Center Settings → Macro Settings** and select **Trust access to the VBA project object model**. This also gives other programs access.

For [UserForms or custom class attributes](https://vba-edit.readthedocs.io/en/stable/headers.html?app=word), add `--in-file-headers` to `edit` and `export` from the start. Keep each `.frx` file unchanged beside its `.frm`.

With [uv](https://docs.astral.sh/uv/) installed, open PowerShell in the folder containing the copy. Run `uvx word-vba@latest check` and look for `enabled`. Use a fresh `src` folder and replace `Letter.docm` with the name of your copy.

```powershell
uvx word-vba edit -f Letter.docm --vba-directory src
```

Prefer pip? Run `pip install -U word-vba`, then `word-vba check` and the command above without `uvx`.

`edit` exports modules that have no file yet and watches `src` for changes. Look for document event handlers in `ThisDocument.cls`.

Open `src` in your editor and save a change to a `.bas` or `.cls` file. Word updates the module and saves the document. Press **Ctrl+C** in PowerShell to stop. The document stays open.

By default, changes flow only from files to Word. **Deleting a watched file can delete its module in Word.** Stop `edit` before switching Git branches.

If you changed code in Word, run [`export`](https://vba-edit.readthedocs.io/en/stable/export.html?app=word) to refresh your files. If you edited files while the session was stopped, run [`import`](https://vba-edit.readthedocs.io/en/stable/import.html?app=word) before restarting `edit`. Use the same filename and source folder. Omit header flags for `import`, which detects headers automatically.

# powerpoint-vba

Use [vba-edit](https://pypi.org/project/vba-edit/) to edit PowerPoint macros in your own editor and track VBA changes in Git.

[PowerPoint quickstart](https://vba-edit.readthedocs.io/en/stable/quickstart.html?app=powerpoint) · [Handbook](https://vba-edit.readthedocs.io/) · [Deutsches Handbuch](https://vba-edit.readthedocs.io/de/stable/quickstart.html?app=powerpoint)

## Try it on a copy

You need desktop PowerPoint on Windows and Python 3.11 or later. Back up your presentation and work on a copy from a trusted source.

In PowerPoint, go to **File → Options → Trust Center → Trust Center Settings → Macro Settings** and select **Trust access to the VBA project object model**. This also gives other programs access.

For [UserForms or custom class attributes](https://vba-edit.readthedocs.io/en/stable/headers.html?app=powerpoint), add `--in-file-headers` to `edit` and `export` from the start. Keep each `.frx` file unchanged beside its `.frm`.

With [uv](https://docs.astral.sh/uv/) installed, open PowerShell in the folder containing the copy. Run `uvx powerpoint-vba@latest check` and look for `enabled`. Use a fresh `src` folder and replace `Deck.pptm` with the name of your copy. Without `-f`, PowerPoint uses the active presentation or the running slide show.

```powershell
uvx powerpoint-vba edit -f Deck.pptm --vba-directory src
```

Prefer pip? Run `pip install -U powerpoint-vba`, then `powerpoint-vba check` and the command above without `uvx`.

`edit` exports modules that have no file yet and watches `src` for changes.

Open `src` in your editor and save a change to a `.bas` or `.cls` file. PowerPoint updates the module and saves the presentation. Press **Ctrl+C** in PowerShell to stop. The presentation stays open.

By default, changes flow only from files to PowerPoint. **Deleting a watched file can delete its module in PowerPoint.** Stop `edit` before switching Git branches.

If you changed code in PowerPoint, run [`export`](https://vba-edit.readthedocs.io/en/stable/export.html?app=powerpoint) to refresh your files. If you edited files while the session was stopped, run [`import`](https://vba-edit.readthedocs.io/en/stable/import.html?app=powerpoint) before restarting `edit`. Use the same filename and source folder. Omit header flags for `import`, which detects headers automatically.

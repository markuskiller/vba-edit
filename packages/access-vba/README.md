# access-vba

Use [vba-edit](https://pypi.org/project/vba-edit/) to edit Access VBA modules in your own editor and track changes in Git.

[Access quickstart](https://vba-edit.readthedocs.io/en/stable/quickstart.html?app=access) · [Handbook](https://vba-edit.readthedocs.io/) · [Deutsches Handbuch](https://vba-edit.readthedocs.io/de/stable/quickstart.html?app=access)

## Try it on a copy

You need desktop Access on Windows and Python 3.11 or later. Back up your database and work on a copy from a trusted source.

Open the copy in a [trusted location](https://vba-edit.readthedocs.io/en/stable/trust.html?app=access). Access checks trust at the database level.

With [uv](https://docs.astral.sh/uv/) installed, open PowerShell in the folder containing the copy. Run `uvx access-vba@latest check` and look for `enabled`. Use a fresh `src` folder and replace `Orders.accdb` with the name of your copy.

```powershell
uvx access-vba edit -f Orders.accdb --vba-directory src
```

Prefer pip? Run `pip install -U access-vba`, then `access-vba check` and the command above without `uvx`.

`edit` exports modules that have no file yet and watches `src` for changes. Existing forms and reports with **Has Module** enabled export their code as `.cls` files. Their layouts stay in Access.

Open `src` in your editor and save a change to a `.bas` or `.cls` file. Access updates the module. Press **Ctrl+C** in PowerShell to stop. The database stays open.

By default, changes flow only from files to Access. **Deleting a watched file can delete its module in Access.** Stop `edit` before switching Git branches.

If you changed code in Access, run [`export`](https://vba-edit.readthedocs.io/en/stable/export.html?app=access) to refresh your files. If you edited files while the session was stopped, run [`import`](https://vba-edit.readthedocs.io/en/stable/import.html?app=access) before restarting `edit`. Use the same filename and source folder.

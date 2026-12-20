# vba-edit documentation

Read the [published handbook](https://vba-edit.readthedocs.io/) in English or [German](https://vba-edit.readthedocs.io/de/stable/).

The handbook uses Sphinx, MyST and Shibuya. Read the Docs Community builds one edition per Git
ref using the repository's [configuration](../.readthedocs.yaml). See the
[handbook build and hosting guide](handbook/README.md) for the local preview, CI and project setup.

## Editing the handbook

- Edit the landing page in `handbook/index.md`.
- Edit the source text and interactive examples in `public/quickstart.html` and `public/guide.html`.
  The guide's table of contents determines the chapter names and navigation. Each top-level section
  becomes a separate page. The first recording on `public/index.html` appears on the landing page.
- Change handbook styling and controls in `handbook/_static/`. The scripts and styles in
  `public/assets/` belong to the standalone source pages. Only the recordings and images are shared.
- Treat `versions/0.5.1/` as a frozen snapshot for local comparisons.

The original source pages can still be viewed with
`python -m http.server 8765 --bind 127.0.0.1 --directory website/public`.
The handbook build does not publish that directory or use its hosting rules.

## Before publishing a change

```powershell
python website/tools/check_site.py
python website/tools/check_commands.py
```

`check_commands.py` needs vba-edit importable (`pip install -e .`). It compares the synopsis blocks and the
config key tables of the guide with the tool's own parsers, and parses every copyable command. With
`--browser` (and Edge or Chrome installed) it does that on the rendered pages for all four applications and
all three ways of running the tool (`?app=word&run=exe` selects a setup), and reports a block that still
names Excel after another application was chosen.

> **`--browser` is opt-in for a reason.** A headless Edge that starts with a new browser profile registers one
> failed sign-in for the Windows account it runs under. Launched 36 times without a profile folder, it locked
> the account out of Remote Desktop for ten minutes (2026-11-20). The script now reuses one profile folder
> (`%TEMP%\vba-edit-site-check-browser-profile`), which costs at most one failed sign-in, the first time the
> folder is created, and it stops launching the browser if the account's failed sign-in counter rises further.
> Do not script headless Edge or Chrome in a loop without a fixed `--user-data-dir`.

A config file or note that belongs to a command must follow the choice too: leave
`data-fixed` off it, and mark derived names with `data-doc-stem` or `data-app-noun`. Use `data-fixed` only
for blocks that are about one particular application.

What the pages say about behaviour (rollback, exit codes, encodings, recovery from a paused sync) is pinned
by the unit tests named after it: `tests/test_component_replacement.py`, `tests/test_failure_reporting.py`,
`tests/test_source_encoding.py`, `tests/test_check_command.py`, `tests/test_bidirectional_recovery.py`.

## Regenerating recordings and screenshots

Both scripts drive a real Excel on this machine, with "Trust access to the VBA project object model" enabled.
They work on a throwaway copy of the sample workbook in a new directory you name, and Excel windows open and
close on the desktop while they run. Use the project's development environment.

```powershell
cd website/tools
python record_casts.py C:\Temp\casts-run-1              # all scenes, about five minutes
python record_casts.py C:\Temp\casts-run-2 edit git     # only these scenes; the others are kept
python capture_screenshots.py C:\Temp\shots-run-1
```

- The recordings are the real output of the commands. The recorder changes two things only: the working
  directory is shown as `C:\Projects\budget`, and idle time is not recorded. The yellow "you" lines are
  narration added by the recorder.
- A page shows a recording with `<div class="term" data-cast="NAME">`. `data-steps="2-6"` shows a slice,
  and `data-running` marks a slice that ends while the command is still running.
- The [project README](../README.md) uses a short excerpt of the Excel `edit` recording.
  If the command or output changes, update both `public/assets/img/excel-edit.gif` and its
  reduced-motion still, `public/assets/img/excel-edit.png`. The recorder does not regenerate these files.
- The screenshots capture one window each (the Config Generator, the VBA editor), not the screen. The menu
  language in the VBA editor screenshot is that of the Office installation used; the captions say so.

## When a release ships

Update the English pages in `public/` and the matching Swiss German pages in `handbook/de/`.
Check the version numbers, package sources, download links and `badge new` labels. Keep safety
warnings for older versions. Follow the [release checklist](handbook/README.md#publishing-a-release)
to activate the new documentation in both languages.

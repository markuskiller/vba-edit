# vba-edit documentation

Read the development handbook in [English](https://vba-edit.readthedocs.io/en/latest/) or
[German](https://vba-edit.readthedocs.io/de/latest/). Both `latest` editions build from `dev`.
The [English](https://vba-edit.readthedocs.io/en/stable/) and [German](https://vba-edit.readthedocs.io/de/stable/)
stable editions follow the latest final release.

## Editing the documentation

| Content | English | Swiss Standard German |
| --- | --- | --- |
| Quickstart | [quickstart_en.md](quickstart_en.md) | [quickstart_de.md](quickstart_de.md) |
| Landing page and navigation | [guide/en/index.md](guide/en/index.md) | [guide/de/index.md](guide/de/index.md) |
| Guide chapters | [guide/en/](guide/en/) | [guide/de/](guide/de/) |

Edit the Markdown files directly. Each chapter has the same filename in both languages.
When adding a chapter, include it in both landing pages' MyST toctrees. The build stages
the selected language in a flat directory. Both quickstarts become `quickstart.html`,
and a chapter such as `guide/en/export.md` becomes `export.html`. Use sibling page names
for links, including links from a quickstart. Keep explicit labels such as `(after-a4)=`
in sync so the language switch can preserve the reader's position.

Keep `<!-- setup -->` where readers choose an Office application and installation method.
The build inserts [_templates/setup.html](_templates/setup.html) there. MyST raw HTML
blocks preserve the command examples, recordings and controls. Keep the styles, scripts,
images and recordings under [_static/](_static/). The [0.5.1 snapshot](versions/0.5.1/)
is frozen and used only for the local version picker.

## Before publishing a change

From the repository root, install [the documentation dependencies](requirements.txt)
and run the source checks. The second check also needs the project installed on Windows
(`pip install -e .`) to use the real Office command parsers.

```powershell
python docs/tools/check_site.py
python docs/tools/check_commands.py
```

The checks cover both languages, including recordings, links, config keys, command
synopses and copyable commands. The optional `--browser` check uses a previously built
[local preview](#local-preview-with-the-version-picker). It combines the English chapters
in a temporary page for each of the 12 application and runner combinations. Read the
warning in the script first.

> **`--browser` is opt-in for a reason.** A headless Edge that starts with a new browser profile registers one
> failed sign-in for the Windows account it runs under. Launched 36 times without a profile folder, it locked
> the account out of Remote Desktop for ten minutes (2026-11-20). The script now reuses one profile folder
> (`%TEMP%\vba-edit-site-check-browser-profile`), which costs at most one failed sign-in, the first time the
> folder is created, and it stops launching the browser if the account's failed sign-in counter rises further.
> Do not script headless Edge or Chrome in a loop without a fixed `--user-data-dir`.

A config file or note that belongs to a command must follow the choice too. Leave
`data-fixed` off it, and mark derived names with `data-doc-stem` or `data-app-noun`. Use `data-fixed` only
for blocks that are about one particular application.

What the pages say about behaviour (rollback, exit codes, encodings, recovery from a paused sync) is pinned
by the unit tests named after it, including `tests/test_component_replacement.py`, `tests/test_failure_reporting.py`,
`tests/test_source_encoding.py`, `tests/test_check_command.py`, `tests/test_bidirectional_recovery.py`.

## Regenerating recordings and screenshots

### Config Generator

Reuse the checked-in screenshots across releases. Recapture them when the visible controls,
layout or example changes. Both languages share the same two PNGs. The capture script opens
the real Tkinter window from this checkout and temporarily hides the version in the title bar,
heading and TOML preview. Normal launches and saved configurations still include the version.

From the repository root on Windows, run the following with a new work directory. This opens
only the Config Generator. It needs Tkinter and uses an isolated environment for Pillow.

```powershell
uv run --with-editable . docs/tools/capture_screenshots.py C:\Temp\config-shots-1 config-gen
```

1. Inspect [General](_static/img/config-gen.png) and [References](_static/img/config-gen-references.png).
   Check that the filters, preview and bottom buttons are visible. The current captures use
   200% Windows scaling on a 2880 × 1806 display.
2. Check the captions, alternative text and image dimensions in both
   [English](guide/en/config-gen.md) and [German](guide/de/config-gen.md).
3. If the General image changed, commit it first. Run
   `git log -1 --format=%H -- docs/_static/img/config-gen.png` and use that full commit ID
   in the [project README](../README.md) image link and sources. Commit the README separately
   so GitHub and PyPI can load the same image. A version bump alone needs no image or pin change.

### Excel recordings and VBA editor

These captures drive Excel with “Trust access to the VBA project object model” enabled.
Use the project's development environment. The scripts create a throwaway workbook in a new
directory you name. Excel windows open and close on the desktop while they run.

```powershell
cd docs/tools
python record_casts.py C:\Temp\casts-run-1              # all scenes, about five minutes
python record_casts.py C:\Temp\casts-run-2 edit git     # only these scenes; the others are kept
uv run --with-editable ../.. capture_screenshots.py C:\Temp\shots-run-1 vbe
```

- The recordings are the real output of the commands. The recorder changes two things only: the working
  directory is shown as `C:\Projects\budget`, and idle time is not recorded. The yellow "you" lines are
  narration added by the recorder.
- A page shows a recording with `<div class="term" data-cast="NAME">`. `data-steps="2-6"` shows a slice,
  and `data-running` marks a slice that ends while the command is still running.
- The [project README](../README.md) uses a short excerpt of the Excel `edit` recording.
  If the command or output changes, update both `_static/img/excel-edit.gif` and its
  reduced-motion still, `_static/img/excel-edit.png`. The recorder does not regenerate these files.
- The screenshot tool captures only the window it opens. The VBA editor menus use the language
  of the local Office installation. Update the captions if that language changes.

## Project setup

1. Merge the documentation changes into `dev` after **Check handbook** passes. Leave GitHub's default
   branch unchanged.
2. Grant the [Read the Docs Community GitHub App](https://github.com/apps/read-the-docs-community/installations/new/)
   access to `markuskiller/vba-edit`. Sign in to [Read the Docs](https://app.readthedocs.org/) with GitHub.
3. In **Projects → Add project**, select the repository. Use `vba-edit` if available, English and
   versioned URLs. Keep the configuration path at the repository root, `.readthedocs.yaml`.
4. Set **Default branch** to `dev` and **Default version** to `stable`. Configure the
   automation rules below in both projects before pushing changes.
5. Under **Settings → Addons**, enable the bottom-right flyout and search.
6. Follow **View docs** for `stable`. Verify the styles, sidebar, search, and one native version menu.
   Check the Word and .exe command in `quickstart.html?app=word&run=exe#edit`, copy it, switch back to
   uvx, then replay an Excel recording. Check version switching once a second edition is active.

Use the confirmed project root for general links after the first successful build. Link stable release notes to `stable` and rolling preview notes to `latest`.

## English and German (Switzerland)

The English project `vba-edit` and its German translation `vba-edit-de` build the same commit
from this repository. Both use `.readthedocs.yaml`, the `dev` branch, `latest` and versioned
URLs with translations. In the English project's **Settings → Translations**, attach the
German project once. Choose **German** on Read the Docs so the public path is
`/de/latest/`. The text uses Swiss Standard German. Keep the same three editions in
both projects so language links stay on the selected version.

Read the Docs sets `READTHEDOCS_LANGUAGE` to `en` or `de`. Edit the English source and the
matching [German MyST page](guide/de/) together. Keep the filenames, explicit MyST targets,
setup placeholders and recording IDs aligned. The German pages reuse the original CLI
recordings. The browser translates the controls and the instructions between commands.

To check the language switch locally, add `--both` to the build command below and set
`READTHEDOCS_VERSION` to `latest`. Serve the resulting `html` directory and open
<http://127.0.0.1:8766/de/latest/quickstart.html>. The browser test detects this layout
and checks both languages and the switch between them. CI runs this check on every
documentation change.

## What gets built

[build_rtd.py](build_rtd.py) stages the selected MyST files in a temporary directory,
builds with Sphinx warnings treated as errors and checks links, fragments, interactive controls
and recordings. It writes `index.html`, chapters and assets directly under `$READTHEDOCS_OUTPUT/html/`.
The stable build pins its installation, changelog and verification links to the release tag.
Development builds link to the changelog and verification guide on `dev`.
The banner warns that some features may be unreleased and links
to stable docs and the current published preview. The preview version in [preview.py](preview.py)
is independent of the package version being developed. An empty string hides the preview.
The canonical base URL comes from `READTHEDOCS_CANONICAL_URL`. Read the Docs adds its flyout on the live site.

To reproduce a hosted build locally in PowerShell, run from the repository root with Python 3.13 and uv.

```powershell
$env:READTHEDOCS_OUTPUT = "$PWD\build\rtd"
$env:READTHEDOCS_GIT_IDENTIFIER = "dev"
uv run --no-project --python 3.13 --with-requirements docs/requirements.txt python docs/build_rtd.py
python -m http.server 8766 --bind 127.0.0.1 --directory build/rtd/html
```

Open <http://127.0.0.1:8766/> and press Ctrl+C to stop the server. A local copy of this build has
no flyout. To run the optional browser checks in the same shell, use the CI commands below.

```powershell
uv run --no-project --with playwright==1.64.0 python -m playwright install --only-shell chromium
uv run --no-project --with playwright==1.64.0 python docs/tools/check_browser.py
```

## Local preview with the version picker

On Windows, open [preview.cmd](preview.cmd). For a fixed port, run the following from the repository root.

```powershell
uv run --no-project --python 3.13 --with-requirements docs/requirements.txt python docs/preview.py --serve 8767
```

Open <http://127.0.0.1:8767/dev/index.html>. The preview pairs the working copy with the frozen
`docs/versions/0.5.1/` snapshot. Its local picker preserves matching chapters, anchors and setup choices.
The preview writes to `build/docs/html/` and runs independently of Read the Docs.

## Publishing a release

Update both languages. Check version numbers, installation sources, download links and
`badge new` labels. Keep the upgrade guide current and preserve precautions for older versions.
[Read the Docs configuration](../.readthedocs.yaml) selects the build command for the checked-out ref.

Keep exactly these three entries in both Read the Docs projects.

| Public edition | Source | When to build |
| --- | --- | --- |
| `stable` (default) | Latest stable release tag | On a new final release |
| `latest` | `dev` (default branch) | Every push to `dev` |
| `0.5.1` | Frozen `0.5.1` branch | Keep the existing archive |

Under **Settings → Automation rules**, trigger builds for the default branch and stable
tags matching `^v[0-9]+\.[0-9]+\.[0-9]+$`. Check that pushes update the aliases themselves.
Disable rules that publish additional versions. Redirect old `prerelease` URLs to `latest`
and `v0.6.0` URLs to `stable`, preserving chapter paths in both languages. Verify the
replacement pages before retiring those entries. Keep Git release tags.

### Rolling pre-release

1. Update the root package and four wrappers, run `uv lock`, and commit the version changes.
   Keep a single **Unreleased** section. Check both languages and wait for CI on `dev`.
2. Draft a GitHub pre-release at the verified commit. Cover all changes since the latest
   stable release. Never refer to previous pre-releases or link to them. Remove the old
   GitHub listing while preserving its tag, then publish the draft.
3. Verify the core and wrappers on TestPyPI. Set `PUBLISHED_PREVIEW` in [preview.py](preview.py)
   to the published version without the leading `v` and push the change to `dev`.
4. Check the banner, pinned TestPyPI wheel and stable links under both `/en/latest/`
   and `/de/latest/`. Confirm that GitHub shows one public pre-release and the same stable release.

### Stable release

Publish from `main` with a final release tag. Verify both `stable` builds against that tag.
Clear `PUBLISHED_PREVIEW` on `dev` when retiring the preview. Keep the legacy archive unchanged.

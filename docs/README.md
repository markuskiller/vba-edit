# vba-edit documentation

Read the handbook for your installed version. Use the numbered URL when linking to a specific release.

| Edition | English | German | Source |
| --- | --- | --- | --- |
| Stable (default) | [stable](https://vba-edit.readthedocs.io/en/stable/) | [stable](https://vba-edit.readthedocs.io/de/stable/) | Highest final release tag |
| Rolling preview | [latest](https://vba-edit.readthedocs.io/en/latest/) | [latest](https://vba-edit.readthedocs.io/de/latest/) | Last published pre-release that passed the TestPyPI uploads |
| Each final release from 0.6.0 onward | [v0.6.0](https://vba-edit.readthedocs.io/en/v0.6.0/) | [v0.6.0](https://vba-edit.readthedocs.io/de/v0.6.0/) | Corresponding `vX.Y.Z` tag |
| Legacy archive | [0.5.1](https://vba-edit.readthedocs.io/en/0.5.1/) | [0.5.1](https://vba-edit.readthedocs.io/de/0.5.1/) | Frozen `0.5.1` branch |

Update both languages on `dev` alongside the code. **Check handbook** tests changes on GitHub
and uploads a preview artifact. Public editions change on releases. The first automated
`latest` update requires the [one-time setup](#project-setup) and a new pre-release.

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

Keep the GitHub integration enabled for both Read the Docs projects. They share the
[root configuration](../.readthedocs.yaml) and use versioned URLs. Apply the following
settings in both projects.

1. Keep **Default version** set to `stable`. Keep `stable`, `latest`, `0.5.1` and every
   numbered final release from `v0.6.0` active. Clear **Hidden** for
   [English v0.6.0](https://app.readthedocs.org/dashboard/vba-edit/version/v0.6.0/edit/)
   and [German v0.6.0](https://app.readthedocs.org/dashboard/vba-edit-de/version/v0.6.0/edit/)
   to include them in the version menu. Deactivating a version deletes its hosted files.
   Keep numbered URLs independent of `stable` and remove any redirects between them.
2. Under **Settings → Automation rules** in
   [English](https://app.readthedocs.org/dashboard/vba-edit/rules/) and
   [German](https://app.readthedocs.org/dashboard/vba-edit-de/rules/), use **Tag** with
   **Custom match** `^v[0-9]+\.[0-9]+\.[0-9]+$` for both actions. Use one rule per action
   and leave the webhook filters empty.
   - **Activate version** keeps each new final tag available as a numbered archive.
   - **Trigger build for version** limits webhook builds to final tags. Keep this rule
     enabled even if it is the only build rule. With no build rules, Read the Docs
     [builds on ordinary pushes again](https://docs.readthedocs.com/platform/stable/automation-rules.html).
3. Disable competing rules that build branches, pull requests or pre-release tags, or
   hide or delete archives. Disable pull request builds on Read the Docs. Keep the
   flyout and search enabled under **Settings → Addons**.

For `latest`, create a [Read the Docs API token](https://app.readthedocs.org/accounts/tokens/)
with admin access to both projects. Save it once as the repository
[Actions secret](https://github.com/markuskiller/vba-edit/settings/secrets/actions/new)
`READTHEDOCS_TOKEN`. The [release workflow](../.github/workflows/publish.yaml) sets the
Read the Docs **Default branch** field to the published pre-release tag in each project.
Leave this field alone between releases. The GitHub default branch stays unchanged.
The stable editions and archives use the existing tag integration independently of this secret.

## English and German (Switzerland)

The English project `vba-edit` and its German translation `vba-edit-de` build the same commit
from this repository. In the English project's **Settings → Translations**, attach the
German project once. Choose **German** on Read the Docs so the public path is
`/de/latest/`. The text uses Swiss Standard German. Keep the same editions in
both projects so language links stay on the selected version.

Read the Docs sets `READTHEDOCS_LANGUAGE` to `en` or `de`. Edit the English source and the
matching [German MyST page](guide/de/) together. Keep the filenames, explicit MyST targets,
setup placeholders and recording IDs aligned. The German pages reuse the original CLI
recordings. The browser translates the controls and the instructions between commands.

## What gets built

[build_rtd.py](build_rtd.py) stages the selected MyST files in a temporary directory,
builds with Sphinx warnings treated as errors and checks links, fragments, interactive controls
and recordings. It writes `index.html`, chapters and assets directly under `$READTHEDOCS_OUTPUT/html/`.
Hosted builds derive the version, pinned installation commands, changelog and verification
links from the Git tag. Pre-release pages show a banner with the version, TestPyPI
instructions and a link to the stable docs. Final releases use PyPI. The
[pre-install check](../.github/scripts/check_release.py) cancels builds for branches,
unexpected version names and tags that disagree with the package version.
The canonical base URL comes from `READTHEDOCS_CANONICAL_URL`. Read the Docs adds its flyout on the live site.

To test the templates locally in PowerShell, run from the repository root with Python 3.13 and uv.
These example values render your working copy without running the hosted pre-install check.
For the stable and archive templates use `v0.6.0` as the identifier and either `stable`
or `v0.6.0` as the version.

```powershell
$env:READTHEDOCS_OUTPUT = "$PWD\build\rtd"
$env:READTHEDOCS_GIT_IDENTIFIER = "v0.6.1rc1"
$env:READTHEDOCS_VERSION = "latest"
uv run --no-project --python 3.13 --with-requirements docs/requirements.txt python docs/build_rtd.py --both
python -m http.server 8766 --bind 127.0.0.1 --directory build/rtd/html
```

Open <http://127.0.0.1:8766/de/latest/quickstart.html> and press Ctrl+C to stop the server.
The local copy has no flyout. The optional browser checks exercise both languages and
the switch between them. Run them in the same shell.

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

### Rolling pre-release

1. Update the root package and four wrappers, run `uv lock`, and commit the version changes.
   Keep a single **Unreleased** section. Check both languages and wait for CI on `dev`.
2. Draft a GitHub pre-release at the verified commit. Cover all changes since the latest
   stable release. Never refer to previous pre-releases or link to them. Remove the old
   GitHub listing while preserving its tag, then publish the draft.
3. After the core and all four wrappers reach TestPyPI, the
   [preview job](../.github/scripts/publish_preview.py) checks that both projects have
   synced the exact tag and commit. It updates `latest`, triggers both builds and verifies
   the resulting commit IDs. Keep the individual pre-release tags inactive on Read the Docs.
   If the job fails, fix the reported problem and rerun only the failed job.
4. Check the banner, pinned TestPyPI wheel and stable links under both `/en/latest/`
   and `/de/latest/`. Confirm that GitHub shows one public pre-release and the same stable release.

### Stable release

Publish from `main` with a final `vX.Y.Z` tag. Pushing the tag triggers Read the Docs, so
create it when the release is ready. Verify the numbered URL in both languages and check
that `stable` follows the highest final version. Switch languages on the numbered page and
confirm the same version and chapter open. Link release notes to the numbered handbook.
Keep all previous archives active and retain their Git tags. The rolling preview stays
on its last published pre-release until the next one.

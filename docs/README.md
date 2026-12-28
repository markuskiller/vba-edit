# vba-edit documentation

Read the published documentation in [English](https://vba-edit.readthedocs.io/) or
[German](https://vba-edit.readthedocs.io/de/stable/). The two editions use Sphinx, MyST and Shibuya.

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

Both scripts drive a real Excel on this machine, with "Trust access to the VBA project object model" enabled.
They work on a throwaway copy of the sample workbook in a new directory you name, and Excel windows open and
close on the desktop while they run. Use the project's development environment. Only the screenshot script needs Pillow. The command below installs it in an isolated environment.
The handbook builds use the checked-in images.

```powershell
cd docs/tools
python record_casts.py C:\Temp\casts-run-1              # all scenes, about five minutes
python record_casts.py C:\Temp\casts-run-2 edit git     # only these scenes; the others are kept
uv run --with ../.. capture_screenshots.py C:\Temp\shots-run-1
```

- The recordings are the real output of the commands. The recorder changes two things only: the working
  directory is shown as `C:\Projects\budget`, and idle time is not recorded. The yellow "you" lines are
  narration added by the recorder.
- A page shows a recording with `<div class="term" data-cast="NAME">`. `data-steps="2-6"` shows a slice,
  and `data-running` marks a slice that ends while the command is still running.
- The [project README](../README.md) uses a short excerpt of the Excel `edit` recording.
  If the command or output changes, update both `_static/img/excel-edit.gif` and its
  reduced-motion still, `_static/img/excel-edit.png`. The recorder does not regenerate these files.
- The screenshots capture one window each (the Config Generator, the VBA editor), not the screen. The menu
  language in the VBA editor screenshot is that of the Office installation used; the captions say so.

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

Use the confirmed project root for general links after the first successful build. Use the tag's
**View docs** URL for release notes. The project name and public domain are not hard-coded in the build.

## English and German (Switzerland)

The English project `vba-edit` and its German translation `vba-edit-de` build the same commit
from this repository. Both use `.readthedocs.yaml`, the `dev` branch, `latest` and versioned
URLs with translations. In the English project's **Settings → Translations**, attach the
German project once. Choose **German** on Read the Docs so the public path is
`/de/latest/`. The text uses Swiss Standard German. Keep the same active release tags in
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
The stable version comes from the Git tag in `READTHEDOCS_GIT_IDENTIFIER`. For the rolling
`prerelease` branch the build reads the package version from the checked-out `pyproject.toml`.
It fills the `<!-- edition -->` markers in both languages, pins the changelog, release links and
installation commands, and checks the rendered pages. Keep historical release notes unchanged.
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

Every push to `dev` should rebuild `latest` in English and German. Pull requests run the local documentation checks. Keep these enabled rules under **Settings → Automation
rules** in both `vba-edit` and `vba-edit-de`. Use custom matches and leave webhook filters empty.

| Version type | Pattern | Action |
| --- | --- | --- |
| Tag | `^v[0-9]+\.[0-9]+\.[0-9]+$` | Trigger build for version |
| Branch | `^dev$` | Trigger build for version (`latest`) |
| Branch | `^prerelease$` | Activate version |
| Branch | `^prerelease$` | Trigger build for version |

Set the default branch for `latest` to `dev` in both projects. Verify that the latest builds match the pushed commit. Keep `stable`
as the default and leave the separate `0.5.1` archive active in both languages.

### Rolling pre-release

1. Update the version in the root `pyproject.toml` and in the Excel, Word, PowerPoint and Access
   wrappers. Run `uv lock` and commit the updated root lockfile with the version change.
   Check both languages and the single **Unreleased** changelog section. To preview the
   exact installation commands offline, set both `READTHEDOCS_GIT_IDENTIFIER` and
   `READTHEDOCS_VERSION` to `prerelease` and run the build above with `--both`. Wait for the checks on `dev`.
2. Draft the next GitHub **pre-release** at the verified `dev` commit. Summarise all changes
   since the latest stable release. Never refer to previous pre-releases or link to them.
   Keep only one pre-release public. Remove the superseded GitHub listing while preserving
   its Git tag, then publish the draft. Check that the stable release remains unchanged.
3. The publish workflow verifies the tag, package version and branch, uploads the core and
   wrappers to TestPyPI, then fast-forwards the `prerelease` branch to the same commit.
   Never push to `prerelease` by hand.
4. Check the pre-release label and the pinned TestPyPI wheel in the **Install** chapter of
   `/en/prerelease/` and `/de/prerelease/`. Confirm that the stable commands remain labelled
   separately and that the default examples use the installed package. Both translations
   share one rolling entry in the picker. Verify that only the new pre-release is
   public and the latest stable release is unchanged. Do not activate individual alpha, beta or
   RC tags on Read the Docs.

### Stable release

Publish the final version from `main` with a stable tag. Verify both `stable` builds and
activate the numbered tag in both projects. Deactivate the rolling pre-release version
once the stable documentation is live. Keep the older stable archives available.

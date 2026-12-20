# Handbook build and hosting

Read the Docs Community builds a single edition from the selected commit. GitHub Actions checks
the same build and saves a separate two-edition preview for reviewers. Neither build needs Office,
the vba-edit package, a deployment token or Cloudflare.

## Project setup

1. Merge the handbook changes into `dev` after **Check handbook** passes. Leave GitHub's default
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
matching [German MyST page](de/) together. Keep the filenames, explicit MyST targets,
setup placeholders and recording IDs aligned. The German pages reuse the original CLI
recordings. The browser translates the controls and the instructions between commands.

To check the language switch locally, add `--both` to the build command below and set
`READTHEDOCS_VERSION` to `latest`. Serve the resulting `html` directory and open
<http://127.0.0.1:8766/de/latest/quickstart.html>. The browser test detects this layout
and checks both languages and the switch between them. CI runs this check on every
handbook change.

## What gets built

[build_rtd.py](build_rtd.py) converts the checked-out source pages in `website/public/` to temporary
MyST files, builds with Sphinx warnings treated as errors and checks links, fragments, interactive controls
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
uv run --no-project --python 3.13 --with-requirements website/handbook/requirements.txt python website/handbook/build_rtd.py
python -m http.server 8766 --bind 127.0.0.1 --directory build/rtd/html
```

Open <http://127.0.0.1:8766/> and press Ctrl+C to stop the server. A local copy of this build has
no flyout. To run the optional browser checks in the same shell, use the CI commands below.

```powershell
uv run --no-project --with playwright==1.64.0 python -m playwright install --only-shell chromium
uv run --no-project --with playwright==1.64.0 python website/handbook/check_browser.py
```

## Local preview with the version picker

On Windows, open [preview.cmd](preview.cmd). For a fixed port, run the following from the repository root.

```powershell
uv run --no-project --python 3.13 --with-requirements website/handbook/requirements.txt python website/handbook/preview.py --serve 8767
```

Open <http://127.0.0.1:8767/dev/index.html>. The preview pairs the working copy with the frozen
`website/versions/0.5.1/` snapshot. Its local picker preserves matching chapters, anchors and setup choices.
The preview writes to `build/handbook/html/` and runs independently of Read the Docs.

## Publishing a release

Normal pushes and pull requests can run the local handbook checks in GitHub Actions.
They do not publish documentation. Keep these enabled rules under **Settings → Automation
rules** in both `vba-edit` and `vba-edit-de`. Use custom matches and leave webhook filters empty.

| Version type | Pattern | Action |
| --- | --- | --- |
| Tag | `^v[0-9]+\.[0-9]+\.[0-9]+$` | Trigger build for version |
| Branch | `^prerelease$` | Activate version |
| Branch | `^prerelease$` | Trigger build for version |

The build rules exclude unmatched webhooks. Keep `latest` on its last build. Keep `stable`
as the default and leave the separate `0.5.1` archive active in both languages.

### Rolling pre-release

1. Update the version in the root `pyproject.toml` and in the Excel, Word, PowerPoint and Access
   wrappers. Check both languages and the single **Unreleased** changelog section. To preview the
   exact installation commands offline, set both `READTHEDOCS_GIT_IDENTIFIER` and
   `READTHEDOCS_VERSION` to `prerelease` and run the build above with `--both`. Wait for the checks on `dev`.
2. Publish a GitHub **pre-release** with a new tag such as `v0.6.1a1` targeting the current
   `dev` commit. A draft, a branch push or a tag alone cannot publish a pre-release.
3. The publish workflow verifies the tag, package version and branch, uploads the core and
   wrappers to TestPyPI, then fast-forwards the `prerelease` branch to the same commit.
   Never push to `prerelease` by hand.
4. Check the pre-release label and the pinned TestPyPI wheel in the **Install** chapter of
   `/en/prerelease/` and `/de/prerelease/`. Confirm that the stable commands remain labelled
   separately and that the default examples use the installed package. Both translations
   share one rolling entry in the picker. Keep old Git tags and retire superseded GitHub
   pre-release listings. Do not activate individual alpha, beta or RC tags on Read the Docs.

### Stable release

Publish the final version from `main` with a stable tag. Verify both `stable` builds and
activate the numbered tag in both projects. Deactivate the rolling pre-release version
once the stable handbook is live. Keep the older stable archives available.

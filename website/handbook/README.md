# Handbook build and hosting

Read the Docs Community builds a single edition from the selected commit. GitHub Actions checks
the same build and saves a separate two-edition preview for reviewers. Neither build needs Office,
the vba-edit package, a deployment token or Cloudflare.

## First build on dev

1. Merge the handbook changes into `dev` after **Check handbook** passes. Leave GitHub's default
   branch unchanged.
2. Grant the [Read the Docs Community GitHub App](https://github.com/apps/read-the-docs-community/installations/new/)
   access to `markuskiller/vba-edit`. Sign in to [Read the Docs](https://app.readthedocs.org/) with GitHub.
3. In **Projects → Add project**, select the repository. Use `vba-edit` if available, English and
   versioned URLs. Keep the configuration path at the repository root, `.readthedocs.yaml`.
4. Set **Default branch** to `dev`. Use `latest` as the initial **Default version**. If the import
   first built `main`, save the settings and rebuild `latest`. Confirm that the build log shows the
   expected commit from `dev`. The GitHub integration handles subsequent pushes.
5. Under **Settings → Addons**, enable the bottom-right flyout and search.
6. Follow **View docs** for `latest`. Verify the styles, sidebar, search, and one native version menu.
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
The version label comes from `READTHEDOCS_GIT_IDENTIFIER` and the canonical base URL comes from
`READTHEDOCS_CANONICAL_URL`. Read the Docs adds its flyout on the live site.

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

Keep **Default branch** set to `dev` in both projects so `latest` continues to track development.
Leave the documentation-only branch `0.5.1` active and visible for the
[English](https://vba-edit.readthedocs.io/en/0.5.1/) and
[German](https://vba-edit.readthedocs.io/de/0.5.1/) archives. The original `v0.5.1` tag predates
the Read the Docs configuration and must stay unchanged.

1. Update the English and German installation instructions and release notes together. For a
   candidate, use the exact TestPyPI version and keep the stable handbook as the default.
2. After publishing a final release, activate its tag in **Versions → Add version** in both
   projects. For 0.6.0, keep `v0.6.0` visible and link the release notes to the pinned
   [English](https://vba-edit.readthedocs.io/en/v0.6.0/) and
   [German](https://vba-edit.readthedocs.io/de/v0.6.0/) editions.
3. Activate or rebuild `stable` in both projects. Check that the tag and `stable` builds use
   the release commit. Test both `/en/stable/` and `/de/stable/`, including the Quickstart.
   Confirm the page displays the new version and the browser stays on the `stable` URL.
4. Once both languages pass, remove the temporary `/en/stable/*` and `/de/stable/*` redirects
   to 0.5.1 under **Settings → Redirects**. Switch **Default version** from `0.5.1` to `stable`
   in both projects. Check the site root, language links and version picker. Deactivate the
   superseded candidate in both projects and retain its Git tag.

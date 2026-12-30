# Repository

**GitHub repository**: `markuskiller/vba-edit`
Always use this exact owner/name for all `gh` CLI calls — never guess or derive it.

# Project overview

vba-edit 0.6.x provides Windows command-line tools for Excel, Word, PowerPoint and Access.
The shared command parser and handlers are in `src/vba_edit/`. Check the actual parser and
documentation for application-specific options and limitations.

- `export` and `import` transfer VBA modules between Office and source files.
- `edit` exports missing files and watches for changes to import. Experimental
  `edit --bidirectional` also tracks Office changes to supported modules and pauses conflicts.
- `--include` and `--exclude` filter modules. `--rubberduck-folders` uses VBA folder annotations.
- `references` manages project references. `check` tests VBA project access.
- `config-gen` opens the configuration generator. The CLI reads TOML settings with `--conf`.
- Keep the English and Swiss Standard German chapters in `docs/guide/en/` and `docs/guide/de/`
  aligned, along with `docs/quickstart_en.md` and `docs/quickstart_de.md`. See `docs/README.md` for build instructions.

## General Instructions

The project's language is English.

Write code (names of classes, objects, variables, methods, comments etc) always in the project language.

Also express all your answers in project language, even when prompted in any other language.
As an exception, the developer may ask for a translation of terms and sentences he or she doesn't understand, on his/her behalf.

---

## Development and testing

Install the development dependencies on Windows and activate the environment. CLI tests
run modules from this checkout using the current interpreter and PYTHONPATH. Use the
same test selection as CI, including for individual files.

```powershell
uv venv .venv
uv pip install -e ".[dev]"
.\.venv\Scripts\Activate.ps1
ruff check --no-fix
ruff format --check src tests .github/scripts docs create_binaries.py
python -m pytest -m "not integration and not gui" -v
python -m pytest -m "not integration and not gui" -v tests/test_cli_common.py
```

Never pipe pytest output. The maintainer wants to see progress as the tests run.
Mock Office COM in unit tests. Mark live Office tests with `pytest.mark.integration`
and interactive display tests with `pytest.mark.gui`. Both groups are deselected by default.
Use a dedicated test environment for live Office tests. They can open applications and
modify documents. Never automate Outlook or start a browser from a script on this machine.
Get the maintainer's explicit approval for each live run. Close all Office documents first
and keep unrelated documents closed throughout the run. The collection check and checks
before automation cannot prevent another document opening in a shared instance.
Selecting any live test disables the thread timeout for the entire run so teardown can run.
CLI subprocesses have a 120-second limit. A COM call can wait indefinitely and may
delay Ctrl+C until you respond to an Office prompt by hand. Check for prompts first.
Pytest prints the location of `office-pids.log` in its base temp directory at startup
for live runs. If an instance remains, compare its PID on Task Manager's Details tab
with the recorded IDs. PIDs can be reused, so always verify the open documents too.
Save your work and close Office normally. If the instance is hidden and you cannot verify
its documents, ask the maintainer for help. Never terminate Office processes in test cleanup.

## Version Control

Obtain the maintainer’s approval before committing, pushing, tagging, publishing or creating a release.

For contributions, start from `dev` and always target `dev`, never `main`. See [CONTRIBUTING.md](../CONTRIBUTING.md).
Keep the change focused. Leave unrelated cleanup and release preparation to maintainers.

When the developer asks questions about tools he uses, switch to a different chat reserved for these questions.

## Github Copilot Modes

When in Agent mode, don't modify any code, unless you did check out to a new Git branch before.
Each prompt shall use the context @workspace automatically.

## CHANGELOG Guidelines

When updating CHANGELOG.md:

### Read First
- **Always read the entire CHANGELOG thoroughly** before making changes
- Check for duplicates - don't repeat existing entries
- Understand the context of what's already documented

### Writing Style
- **User-focused**: Write for end users, not developers
- **Benefits-oriented**: Explain what it means for users, not how it works internally
- **Simple language**: Avoid technical jargon and implementation details
- **Concise**: Each entry should be clear and brief

### What to Include
- ✅ New features users can see and use
- ✅ Changes to existing behavior users will notice
- ✅ Bug fixes that affected users
- ✅ Security improvements that matter to users
- ✅ Deprecated features with migration guidance
- ✅ Breaking changes (clearly marked)

### What to Exclude
- ❌ Internal refactoring (unless it impacts performance/behavior)
- ❌ Test changes or additions
- ❌ Code architecture changes
- ❌ Function/class names and technical implementation
- ❌ Developer-only improvements
- ❌ CI/CD changes (unless they affect releases/binaries)

### Format Guidelines
- Use **bold** for feature names
- Keep entries action-oriented ("Added", "Fixed", "Changed")
- Include issue numbers with links: `[Issue #20](https://github.com/...)`
- Credit contributors: `([@username](https://github.com/username))`
- Group related changes together

### Categories
- **Added**: New features
- **Changed**: Modifications to existing features
- **Deprecated**: Features being phased out
- **Removed**: Features that were removed
- **Fixed**: Bug fixes
- **Security**: Security-related improvements
- **Maintenance** covers release and packaging changes and test safety.

### Examples

❌ **Too Technical**:
> "Refactored CLI architecture with inline argument definitions using EnhancedHelpFormatter class"

✅ **User-Focused**:
> "Improved help messages with organized option groups and practical examples"

❌ **Internal Detail**:
> "Added `add_folder_organization_arguments()` function in `cli_common.py`"

✅ **User Benefit**:
> "Folder options now appear only on commands where they're relevant"

### Special Notes
- Security improvements get their own **Security** section
- Always check if Windows binary/release features should be mentioned
- Dependabot and automation features belong in **Added** if user-facing
- Breaking changes should be very clearly called out

## Documentation Strategy

### Current Approach
- **Public documentation** on [Read the Docs](https://vba-edit.readthedocs.io/) for 0.5.1 and later. Keep English and Swiss Standard German pages in sync, including interactive examples.
- Keep private notes in the git-ignored `_workbench/` folder. The guide and quickstarts under `docs/` are public.

### Public Documentation (What to Include)
- ✅ **README.md**: Quick start and links to the documentation
- ✅ **CLI help messages**: Well-organized, grouped options with examples
- ✅ **CHANGELOG.md**: User-focused release notes
- ✅ **SECURITY.md**: Security policy and vulnerability reporting
- ✅ **LICENSE**: Project license and third-party licenses
- ✅ **AUTHORS.md**: Contributor recognition
- ✅ **CONTRIBUTING.md**: How to send a focused pull request to `dev`

### Private/Local Documentation (Not for GitHub)
- 🔒 **Testing guides**: Internal test strategies and procedures
- 🔒 **Build documentation**: Binary creation, development setup
- 🔒 **Developer workflows**: Team-specific processes
- 🔒 **Architecture notes**: Internal design decisions
- 🔒 **Experimental features**: Ideas and prototypes

### Future Plans (Post-1.0)
- 📚 **API documentation**: If/when programmatic usage becomes common
- 📚 **Tutorials**: Once core features are stable

---

## Code Quality & Testing

### Testing practices

Add regression tests for changes. Cover errors and edge cases, using
`pytest.mark.parametrize` for related scenarios. Follow the test commands above.

### Error Handling
- Custom exception hierarchy exists in `exceptions.py` - use appropriate exceptions:
  - `OfficeError` base for Office application issues
  - `VBAError` base for VBA-specific issues
  - `VBAExportWarning` for warnings requiring user decision (doesn't inherit from VBAError)
  - Specific: `VBAAccessError`, `VBAImportError`, `VBAExportError`, `DocumentClosedError`, etc.
- Always provide clear, user-friendly error messages
- Include context about what failed and potential solutions

### Code Comments
- Use `NOTE:` for implementation notes worth highlighting
- Use `IMPORTANT:` for critical information about behavior or requirements
- Document complex logic, especially around VBA/COM interactions
- Include examples in docstrings where helpful

---

## Release Management

### Version Numbering
Use the Python package version in `pyproject.toml` for the core and all four wrappers.
Pre-release suffixes are `a1`, `b1`, and `rc1` for the first alpha, beta, and release
candidate. Git tags prefix the package version with `v`.

### Release Process
- Pre-releases go through `dev` branch
- Keep only one public GitHub pre-release. Prepare the replacement as a draft, retire the old pre-release listing while keeping its Git tag, then publish the replacement. Verify that the latest stable release is unchanged.
- Write cumulative release notes covering all changes since the latest stable release. Never refer to previous pre-releases or link to their listings.
- Update both handbooks on `dev`. Read the Docs builds release tags. Link pre-release notes directly to `https://vba-edit.readthedocs.io/en/<tag>/` and `https://vba-edit.readthedocs.io/de/<tag>/` using the full Git tag. Keep previews hidden, `stable` as default and all numbered stable archives including `0.5.1` visible. See docs/README.md.
- Keep all alpha, beta and RC changes together under [Unreleased]. Update the current pre-release link and date in place. Give this section its final version heading when the stable release ships.
- Stable releases merge `dev` → `main`
- Always update `pyproject.toml` version before release
- Update CHANGELOG.md with release date
- Check `.github/scripts/check_release.py` for the release gate. Use the exact commit at the tip of the release branch as the target.
- Published releases trigger the binary workflow. It checks the release before building.

### Creating GitHub Releases via `gh` CLI — CRITICAL

**NEVER use `--notes "..."` with inline backticks in PowerShell.**

PowerShell interprets `` \` `` inside double-quoted strings before `gh` sees the argument, stripping
backticks and corrupting inline code spans (e.g. `` `references` `` becomes `eferences`).

**Always write release notes to a temp file and use `--notes-file`:**

```powershell
$notes = @'
## Release notes with `backticks` that work correctly
- `some-command` does something
'@
$notes | Set-Content -Path "$env:TEMP\release_notes.md" -Encoding UTF8
# For an approved stable release, use the verified tag and full commit ID.
gh release create $releaseTag --target $releaseCommit --notes-file "$env:TEMP\release_notes.md"
```

This applies to both `gh release create` and `gh release edit`.

### Release Branches
- `dev`: Active development, pre-releases
- `main`: Stable releases only
- Feature branches: `feature/<name>` (merge to dev via PR)

### Satellite Entry-Point Packages
- Located in `packages/` — `excel-vba`, `word-vba`, `powerpoint-vba`, `access-vba`
- Also placeholder name reservations: `outlook-vba`, `visio-vba`, `project-vba` (no entry points, not yet implemented)
- **Dependency pinning policy**: satellites use EXACT version pin — `vba-edit==X.Y.Z` — NOT a range
  - Each release publishes new satellite versions pinned to that exact core release
  - Users who want a newer core must upgrade the satellite package (`pip install -U excel-vba`)
  - The CI `publish-satellites` job in `publish.yaml` enforces this automatically
- **Version alignment**: satellite version always equals core version (e.g. core `0.6.1` → satellites `0.6.1`)
- **Never use** `>=X.Y.Z,<X.(Y+1).0` or any other range — always `==X.Y.Z`

---

## Dependencies & Tools

### Dependency Management
- Use `uv` for fast dependency installation and management
- Keep `requirements.txt` minimal (VS Code needs only)
- Main dependencies in `pyproject.toml`
- Optional dependencies (like `xlwings`) properly declared in `[project.optional-dependencies]`
- Dependabot monitors weekly for security updates

### Python Support
- Support Python 3.11 - 3.15 (3.10 reached end of life in October 2026)
- Test against all supported versions in CI
- Don't use features from Python > 3.11 without compatibility checks

---

## Windows Binary Distribution

### PyInstaller Binaries
- Four separate executables: `excel-vba.exe`, `word-vba.exe`, `access-vba.exe`, `powerpoint-vba.exe`
- Built via `create_binaries.py` script
- Currently unsigned (expect Windows SmartScreen warnings)
- Include SHA256 checksums, SBOM, and GitHub Attestations for security
- Build workflow: `.github/workflows/build-binaries.yml`

---

## Office Application Support

### Supported Applications (Current)
- **Excel**: Full support (VBA modules, classes, forms)
- **Word**: Full support (VBA modules, classes, forms)
- Access `import` and `edit` update the code behind existing forms and reports with a module. Layouts and bidirectional sync of this code are unsupported.
- **PowerPoint**: Full support (VBA modules, classes, forms)

### Edit Mode Sync Behavior
- **Initial export**: By default `edit` exports missing source files and preserves existing ones
- **Default behavior**: Saving a source file updates Office. VBA editor changes stay in Office.
- **Experimental two-way sync**: With `edit --bidirectional`, standard modules and supported document modules also sync from Office to files. Conflicting changes pause the affected module. Classes, UserForms, Access form and report code, and references are excluded.

### VBA Trust Requirement
- Excel, Word and PowerPoint need "Trust access to the VBA project object model" for VBA operations. Access needs a trusted database.
- `check` command verifies this setting
- Provide clear error messages when not enabled

---

## User Communication

### CLI color

Use the Rich theme in `console.py`. Preserve literal paths, brackets and error codes
in colored messages, plain text and log files. Respect `NO_COLOR`, `--no-color`
and `--no-colour`.

### CLI Messages
- Use clear, actionable messages
- `IMPORTANT:` prefix for critical warnings
- `NOTE:` prefix for helpful information
- Include next steps when operations fail
- Be explicit about data loss risks (overwrites, deletions)

### User Prompts
- Use `--force-overwrite` flag to bypass safety prompts (for CI/CD)
- Always confirm before destructive operations (unless forced)
- Explain consequences clearly in prompts

---

## Security Practices

### Binary Verification
- Provide multiple verification methods: GitHub Attestations (preferred), SHA256 checksums, SBOM
- Document verification process in `SECURITY_VERIFICATION.md`
- Include checksums in two formats for compatibility

### Vulnerability Management
- Security policy documented in `SECURITY.md`
- Report vulnerabilities via GitHub Security Advisories
- Dependabot provides automated monitoring
- Follow the response timeline in `SECURITY.md`.

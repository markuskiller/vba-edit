# Verify a Windows executable

Download the `.exe` and `SHA256SUMS` from the **same [vba-edit release](https://github.com/markuskiller/vba-edit/releases)**. The examples below use `excel-vba.exe` from `v0.6.0`. Substitute your filename and release tag.

The executables have no Windows code signature. [Microsoft Defender SmartScreen](https://learn.microsoft.com/windows/apps/package-and-deploy/smartscreen-reputation) can warn that a new build is unrecognised because each unsigned release starts without a download reputation. Keep protection enabled and verify both the build and the checksum before deciding whether to run it.

## Check the build with GitHub CLI

Install the [GitHub CLI](https://cli.github.com/) (`gh`). If it asks you to sign in, run [`gh auth login`](https://cli.github.com/manual/gh_auth_login). In PowerShell, open the download folder and run the verification command.

```powershell
gh attestation verify .\excel-vba.exe `
  --repo markuskiller/vba-edit `
  --signer-workflow markuskiller/vba-edit/.github/workflows/build-binaries.yml `
  --source-ref refs/tags/v0.6.0
```

A successful check ties this file to the repository, release workflow and tag you specified. It cannot rule out vulnerabilities in the software.

## Compare the SHA-256 checksum

```powershell
Get-FileHash .\excel-vba.exe -Algorithm SHA256
Get-Content .\SHA256SUMS
```

Compare all 64 characters of the hash with the entry for your filename. Ignore differences in letter case. This check depends on having a trustworthy copy of `SHA256SUMS`.

## Check the dependency versions

Download `SBOM.txt` from the same release to see the Python runtime dependencies and build commit. Starting with 0.6.1a3, you can compare the versions and package hashes with `uv.lock` at that commit. The lock also covers development and build tools. Use `SHA256SUMS` for the executable itself.

## After verification

**If either check fails**, leave the file unopened. Confirm that the release tag, filename and checksum list match your download.

**If both checks pass and the only warning is an unknown publisher in SmartScreen**, proceed only if you trust the release and your organisation permits it.

[Smart App Control](https://support.microsoft.com/en-us/windows/security/threat-malware-protection/smart-app-control-frequently-asked-questions) can block unsigned executables it cannot assess. If Windows blocks the executable or your antivirus flags a verified download, you can use the [Python package from PyPI](https://pypi.org/project/vba-edit/) where your organisation permits it.

Some antivirus engines on VirusTotal have flagged previous vba-edit releases. Bundling Python and vba-edit into one file with PyInstaller can trigger false positives.

If a verification mismatch persists or you suspect a compromised release, [report it privately](SECURITY.md#report-a-vulnerability) or email <m.killer@langui.ch>. Include the release tag, filename, SHA-256 hash and exact warning text. Remove any sensitive information first.

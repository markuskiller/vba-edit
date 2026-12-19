# Verify a Windows executable

Download the `.exe` and `SHA256SUMS` from the **same [vba-edit release](https://github.com/markuskiller/vba-edit/releases)**. The examples below use `excel-vba.exe` from `v0.6.0`. Substitute your filename and release tag.

The executables have no Windows code signature. If SmartScreen or antivirus software flags a file, keep protection enabled and leave the file unopened while you investigate.

## Check the build with GitHub CLI

In PowerShell, open the download folder and run this command with the [GitHub CLI](https://cli.github.com/).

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

The release also includes `SBOM.txt` with dependency versions and the build commit.

## If a check fails or a warning persists

Do not run the file. Confirm that the release tag, filename and checksum list match your download. If a mismatch or warning remains unexplained, [report it privately](SECURITY.md#report-a-vulnerability) or email <m.killer@langui.ch>. Include the release tag, filename, SHA-256 hash and warning text. Remove any sensitive information first.

# Security policy

## Report a vulnerability

[Report privately on GitHub](https://github.com/markuskiller/vba-edit/security/advisories/new) or email <m.killer@langui.ch> with the subject `[SECURITY] vba-edit vulnerability`. Please keep vulnerability details out of public issues and discussions.

Include the affected command and its version (for example, `excel-vba --version`), your Windows and Office versions, steps to reproduce the problem and its potential impact. Use a minimal example with sensitive data removed.

Report unexpected code execution, access to files outside the intended directory, data exposure, privilege escalation or vulnerable dependencies.

Physical access attacks, social engineering and denial of service caused solely by malformed Office files are outside this policy. Use the [issue tracker](https://github.com/markuskiller/vba-edit/issues) for bugs without a security impact.

## What to expect

We acknowledge reports within **48 hours**, investigate within **3–7 days** and send updates every **3–5 days** until resolution.

| Severity | Target for a fix |
| --- | --- |
| Critical | 7 days |
| High | 14 days |
| Medium | 30 days |
| Low | Next minor release |

For confirmed vulnerabilities, we develop and test fixes privately, coordinate disclosure with you and publish a [security advisory](https://github.com/markuskiller/vba-edit/security/advisories). Let us know how you would like to be credited or if you prefer anonymity. We do not offer bug bounties.

## Supported versions

We support the latest stable minor version on [PyPI](https://pypi.org/project/vba-edit/), currently **0.6.x**. Earlier versions no longer receive security updates. TestPyPI pre-releases do not change this policy.

## Python dependency policy

Windows binaries use the versions and hashes recorded in the repository's `uv.lock`.
CI checks the lock against the project metadata and rejects locked distributions uploaded
less than seven days ago. The Windows test matrix audits the installed dependencies with
`pip-audit`, including the binary build tools. The release workflow also audits before publishing.
These checks cover known Python advisories. They cannot detect every malicious release.

Dependabot proposes weekly updates against `dev` with a seven-day cooldown for Python
version updates. Security alerts should be reviewed immediately. The CI age check still
applies to security fixes. For an urgent exception, document the affected package and
version in a reviewed change to the policy.

The lock applies to our builds. Installing the published Python package resolves compatible
versions in your environment. Run `python -m pip_audit` in that environment with
`pip-audit` installed to check your own versions.

## Using vba-edit safely

- Save and back up your Office files. Review VBA code, references and configuration files before running `import` or `edit`. In `edit` mode, saving a file in the watched folder can change the open VBA project.
- In Excel, Word and PowerPoint, enable **Trust access to the VBA project object model** only where needed. This setting also allows other programs to access VBA projects. Access requires a trusted database instead.
- Our Windows executables are unsigned, so SmartScreen can show an unknown publisher even for a genuine release. [Verify the build and checksum](SECURITY_VERIFICATION.md). If a warning remains unexplained, leave the file unopened.

For security questions, email <m.killer@langui.ch>.

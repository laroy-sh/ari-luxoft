# Security Policy

## Luxoft fork

This repository is a personal fork of microsoft/ARI maintained by Laroy Shtotland. A problem in code the fork added or changed (anything marked "Luxoft fork", and everything under `Modules/Private/5.LuxoftFunctions`, `tools`, `tests` and `docs/luxoft`) should be reported to the maintainer of this repository through a private GitHub security advisory on this repository, not through a public issue. A problem in unchanged upstream code should be reported to Microsoft as described below, and to the maintainer of the fork as well so that the fork can be fixed without waiting for upstream.

The security review that preceded the fork, and the status of its findings, is in [docs/luxoft/security-review.md](docs/luxoft/security-review.md).

The rest of this file is the upstream policy, unchanged.

<!-- BEGIN MICROSOFT SECURITY.MD V0.0.7 BLOCK -->

<div align="center">
  <img src="https://upload.wikimedia.org/wikipedia/commons/thumb/4/44/Microsoft_logo.svg/512px-Microsoft_logo.svg.png" alt="Microsoft Logo" width="200">
  <h2>Microsoft Security Reporting</h2>
</div>

## 🛡️ Security Commitment

Microsoft takes the security of our software products and services seriously. This commitment extends to all source code repositories managed through our GitHub organizations, including:

- [Microsoft](https://github.com/Microsoft)
- [Azure](https://github.com/Azure)
- [DotNet](https://github.com/dotnet)
- [AspNet](https://github.com/aspnet)
- [Xamarin](https://github.com/xamarin)
- [Other Microsoft GitHub organizations](https://opensource.microsoft.com/)

If you believe you have discovered a security vulnerability in any Microsoft-owned repository that meets [Microsoft's definition of a security vulnerability](https://aka.ms/opensource/security/definition), please report it to us following the guidelines below.

## 🔐 Reporting Security Issues

> **Important:** Please do not report security vulnerabilities through public GitHub issues.

### Reporting Process

1. **Submit your report** to the Microsoft Security Response Center (MSRC):
   - Preferred method: [https://msrc.microsoft.com/create-report](https://aka.ms/opensource/security/create-report)
   - Alternative method (if you prefer not to log in): Send email to [secure@microsoft.com](mailto:secure@microsoft.com)

2. **For encrypted communication**: Consider encrypting your message with our PGP key, available from the [Microsoft Security Response Center PGP Key page](https://aka.ms/opensource/security/pgpkey).

3. **Response timeline**: You should receive a response within 24 hours. If you don't, please send a follow-up email to ensure we received your original message.

4. **Additional information**: For more details on the reporting process, visit [microsoft.com/msrc](https://aka.ms/opensource/security/msrc).

### Information to Include

To help us quickly assess the issue, please include as much of the following information as possible:

| Information Type | Details to Provide |
|-----------------|-------------------|
| Issue type | Buffer overflow, SQL injection, cross-site scripting, etc. |
| Source files | Full paths of source file(s) related to the issue |
| Location | Tag/branch/commit or direct URL to affected code |
| Configuration | Any special configuration required to reproduce the issue |
| Reproduction steps | Step-by-step instructions to reproduce the issue |
| Proof of concept | Exploit code or demonstration (if possible) |
| Impact assessment | How an attacker might exploit the issue and potential impact |

Providing thorough information helps us evaluate your report more efficiently.

> **Bug Bounty Programs**: If you're reporting for a bug bounty, more complete reports can contribute to a higher bounty award. For details about our active programs, visit the [Microsoft Bug Bounty Program](https://aka.ms/opensource/security/bounty) page.

## 🌐 Communication

We prefer all communications to be in English.

## 📜 Disclosure Policy

Microsoft follows the principle of [Coordinated Vulnerability Disclosure](https://aka.ms/opensource/security/cvd).

<!-- END MICROSOFT SECURITY.MD BLOCK -->

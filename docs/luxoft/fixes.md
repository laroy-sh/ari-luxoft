# Security fixes in the Luxoft fork

This document describes what the fork changed for each finding of the [security review](security-review.md): what the upstream code did, what the fork does instead, what an operator will notice, and how the change is tested. File paths are relative to the repository root. Line numbers in the review refer to upstream commit 9378d2c; this document names functions instead, because the lines have moved.

Every changed place in an upstream file carries a comment that begins with "Luxoft fork", followed by the finding number where there is one. `git grep "Luxoft fork"` lists them all.

A word on what "tested" means here. The test suite in `tests/Invoke-ARITests.ps1` imports the module and calls the changed functions. Where a function calls an Azure cmdlet, the test replaces the cmdlet with a stub. That shows the fork's logic does what it is meant to do. It does not show the change working against Azure, because the fork has not yet been run against a tenant. Where a fix has a part that only a real run or a Windows host can confirm, the section says so.

## F-01 Self-update from the PowerShell Gallery (High)

Upstream `Invoke-ARI` called `Update-Module` or `Update-PSResource` for its own module after the operator had signed in, on every interactive run, unless `-NoAutoUpdate` was passed. The package it pulled is published from a single personal gallery account and is not Authenticode-signed. A reviewed version therefore did not stay the version that ran, and whoever controlled that account could ship code into sessions that already held an Azure token.

The fork removes the block. Nothing in the module updates, installs or downloads code. `-NoAutoUpdate` is still accepted, so existing scripts and pipelines keep working, and it has no effect. New upstream versions arrive when a maintainer merges them into this repository, reads what changed, runs the tests and builds a release; the procedure is in [release.md](release.md).

There is one consequence to be aware of. The fork keeps the module name `AzureResourceInventory`, because the code refers to it in many places. On a machine where the upstream module is also installed from the gallery, `Import-Module AzureResourceInventory` by name may load either one. Import the fork by path, or publish it to an internal repository and make sure the public gallery is not a registered source for this name. `(Get-Module AzureResourceInventory).PrivateData.PSData.Prerelease` returns `luxoft1` on the fork, and the HTML report and the manifest print `3.6.16-luxoft1`.

Test: for every `.ps1` file under `Modules` and for the `.psm1`, the suite parses the file and checks that none of the commands it calls is `Update-Module`, `Update-PSResource`, `Install-Module`, `Install-PSResource`, `Save-Module`, `Invoke-Expression`, `iex` or `Start-BitsTransfer`, and that the text contains no `DownloadString` or `DownloadFile` call. A merge from upstream that brings the update back will fail this test.

## F-02 Formula injection into the Excel report (Medium)

ImportExcel writes any string that starts with an equals sign as a formula, and upstream relied on that for one column of the Advisor sheet. Seventy-eight of the 87 `Export-Excel` calls under `InventoryModules` did not limit the conversion. Tag names and values, and a few other fields an ordinary tenant user can set, reach the workbook, so a user with tag-write rights could plant a formula that runs when an administrator opens the report.

The fork adds `Protect-ARISpreadsheetValue` and `Protect-ARISpreadsheetRows` in `Modules/Private/5.LuxoftFunctions/Protect-ARIInput.ps1`. A string that starts with `=`, `+`, `-`, `@`, a tab or a carriage return gets an apostrophe in front, unless the whole string parses as a number, so `-5` and `+3.25` stay numbers and `=1+1` becomes text. `Start-ARIExcelJob` calls it on the rows of every inventory module before the module's reporting branch runs, and `Start-ARIExtraReports` calls it on the Defender for Cloud, Policy, Advisor and Subscriptions rows. The Advisor column `Annual Savings`, which ARI builds itself from a number, is exempt and stays a formula.

This approach was chosen over adding `-NoNumberConversion` to 78 module files because it is one change in two orchestration functions and none in the modules, which keeps merges from upstream small, and because it also covers the characters that matter when a sheet is later saved as CSV.

An operator will see a leading apostrophe on such values in the workbook. ImportExcel stores the neutralised value as an ordinary string that begins with an apostrophe, so Excel shows the apostrophe in the cell; it is not the hidden text marker Excel adds when a person types one. That is deliberate: the value is visibly marked as altered. The rows saved for the HTML report are taken before neutralising, because the HTML report does not interpret cell content at all; its CSV export applies the same rule when the data leaves the page.

The finding and the fix have both been demonstrated through the whole pipeline. In the simulated run (`tests/Invoke-ARISimulatedRun.ps1`), five storage accounts carry tags such as `=HYPERLINK("http://example.invalid/?"&A1,"click")` and `=1+1`. The unmodified upstream code at commit 9378d2c, with only the loader repaired, produced a workbook with seven formula cells that came from those tags. The fork produced a workbook from the same data with none; the worksheet XML was read directly to establish both. Nobody has opened either workbook in Excel yet.

A run with `-SkipExcel` writes no workbook and is not exposed to this finding in the first place.

Test: fourteen input strings with their expected output, including DDE-style payloads, signed numbers and ordinary text; hashtable rows and object rows; the exempt column; and a second pass that must change nothing. A further test confirms that both orchestration functions still call the neutraliser, so a merge cannot drop it silently.

## F-03 Secret on the command line (Medium)

Upstream typed `-Secret` as a string on `Invoke-ARI` and `Invoke-AzureRAMPInventory` and converted it with `ConvertTo-SecureString -AsPlainText`. A secret passed that way ends up in the PSReadLine history, in transcripts, in script block logs and on the process command line of a pipeline agent.

In the fork the parameter is untyped and `Connect-ARILoginSession` accepts a SecureString and uses it as given. A plain string is still accepted, so nothing breaks, but it raises a warning that says to use a SecureString, a certificate, a managed identity or a federated credential. The warning cannot undo the exposure; by the time the function sees a plain string it has already been logged wherever logging is on.

```powershell
$Secret = Read-Host -AsSecureString -Prompt 'Client secret'
Invoke-ARI -TenantID $TenantId -AppId $AppId -Secret $Secret -SkipExcel
```

The better answer for unattended runs is not to have a secret at all: a managed identity where the tool runs in Azure, workload identity federation from GitHub Actions or Azure Pipelines, or a certificate.

Test: with stubbed Az cmdlets, a SecureString reaches `Connect-AzAccount` inside a credential object and raises no warning; a plain string signs in and raises exactly one warning.

## F-04 Output folder on shared hosts (Medium)

Without `-ReportDir`, upstream wrote the report, the diagram, the debug log and the transient cache to `C:\AzureResourceInventory` on Windows. A folder created at the root of the system drive usually inherits access for all authenticated local users, so on a jump host or a shared build agent others could read the inventory and alter the cache during a run.

The fork changes the default in `Set-ARIReportPath` to `AzureResourceInventory` under the user profile, on every platform. When the run creates that default folder, `Set-ARIFolder` restricts it: on Linux and macOS to mode 700, on Windows to an access control list with inheritance switched off and full control for the current user, SYSTEM and the local Administrators group. A folder given with `-ReportDir`, and a folder that already existed, are left exactly as their owner set them up; the tool does not rewrite permissions on directories it did not create.

An operator will notice that reports are in a new place. Scripts that collect output from `C:\AzureResourceInventory` need `-ReportDir` or a new path.

Test: the default path is under `$HOME` and is flagged as the default; a path given with `-ReportDir` is not. On Linux the created folder has mode 700. The Windows branch of the same test checks that inheritance is off, that there are exactly three entries and that they are the three expected identities; it runs in the Windows job of the CI workflow, where it passes, and has not been run on a real shared host. Read the permissions on one of your own hosts before relying on it.

## F-05 Sign-in configuration left changed (Medium)

To force a browser prompt, upstream switched the Az setting `LoginExperienceV2` off and, on one path, set `EnableLoginByWam` to false, and switched them back after `Connect-AzAccount`. The settings were written to the user's saved configuration, and the restore sat inside the try block, so a failed sign-in left the Web Account Manager broker disabled for that user until someone noticed.

The fork passes `-Scope Process` on every `Update-AzConfig` call, so the saved configuration is never touched, and moves the restore into a finally block, so the process setting is put back whether sign-in succeeds or fails.

Test: with stubbed Az cmdlets and a `Connect-AzAccount` that throws, the function is called and the recorded `Update-AzConfig` calls are inspected: four calls, all scoped to the process, the last value of each setting being the original one. A second, static check parses every module file and fails if any `Update-AzConfig` call lacks `-Scope Process`.

## F-06 Token sent to a fixed or unchecked host (Low)

Two places. `Get-ARIUnsupportedData`, which looks up service retirements, always called `management.azure.com`, so a run against the US Government or China cloud sent a sovereign-cloud token to the public-cloud endpoint. And the Advisor pagination in `Get-ARIAPIResources` followed whatever `nextLink` a response contained, with the bearer header attached.

The fork takes the Resource Manager URL for the retirement lookup from the Az context of the signed-in session. For pagination it adds `Test-ARITrustedArmUri`: a link is followed only if it is an absolute HTTPS URL whose host is the Resource Manager host the first request went to. A link that fails the check is not followed, and the subscription is recorded as a partial read in the collection gaps.

Test: the host check accepts the expected host in any letter case and refuses plain HTTP, a host that merely starts with the expected name, the expected name in the path, the expected name as a user-info prefix, a relative link, an empty string and a `javascript:` URL. The context lookup itself needs a real Az session and is not tested.

## F-07 Resource Graph queries built from raw input (Low)

`Start-ARIGraphExtraction` placed the values of `-ResourceGroup`, `-TagKey`, `-TagValue` and `-ManagementGroup` between single quotes in query text without escaping. The caller cannot gain privilege that way, since the query runs with the caller's own identity, but once those values come from a pipeline parameter a crafted value could change what the query returns, and with it what the report shows.

The fork adds `ConvertTo-ARIKqlLiteral`, which escapes the backslash and the single quote the way a Kusto string literal requires and throws on control characters. `Start-ARIGraphExtraction` builds escaped copies of the four values and uses those in query text only; the original values are still passed on unchanged to the functions that use them as parameters and not as text.

Test: the escaping of quotes, backslashes and their combination, and the refusal of a line break. Then the real `Start-ARIGraphExtraction` is run with `Search-AzGraph` replaced by a stub that records every query. An injection attempt in a resource group name and in a tag key and value must appear in the recorded queries in escaped form and must not appear in raw form.

## F-08 Sample pipelines (Low)

The sample workflow and the Azure Pipelines sample are what people copy. Upstream's installed whatever module versions were current and wrote user input into script text with template expressions, which are expanded before the shell parses the script.

In `.github/workflows/azure-inventory.yml` the inputs now reach the script as environment variables, and the workflow has a `permissions` block that gives its token read access to contents and nothing more. `documentation.yml` and `stale.yml` belong to the upstream project; they now run only when the repository is `microsoft/ARI`, so the fork does not publish a documentation site or close issues on a schedule, and both have explicit permissions.

`azure-pipelines/ari-inventory.yml` was rewritten. It checks out this repository, installs the dependency versions from the lock file, imports the module from the checkout and not from the gallery, takes its parameters from environment variables, reuses the sign-in of the service connection, and runs with `-SkipExcel -Snapshot`. It has not been run in Azure Pipelines; try it in a test project first.

The fork adds its own workflow, `.github/workflows/luxoft-ci.yml`, which runs the unit suite and the simulated run on Linux, Windows and macOS and PSScriptAnalyzer on the fork's own files. It uses no secrets, has a read-only token and does not persist credentials after checkout. The unit and lint jobs install nothing; the simulated-run job installs the pinned dependency modules from the PowerShell Gallery.

Test: every workflow file must declare permissions at the top level, every action must be pinned to a full commit hash, no script line may contain an input expression, the two upstream workflows must carry the repository condition, and the pipeline must not call `Install-Module` or paste a parameter into script text.

## F-09 No tests, no static analysis, no signing, unpinned dependencies (Low)

Several things were grouped under this finding, and they are not all at the same stage.

The loader. The `.psm1` used a lower-case folder name and backslashes. On Linux and macOS a git checkout loaded no functions and reported no error. The fork resolves the `Modules` folder without relying on letter case and builds paths with `Join-Path`. The gallery package uses a lower-case folder and git uses an upper-case one, and both now work.

Tests and analysis. There is a unit suite with 40 tests and no dependencies beyond PowerShell 7.4, a simulated run that takes the real `Invoke-ARI` with the real Az modules and ImportExcel through an invented estate, and a CI workflow that runs both on Linux, Windows and macOS. PSScriptAnalyzer runs in CI on the files the fork owns and fails on errors. The upstream files are not analysed: they carry a large number of findings of their own, and cleaning them would make every future merge from upstream harder for little gain.

Dependencies. `dependencies.lock.psd1` records one exact version for each of the six Az modules and for ImportExcel. `tools/Install-ARIDependencies.ps1` installs exactly those. `Invoke-ARI` warns when a loaded module differs from the lock file, and the manifest of each run records the versions actually loaded. The manifest of the module still lists the Az modules by name without a version, because a hard version requirement in `RequiredModules` makes the module fail to import on any machine that has a newer Az installed, which is most of them. ImportExcel is no longer a required module. The versions in the lock file are the ones current on the gallery on 29 November 2026. The CI workflow installs them and runs the simulated run with them on Linux, Windows and macOS; a run against a tenant with this set is still to come.

The module manifest. It no longer exports cmdlets or variables by wildcard.

Dead code. A commented-out block in `Start-ARIExtraJobs` that downloaded a script and ran it has been deleted, so nobody can revive it by removing two comment markers.

Signing. `tools/New-ARIRelease.ps1` builds a release folder, writes a manifest with the SHA-256 hash of every file and the source commit, and, given a code-signing certificate, signs every script with Authenticode and the release manifest with a detached signature. `tools/Test-ARIRelease.ps1` verifies an installed copy against that manifest. The hash part is tested. The signing part needs Windows and a certificate and has not been run; no certificate has been assigned to this project yet, so releases are currently unsigned.

## F-10 Deletes and stops things it does not own (Low)

`Clear-ARICacheFolder` force-deleted everything under `ReportCache`, recursively, in whatever directory the operator had named. `Remove-ARIExcelProcess` stopped every Excel process that had been started with the automation switch, including those of other tools or other users' sessions on the same host.

In the fork the cleanup removes only files with the extensions `.json` and `.htmlextra` directly in the cache folder, which are the two kinds of file the tool writes there, and does not descend into sub-folders. For Excel, the process identifiers of the instances already running are recorded when the run starts, and at the end only automation instances that are not on that list are stopped.

Test: a cache folder is filled with two cache files, a text file, a workbook and a sub-folder containing a JSON file; after cleanup only the two cache files are gone. The Excel handling is checked for its logic only, since there is no Excel where the tests run.

## Other defects fixed along the way

These were not findings of the review. They turned up while the fork was being built and tested.

A Resource Graph query that failed twice, once asking for a thousand rows and once for a hundred, left an empty result and no trace outside the debug stream. It is now recorded as a collection gap, and it no longer aborts the run for an operator whose session is set to stop on every error.

A processing job that failed, or that raised errors while still returning rows, was indistinguishable from a successful one. Both now appear as collection gaps, with the reason, for process jobs and for thread jobs. Collecting the output of a job that had raised errors also ended the whole run when the session was set to stop on every error, which is the default of the PowerShell step in GitHub Actions; the first CI run of the fork found that, and the errors are now shown without ending the run.

The evidence manifest function refused a list of files that contained an empty entry, which is what `Invoke-ARI` passes whenever an optional output was not produced. The test suite found this before any run did.

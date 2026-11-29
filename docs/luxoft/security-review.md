# microsoft/ARI - security due diligence before the Luxoft fork

Review date: 29 November 2026. Reviewed: microsoft/ARI at commit 9378d2c, module version 3.6.16. Author: Laroy Shtotland.

This is the review that was done before the fork was taken, followed by the status of each finding in the fork. The review text describes the upstream code as it was found; it has been left as written, apart from one correction noted at the end. What the fork did about each finding is summarised in the last section and described in full in [fixes.md](fixes.md).

The findings also apply to the upstream project and have not been reported there at the time of writing. Upstream asks for vulnerabilities to be reported privately to the Microsoft Security Response Center. This document is in a public fork, so the report for F-01 and F-02 should be made without delay.


## Verdict

The repository is fit to fork and to use for read-only inventory, provided five conditions are met first. Nothing in the code reads secrets, changes Azure resources or sends data anywhere other than Azure Resource Manager. The review found one high, four medium and five low findings, and none of them is a reason to walk away.

The high finding is about how the tool is delivered, not about what it does. By default every interactive run updates the module from the PowerShell Gallery after sign-in, so the code that holds the operator's token is not necessarily the code that was reviewed. The four medium findings concern the Excel output, the handling of a service principal secret, the default output folder on shared Windows hosts and a change to the local Azure sign-in configuration that is not always undone.

The conditions for use are these. First, turn the self-update off and run only from a pinned internal copy of the fork. Second, run it with an identity that holds Reader and nothing more, and never pass a secret on the command line - use a managed identity, a federated credential or a certificate. Third, write the output to a protected folder and handle every report as confidential, because an inventory is reconnaissance-grade material. Fourth, when tags are included, either use the HTML report or neutralise formulas before the Excel file is written. Fifth, give the fork its own CI with PSScriptAnalyzer, a secret scan and tests before the first client run.

## Scope and method

The review covers microsoft/ARI at commit 9378d2c of 18 November 2026, module version 3.6.16, 592 commits of history. That is 152 PowerShell files, of which 86 are inventory modules, plus seven workflow and pipeline definitions, two Excel templates and the documentation build.

The core was read in full: the entry point, sign-in, extraction, REST and Resource Graph calls, job orchestration, cache handling and the Excel reporting path, about 4,000 lines. The 86 inventory modules and the 5,700 lines of diagram code were covered by a census of every cmdlet they call and by pattern searches for dynamic execution, network access, file and process operations, with sample modules read end to end.

Three things were run and not just read. The module loader was executed under PowerShell 7.4 on Linux. The pinned GitHub Action commit hashes were resolved against their upstream repositories. The working tree and the full git history were scanned for credential patterns.

## How the tool handles identity and data

The tool acts entirely with the caller's own Azure identity and adds no privilege of its own. It signs in through Az.Accounts - interactive, device code, service principal with secret or certificate, or managed identity in automation mode - and from then on every call is a read.

Data comes from two places. Resource Graph queries return the full properties object of every resource in scope, with a short exclusion list that covers snapshots, Logic App workflows, portal dashboards and template specs. A second set of REST calls to Azure Resource Manager fetches resource health, managed identities, Advisor scores and recommendations, reservation recommendations, policy state, storage service properties and capacity metrics. For those calls the access token is converted to plain text in memory and passed to parallel runspaces as a bearer header.

Processing runs each inventory module in a background job and writes the result as JSON into a ReportCache folder under the report directory. The Excel workbook and the draw.io diagram are built from that cache, and the cache is deleted at the end of the run. The only write to Azure is an optional upload of the finished files to a storage container the operator names. The only outbound traffic that does not go to Azure Resource Manager is the PowerShell Gallery update check.

## Findings

Ten findings: one high, four medium, five low. File paths are relative to the repository root and line numbers refer to commit 9378d2c.

| ID | Severity | Finding | Where | Fix in the fork |
| --- | --- | --- | --- | --- |
| F-01 | High | Module updates itself from the PowerShell Gallery on every interactive run | Modules/Public/PublicFunctions/Invoke-ARI.ps1:213-227 | Remove the update, pin the version, install from an internal feed |
| F-02 | Medium | Tenant-controlled text can become a live formula in the Excel report | 78 of the 87 Export-Excel calls under Modules/Public/InventoryModules | Neutralise leading =, +, -, @ before export, or use the HTML report |
| F-03 | Medium | Service principal secret is a plain string parameter | Invoke-ARI.ps1:132, Modules/Private/0.MainFunctions/Connect-ARILoginSession.ps1:111 and 117 | Accept SecureString or PSCredential, prefer certificate, managed identity or federation |
| F-04 | Medium | Default output folder is readable by other local users on shared Windows hosts | Modules/Private/0.MainFunctions/Set-ARIReportPath.ps1:29-34 | Default to the user profile, set an explicit ACL |
| F-05 | Medium | Local Azure sign-in settings are changed and not always restored | Connect-ARILoginSession.ps1:44-59 and 128-145 | Use process scope and restore in a finally block |
| F-06 | Low | Token handling: fixed public-cloud endpoint and unchecked pagination links | Modules/Private/0.MainFunctions/Get-ARIUnsupportedData.ps1:37, Modules/Private/1.ExtractionFunctions/Get-ARIAPIResources.ps1:121 | Take the endpoint from the Az context, check the host of nextLink |
| F-07 | Low | Resource Graph queries built by string concatenation | Modules/Private/1.ExtractionFunctions/Start-ARIGraphExtraction.ps1:68, 76, 80, 87-88 | Validate or escape the four parameters |
| F-08 | Low | Sample pipelines install unpinned modules and interpolate inputs into scripts | azure-pipelines/ari-inventory.yml:40-42 and 51-62, .github/workflows/azure-inventory.yml:37-39 | Pin versions, pass inputs through environment variables, add a permissions block |
| F-09 | Low | No tests, no static analysis, no signing, unpinned dependencies | AzureResourceInventory.psd1:54, 95, 98, AzureResourceInventory.psm1 | Add Pester and PSScriptAnalyzer, pin RequiredModules, sign releases |
| F-10 | Low | Run deletes and kills things it does not own | Modules/Private/0.MainFunctions/Clear-ARICacheFolder.ps1:25-30, Remove-ARIExcelProcess.ps1:23-26 | Use a uniquely named temp folder, track the Excel process it started |

### F-01 Self-update from the PowerShell Gallery

After the operator has signed in, Invoke-ARI calls Update-Module or Update-PSResource for its own module with -AcceptLicense, unless -NoAutoUpdate is passed. The update happens on every run outside Cloud Shell and automation mode. The module is not Authenticode-signed, so nothing verifies the publisher beyond the gallery itself.

The consequence is that a reviewed version does not stay the version that runs. Whoever controls the single gallery account that owns the package can ship code that executes in a session already holding an Azure token, on every operator's machine, at their next run. For a fork loaded from a git checkout the update is skipped with a warning, but any copy installed from the gallery would be replaced by upstream.

### F-02 Formula injection into the Excel report

The Excel report is written with ImportExcel, which treats a string that starts with an equals sign as a formula. ARI depends on that behaviour itself: the Advisor job builds the Annual Savings value as the string "=" followed by a number (Modules/Public/PublicFunctions/Jobs/Start-ARIAdvisoryJob.ps1:104). Only 9 of the 87 Export-Excel calls under InventoryModules pass the switch that limits conversion; the 87 are the 86 inventory modules and the module template.

Several report columns carry text that an ordinary tenant user can set: tag names and values when -IncludeTags is used, and support ticket titles. A user with tag-write rights can therefore plant a formula that evaluates when an administrator opens the workbook. The realistic impact is data leaving through HYPERLINK or WEBSERVICE, and command execution where DDE is still enabled. This was established by reading the code and was not exploited against a live tenant.

### F-03 Secret on the command line

The -Secret parameter of Invoke-ARI and Invoke-AzureRAMPInventory is typed as a string and converted with ConvertTo-SecureString -AsPlainText. A secret passed this way is written to the PSReadLine history file, to transcripts, to script block logging where it is enabled, and to the process command line in a pipeline agent.

### F-04 Output folder on shared hosts

When no -ReportDir is given on Windows, the report, the diagram, the debug log and the transient cache all go to C:\AzureResourceInventory. A folder created at the root of the system drive inherits read and modify rights for authenticated local users under the default ACL. On a jump host or a shared build agent, other users can read the inventory and tamper with the cache while a run is in progress. The ACL assumption should be confirmed on the actual hosts.

### F-05 Sign-in configuration left changed

To force a browser prompt, the sign-in function switches LoginExperienceV2 off and, on one path, sets EnableLoginByWam to 0, then switches them back after Connect-AzAccount. The restore sits inside the try block. If the connection throws, the catch block connects again and the settings are never restored, so the Web Account Manager broker stays disabled for that user until someone notices.

### F-06 to F-10 in brief

F-06: the retirement lookup always calls management.azure.com, so a run against the US Government or China cloud sends a sovereign-cloud token to the public endpoint, and the Advisor pagination follows whatever nextLink the response contains with the bearer header attached. F-07: the resource group, tag key, tag value and management group parameters are placed into the query text unescaped, which gives no extra privilege but matters once those values come from pipeline inputs. F-08: the sample pipelines are the pattern people copy, and they install whatever module version is current and place user input directly into script text.

F-09: there is no test suite and no analyzer in CI, the manifest pins no dependency version and exports all cmdlets and variables, and a commented-out block in Modules/Private/2.ProcessingFunctions/Start-ARIExtraJobs.ps1:59-67 still shows the earlier download-and-execute design. The loader in the psm1 uses a lower-case folder name and backslashes, and on Linux a git checkout loads zero functions without any error - this was reproduced. F-10: the cache cleanup force-deletes everything under ReportCache in whatever directory the operator names, and the Excel cleanup stops every Excel process started with the automation switch, including ones the run did not start.

## Third-party assessments and external signals

No independent security assessment of ARI was found: no published audit, no penetration test report, no CVE that names the tool or its gallery package, and no advisory in the repository. The [repository's security advisories page](https://github.com/microsoft/ARI/security/advisories) lists none as of 29 November 2026. That is an absence of evidence, and it should not be read as assurance.

The distribution channel deserves more attention than the code. The [PowerShell Gallery package](https://www.powershellgallery.com/packages/AzureResourceInventory/) shows version 3.6.16 published on 23 November 2026, about 91,700 downloads in total, a single owner account and a personal copyright line, with seven dependencies and no version constraint on any of them. The source lives under the Microsoft organisation on GitHub, but the package that the self-update pulls is published from one individual's gallery account.

The gallery itself has a documented weakness in exactly this area. Aqua Security's research team reported in August 2023 that the PowerShell Gallery had no protection against look-alike package names, that the displayed author of a module could be made to resemble a trusted publisher, and that unlisted packages remained retrievable through the API ([Aqua Nautilus, PowerHell](https://www.aquasec.com/blog/powerhell-active-flaws-in-powershell-gallery-expose-users-to-attacks)). This is the background against which finding F-01 was rated high.

The one third-party code dependency outside the Az modules is ImportExcel, whose latest gallery release dates from October 2024 and which ships a bundled EPPlus.dll ([gallery listing](https://www.powershellgallery.com/packages/ImportExcel/3.0.0)). EPPlus 4.5.3.3 was the last release under the LGPL before the project moved to a commercial licence with version 5 ([NuGet, EPPlus 4.5.3.3](https://www.nuget.org/packages/EPPlus/4.5.3.3)). Which EPPlus build the current ImportExcel carries was not confirmed here and should be read from the DLL in an installed copy. An OpenSSF Scorecard result for the repository was not retrieved, so running Scorecard against the fork is an open item.

## What came back clean

The tool's claim to be read-only holds. Across all 152 PowerShell files the only Azure cmdlets called are Connect-AzAccount, Set-AzContext, Get-AzContext, Get-AzTenant, Get-AzSubscription, Get-AzAccessToken, Search-AzGraph, Get-AzMetric, Get-AzComputeResourceSku, Invoke-AzCostManagementQuery, the two local Az configuration cmdlets from finding F-05, and the storage upload of the finished report. The REST calls are GET requests plus one POST that asks Policy Insights for a summary. Nothing creates, changes or deletes an Azure resource.

The tool does not read secrets. There is no call that lists storage keys, reads Key Vault secrets or certificates, or pulls app settings or connection strings, and Logic App workflow definitions are excluded from the Resource Graph query.

No code is fetched and executed at run time. The only download-and-execute statement left in the repository is inside a comment block, and the remaining uses of ScriptBlock creation load the tool's own inventory modules from the local module folder. There is no telemetry and no call to any host other than Azure Resource Manager and the PowerShell Gallery.

No credential was found in the working tree or anywhere in the 592 commits of history, using patterns for cloud access keys, private keys, GitHub tokens, storage account keys and signed tokens. The four GitHub Actions used are pinned to full commit hashes, and each hash resolves to the release tag named in the comment beside it. Dependabot is configured for the workflows with a seven-day cooldown. The two Excel templates contain no macros, external links or embedded objects. The licence is MIT, and the security policy routes reports to the Microsoft Security Response Center.

## Limits of this review

This was a static review of one commit, and the tool was not run against a live tenant. Four gaps follow from that and should be closed before the first client engagement.

The gallery package was not compared with the source. Version 3.6.16 on the PowerShell Gallery should be downloaded without installing it and compared file by file with the 3.6.16 tag, because the gallery copy is what most users actually run. The dependencies were not audited either: ImportExcel, its bundled EPPlus library and the six Az modules were treated as given.

Two findings rest on behaviour that was reasoned from code and documentation and not demonstrated. The formula behaviour in F-02 should be confirmed with a tagged test resource and a real export, and the folder permissions in F-04 should be read from a host of the kind the team will use. The diagram code and most of the 86 inventory modules were covered by pattern search and sampling, not line by line, so a defect that needs full reading to see could remain there.

Finally, the review says nothing about the accuracy or completeness of the inventory itself. Whether the report shows every resource, and shows it correctly, is a separate question from whether the tool is safe to run.

## Status of the findings in the fork

All ten findings have been addressed in the fork as of version 3.6.16-luxoft1. "Tested" below means that the unit suite in tests/Invoke-ARITests.ps1 exercises the changed code. "Simulated run" means tests/Invoke-ARISimulatedRun.ps1, which runs the real Invoke-ARI with the real Az modules and ImportExcel against invented Resource Graph data, on Linux, Windows and macOS. Neither means the change has been seen working against a live tenant; the fork has not been run against one yet.

| ID | Status | Change | Evidence |
| --- | --- | --- | --- |
| F-01 | Fixed | The self-update block is removed from Invoke-ARI. Nothing in the module updates, installs or downloads code. New versions arrive through a merge and a release build. | Tested: every command in every module file is checked against a list of update, install and execute-from-text commands. |
| F-02 | Fixed | Every string cell is neutralised before an inventory module or an extra report writes it with Export-Excel. The Advisor column that ARI itself writes as a formula is exempt. A run with -SkipExcel writes no workbook at all. | Tested, and demonstrated in the simulated run: the upstream code wrote seven formula cells from tag values, the fork none. Not yet opened in Excel; a neutralised value shows a leading apostrophe. |
| F-03 | Fixed | -Secret takes a SecureString. A plain string is still accepted, with a warning that it has already been exposed. | Tested with stubbed Az cmdlets, both paths. |
| F-04 | Fixed, not yet checked on a real shared host | The default folder is AzureResourceInventory in the user profile on every platform. A default folder the run creates is restricted to the user, and on Windows also SYSTEM and Administrators. | Tested on Linux (mode 700) and on Windows in the CI job (inheritance off, three entries). Not yet read on a real shared host. |
| F-05 | Fixed | Both settings are changed with -Scope Process and restored in a finally block. | Tested with stubbed Az cmdlets and a sign-in that fails; also a static check that no Update-AzConfig call lacks the process scope. |
| F-06 | Fixed | The retirement lookup takes the Resource Manager URL from the Az context. A nextLink is followed only over HTTPS and only to the host the first request went to. | The host check is tested, including look-alike hosts. The context lookup needs a real Az session. |
| F-07 | Fixed | Resource group, tag key, tag value and management group are escaped as Kusto string literals before they enter query text. Control characters are refused. | Tested by capturing the queries Start-ARIGraphExtraction builds from injection attempts. |
| F-08 | Fixed, pipeline not yet run | The sample workflow passes inputs through environment variables and has a read-only token. The documentation and stale workflows run only in the upstream repository. The Azure Pipelines sample imports the fork from its checkout, installs pinned dependencies and no longer pastes parameters into script text. | The workflow files are checked by the test suite. The Azure Pipelines file has not been run. |
| F-09 | Fixed in part | The loader resolves the Modules folder on case-sensitive file systems. A unit suite with 47 tests, a simulated end-to-end run and a CI workflow on Linux, Windows and macOS exist. Dependencies are pinned in a lock file and the versions in use are recorded in each manifest. The manifest no longer exports wildcards. The dead download-and-execute block is deleted. A release build writes a hash for every file and can sign scripts and the release manifest. | Tested, except Authenticode signing and publishing. PSScriptAnalyzer runs on fork-owned files only; the upstream files have not been cleaned up. Releases are not yet signed, because no code-signing certificate has been assigned. |
| F-10 | Fixed, Excel part not yet verified | Cache cleanup removes only .json and .htmlextra files directly in the cache folder. Only Excel automation processes that were not running when the run started are stopped. | Cache cleanup is tested. The Excel process handling needs Windows with Excel. |

The five conditions for use in the verdict stand as follows. The self-update is gone and the fork runs from a checkout or a release build. The tool still needs an identity with read access only; a generated custom role narrower than Reader is in deploy/ari-inventory-reader.role.json and has yet to be compared with Reader on a real tenant. The default output folder is protected, and the HTML report can carry a classification label (-HtmlSensitivity); it prints none by default, so handling the output as confidential is up to the operator. Formulas are neutralised in the workbook and inert in the HTML report. The fork has its own CI with tests and with PSScriptAnalyzer on its own files; a secret scan in CI is not set up yet and should be enabled in the repository settings (GitHub secret scanning and push protection).

## Open items

These were open in the review and are still open.

The PowerShell Gallery package of upstream 3.6.16 has not been compared with the source at the 3.6.16 tag. This matters less for the fork, which no longer uses the gallery package, but it matters for anyone who used the upstream tool before.

The dependencies have not been audited. ImportExcel and the EPPlus library it carries are now optional and unused in a run with -SkipExcel. The six Az modules are pinned by version in dependencies.lock.psd1, as recorded from the gallery listing on 29 November 2026; they install and run together in the simulated run, and have not been run against a tenant.

F-02 has been demonstrated with the upstream code in the simulated run (seven formula cells from tag values, none with the fix) but not against a live tenant, and the workbook has not been opened in Excel. F-04 has not been checked on a real shared host.

An OpenSSF Scorecard run against the fork has not been done.

The findings have not been reported to the upstream project.

## Correction to the first issue of this review

The first issue of this document counted 87 inventory modules. There are 86; the 87th file in that folder is a module template. The figure of 87 Export-Excel calls was correct for the folder as a whole and is now worded that way. The correction was found by the fork's test suite, which loads every module.

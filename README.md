# Azure Resource Inventory - Luxoft fork

This repository is a fork of [microsoft/ARI](https://github.com/microsoft/ARI), the PowerShell module that reads an Azure estate through Azure Resource Graph and the Azure Resource Manager API and writes it out as an Excel workbook and a draw.io diagram. The fork was taken from upstream commit 9378d2c of 18 November 2026, module version 3.6.16, and identifies itself as 3.6.16-luxoft1. The upstream README is kept unchanged as [README.upstream.md](README.upstream.md); everything it says about scopes, parameters and the Excel report still applies unless this page says otherwise.

The fork exists for three reasons. The Excel report is hard to read and hard to hand to a client, so the fork adds a self-contained HTML report in the DXC Luxoft design. A security review done before forking found ten issues in the upstream code, and the fork fixes them. And an inventory that is going to be used as audit evidence needs a few things upstream does not have: a way to see what changed since the last run, findings tied to control frameworks, an honest account of what the run could not read, and a way to show later that a report is the one the run produced.

## Read this before you rely on it

The fork has not yet been run against a live Azure tenant. Everything short of that has been checked: a unit suite that runs the real code, and a simulated run in which the real `Invoke-ARI`, with the real Az modules and ImportExcel, works through an invented estate from sign-in check to manifest. Both run on Linux, Windows and macOS in CI. What that leaves open is set out under [What is tested and what is not](#what-is-tested-and-what-is-not). The short version: nothing here shows that the answers of a real tenant have the shape and the volume the code expects, so do one supervised run against a test subscription, with the Excel report and without it, before relying on the tool.

Every report this tool writes is a map of an estate: names, addresses, firewall settings, public endpoints. The fork is a public project; what it writes about a tenant is not public material and should be handled the way the owner of that tenant classifies it. The HTML report prints no classification of its own unless `-HtmlSensitivity` asks for one.

## Quick start

The fork is used from a checkout or from an internal release, never from the PowerShell Gallery. The gallery package with the same name is the upstream module and does not contain any of this.

```powershell
git clone https://github.com/laroy-sh/ari-luxoft.git
cd ari-luxoft

# Installs exactly the versions in dependencies.lock.psd1. Leave ImportExcel out if you only want the HTML report.
./tools/Install-ARIDependencies.ps1 -SkipOptional

Import-Module ./AzureResourceInventory.psd1

# HTML report, snapshot and manifest, no Excel workbook
Invoke-ARI -TenantID <tenant-id> -SkipExcel -Snapshot -SecurityCenter -IncludeTags

# The next run, compared with the first
Invoke-ARI -TenantID <tenant-id> -SkipExcel -CompareWith ~/AzureResourceInventory/AzureResourceInventory_Snapshot_<stamp>.json
```

### On a Mac

There are two ways to put the fork on a Mac, and both start the same guided run: it asks for the tenant and a few options, runs the inventory without the Excel workbook, compares with the last snapshot of that tenant if there is one, and opens the HTML report.

With Homebrew, which also installs PowerShell and involves no approval dialog:

```sh
brew tap laroy-sh/ari-luxoft https://github.com/laroy-sh/ari-luxoft
brew install ari-luxoft
ari-luxoft
```

Or as an app, ARI Luxoft, from a disk image: drag it to Applications and start it with a double-click. The app needs PowerShell 7 on the Mac, and because it is not signed with an Apple Developer ID, macOS asks for a one-time approval. [docs/luxoft/mac.md](docs/luxoft/mac.md) has the details for both.

### On Windows

There are three ways to put the fork on a Windows machine, and all start the same guided run.

With Scoop, which also installs PowerShell and involves no warning from Windows:

```powershell
scoop bucket add ari-luxoft https://github.com/laroy-sh/ari-luxoft
scoop install ari-luxoft
ari-luxoft
```

Or with an installer, which puts the fork under your user profile, without administrator rights, and adds an entry named ARI Luxoft to the Start menu; a zip with the same content can be unpacked anywhere instead. Both need PowerShell 7 on the machine. The installer is not signed, so Windows shows its SmartScreen warning for a downloaded copy. [docs/luxoft/windows.md](docs/luxoft/windows.md) has the details for all three.

To see what the report looks like without any Azure access, generate one from synthetic data. The generator uses the column definitions of the real inventory modules and the real checks file, so the layout is the one a real run produces.

```powershell
./tools/New-ARISampleReport.ps1 -OutDir ./sample
```

## What the fork changes

### A self-contained HTML report

`-HtmlReport` writes one HTML file next to the Excel workbook, and `-SkipExcel` writes it in place of the workbook. The file carries its data, style sheet, script, typeface and logo inside itself. It makes no network request when it is opened, so it can be mailed, archived or opened on an isolated machine and will look the same in five years.

The report opens on an overview: resources, subscriptions, regions, findings, collection gaps and Advisor recommendations as headline figures, then the drift since the last snapshot, the coverage of this run, the composition of the estate by category, type, region and subscription, and the findings grouped by check. From there every sheet of the Excel report is available as a table that can be filtered, sorted, restricted to flagged rows, and copied or downloaded as CSV. Selecting a row opens a panel with every field of that resource and, for a flagged value, the check that flagged it, its severity, the reason and the controls it relates to.

The report is built so that hostile content in the tenant stays content. Resource names, tags and descriptions are written into an inert data block with HTML-significant characters escaped, and the page puts them on screen as text only. A Content Security Policy in the file allows exactly one style sheet and one script, identified by their SHA-256 hashes, and nothing else: no remote origin, no inline handler, no evaluated string. An added or altered script in a copy of the file is refused by the browser. CSV export prefixes an apostrophe to any cell that a spreadsheet would read as a formula. The test suite feeds markup, script and formula payloads through a real inventory module and fails if any of them reaches the file unescaped.

The inventory modules are never executed a second time to build the report. The fork reads the cache files the processing stage already wrote and takes sheet names, column order and highlight rules from the module source as text.

### The design

The report follows the DXC Luxoft design system: the Canvas background, Midnight Blue for text and the header band, Melon and Royal as accents, GT Standard L Extended for display type and Inter for body text, the eyebrow with the melon rule, pill badges and buttons, and no icons. The logo in the header is the official DXC Luxoft lockup; the text of the report says Luxoft. `-HtmlSensitivity` prints an optional label top right and in the footer.

GT Standard L Extended is a licensed typeface and is not in this repository. If the OTF files are placed in `Modules/Private/3.ReportingFunctions/HtmlReport/fonts/` they are embedded in the report; without them the display type falls back to Inter, which is included under the SIL Open Font License. The file pattern is listed in `.gitignore` so the licensed files cannot be committed by accident, and the release script leaves them out unless told otherwise. More on the three design-system versions that were reviewed, and on a defect found in the supplied logo file, is in [docs/luxoft/design.md](docs/luxoft/design.md).

### Security fixes

All ten findings of the review are addressed. The review itself, with the status of each finding, is in [docs/luxoft/security-review.md](docs/luxoft/security-review.md), and [docs/luxoft/fixes.md](docs/luxoft/fixes.md) describes each change, why it was made that way and how it is tested.

| Finding | Severity | What the fork does |
| --- | --- | --- |
| F-01 Self-update from the PowerShell Gallery | High | Removed. The module never updates or installs anything. `-NoAutoUpdate` is still accepted and does nothing. |
| F-02 Formula injection into the Excel report | Medium | Every string cell is neutralised before a module writes it to the workbook. The one column ARI itself writes as a formula is exempt. |
| F-03 Secret as a plain string | Medium | `-Secret` takes a SecureString. A plain string still works and raises a warning. |
| F-04 Output folder readable by other users | Medium | The default folder is in the user profile on every platform and is closed to other users when the run creates it. |
| F-05 Sign-in settings left changed | Medium | The settings are changed for the process only and restored in a finally block. |
| F-06 Token sent to a fixed or unchecked host | Low | The endpoint comes from the Az context, and a pagination link is followed only to the expected host over HTTPS. |
| F-07 Resource Graph query built from raw input | Low | The four values placed into query text are escaped; control characters are refused. |
| F-08 Sample pipelines | Low | Inputs go through environment variables, tokens are read-only, the pipeline runs this checkout with pinned dependencies. |
| F-09 No tests, analysis, signing or pinning | Low | Unit suite and simulated end-to-end run, CI on Linux, Windows and macOS, lock file, release build with hashes and optional signing, loader fixed for Linux and macOS. |
| F-10 Deletes and stops things it does not own | Low | Only the tool's own cache files are removed, and only Excel processes that started during the run are stopped. |

Three of these change behaviour an existing user will notice. Reports no longer land in `C:\AzureResourceInventory` but in `AzureResourceInventory` under the user profile, unless `-ReportDir` says otherwise. A new upstream version no longer arrives by itself; it arrives when someone merges it here and builds a release. And ImportExcel is no longer a required module: a run that builds the workbook checks for it at the start and stops with a clear message if it is missing, and a run with `-SkipExcel` does not need it at all.

### Five additions

Each of these is described with examples in [docs/luxoft/features.md](docs/luxoft/features.md).

Drift between runs. `-Snapshot` writes the inventory, the findings and the collection gaps of a run as one JSON file. `-CompareWith <snapshot>` compares the current run with an earlier snapshot of the same tenant and reports resources added, removed and changed, with the field and the value before and after, and findings that are new or gone. The comparison appears as a panel on the overview and as a Changes sheet, and is also written as a JSON file. Counters and power states that move without anyone touching the configuration are ignored by default.

Checks mapped to controls. The highlight rules of the Excel report lived in 86 separate module files as cell-colouring instructions. The fork adds one declarative file, [checks.json](Modules/Private/5.LuxoftFunctions/Data/checks.json), with 34 checks. Each has an identifier, a severity, a one-line reason, and references to the Microsoft cloud security benchmark v2, to CIS Controls v8.1 through Microsoft's own mapping, and to the measures of NIS 2 Article 21(2). A different file can be supplied with `-ChecksFile`. The old highlight rules are still shown, as informational badges, wherever no check covers the same column.

A run without Excel. `-SkipExcel` leaves out the workbook and with it ImportExcel, its bundled EPPlus library, and the Excel automation the upstream tool uses for formatting. This is the recommended way to run the fork on a server or in a pipeline. It also takes the formula-injection finding off the table entirely, since no workbook is written.

Coverage. Upstream wrote a failed REST call or a failed query to the debug stream and carried on, so a report could be missing a subscription's worth of detail without saying so. The fork records every failed or partial read, every category whose processing raised errors, and everything left out by an option, and shows them on the overview and in a Collection gaps sheet. Resource Graph returns only what the identity can read and is silent about the rest, so the report says that too.

Evidence integrity. Every run writes a manifest listing each output file with its size and SHA-256 hash, together with the tenant, the scope, the account, the start and end time, the options used, the counts of resources, findings and gaps, and the versions of the modules that were loaded. `-ManifestCertificate` adds a detached signature. The fork also pins its dependencies in [dependencies.lock.psd1](dependencies.lock.psd1), builds releases with a hash for every file, and comes with a generator for a custom role that grants read on the providers the inventory uses and nothing else.

### New parameters of Invoke-ARI

| Parameter | Effect |
| --- | --- |
| `-HtmlReport` (alias `-Html`) | Also writes the HTML report. |
| `-HtmlSensitivity` | Optional label on the report: Public, Internal, Confidential or Restricted. Without it the report carries no label. |
| `-SkipExcel` (alias `-NoExcel`) | Does not build the workbook. Implies `-HtmlReport`. |
| `-Snapshot` | Writes the snapshot file. |
| `-CompareWith` (alias `-Baseline`) | Path of an earlier snapshot to compare with. Implies `-Snapshot`. |
| `-DriftIgnoreColumns` | Columns left out of the comparison, in place of the default list. |
| `-ChecksFile` | A checks file to use in place of the shipped one. |
| `-SkipManifest` | Does not write the manifest. |
| `-ManifestCertificate` | Certificate with a private key, used to sign the manifest. |

`-Secret` changed type, as described above. No upstream parameter was removed.

### Output files

A run with the report name `Inventory` writes these files into the report folder. The time stamp is the same on all files of one run.

| File | Written when |
| --- | --- |
| `Inventory_Report_<stamp>.xlsx` | Unless `-SkipExcel`. Unchanged from upstream apart from the neutralised cells. |
| `Inventory_Diagram_<stamp>.xml` | Unless `-SkipDiagram`. The draw.io diagram, unchanged from upstream. |
| `Inventory_Report_<stamp>.html` | With `-HtmlReport` or `-SkipExcel`. |
| `Inventory_Snapshot_<stamp>.json` | With `-Snapshot` or `-CompareWith`. |
| `Inventory_Drift_<stamp>.json` | With `-CompareWith`. |
| `Inventory_Manifest_<stamp>.json` | Unless `-SkipManifest`. |
| `Inventory_Manifest_<stamp>.json.p7s` | With `-ManifestCertificate`. |

When `-StorageAccount` and `-StorageContainer` are given, the HTML report, the snapshot, the drift file, the manifest and its signature are uploaded together with the upstream files.

## What is tested and what is not

There are three layers. The unit suite, [tests/Invoke-ARITests.ps1](tests/Invoke-ARITests.ps1), needs PowerShell 7.4 or later and nothing else and runs in about twenty seconds. The simulated run, [tests/Invoke-ARISimulatedRun.ps1](tests/Invoke-ARISimulatedRun.ps1), needs the dependency modules and runs `Invoke-ARI` itself. The CI workflow runs both on GitHub's hosted Linux, Windows and macOS runners with PowerShell 7.6, and both pass there; they were written and first run on 7.4. The third layer is four jobs of the same workflow that build and install the packaged forms on the systems they are for; they are described further down.

```powershell
./tests/Invoke-ARITests.ps1

./tools/Install-ARIDependencies.ps1
./tests/Invoke-ARISimulatedRun.ps1
```

The unit suite has 47 tests. They import the module through its own loader and call the real functions; where a code path calls an Azure cmdlet, the cmdlet is replaced by a stub that records what it was asked. The suite checks that no code path updates, installs or downloads and runs code; that formula text is neutralised and numbers are not; that injection attempts in a resource group name, a tag key and a tag value arrive in the Resource Graph query as escaped literals; that look-alike hosts and plain HTTP are refused for pagination links; that sign-in settings are scoped to the process and restored when sign-in fails; that a failed REST call, a failed query and a failed processing job each become a collection gap; that all 86 inventory modules yield a sheet name and columns; that every check points at a sheet and a column that exist; that the real Storage Accounts module, fed five accounts with hostile tag values, produces the expected findings per resource and an HTML file in which the Content Security Policy hashes match the script and style sheet actually present; that drift reports the right additions, removals, changes and findings, refuses a baseline from another tenant and honours ignored columns; that the manifest detects a changed file, a missing file and a path that tries to leave its folder, and that its signature fails when someone rewrites both a report and the manifest; that the default folder is in the profile and has mode 700 on Linux; that cache cleanup leaves foreign files alone; that the role definition contains read actions only; that workflows pin their actions and take inputs through the environment; that the sample generator and the release build produce output that verifies; that the guided run refuses bad input before it installs or asks anything and takes no secret; that the Mac app bundle and the Windows folder are complete, carry the version of the module and leave out the licensed typeface; that the Windows command files download nothing, and that the installer script names only files that exist and asks for no administrator rights by default; and that the Homebrew formula and the Scoop manifest each name one full commit hash and the version of the module.

Four deliberate regressions were introduced one at a time to confirm the suite notices them: removing the Kusto escaping, removing the process scope from one sign-in setting, removing the HTML escaping of the data block, and making the cache cleanup recursive. Each made the relevant tests fail. The HTML report was also opened in headless Chrome: no console errors, no network requests, hostile values shown as text, and an inline script added to a copy of the file blocked by the file's own policy.

The simulated run replaces only the cmdlets that would leave the machine: the Az context, the subscription list, the token and `Search-AzGraph`, which returns one subscription, one resource group and five storage accounts whose tags carry markup, script and formula payloads. Everything else is the real thing: the module imported through its manifest with Az.Accounts 5.5.5 and the other pinned versions, the processing jobs, ImportExcel 7.8.10 building the workbook, the diagram job, and the fork's own outputs. It makes three runs, the second with `-SkipExcel` on a changed estate compared with the first snapshot and the third as the guided run started from inside a freshly built Mac app bundle, and checks 30 things, among them that the workbook contains no formula cell, that the findings are the expected seventeen, that the REST reads that could not start appear as collection gaps, that the manifests verify, that drift reports exactly the one added, one removed and one changed account, and that the guided run finds the newest snapshot of the same tenant and compares with it.

The packaged forms are tested where they run, by jobs of the CI workflow that pass on the main branch. On a macOS runner one job builds the app and its disk image, checks the property list with `plutil`, verifies and mounts the image, runs the launcher from the mounted image in its dry-run mode and asks the guided run inside it for its version; a second job taps the Homebrew formula, installs it, which fetches the commit the formula names and brings PowerShell as a dependency, and runs the formula's own test. On a Windows runner one job compiles the installer with Inno Setup, installs a copy marked as downloaded without questions for the current user into a folder with a space in its name, checks the installed files, the entry in the list of installed programs, the Start menu entry and that no installed file carries the download mark, starts the installed launcher under the RemoteSigned execution policy, uninstalls and checks that nothing is left; a second job installs Scoop, adds the checkout as a bucket, lets Scoop download the archive the manifest names and compare its hash, runs the command from PowerShell and from the command prompt, and uninstalls. These jobs start nothing through the graphical shell, which is why the items about a person at a Mac or a Windows machine remain in the list below. [docs/luxoft/mac.md](docs/luxoft/mac.md) and [docs/luxoft/windows.md](docs/luxoft/windows.md) have the detail.

The same simulation was run once against the unmodified upstream code at commit 9378d2c, with only the loader repaired so that it starts on Linux. Its workbook contained seven live formula cells that came from tag values, including a HYPERLINK. That is review finding F-02 demonstrated through the whole pipeline, and the fork's workbook from the same data contains none.

The following has not been exercised and should be treated as unverified until someone does.

A run against a real tenant. The simulated estate has one resource type and a few rows. It does not show that real Resource Graph and REST answers have the shape the 86 inventory modules expect, that the REST reads succeed with a real token, or how the tool behaves with tens of thousands of resources. The largest report rendered so far is synthetic: 24,358 rows across 61 sheets in a 10.5 MB file, which opens in about half a second in headless Chrome.

The Excel workbook as a person sees it. That no formula is written is verified. A neutralised value is stored with a leading apostrophe, which Excel will show in the cell; nobody has opened the workbook in Excel yet. On Linux and macOS, and on Windows without Excel, upstream's formatting step reports errors about pivot tables and the Excel automation object; the unmodified upstream code does the same in the same simulation, and the workbook is still written.

The Mac app as a person meets it. Nobody has started it with a double-click, seen the approval macOS asks for with this particular bundle, or answered the questions of the guided run at the keyboard with a real sign-in.

The Windows installer as a person meets it. The CI workflow compiles it, installs it without questions for one user, starts the installed launcher and uninstalls. Nobody has clicked through its pages, seen the SmartScreen warning for it, or installed it for all users.

Windows specifics. The access control list on the default folder is checked by the Windows job of the CI workflow and passes there, on a hosted runner; it has not been read on a real jump host, so check the folder permissions on one of yours. The handling of Excel processes needs Windows with Excel installed and has not been run at all.

Authenticode signing and publishing to an internal repository, which need a certificate and a repository. The Azure Pipelines sample was rewritten and has not been run in Azure Pipelines. `tools/Install-ARIDependencies.ps1` has been run, on all three systems, against the PowerShell Gallery.

The custom role. It is derived from the source code by listing the resource providers the modules refer to. A missing permission does not raise an error in Resource Graph; it shows up as missing rows. Compare one run under the custom role with one under Reader before using it.

The mapping of checks to controls. The control identifiers, their names and the CIS numbers are taken from Microsoft's published tables. Which check belongs under which control is the maintainer's judgement, and the file says so. A finding is a prompt to look at a configuration value, not a compliance verdict.

## Repository layout

Fork-owned code is kept apart from upstream code wherever that was possible, to keep merges from upstream small.

| Path | Content |
| --- | --- |
| `Modules/Private/5.LuxoftFunctions/` | Checks, snapshot and drift, coverage, manifest, dependency state, input protection, and the function that produces the fork's outputs. |
| `Modules/Private/5.LuxoftFunctions/Data/checks.json` | The checks and the control catalogue. |
| `Modules/Private/3.ReportingFunctions/Export-ARIHtmlReport.ps1` | Reads the cache and writes the HTML file. |
| `Modules/Private/3.ReportingFunctions/HtmlReport/` | The report template, the logos and the Inter typeface. |
| `dependencies.lock.psd1` | Pinned dependency versions. |
| `deploy/ari-inventory-reader.role.json` | The generated custom role. |
| `tools/` | Dependency installer, role generator, sample generator, release build and release check, Mac app build, Windows package build. |
| `app/` | The guided run; the launcher, property list and icon of the Mac app; the command files, icon and installer script for Windows. |
| `Formula/` | The Homebrew formula. |
| `bucket/` | The Scoop manifest. |
| `tests/` | The test suite, the simulated run, the tests of the Windows installer and of the Scoop manifest, and the lint script. |
| `docs/luxoft/` | Security review, fixes, features, release procedure, design notes, and the pages for the Mac and for Windows. |
| `.github/workflows/luxoft-ci.yml` | CI for the fork. |

Twenty-nine upstream files were changed. In each, the changed lines carry a comment that begins with "Luxoft fork", with the finding number where there is one, so `git grep "Luxoft fork"` lists every place the fork departs from upstream.

## Keeping up with upstream

```powershell
git remote add upstream https://github.com/microsoft/ARI.git
git fetch upstream
git merge upstream/main
./tests/Invoke-ARITests.ps1
```

A merge is the moment to re-read what upstream changed, because upstream changes are no longer pulled in at run time. The tests will catch a module that no longer yields columns, a check that points at a renamed column, a reappearing update call and a new unscoped sign-in setting. The release procedure, including signing and an internal repository, is in [docs/luxoft/release.md](docs/luxoft/release.md).

## Reporting the findings upstream

The findings in the review apply to the upstream project as well, and at the time of writing none has been reported there. Upstream's [security policy](SECURITY.md) asks for vulnerabilities to be reported privately to the Microsoft Security Response Center and not through public issues. F-01 and F-02 are the two that warrant a report. This repository is a public fork and the review document in it describes both in detail, so that report should be made without delay.

## Licence and attribution

The upstream project is published under the MIT licence, copyright of its authors, and the fork keeps that licence and notice ([LICENSE](LICENSE)). The Inter typeface is included under the SIL Open Font License; the licence text is next to the font file. The report carries the DXC Luxoft logo and follows the DXC Luxoft design system because the maintainer uses the tool in his work at Luxoft; the logo belongs to its owner and is not covered by the licence of this repository.

This is a personal fork maintained by Laroy Shtotland. It is not a Microsoft product and is not endorsed by Microsoft, and it is not an official product of Luxoft.

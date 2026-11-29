# What the Luxoft fork adds

This document describes the HTML report and the five additions of the fork, with the commands to use them and the limits of each. The security fixes are described in [fixes.md](fixes.md).

Everything here is produced from the cache files the upstream processing stage writes. None of it makes an additional call to Azure, and none of it executes an inventory module a second time.

## The HTML report

```powershell
# Next to the Excel workbook
Invoke-ARI -TenantID <tenant-id> -HtmlReport

# In place of the Excel workbook
Invoke-ARI -TenantID <tenant-id> -SkipExcel

# With a classification label
Invoke-ARI -TenantID <tenant-id> -SkipExcel -HtmlSensitivity 'Confidential'
```

The report is one file. It needs no web server and no network: open it from disk, from a share or from a mail attachment. It contains one sheet for every inventory module that returned rows, with the same name and the same columns in the same order as the Excel report, plus the governance datasets (Advisor, Defender for Cloud, Policy, Subscriptions, Quota usage) when the run collected them, plus up to three sheets the fork derives: Findings, Collection gaps and Changes.

On each sheet the filter box narrows all sheets at once, column headers sort, "Flagged only" keeps the rows with a finding, and the two CSV buttons copy or download what is currently shown. Selecting a row opens a panel with every field of the resource. Sheets and the overview have their own address in the URL fragment, so a link such as `Inventory_Report_....html#storage-accounts` opens on that sheet.

By default the report prints no classification label. `-HtmlSensitivity` adds one, top right and in the footer: Public, Internal, Confidential or Restricted. An inventory is reconnaissance-grade material whatever the label says, so handle the file the way the owner of the tenant classifies it.

Size is governed by the number of rows. A synthetic report with 24,358 rows across 61 sheets is 10.5 MB and opens in about half a second in headless Chrome. An estate ten times that size has not been tried.

## 1. Drift between runs

```powershell
# First run: keep a snapshot
Invoke-ARI -TenantID <tenant-id> -SkipExcel -Snapshot

# Later run: compare with it. A new snapshot is written as well, ready for the next comparison.
Invoke-ARI -TenantID <tenant-id> -SkipExcel -CompareWith ./Inventory_Snapshot_2026-11-01_09_30.json

# Compare two snapshots after the fact, without a run
Compare-ARISnapshot -Baseline ./Inventory_Snapshot_2026-11-01_09_30.json -Current ./Inventory_Snapshot_2026-11-29_09_30.json
```

A snapshot is a JSON file with the inventory and governance sheets of a run, its findings and its collection gaps, the tenant, the scope and the module version. It holds the same data as the report and deserves the same handling.

The comparison matches resources by their Azure resource ID within each sheet. It reports a resource as added or removed, or as changed with one line per field that differs, giving the value before and after. A resource that takes several rows in a sheet, which is the case for every resource with more than one tag when `-IncludeTags` is used and for anything with several rules or addresses, has no stable row order; for those, each field is compared as the set of values it takes across the rows of that resource. Findings are compared separately: a finding is new when the same check on the same resource and column was not in the baseline, and gone when it no longer is in the current run.

Columns that move without anyone changing the configuration are left out by default: Resource U, Used Capacity (GB), Consumed IPs, Available IPs, Remaining Quota, Remaining Quota (vCPUs), Power State, Cluster Power State and Node Pool Power State. `-DriftIgnoreColumns` replaces that list with your own.

A baseline from a different tenant is refused, since every resource would show as removed and added. A baseline taken with a different scope is accepted, and the report says that the scopes differ; resources outside the smaller scope will then show as added or removed, which is correct but may not be what you meant. Only columns that exist in both snapshots are compared, so a column added by a later version of the tool is not reported as a change. Sheets without an ID column cannot be matched and are listed as not compared.

A resource that disappears from the inventory has not necessarily been deleted. It may have moved out of the scope, or the identity may have lost read access to it. Read the Collection gaps sheet together with the Changes sheet.

## 2. Checks mapped to control frameworks

The checks live in one file, `Modules/Private/5.LuxoftFunctions/Data/checks.json`. Each check names a sheet, a column, a comparison and a value. A row that matches becomes a finding.

```json
{
  "id": "ARI-STG-002",
  "sheet": "Storage Accounts",
  "column": "Allow Blob Anonymous Access",
  "op": "eq",
  "value": "true",
  "severity": "high",
  "title": "Storage account allows anonymous blob access",
  "why": "Any container can be made publicly readable without authentication.",
  "mcsb": ["NS-2"],
  "nis2": ["i"]
}
```

The comparisons are `eq`, `ne`, `in`, `contains`, `gt`, `lt` and `notempty`. Text comparisons ignore letter case, the numeric ones ignore cells that are not numbers, and none of them matches an empty cell except `ne`. The severities are high, medium, low and info.

The shipped file has 34 checks, six high, twenty-one medium and seven low, across sixteen resource types: storage accounts, key vaults, SQL servers and managed instances, PostgreSQL and MySQL flexible servers, Redis, Cosmos DB, AKS, App Services, virtual machines, virtual networks, network security groups, Event Hubs, Databricks and disks. They cover the settings an architect looks at first: transport encryption and TLS version, public network access, anonymous and shared-key access, local and password authentication, soft delete, RBAC, missing network security groups and flow logs, and backup redundancy.

Each check refers to one or more controls of the Microsoft cloud security benchmark v2 and, where it fits, to a measure of Article 21(2) of the NIS 2 directive. The benchmark control brings the CIS Controls v8.1 safeguards that Microsoft's own mapping table lists for it. The report shows these references next to each check and in the row panel.

Be clear about what this is. The control identifiers, their names and the CIS numbers were copied from Microsoft's documentation and can be checked against it. The decision that a given check belongs under a given control or NIS 2 measure is the maintainer's judgement, and the file says so in its header. The benchmark v2 was in preview when the file was written. A finding says that a configuration value is one that usually deserves a second look. It is not a statement that a control is met or failed, and a report without findings is not evidence of compliance: 34 checks look at 34 settings.

To use your own checks, copy the file, edit it and pass it with `-ChecksFile`. The file is validated before sign-in, so a malformed file stops the run at the start and not after an hour of extraction. A check whose sheet has no rows in a run is simply not evaluated. A check whose column does not exist in its sheet, which is what happens when upstream renames a column, is reported as a collection gap, and the test suite fails on it for the shipped file.

A finding is counted once per resource, not once per row, so an account with ten tags and one weak setting is one finding.

The highlight rules of the Excel report have not been thrown away. Where no check covers the same column, the old rule still marks the cell, as a grey informational badge. The overview states how many such rules matched.

## 3. A run without Excel

```powershell
Invoke-ARI -TenantID <tenant-id> -SkipExcel
```

`-SkipExcel` leaves out the workbook and writes the HTML report in its place. Such a run does not load ImportExcel, does not load the EPPlus library ImportExcel carries, and does not start Excel for formatting, which the upstream tool does on Windows when Excel is installed. The check for ImportExcel at the start of the run is skipped, and `tools/Install-ARIDependencies.ps1 -SkipOptional` leaves the module out.

This is the mode to use on servers, in containers and in pipelines. It also removes the formula-injection finding from consideration, because no workbook is written.

The diagram is independent of this switch and is controlled, as before, by `-SkipDiagram`.

## 4. Coverage

An inventory is only as good as what the identity could read, and the upstream tool did not say what it had failed to read. The fork collects that during the run and reports it.

Four kinds of entry are recorded. Failed: a REST call, a Resource Graph query or a processing job did not succeed, so something is missing. Partial: a read succeeded in part, for example two of three policy calls for a subscription, a pagination that stopped early, or a processing job that returned rows but raised errors. Skipped by option: something left out because of a switch, such as `-SkipAdvisory`, `-SkipPolicy`, `-SkipVMDetails` or `-SkipAPIs`. Not requested: something the tool reads only when asked, such as tags, costs and Defender for Cloud assessments.

The overview shows the four counts, and the Collection gaps sheet lists each entry with the area, the subscription or resource concerned, and the error text. The headline figure counts failed and partial entries only. The same entries go into the snapshot and their count into the manifest.

One limit cannot be engineered away. Resource Graph returns the resources the identity is allowed to read and says nothing about the others. A subscription the identity cannot see does not produce an error; it is simply absent. The report states this on the coverage panel. The way to be sure of the scope is to compare the subscription count in the report with the count you expect.

## 5. Evidence integrity

### The manifest

Every run writes `<ReportName>_Manifest_<stamp>.json` unless `-SkipManifest` is given. It lists each output file of the run with its size and SHA-256 hash, and records the tool version, tenant, scope, account, Azure environment, platform, start and end time, the names of the options that were used (never the secret or the certificate), the number of resources, findings and collection gaps, and the versions of the dependency modules that were loaded next to the versions the lock file pins.

```powershell
# After the run, or a year later
Test-ARIEvidenceManifest -Path ./Inventory_Manifest_2026-11-29_09_30.json
```

The check recomputes each hash and reports every file as ok, missing or changed. It looks for files next to the manifest and by plain file name only; an entry that tries to point elsewhere is refused.

A hash shows that a file has not changed since the manifest was written. On its own it does not show who wrote the manifest: anyone able to alter a report can also recompute the hash. For that, sign it.

```powershell
$Certificate = Get-Item Cert:\CurrentUser\My\<thumbprint>
Invoke-ARI -TenantID <tenant-id> -SkipExcel -ManifestCertificate $Certificate

Test-ARIEvidenceManifest -Path ./Inventory_Manifest_2026-11-29_09_30.json -RequireSignature -TrustedThumbprint <thumbprint>
```

The signature is a detached CMS signature in a `.p7s` file next to the manifest, with the signer certificate and the signing time included. `Test-ARIEvidenceManifest` verifies that the signature matches the manifest and, with `-TrustedThumbprint`, that the signer is one you named. It does not evaluate the certificate chain or revocation; without a pinned thumbprint it reports who signed and leaves the judgement to you. The signing time is the clock of the machine that signed, not a trusted timestamp. If the evidence has to stand up to a dispute about when it was produced, store the manifest in a system that records that independently, such as an immutable blob container or a ticket.

### Pinned dependencies

`dependencies.lock.psd1` records one exact version for each of the six Az modules and for ImportExcel. `tools/Install-ARIDependencies.ps1` installs exactly those versions, from the PowerShell Gallery or from the repository given with `-Repository`. `Invoke-ARI` warns at the start when a loaded module differs from the lock file, and the manifest records what was actually loaded, so a report can be traced to the code that produced it.

The versions were recorded from the gallery on 29 November 2026. They install together and run together in the simulated run on Linux, Windows and macOS; they have not been run against a tenant. After the first successful supervised run, commit the versions that run used.

### Releases

`tools/New-ARIRelease.ps1` builds a release from a commit and `tools/Test-ARIRelease.ps1` verifies an installed copy against it. See [release.md](release.md).

### A role narrower than Reader

The built-in Reader role grants read on every resource provider, including ones the inventory never touches and ones that do not exist yet. `deploy/ari-inventory-reader.role.json` is a custom role definition with 93 read actions: read on each of the resource providers the inventory modules, the diagram code and the extraction functions refer to, and a short list of specific read actions for subscriptions, resource groups, management groups, policy, cost queries and metrics. It contains no write, delete or action permission and no data-plane permission, and it does not grant read on role assignments.

```powershell
# Regenerate after a merge from upstream, with your own scope
./tools/New-ARIRoleDefinition.ps1 -AssignableScope /providers/Microsoft.Management/managementGroups/<group>

New-AzRoleDefinition -InputFile ./deploy/ari-inventory-reader.role.json
```

The role is derived from the source code, not from observed API calls, and it has not been tried against a tenant. Because a missing read permission produces missing rows and no error, the only reliable test is to run the inventory once under Reader and once under this role against the same scope and compare the two snapshots with `Compare-ARISnapshot`. Do that before using the role for anything that matters. Creating the role is a change to the tenant and needs the usual approval; the tool itself never creates or assigns roles.

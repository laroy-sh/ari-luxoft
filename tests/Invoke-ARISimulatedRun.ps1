<#
.Synopsis
Runs Invoke-ARI end to end against a simulated tenant and checks what it writes.

.DESCRIPTION
Everything is real except Azure: the module is imported through its manifest with the real Az modules, the
processing jobs run the real inventory modules, ImportExcel builds the real workbook, and the HTML report,
snapshot, drift file and manifest are written by the same code a real run uses. Only the cmdlets that would leave
the machine are replaced, in this session, by functions that return invented data: one subscription, one resource
group and a handful of storage accounts whose tags carry markup, script and spreadsheet-formula payloads. No token
is issued, so the REST reads cannot start and must show up as collection gaps.

Three runs are made. The first builds the workbook, the HTML report, a snapshot and the diagram. The second runs
with -SkipExcel on a changed estate and compares itself with the first snapshot. The third builds the Mac app
bundle and starts the guided run from inside it, without questions, the way the app and the ari-luxoft command do.

Needs the dependency modules: ./tools/Install-ARIDependencies.ps1. It makes no network request and needs no
Azure account. It does not replace a run against a real tenant: the invented estate has one resource type, and
nothing here shows that real Azure answers have the shape the inventory modules expect.

Exit code 0 when every check passes, 1 when one fails, 2 when a dependency module is missing.

.EXAMPLE
pwsh ./tests/Invoke-ARISimulatedRun.ps1
#>
[CmdletBinding()]
param(
    [string]$OutDir = (Join-Path ([System.IO.Path]::GetTempPath()) ('ari-sim-' + [guid]::NewGuid().ToString('N'))),
    # Keeps the output folder and prints its path.
    [switch]$KeepOutput
)

$RepoRoot = Split-Path $PSScriptRoot -Parent
$Lock = Import-PowerShellDataFile -LiteralPath (Join-Path $RepoRoot 'dependencies.lock.psd1')
$Missing = @($Lock.Modules | Where-Object { -not (Get-Module -ListAvailable -Name $_.Name) } | ForEach-Object { $_.Name })
if ($Missing) { Write-Warning ('Not installed: ' + ($Missing -join ', ') + '. Run ./tools/Install-ARIDependencies.ps1 first.'); exit 2 }

# The upstream reporting code writes non-terminating errors on a host without Excel. A session that stops on
# every error (the pwsh step of GitHub Actions) would end the run there, so the preference is set for this script.
$Global:ErrorActionPreference = 'Continue'
$ProgressPreference = 'SilentlyContinue'

$Global:SimSubscription = '00000000-0000-4000-8000-000000000001'
$Global:SimTenant = '11111111-1111-4111-8111-111111111111'
$Global:SimPayloads = '</script><script>window.__ari_pwned=1</script>', '<img src=x onerror="window.__ari_pwned=2">', '=HYPERLINK("http://example.invalid/?"&A1,"click")', '"><svg onload=window.__ari_pwned=3>', '=1+1'
$Global:SimSecondRun = $false
$Global:SimQueries = [System.Collections.Generic.List[string]]::new()

function Global:Get-AzContext {
    [PSCustomObject]@{
        Tenant = [PSCustomObject]@{ Id = $Global:SimTenant }; Account = [PSCustomObject]@{ Id = 'sim-reader@example.invalid' }
        Environment = [PSCustomObject]@{ ResourceManagerUrl = 'https://management.azure.com/' }
        Subscription = [PSCustomObject]@{ Id = $Global:SimSubscription; Name = 'sim-sub' }
    }
}
function Global:Set-AzContext { param($Tenant, $Subscription, $SubscriptionName, $DefaultProfile) }
function Global:Get-AzSubscription { param($TenantId, $SubscriptionId) [PSCustomObject]@{ Id = $Global:SimSubscription; Name = 'sim-sub'; State = 'Enabled'; TenantId = $Global:SimTenant } }
function Global:Connect-AzAccount { throw 'simulation: Connect-AzAccount must not be reached' }
function Global:Get-AzAccessToken { throw 'simulation: no token is issued, so REST reads cannot start' }
function Global:Get-AzComputeResourceSku { @() }
function Global:Search-AzGraph {
    # The real cmdlet returns one response object that enumerates its rows and has a SkipToken property.
    param($Query, $First, $Subscription, $SkipToken)
    $Global:SimQueries.Add([string]$Query)
    $Sub = $Global:SimSubscription; $Tenant = $Global:SimTenant
    $Rows = @()
    if ($Query -match '^resourcecontainers') {
        $Rows = @(
            [PSCustomObject]@{ id = "/subscriptions/$Sub"; name = 'sim-sub'; type = 'microsoft.resources/subscriptions'; tenantId = $Tenant; subscriptionId = $Sub; properties = [PSCustomObject]@{ state = 'Enabled' }; tags = $null }
            [PSCustomObject]@{ id = "/subscriptions/$Sub/resourceGroups/rg-sim"; name = 'rg-sim'; type = 'microsoft.resources/subscriptions/resourcegroups'; tenantId = $Tenant; subscriptionId = $Sub; location = 'westeurope'; resourceGroup = 'rg-sim'; properties = [PSCustomObject]@{ provisioningState = 'Succeeded' }; tags = $null }
        )
    }
    elseif ($Query -match '^resources ') {
        # Second run: account 0 is gone, account 1 is fixed, account 5 is new.
        $Count = if ($Global:SimSecondRun) { 6 } else { 5 }
        $Rows = @(for ($i = 0; $i -lt $Count; $i++) {
            if ($Global:SimSecondRun -and $i -eq 0) { continue }
            $Fixed = ($Global:SimSecondRun -and $i -eq 1)
            [PSCustomObject]@{
                id = "/subscriptions/$Sub/resourceGroups/rg-sim/providers/Microsoft.Storage/storageAccounts/stsim$i"
                name = "stsim$i"; type = 'microsoft.storage/storageaccounts'; kind = 'StorageV2'; location = 'westeurope'; tenantId = $Tenant
                resourceGroup = 'rg-sim'; subscriptionId = $Sub; zones = $null; managedBy = $null; plan = $null; identity = $null; extendedLocation = $null
                sku = [PSCustomObject]@{ name = 'Standard_LRS'; tier = 'Standard' }
                tags = [PSCustomObject]@{ owner = $Global:SimPayloads[$i % $Global:SimPayloads.Count]; costcenter = '=1+1' }
                properties = [PSCustomObject]@{
                    creationTime = '2026-01-15T10:00:00Z'; minimumTlsVersion = $(if (($i % 2) -and -not $Fixed) { 'TLS1_0' } else { 'TLS1_2' })
                    supportsHttpsTrafficOnly = ([bool]($i % 2) -or $Fixed); allowBlobPublicAccess = ([bool]($i % 2) -and -not $Fixed); allowSharedKeyAccess = $true
                    accessTier = 'Hot'; publicNetworkAccess = 'Enabled'; primaryLocation = 'westeurope'; statusOfPrimary = 'available'
                    networkAcls = [PSCustomObject]@{ defaultAction = 'Allow'; bypass = 'AzureServices'; ipRules = @(); virtualNetworkRules = @() }
                    encryption = [PSCustomObject]@{ requireInfrastructureEncryption = $false }
                }
            }
        })
    }
    $Response = [System.Collections.Generic.List[object]]::new()
    foreach ($Row in $Rows) { $Response.Add($Row) }
    Add-Member -InputObject $Response -NotePropertyName SkipToken -NotePropertyValue $null
    return , $Response
}

$Script:Failures = [System.Collections.Generic.List[string]]::new()
function Confirm-That {
    param($Condition, [string]$What)
    if ($Condition) { Write-Host ('  ok    ' + $What) } else { $Script:Failures.Add($What); Write-Host ('  FAIL  ' + $What) -ForegroundColor Red }
}
function Get-WorkbookFormulas {
    # Every formula stored in any sheet of the workbook, read from the file itself.
    param([string]$Path)
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $Zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
    try {
        foreach ($Entry in $Zip.Entries | Where-Object { $_.FullName -like 'xl/worksheets/sheet*.xml' }) {
            $Reader = [System.IO.StreamReader]::new($Entry.Open())
            try { [regex]::Matches($Reader.ReadToEnd(), '<f[ >].*?</f>|<f>.*?</f>') | ForEach-Object { $_.Value } } finally { $Reader.Dispose() }
        }
    }
    finally { $Zip.Dispose() }
}

New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
$Module = Import-Module (Join-Path $RepoRoot 'AzureResourceInventory.psd1') -Force -PassThru
Write-Host ('PowerShell ' + $PSVersionTable.PSVersion + ' on ' + $PSVersionTable.OS)
Write-Host ('Modules: ' + ((Get-Module Az.Accounts, Az.ResourceGraph, ImportExcel | ForEach-Object { $_.Name + ' ' + $_.Version }) -join ', '))
Write-Host ''
Write-Host 'First run: workbook, HTML report, snapshot, diagram'
$Timer = [System.Diagnostics.Stopwatch]::StartNew()
Invoke-ARI -TenantID $Global:SimTenant -ReportDir $OutDir -ReportName Sim -IncludeTags -HtmlReport -Snapshot -HtmlSensitivity Internal *> (Join-Path $OutDir 'run1.log')
$FirstSeconds = $Timer.Elapsed.TotalSeconds

$Workbook = Get-ChildItem $OutDir -Filter 'Sim_Report_*.xlsx' | Select-Object -First 1
$Html = Get-ChildItem $OutDir -Filter 'Sim_Report_*.html' | Select-Object -First 1
$Snapshot = Get-ChildItem $OutDir -Filter 'Sim_Snapshot_*.json' | Select-Object -First 1
$ManifestFile = Get-ChildItem $OutDir -Filter 'Sim_Manifest_*.json' | Select-Object -First 1
$Diagram = Get-ChildItem $OutDir -Filter 'Sim_Diagram_*.xml' | Select-Object -First 1
Confirm-That ($Workbook -and $Workbook.Length -gt 10000) 'the Excel workbook was written'
Confirm-That ($Html -and $Html.Length -gt 100000) 'the HTML report was written'
Confirm-That ($Snapshot) 'the snapshot was written'
Confirm-That ($ManifestFile) 'the manifest was written'
Confirm-That ($Diagram) 'the diagram was written'
Confirm-That (@(Get-ChildItem (Join-Path $OutDir 'ReportCache') -File -ErrorAction SilentlyContinue).Count -eq 0) 'the cache was cleared at the end of the run'
Confirm-That (@($Global:SimQueries | Where-Object { $_ -match '^resources ' }).Count -ge 1 -and @($Global:SimQueries | Where-Object { $_ -match 'resourcecontainers' }).Count -ge 1) 'the run asked Resource Graph for resources and containers'
if ($Workbook) {
    $Formulas = @(Get-WorkbookFormulas -Path $Workbook.FullName)
    Confirm-That ($Formulas.Count -eq 0) ('no tag value became a formula in the workbook (found ' + $Formulas.Count + ')')
}
if ($Snapshot) {
    $First = [System.IO.File]::ReadAllText($Snapshot.FullName) | ConvertFrom-Json
    $ByCheck = @{}; foreach ($Finding in $First.findings) { $ByCheck[$Finding.check] = 1 + [int]$ByCheck[$Finding.check] }
    Confirm-That (@($First.findings).Count -eq 17 -and $ByCheck['ARI-STG-001'] -eq 3 -and $ByCheck['ARI-STG-002'] -eq 2 -and $ByCheck['ARI-STG-003'] -eq 2 -and $ByCheck['ARI-STG-004'] -eq 5 -and $ByCheck['ARI-STG-005'] -eq 5) ('17 findings, counted per storage account (found ' + @($First.findings).Count + ')')
    Confirm-That (@($First.coverage | Where-Object { $_.Status -eq 'Failed' }).Count -ge 3) 'REST reads that could not start are recorded as collection gaps'
    Confirm-That (@($First.coverage | Where-Object { $_.Status -eq 'Not requested' -and $_.Area -eq 'Costs' }).Count -eq 1) 'what was not asked for is recorded too'
}
if ($Html) {
    $Text = [System.IO.File]::ReadAllText($Html.FullName)
    $Data = [regex]::Match($Text, '(?s)<script id="ari-data" type="application/json">(.*?)</script>').Groups[1].Value
    Confirm-That ($Data.Length -gt 1000 -and $Data -notmatch '[<>]') 'hostile tag values are escaped in the HTML report'
    Confirm-That ($Data.Contains('"sensitivity":"Internal"')) 'the label asked for is in the report'
    Confirm-That ($Data.Contains('1 subscription"') -or $Data.Contains('1 subscription,')) 'the scope is described'
}
if ($ManifestFile) {
    $Check = Test-ARIEvidenceManifest -Path $ManifestFile.FullName
    Confirm-That ($Check.Passed -and @($Check.Files).Count -eq 4) 'the manifest lists workbook, report, diagram and snapshot, and verifies'
    $Run = ([System.IO.File]::ReadAllText($ManifestFile.FullName) | ConvertFrom-Json).run
    Confirm-That ($Run.tenantId -eq $Global:SimTenant -and $Run.runBy -eq 'sim-reader@example.invalid' -and $Run.findings -eq 17) 'the manifest records tenant, account and findings'
    Confirm-That (@($Run.options) -notcontains 'Secret' -and @($Run.modules).Count -ge 6) 'the manifest records options and module versions'
}

Write-Host ''
Write-Host 'Second run: no workbook, changed estate, compared with the first snapshot'
$Global:SimSecondRun = $true
$Timer.Restart()
Invoke-ARI -TenantID $Global:SimTenant -ReportDir $OutDir -ReportName Sim2 -IncludeTags -SkipExcel -SkipDiagram -CompareWith $Snapshot.FullName *> (Join-Path $OutDir 'run2.log')
$SecondSeconds = $Timer.Elapsed.TotalSeconds
$Drift = Get-ChildItem $OutDir -Filter 'Sim2_Drift_*.json' | Select-Object -First 1
Confirm-That (@(Get-ChildItem $OutDir -Filter 'Sim2_Report_*.xlsx').Count -eq 0) 'no workbook with -SkipExcel'
Confirm-That (@(Get-ChildItem $OutDir -Filter 'Sim2_Report_*.html').Count -eq 1) 'the HTML report takes its place'
Confirm-That ($Drift) 'the drift file was written'
if ($Drift) {
    $Summary = ([System.IO.File]::ReadAllText($Drift.FullName) | ConvertFrom-Json)
    Confirm-That ($Summary.summary.added -eq 1 -and $Summary.summary.removed -eq 1 -and $Summary.summary.changed -eq 1) 'drift: one account added, one removed, one changed'
    Confirm-That (@($Summary.changes | Where-Object { $_.Change -eq 'Changed' -and $_.Field -eq 'Minimum TLS Version' -and $_.Before -eq 'TLS 1.0' -and $_.After -eq 'TLS 1.2' }).Count -eq 1) 'drift: the changed field is named with its values'
    Confirm-That ($Summary.summary.newFindings -eq 4 -and $Summary.summary.resolvedFindings -eq 5) 'drift: four new findings, five gone'
}
$Manifest2 = Get-ChildItem $OutDir -Filter 'Sim2_Manifest_*.json' | Select-Object -First 1
Confirm-That ($Manifest2 -and (Test-ARIEvidenceManifest -Path $Manifest2.FullName).Passed) 'the manifest of the second run verifies'

Write-Host ''
Write-Host 'Third run: the guided run, started from a freshly built Mac app bundle'
$Timer.Restart()
$Build = & (Join-Path $RepoRoot 'tools' 'New-ARIMacApp.ps1') -OutDir (Join-Path $OutDir 'macapp') 3>$null
$Guided = Join-Path $Build.App 'Contents' 'Resources' 'module' 'app' 'Start-ARILuxoft.ps1'
Confirm-That (Test-Path -LiteralPath $Guided) 'the app bundle contains the guided-run script'
& $Guided -TenantID $Global:SimTenant -ReportDir $OutDir -ReportName Sim3 -NonInteractive -NoOpen *> (Join-Path $OutDir 'run3.log')
$ThirdSeconds = $Timer.Elapsed.TotalSeconds
$Log3 = [System.IO.File]::ReadAllText((Join-Path $OutDir 'run3.log'))
Confirm-That (@(Get-ChildItem $OutDir -Filter 'Sim3_Report_*.html').Count -eq 1 -and @(Get-ChildItem $OutDir -Filter 'Sim3_Report_*.xlsx').Count -eq 0) 'the guided run wrote the HTML report and no workbook'
Confirm-That ($Log3 -match 'Manifest check: all \d+ files match') 'the guided run verified its manifest'
$Drift3 = Get-ChildItem $OutDir -Filter 'Sim3_Drift_*.json' | Select-Object -First 1
Confirm-That ($Drift3) 'the guided run found the earlier snapshot of the same tenant and compared with it'
if ($Drift3) {
    $Summary3 = ([System.IO.File]::ReadAllText($Drift3.FullName) | ConvertFrom-Json).summary
    Confirm-That ([string]$Summary3.baselineFile -like 'Sim2_Snapshot_*' -and ($Summary3.added + $Summary3.removed + $Summary3.changed) -eq 0) 'it chose the newest snapshot, and an unchanged estate shows no drift'
}
Confirm-That ((Get-Module AzureResourceInventory).ModuleBase -like (Join-Path $Build.App '*')) 'the run used the module inside the app bundle'

Write-Host ''
Write-Host ('First run {0:N0} s, second run {1:N0} s, third run {2:N0} s. {3} checks failed.' -f $FirstSeconds, $SecondSeconds, $ThirdSeconds, $Script:Failures.Count)
foreach ($Name in 'Get-AzContext', 'Set-AzContext', 'Get-AzSubscription', 'Connect-AzAccount', 'Get-AzAccessToken', 'Get-AzComputeResourceSku', 'Search-AzGraph') { Remove-Item "Function:\$Name" -ErrorAction SilentlyContinue }
Remove-Variable -Name SimSubscription, SimTenant, SimPayloads, SimSecondRun, SimQueries -Scope Global -ErrorAction SilentlyContinue
if ($Script:Failures.Count -gt 0) { Write-Host "Logs and output are in $OutDir"; exit 1 }
if ($KeepOutput) { Write-Host "Output kept in $OutDir" } else { Remove-Item -LiteralPath $OutDir -Recurse -Force -ErrorAction SilentlyContinue }
exit 0

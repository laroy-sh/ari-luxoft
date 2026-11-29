<#
.Synopsis
Guided run of the Luxoft fork of Azure Resource Inventory.

.DESCRIPTION
This is what the Mac app and the "ari-luxoft" command start. It asks for what a run needs, runs Invoke-ARI
without the Excel workbook, and opens the HTML report.

Step by step: it checks that the dependency modules of dependencies.lock.psd1 are installed and offers to install
the pinned versions if they are not; asks for the tenant, an optional list of subscriptions and three options;
looks in the report folder for the newest snapshot of the same tenant and offers to compare with it; runs
Invoke-ARI -SkipExcel -Snapshot; verifies the evidence manifest of the run; and opens the report in the browser.

Every question can be answered in advance with a parameter, and -NonInteractive asks nothing at all, so the same
script serves scheduled and scripted runs. It never asks for a password or a secret: sign-in is the browser or
device-code sign-in of the Az module.

.EXAMPLE
pwsh ./app/Start-ARILuxoft.ps1
.EXAMPLE
pwsh ./app/Start-ARILuxoft.ps1 -TenantID 00000000-0000-0000-0000-000000000000 -IncludeTags -NonInteractive
#>
[CmdletBinding()]
param(
    [string]$TenantID,
    [string[]]$SubscriptionID,
    [string]$ReportDir,
    [string]$ReportName = 'AzureResourceInventory',
    [switch]$IncludeTags,
    [switch]$SecurityCenter,
    [switch]$DeviceLogin,
    [ValidateSet('', 'Public', 'Internal', 'Confidential', 'Restricted')]
    [string]$Sensitivity = '',
    # Does not compare with an earlier snapshot even when one exists.
    [switch]$NoCompare,
    # Does not open the report in the browser.
    [switch]$NoOpen,
    # Installs missing dependency modules without asking.
    [switch]$InstallDependencies,
    # Asks nothing. What was not given as a parameter takes its default.
    [switch]$NonInteractive,
    # Prints the version and stops.
    [switch]$Version
)

$ModuleRoot = Split-Path $PSScriptRoot -Parent
$Manifest = Import-PowerShellDataFile -LiteralPath (Join-Path $ModuleRoot 'AzureResourceInventory.psd1')
$Label = [string]$Manifest.PrivateData.PSData.Prerelease
$FullVersion = if ($Label) { "$($Manifest.ModuleVersion)-$Label" } else { [string]$Manifest.ModuleVersion }

if ($Version) { "ari-luxoft $FullVersion"; return }

function Read-Answer {
    # One question on the console. Returns the default when nothing is typed or when questions are switched off.
    param([string]$Question, [string]$Default = '')
    if ($NonInteractive) { return $Default }
    $Suffix = if ($Default) { " [$Default]" } else { '' }
    $Answer = Read-Host -Prompt ($Question + $Suffix)
    if ([string]::IsNullOrWhiteSpace($Answer)) { return $Default }
    return $Answer.Trim()
}
function Read-YesNo {
    param([string]$Question, [bool]$Default = $false)
    if ($NonInteractive) { return $Default }
    $Hint = if ($Default) { 'Y/n' } else { 'y/N' }
    while ($true) {
        $Answer = (Read-Host -Prompt "$Question [$Hint]").Trim()
        if ($Answer -eq '') { return $Default }
        if ($Answer -match '^(y|yes)$') { return $true }
        if ($Answer -match '^(n|no)$') { return $false }
    }
}
function Test-TenantText {
    # A tenant is named by its ID or by one of its domain names. Anything else is a typing mistake.
    param([string]$Text)
    return ($Text -match '^[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$' -or $Text -match '^(?=.{4,253}$)([A-Za-z0-9]([A-Za-z0-9-]{0,61}[A-Za-z0-9])?\.)+[A-Za-z]{2,63}$')
}
function Test-SubscriptionText {
    param([string]$Text)
    return ($Text -match '^[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$')
}
function Find-Baseline {
    # The newest snapshot in the folder that belongs to the given tenant. Files that are not snapshots are passed over.
    param([string]$Folder, [string]$Tenant)
    if (-not (Test-Path -LiteralPath $Folder -PathType Container)) { return $null }
    foreach ($File in (Get-ChildItem -LiteralPath $Folder -Filter '*_Snapshot_*.json' -File | Sort-Object LastWriteTimeUtc -Descending)) {
        try {
            $Head = [System.IO.File]::ReadAllText($File.FullName) | ConvertFrom-Json
            if ($Head.schema -eq 'ari-snapshot/1' -and [string]$Head.tenantId -eq $Tenant) { return $File }
        }
        catch { continue }
    }
    return $null
}

Write-Host ''
Write-Host "Azure Resource Inventory - Luxoft fork $FullVersion"
Write-Host "PowerShell $($PSVersionTable.PSVersion) on $($PSVersionTable.OS)"
Write-Host ''

if ($PSVersionTable.PSVersion -lt [version]'7.4') {
    Write-Host 'This tool needs PowerShell 7.4 or later.' -ForegroundColor Red
    exit 2
}

# What was given on the command line is checked before anything is installed or asked.
if ($TenantID -and -not (Test-TenantText -Text $TenantID)) {
    Write-Host "'$TenantID' is neither a tenant ID nor a domain name." -ForegroundColor Red
    exit 2
}
foreach ($Id in @($SubscriptionID)) {
    if ($Id -and -not (Test-SubscriptionText -Text $Id)) { Write-Host "'$Id' is not a subscription ID." -ForegroundColor Red; exit 2 }
}
if ($NonInteractive -and -not $TenantID) { Write-Host 'A tenant is needed: -TenantID.' -ForegroundColor Red; exit 2 }

# 1. Dependency modules
$Lock = Import-PowerShellDataFile -LiteralPath (Join-Path $ModuleRoot 'dependencies.lock.psd1')
$Needed = @($Lock.Modules | Where-Object { -not $_.Optional })
$Missing = @($Needed | Where-Object { -not (Get-Module -ListAvailable -Name $_.Name) })
if ($Missing.Count -gt 0) {
    Write-Host ('Not installed yet: ' + (($Missing | ForEach-Object { "$($_.Name) $($_.Version)" }) -join ', '))
    $Install = $InstallDependencies -or (Read-YesNo -Question "Install these versions for your user from $($Lock.Repository) now?" -Default $false)
    if (-not $Install) {
        Write-Host 'Nothing was installed. Run tools/Install-ARIDependencies.ps1 -SkipOptional when you are ready.'
        exit 2
    }
    & (Join-Path $ModuleRoot 'tools' 'Install-ARIDependencies.ps1') -SkipOptional
    $Missing = @($Needed | Where-Object { -not (Get-Module -ListAvailable -Name $_.Name) })
    if ($Missing.Count -gt 0) {
        Write-Host ('Still missing after the installation: ' + (($Missing | ForEach-Object { $_.Name }) -join ', ')) -ForegroundColor Red
        exit 2
    }
    Write-Host ''
}

# 2. Tenant and scope
while (-not $TenantID) {
    $TenantID = Read-Answer -Question 'Tenant ID or tenant domain'
    if ($TenantID -and -not (Test-TenantText -Text $TenantID)) { Write-Host "'$TenantID' is neither a tenant ID nor a domain name."; $TenantID = '' }
}
if (-not $PSBoundParameters.ContainsKey('SubscriptionID')) {
    $Text = Read-Answer -Question 'Subscription IDs, separated by commas (empty: every subscription this sign-in can read)'
    if ($Text) { $SubscriptionID = @($Text -split '[,;\s]+' | Where-Object { $_ }) }
    foreach ($Id in @($SubscriptionID)) {
        if ($Id -and -not (Test-SubscriptionText -Text $Id)) { Write-Host "'$Id' is not a subscription ID." -ForegroundColor Red; exit 2 }
    }
}

# 3. Options
if (-not $PSBoundParameters.ContainsKey('IncludeTags')) { $IncludeTags = Read-YesNo -Question 'Include resource tags?' -Default $true }
if (-not $PSBoundParameters.ContainsKey('SecurityCenter')) { $SecurityCenter = Read-YesNo -Question 'Include Defender for Cloud assessments?' -Default $false }
if (-not $PSBoundParameters.ContainsKey('DeviceLogin')) { $DeviceLogin = Read-YesNo -Question 'Sign in with a device code instead of the browser?' -Default $false }

# 4. Report folder and baseline
if (-not $ReportDir) { $ReportDir = Join-Path $HOME 'AzureResourceInventory' }
$Baseline = $null
if (-not $NoCompare) {
    $Candidate = Find-Baseline -Folder $ReportDir -Tenant $TenantID
    if ($Candidate -and (Read-YesNo -Question "Compare with the snapshot of $($Candidate.LastWriteTime.ToString('yyyy-MM-dd HH:mm')) ($($Candidate.Name))?" -Default $true)) { $Baseline = $Candidate }
}

# 5. The run
$Run = @{ TenantID = $TenantID; ReportDir = $ReportDir; ReportName = $ReportName; SkipExcel = $true; Snapshot = $true }
if (@($SubscriptionID | Where-Object { $_ }).Count -gt 0) { $Run.SubscriptionID = @($SubscriptionID | Where-Object { $_ }) }
if ($IncludeTags) { $Run.IncludeTags = $true }
if ($SecurityCenter) { $Run.SecurityCenter = $true }
if ($DeviceLogin) { $Run.DeviceLogin = $true }
if ($Sensitivity) { $Run.HtmlSensitivity = $Sensitivity }
if ($Baseline) { $Run.CompareWith = $Baseline.FullName }

Write-Host ''
Write-Host ('Starting: Invoke-ARI ' + (($Run.GetEnumerator() | Sort-Object Key | ForEach-Object { if ($_.Value -is [bool]) { "-$($_.Key)" } else { "-$($_.Key) $(@($_.Value) -join ',')" } }) -join ' '))
Write-Host ''

$Started = Get-Date
Import-Module (Join-Path $ModuleRoot 'AzureResourceInventory.psd1') -Force
Invoke-ARI @Run

# 6. What was written
$New = @(Get-ChildItem -LiteralPath $ReportDir -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -like "$($ReportName)_*" -and $_.LastWriteTime -ge $Started.AddSeconds(-2) })
$Report = $New | Where-Object { $_.Name -like '*_Report_*.html' } | Sort-Object LastWriteTime -Descending | Select-Object -First 1
$ManifestFile = $New | Where-Object { $_.Name -like '*_Manifest_*.json' } | Sort-Object LastWriteTime -Descending | Select-Object -First 1
if (-not $Report) {
    Write-Host ''
    Write-Host 'The run did not write a report. The messages above say why.' -ForegroundColor Red
    exit 1
}
if ($ManifestFile) {
    $Check = Test-ARIEvidenceManifest -Path $ManifestFile.FullName
    Write-Host ('Manifest check: ' + $(if ($Check.Passed) { "all $(@($Check.Files).Count) files match their hashes" } else { 'FAILED - a file does not match the manifest' }))
}
Write-Host "Report: $($Report.FullName)"
if (-not $NoOpen) {
    try {
        if ($IsMacOS) { & /usr/bin/open $Report.FullName }
        elseif ($IsWindows) { Start-Process -FilePath $Report.FullName }
        elseif (Get-Command xdg-open -ErrorAction SilentlyContinue) { & xdg-open $Report.FullName }
    }
    catch { Write-Host "The report could not be opened automatically: $($_.Exception.Message)" }
}

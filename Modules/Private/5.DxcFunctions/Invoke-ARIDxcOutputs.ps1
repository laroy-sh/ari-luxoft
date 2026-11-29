<#
.Synopsis
Produces the outputs the DXC Luxoft fork adds to a run: findings, snapshot, drift and the HTML report.

.DESCRIPTION
Called by Invoke-ARI after processing and before the report cache is cleared. Everything is derived from the
same cache files the Excel report is built from. The evidence manifest is written separately, at the very end
of the run, because the diagram file is still being produced at this point.

.COMPONENT
This PowerShell Module is part of Azure Resource Inventory (ARI) - DXC Luxoft fork.
#>

function Get-ARIForkVersion {
    <# Module version including the fork's prerelease label, for example 3.6.16-dxc1. #>
    Param($Module)
    if (-not $Module) { return '' }
    $Version = [string]$Module.Version
    $Label = [string]$Module.PrivateData.PSData.Prerelease
    if ($Label) { return $Version + '-' + $Label }
    return $Version
}

function Invoke-ARIDxcOutputs {
    [CmdletBinding()]
    Param(
        [Parameter(Mandatory)][string]$ReportCache,
        # Full path with a {kind} token, for example C:\Reports\Inventory_{kind}_2026-11-29_10_30
        [Parameter(Mandatory)][string]$NamePattern,
        [bool]$HtmlReport,
        [bool]$Snapshot,
        [string]$CompareWith,
        [string]$ChecksFile,
        [string[]]$DriftIgnoreColumns,
        [string]$Sensitivity = 'DXC Confidential',
        [string]$Brand = 'DXC Luxoft',
        [string]$TenantID,
        [string]$Scope,
        [string]$RunBy,
        [int]$SubscriptionCount,
        [string]$Duration,
        [string]$ModuleVersion
    )

    $Result = [ordered]@{ HtmlFile = $null; SnapshotFile = $null; DriftFile = $null; Resources = 0; Findings = 0; Gaps = 0 }
    if (-not ($HtmlReport -or $Snapshot -or $CompareWith)) { return [PSCustomObject]$Result }

    $Sheets = Get-ARIReportData -ReportCache $ReportCache
    $Checks = Invoke-ARIChecks -Sheets $Sheets -ChecksFile $ChecksFile
    foreach ($Item in @($Checks.Unresolved | Where-Object { $_.Reason -eq 'column not in this sheet' })) {
        Add-ARICoverageEntry -Status 'Partial' -Area 'Checks' -Target $Item.Check -Detail ("Column '" + $Item.Column + "' not found in sheet '" + $Item.Sheet + "'. The check was not evaluated.")
    }
    $Result.Findings = @($Checks.Findings).Count
    $Result.Resources = (@($Sheets | Where-Object { $_.kind -eq 'inventory' }) | ForEach-Object { $_.unique } | Measure-Object -Sum).Sum

    $Coverage = @(Get-ARICoverage)
    $Result.Gaps = @($Coverage | Where-Object { $_.Status -in 'Failed', 'Partial' }).Count
    $Current = New-ARISnapshot -Sheets $Sheets -Findings $Checks.Findings -Coverage $Coverage -TenantID $TenantID -Scope $Scope -ModuleVersion $ModuleVersion

    $DriftSummary = $null; $Drift = $null
    if ($CompareWith) {
        $IgnoreArgs = @{}
        if ($DriftIgnoreColumns) { $IgnoreArgs.IgnoreColumns = $DriftIgnoreColumns }
        $Drift = Compare-ARISnapshot -Baseline $CompareWith -Current $Current @IgnoreArgs
        $DriftSummary = $Drift.Summary
        $Result.DriftFile = $NamePattern.Replace('{kind}', 'Drift') + '.json'
        [System.IO.File]::WriteAllText($Result.DriftFile, ([ordered]@{ schema = 'ari-drift/1'; summary = $Drift.Summary; changes = @($Drift.Changes) } | ConvertTo-Json -Depth 6), [System.Text.UTF8Encoding]::new($false))
    }
    if ($Snapshot -or $CompareWith) {
        $Result.SnapshotFile = Export-ARISnapshot -Snapshot $Current -File ($NamePattern.Replace('{kind}', 'Snapshot') + '.json')
    }

    if ($HtmlReport) {
        $Assurance = @(
            New-ARIStatusSheet -Name 'Findings' -Rows $Checks.Findings -ToneColumn 'Severity' -Tone @{ 'High' = 'high'; 'Medium' = 'medium'; 'Low' = 'low' } -Note 'One row per resource and check. Review prompts, not a compliance verdict.'
            New-ARIStatusSheet -Name 'Collection gaps' -Rows $Coverage -ToneColumn 'Status' -Tone @{ 'Failed' = 'high'; 'Partial' = 'medium'; 'Skipped by option' = 'low'; 'Not requested' = 'info' } -Note 'What this run could not or did not read. Resource Graph does not report resources the identity cannot see.'
            $(if ($Drift) { New-ARIStatusSheet -Name 'Changes' -Rows $Drift.Changes -ToneColumn 'Change' -Tone @{ 'New finding' = 'high'; 'Removed' = 'medium'; 'Added' = 'low'; 'Changed' = 'low'; 'Finding gone' = 'info' } -Note ('Compared with the snapshot of ' + $Drift.Summary.baseline) })
        ) | Where-Object { $null -ne $_ }
        $All = [System.Collections.Generic.List[object]]::new()
        foreach ($Sheet in $Assurance) { $All.Add($Sheet) }
        foreach ($Sheet in $Sheets) { $All.Add($Sheet) }

        $CoverageSummary = [ordered]@{
            failed       = @($Coverage | Where-Object { $_.Status -eq 'Failed' }).Count
            partial      = @($Coverage | Where-Object { $_.Status -eq 'Partial' }).Count
            skipped      = @($Coverage | Where-Object { $_.Status -eq 'Skipped by option' }).Count
            notRequested = @($Coverage | Where-Object { $_.Status -eq 'Not requested' }).Count
            checks       = $Checks.CheckCount
            notEvaluated = @($Checks.Unresolved).Count
        }
        $Html = Export-ARIHtmlReport -File ($NamePattern.Replace('{kind}', 'Report') + '.html') -Sheets $All -Sensitivity $Sensitivity -Brand $Brand -TenantID $TenantID -Scope $Scope -RunBy $RunBy `
            -SubscriptionCount $SubscriptionCount -Duration $Duration -ModuleVersion $ModuleVersion -Drift $DriftSummary -Coverage $CoverageSummary -Frameworks $Checks.Frameworks
        $Result.HtmlFile = $Html.File
    }
    return [PSCustomObject]$Result
}

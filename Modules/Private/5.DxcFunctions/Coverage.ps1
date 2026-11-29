<#
.Synopsis
Collection coverage log for the DXC Luxoft fork.

.DESCRIPTION
Upstream ARI writes failed REST calls, missing tokens and skipped collections to the debug stream only, so a
finished report does not say what it could not read. These functions keep a list of such gaps for the run.
The list is shown in the HTML report, stored in the snapshot and counted in the evidence manifest.

Only instrumented code paths report here. Resource Graph returns the resources the caller can read and stays
silent about the rest, so a missing permission on a resource type does not appear as a gap.

.COMPONENT
This PowerShell Module is part of Azure Resource Inventory (ARI) - DXC Luxoft fork.
#>

function Initialize-ARICoverage {
    $Script:ARICoverage = [System.Collections.Generic.List[object]]::new()
}

function Add-ARICoverageEntry {
    Param(
        [Parameter(Mandatory)][ValidateSet('Failed', 'Partial', 'Skipped by option', 'Not requested')][string]$Status,
        [Parameter(Mandatory)][string]$Area,
        [string]$Target = '',
        [string]$Detail = ''
    )
    if ($null -eq $Script:ARICoverage) { Initialize-ARICoverage }
    if ($Detail.Length -gt 300) { $Detail = $Detail.Substring(0, 300) + '...' }
    $Script:ARICoverage.Add([PSCustomObject][ordered]@{ 'Status' = $Status; 'Area' = $Area; 'Target' = $Target; 'Detail' = $Detail })
    Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+"Coverage: $Status - $Area - $Target - $Detail")
}

function Get-ARICoverage {
    if ($null -eq $Script:ARICoverage) { return @() }
    return @($Script:ARICoverage)
}

function Get-ARICoverageTargetFromUri {
    <# Turns an ARM request URI into "area" and "target" text without the query string or the token. #>
    Param([string]$Uri)
    $Path = ($Uri -replace '\?.*$', '')
    $Subscription = if ($Path -match '/subscriptions/([0-9a-fA-F-]{36})') { $Matches[1] } else { '' }
    $Provider = if ($Path -match '.*/providers/([^/]+/[^/]+)') { $Matches[1] } else { 'Azure Resource Manager' }
    $Resource = if ($Path -match '/resourceGroups/([^/]+)/providers/[^/]+/[^/]+/([^/]+)') { $Matches[1] + '/' + $Matches[2] } else { '' }
    return [PSCustomObject]@{ Area = $Provider; Target = (@($Subscription, $Resource) | Where-Object { $_ }) -join ' ' }
}

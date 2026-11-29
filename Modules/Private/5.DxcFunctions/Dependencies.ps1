<#
.Synopsis
Dependency lock check for the DXC Luxoft fork.

.DESCRIPTION
The module manifest names its dependencies without versions, as upstream does, so that it loads next to
whatever Az version an administrator already has. The versions the fork was reviewed and tested with are
recorded in dependencies.lock.psd1. Get-ARIDependencyState compares that file with what is loaded or installed.

.COMPONENT
This PowerShell Module is part of Azure Resource Inventory (ARI) - DXC Luxoft fork.
#>

function Get-ARIDependencyState {
    Param([string]$LockFile)

    if (-not $LockFile) { $LockFile = Join-Path (Get-Item $PSScriptRoot).Parent.Parent.Parent.FullName 'dependencies.lock.psd1' }
    if (-not (Test-Path -LiteralPath $LockFile)) { return @() }
    $Lock = Import-PowerShellDataFile -LiteralPath $LockFile

    foreach ($Entry in $Lock.Modules) {
        $Loaded = Get-Module -Name $Entry.Name | Sort-Object Version -Descending | Select-Object -First 1
        $Source = 'loaded'
        if (-not $Loaded) {
            $Loaded = Get-Module -ListAvailable -Name $Entry.Name | Sort-Object Version -Descending | Select-Object -First 1
            $Source = 'installed'
        }
        $Actual = if ($Loaded) { [string]$Loaded.Version } else { '' }
        [PSCustomObject][ordered]@{
            name     = $Entry.Name
            locked   = [string]$Entry.Version
            actual   = $Actual
            source   = $(if ($Loaded) { $Source } else { 'not found' })
            optional = [bool]$Entry.Optional
            matches  = ($Actual -eq [string]$Entry.Version)
        }
    }
}

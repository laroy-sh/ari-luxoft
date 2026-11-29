<#
.Synopsis
Installs exactly the dependency versions listed in dependencies.lock.psd1.

.DESCRIPTION
Uses Install-PSResource with an exact version for each module, from the repository named in the lock file or
the one given with -Repository (an internal feed that mirrors the reviewed packages is the intended source).
On Windows it then reports the Authenticode status of each installed module manifest.

This script has not been run in the environment the fork was prepared in, because the PowerShell Gallery was
not reachable from there. Try it on a test machine first.

.EXAMPLE
pwsh ./tools/Install-ARIDependencies.ps1 -Repository LuxoftInternal -SkipOptional
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [string]$Repository,
    [ValidateSet('CurrentUser', 'AllUsers')][string]$Scope = 'CurrentUser',
    # Leaves out ImportExcel, which only the Excel workbook needs.
    [switch]$SkipOptional
)

$ErrorActionPreference = 'Stop'
$Lock = Import-PowerShellDataFile -LiteralPath (Join-Path (Split-Path $PSScriptRoot -Parent) 'dependencies.lock.psd1')
if (-not $Repository) { $Repository = $Lock.Repository }

foreach ($Entry in $Lock.Modules) {
    if ($SkipOptional -and $Entry.Optional) { continue }
    $Have = Get-Module -ListAvailable -Name $Entry.Name | Where-Object { [string]$_.Version -eq $Entry.Version }
    if ($Have) { "{0,-20} {1,-10} already installed" -f $Entry.Name, $Entry.Version; continue }
    if ($PSCmdlet.ShouldProcess("$($Entry.Name) $($Entry.Version) from $Repository", 'Install')) {
        # The square brackets ask for this version and no other.
        Install-PSResource -Name $Entry.Name -Version "[$($Entry.Version)]" -Repository $Repository -Scope $Scope -TrustRepository
        "{0,-20} {1,-10} installed from {2}" -f $Entry.Name, $Entry.Version, $Repository
    }
}

if ($IsWindows) {
    foreach ($Entry in $Lock.Modules) {
        if ($SkipOptional -and $Entry.Optional) { continue }
        $Module = Get-Module -ListAvailable -Name $Entry.Name | Where-Object { [string]$_.Version -eq $Entry.Version } | Select-Object -First 1
        if (-not $Module) { continue }
        $Signature = Get-AuthenticodeSignature -LiteralPath $Module.Path
        "{0,-20} signature: {1} ({2})" -f $Entry.Name, $Signature.Status, $Signature.SignerCertificate.Subject
    }
}

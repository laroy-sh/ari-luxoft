<#
.Synopsis
Checks an installed or unpacked copy of the fork against a release manifest.

.DESCRIPTION
Recomputes the SHA-256 hash of every file the release manifest lists and reports files that are missing, changed
or not listed. When a signature file sits next to the manifest it is verified, and -TrustedThumbprint pins the signer.

.EXAMPLE
pwsh ./tools/Test-ARIRelease.ps1 -Manifest ./out/AzureResourceInventory-3.6.16-luxoft1.release.json -Path ./out/AzureResourceInventory/3.6.16
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Manifest,
    [Parameter(Mandatory)][string]$Path,
    [string[]]$TrustedThumbprint
)

$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path $PSScriptRoot -Parent) 'Modules' 'Private' '5.LuxoftFunctions' 'Manifest.ps1')

$Bytes = [System.IO.File]::ReadAllBytes($Manifest)
$Document = [System.Text.Encoding]::UTF8.GetString($Bytes) | ConvertFrom-Json
if ($Document.schema -ne 'ari-release/1') { throw "Not an ARI release manifest: $Manifest" }
$Root = (Resolve-Path -LiteralPath $Path).Path

$Problems = [System.Collections.Generic.List[string]]::new()
$Listed = @{}
foreach ($Entry in $Document.files) {
    $Relative = [string]$Entry.path
    if ($Relative -match '(^|/)\.\.(/|$)' -or [System.IO.Path]::IsPathRooted($Relative)) { $Problems.Add("refused path: $Relative"); continue }
    $Listed[$Relative] = $true
    $Target = Join-Path $Root $Relative
    if (-not (Test-Path -LiteralPath $Target -PathType Leaf)) { $Problems.Add("missing: $Relative"); continue }
    if ((Get-ARIFileSha256 -Path $Target) -ne [string]$Entry.sha256) { $Problems.Add("changed: $Relative") }
}
foreach ($File in (Get-ChildItem -Path $Root -Recurse -File)) {
    $Relative = [System.IO.Path]::GetRelativePath($Root, $File.FullName).Replace('\', '/')
    if (-not $Listed.ContainsKey($Relative)) { $Problems.Add("not in manifest: $Relative") }
}

$Signature = 'none'
if (Test-Path -LiteralPath ($Manifest + '.p7s')) {
    try {
        $Signer = Test-ARIDetachedSignature -Bytes $Bytes -Signature ([System.IO.File]::ReadAllBytes($Manifest + '.p7s'))
        $Signature = 'valid, signed by ' + $Signer.Subject + ' [' + $Signer.Thumbprint + ']'
        if ($TrustedThumbprint -and ($TrustedThumbprint -notcontains $Signer.Thumbprint)) { $Problems.Add('signer is not in the trusted list') }
    }
    catch { $Signature = 'invalid'; $Problems.Add('manifest signature is invalid: ' + $_.Exception.Message) }
}
elseif ($TrustedThumbprint) { $Problems.Add('a trusted signer was required but the manifest is not signed') }

[PSCustomObject]@{ Version = $Document.version; Commit = $Document.commit; Files = @($Document.files).Count; Signature = $Signature; Problems = @($Problems); Passed = ($Problems.Count -eq 0) }

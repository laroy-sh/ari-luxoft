<#
.Synopsis
Builds a release of the Luxoft fork for an internal PowerShell repository.

.DESCRIPTION
Runs the test suite, copies the module files into a clean folder named after the version, optionally signs every
script with a code-signing certificate, writes a release manifest with the SHA-256 hash of every file and the
source commit, optionally signs that manifest, and optionally publishes the folder to a named repository.

The fork does not update itself (review finding F-01). This script is the other half of that decision: a new
version reaches operators only as a release that someone built from a reviewed commit.

Tested here: the test run, the staging and the release manifest. Not tested here: Authenticode signing, which
needs Windows and a code-signing certificate, and Publish-PSResource, which needs a repository.

.EXAMPLE
pwsh ./tools/New-ARIRelease.ps1 -OutDir ./out
.EXAMPLE
pwsh ./tools/New-ARIRelease.ps1 -OutDir .\out -CodeSigningCertificate (Get-Item Cert:\CurrentUser\My\<thumbprint>) -Repository LuxoftInternal
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)][string]$OutDir,
    [System.Security.Cryptography.X509Certificates.X509Certificate2]$CodeSigningCertificate,
    [string]$TimestampServer = 'http://timestamp.digicert.com',
    [string]$Repository,
    # The licensed GT Standard L Extended files are left out of a release unless this is set.
    [switch]$IncludeBrandFont,
    [switch]$SkipTests
)

$ErrorActionPreference = 'Stop'
$RepoRoot = Split-Path $PSScriptRoot -Parent
. (Join-Path $RepoRoot 'Modules' 'Private' '5.LuxoftFunctions' 'Manifest.ps1')

if (-not $SkipTests) {
    & (Join-Path $RepoRoot 'tests' 'Invoke-ARITests.ps1')
    if ($LASTEXITCODE -ne 0) { throw 'The test suite failed. No release was built.' }
}

$Data = Import-PowerShellDataFile -LiteralPath (Join-Path $RepoRoot 'AzureResourceInventory.psd1')
$Version = [string]$Data.ModuleVersion
$Label = [string]$Data.PrivateData.PSData.Prerelease
$FullVersion = if ($Label) { "$Version-$Label" } else { $Version }
$Commit = ''
try { $Commit = (& git -C $RepoRoot rev-parse HEAD 2>$null) } catch { }
$Dirty = $false
try { $Dirty = [bool](& git -C $RepoRoot status --porcelain 2>$null) } catch { }
if ($Dirty) { Write-Warning 'The working tree has uncommitted changes. The release manifest will say so.' }

$Stage = Join-Path $OutDir 'AzureResourceInventory' $Version
if (Test-Path -LiteralPath $Stage) { Remove-Item -LiteralPath $Stage -Recurse -Force }
New-Item -ItemType Directory -Path $Stage -Force | Out-Null
foreach ($Item in 'AzureResourceInventory.psd1', 'AzureResourceInventory.psm1', 'dependencies.lock.psd1', 'LICENSE', 'README.md') {
    Copy-Item -LiteralPath (Join-Path $RepoRoot $Item) -Destination $Stage
}
Copy-Item -LiteralPath (Join-Path $RepoRoot 'Modules') -Destination $Stage -Recurse
if (-not $IncludeBrandFont) {
    Get-ChildItem -Path $Stage -Recurse -Filter 'GT-Standard-*.otf' | Remove-Item -Force
}

if ($CodeSigningCertificate) {
    if (-not $IsWindows) { throw 'Authenticode signing needs Windows. Build the signed release there.' }
    foreach ($Script in (Get-ChildItem -Path $Stage -Recurse -Include '*.ps1', '*.psm1', '*.psd1' -File)) {
        $Signature = Set-AuthenticodeSignature -LiteralPath $Script.FullName -Certificate $CodeSigningCertificate -TimestampServer $TimestampServer -HashAlgorithm SHA256
        if ($Signature.Status -ne 'Valid') { throw "Signing failed for $($Script.FullName): $($Signature.StatusMessage)" }
    }
}

# The manifest is written last so that its hashes cover the signed files.
$Files = foreach ($File in (Get-ChildItem -Path $Stage -Recurse -File | Sort-Object FullName)) {
    [ordered]@{ path = [System.IO.Path]::GetRelativePath($Stage, $File.FullName).Replace('\', '/'); bytes = $File.Length; sha256 = (Get-ARIFileSha256 -Path $File.FullName) }
}
$Manifest = [ordered]@{
    schema      = 'ari-release/1'
    module      = 'AzureResourceInventory'
    version     = $FullVersion
    commit      = [string]$Commit
    dirty       = $Dirty
    built       = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    authenticode = [bool]$CodeSigningCertificate
    files       = @($Files)
}
$ManifestFile = Join-Path $OutDir "AzureResourceInventory-$FullVersion.release.json"
$Bytes = [System.Text.UTF8Encoding]::new($false).GetBytes(($Manifest | ConvertTo-Json -Depth 5))
[System.IO.File]::WriteAllBytes($ManifestFile, $Bytes)
$SignatureFile = $null
if ($CodeSigningCertificate) {
    $SignatureFile = $ManifestFile + '.p7s'
    [System.IO.File]::WriteAllBytes($SignatureFile, (New-ARIDetachedSignature -Bytes $Bytes -Certificate $CodeSigningCertificate))
}

if ($Repository -and $PSCmdlet.ShouldProcess("$Stage to repository $Repository", 'Publish')) {
    Publish-PSResource -Path $Stage -Repository $Repository
}

[PSCustomObject]@{ Version = $FullVersion; Commit = $Commit; Stage = $Stage; Files = @($Files).Count; Manifest = $ManifestFile; Signature = $SignatureFile; Published = [bool]$Repository }

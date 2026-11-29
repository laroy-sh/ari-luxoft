<#
.Synopsis
Builds the "ARI Luxoft" Mac app from this checkout.

.DESCRIPTION
The app is a folder: an Info.plist, a launcher script, an icon, and a copy of the module with the guided-run
script. This script assembles that folder and packs it. A zip is written on every system. A disk image (.dmg)
with a shortcut to the Applications folder is written as well when the script runs on macOS, because the tool
that makes disk images exists only there.

The app does not contain PowerShell or the Az modules. PowerShell 7 has to be installed on the Mac; the Az
modules are installed, in the versions of dependencies.lock.psd1 and after a question, at the first run.

The app is not signed with an Apple Developer ID and not notarized; a build on macOS gets an ad-hoc signature
only. A Mac that downloads it will refuse to open it until the user allows it once under System Settings,
Privacy and Security, or removes the quarantine mark. docs/luxoft/mac.md describes both.

.EXAMPLE
pwsh ./tools/New-ARIMacApp.ps1 -OutDir ./out
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$OutDir
)

$ErrorActionPreference = 'Stop'
$RepoRoot = Split-Path $PSScriptRoot -Parent
$Source = Join-Path $RepoRoot 'app' 'macos'
$Data = Import-PowerShellDataFile -LiteralPath (Join-Path $RepoRoot 'AzureResourceInventory.psd1')
$Version = [string]$Data.ModuleVersion
$Label = [string]$Data.PrivateData.PSData.Prerelease
$FullVersion = if ($Label) { "$Version-$Label" } else { $Version }
$Commit = ''
try { $Commit = [string](& git -C $RepoRoot rev-parse --short HEAD 2>$null) } catch { }

New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
$OutDir = (Resolve-Path -LiteralPath $OutDir).Path
$Stage = Join-Path $OutDir 'stage'
if (Test-Path -LiteralPath $Stage) { Remove-Item -LiteralPath $Stage -Recurse -Force }
$App = Join-Path $Stage 'ARI Luxoft.app'
$Contents = Join-Path $App 'Contents'
$Module = Join-Path $Contents 'Resources' 'module'
foreach ($Folder in (Join-Path $Contents 'MacOS'), $Module) { New-Item -ItemType Directory -Path $Folder -Force | Out-Null }

# The two version keys of a bundle take numbers only: 3.6.16 and, with the number of the fork label, 3.6.16.1.
# The full version and the commit go into the info string.
$Build = if ($Label -match '(\d+)$') { "$Version.$($Matches[1])" } else { $Version }
$Info = 'Azure Resource Inventory - Luxoft fork ' + $FullVersion + $(if ($Commit) { " ($Commit)" } else { '' })
$Plist = [System.IO.File]::ReadAllText((Join-Path $Source 'Info.plist')).Replace('__ARI_VERSION__', $Version).Replace('__ARI_BUILD__', $Build).Replace('__ARI_INFO__', $Info)
[System.IO.File]::WriteAllText((Join-Path $Contents 'Info.plist'), $Plist, [System.Text.UTF8Encoding]::new($false))
[System.IO.File]::WriteAllText((Join-Path $Contents 'PkgInfo'), 'APPL????', [System.Text.ASCIIEncoding]::new())
$Launcher = Join-Path $Contents 'MacOS' 'ari-luxoft'
# Line endings are forced to LF: a checkout on Windows may have changed them, and bash would not run the file.
[System.IO.File]::WriteAllText($Launcher, [System.IO.File]::ReadAllText((Join-Path $Source 'launcher.sh')).Replace("`r`n", "`n"), [System.Text.UTF8Encoding]::new($false))
Copy-Item -LiteralPath (Join-Path $Source 'AppIcon.icns') -Destination (Join-Path $Contents 'Resources' 'AppIcon.icns')

foreach ($Item in 'AzureResourceInventory.psd1', 'AzureResourceInventory.psm1', 'dependencies.lock.psd1', 'LICENSE', 'README.md') {
    Copy-Item -LiteralPath (Join-Path $RepoRoot $Item) -Destination $Module
}
Copy-Item -LiteralPath (Join-Path $RepoRoot 'Modules') -Destination $Module -Recurse
New-Item -ItemType Directory -Path (Join-Path $Module 'tools'), (Join-Path $Module 'app') -Force | Out-Null
Copy-Item -LiteralPath (Join-Path $RepoRoot 'tools' 'Install-ARIDependencies.ps1') -Destination (Join-Path $Module 'tools')
Copy-Item -LiteralPath (Join-Path $RepoRoot 'app' 'Start-ARILuxoft.ps1') -Destination (Join-Path $Module 'app')
# The licensed typeface never goes into something that is handed out.
Get-ChildItem -Path $Module -Recurse -Filter 'GT-Standard-*.otf' | Remove-Item -Force

if (-not $IsWindows) {
    [System.IO.File]::SetUnixFileMode($Launcher, [System.IO.UnixFileMode]'UserRead, UserWrite, UserExecute, GroupRead, GroupExecute, OtherRead, OtherExecute')
}

$Signed = $false
if ($IsMacOS) {
    # An ad-hoc signature is not a Developer ID and does not satisfy Gatekeeper. It gives the bundle a sealed,
    # well-formed signature, which recent macOS versions expect before they offer "Open Anyway" at all.
    & /usr/bin/codesign --force --deep --sign - $App 2>&1 | Out-Null
    if ($LASTEXITCODE -eq 0) { $Signed = $true } else { Write-Warning 'codesign could not put an ad-hoc signature on the bundle. The build continues without one.' }
}

$Zip = Join-Path $OutDir "ARI-Luxoft-$FullVersion-mac.zip"
if (Test-Path -LiteralPath $Zip) { Remove-Item -LiteralPath $Zip -Force }
if ($IsWindows) {
    Write-Warning 'Built on Windows: the zip does not carry the executable bit of the launcher, so the app from it will not start. Build on macOS or Linux.'
    Compress-Archive -Path $App -DestinationPath $Zip
}
elseif ($IsMacOS) {
    # ditto keeps what Finder expects of an app inside a zip.
    & /usr/bin/ditto -c -k --keepParent $App $Zip
    if ($LASTEXITCODE -ne 0) { throw 'ditto failed.' }
}
else {
    Push-Location $Stage
    try { & zip -q -r -y $Zip 'ARI Luxoft.app'; if ($LASTEXITCODE -ne 0) { throw 'zip failed.' } } finally { Pop-Location }
}

$Dmg = $null
if ($IsMacOS) {
    $Dmg = Join-Path $OutDir "ARI-Luxoft-$FullVersion.dmg"
    if (Test-Path -LiteralPath $Dmg) { Remove-Item -LiteralPath $Dmg -Force }
    & /bin/ln -s /Applications (Join-Path $Stage 'Applications')
    & /usr/bin/hdiutil create -volname 'ARI Luxoft' -srcfolder $Stage -ov -format UDZO $Dmg | Out-Null
    if ($LASTEXITCODE -ne 0) { throw 'hdiutil failed.' }
    Remove-Item -LiteralPath (Join-Path $Stage 'Applications') -Force
}

$Hash = { param($Path) if ($Path) { (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant() } }
[PSCustomObject]@{ Version = $FullVersion; Commit = $Commit; App = $App; AdHocSigned = $Signed; Zip = $Zip; ZipSha256 = (& $Hash $Zip); Dmg = $Dmg; DmgSha256 = (& $Hash $Dmg) }

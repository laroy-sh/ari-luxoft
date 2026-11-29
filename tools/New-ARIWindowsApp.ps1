<#
.Synopsis
Builds the Windows package of the Luxoft fork from this checkout: a folder, a zip, and an installer.

.DESCRIPTION
The package is a copy of the module with the guided-run script, two command files that start it, and an icon,
laid out the way the repository is laid out. This script assembles that folder and packs it. A zip is written on
every system. The installer, ARI-Luxoft-<version>-setup.exe, is written as well when the script runs on Windows
and the Inno Setup compiler is installed, because that compiler exists only for Windows.

The package does not contain PowerShell or the Az modules. PowerShell 7 has to be installed on the machine; the
Az modules are installed, in the versions of dependencies.lock.psd1 and after a question, at the first run.

The installer is not signed. Windows shows its SmartScreen warning for a downloaded copy, and a machine with
Smart App Control switched on refuses it. docs/luxoft/windows.md describes both.

.PARAMETER OutDir
Where the folder, the zip and the installer are written.

.PARAMETER InnoSetupCompiler
Path of ISCC.exe. Without it the script looks in PATH and in the folders Inno Setup 6 installs itself to.

.PARAMETER RequireInstaller
Fail when the installer cannot be built, instead of writing the zip only.

.EXAMPLE
pwsh ./tools/New-ARIWindowsApp.ps1 -OutDir ./out
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$OutDir,
    [string]$InnoSetupCompiler,
    [switch]$RequireInstaller
)

$ErrorActionPreference = 'Stop'
$RepoRoot = Split-Path $PSScriptRoot -Parent
$Source = Join-Path $RepoRoot 'app' 'windows'
$Data = Import-PowerShellDataFile -LiteralPath (Join-Path $RepoRoot 'AzureResourceInventory.psd1')
$Version = [string]$Data.ModuleVersion
$Label = [string]$Data.PrivateData.PSData.Prerelease
$FullVersion = if ($Label) { "$Version-$Label" } else { $Version }
# The version resource of an executable takes four numbers: 3.6.16 and the number of the fork label, 3.6.16.1.
$Numeric = if ($Label -match '(\d+)$') { "$Version.$($Matches[1])" } else { "$Version.0" }
$Commit = ''
try { $Commit = [string](& git -C $RepoRoot rev-parse --short HEAD 2>$null) } catch { }

New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
$OutDir = (Resolve-Path -LiteralPath $OutDir).Path
$StageRoot = Join-Path $OutDir 'stage-windows'
if (Test-Path -LiteralPath $StageRoot) { Remove-Item -LiteralPath $StageRoot -Recurse -Force }
$Stage = Join-Path $StageRoot 'ARI Luxoft'
$AppWindows = Join-Path $Stage 'app' 'windows'
New-Item -ItemType Directory -Path $AppWindows, (Join-Path $Stage 'tools') -Force | Out-Null

foreach ($Item in 'AzureResourceInventory.psd1', 'AzureResourceInventory.psm1', 'dependencies.lock.psd1', 'LICENSE', 'README.md') {
    Copy-Item -LiteralPath (Join-Path $RepoRoot $Item) -Destination $Stage
}
Copy-Item -LiteralPath (Join-Path $RepoRoot 'Modules') -Destination $Stage -Recurse
Copy-Item -LiteralPath (Join-Path $RepoRoot 'tools' 'Install-ARIDependencies.ps1') -Destination (Join-Path $Stage 'tools')
Copy-Item -LiteralPath (Join-Path $RepoRoot 'app' 'Start-ARILuxoft.ps1') -Destination (Join-Path $Stage 'app')
Copy-Item -LiteralPath (Join-Path $Source 'AppIcon.ico') -Destination $AppWindows
# Command files are written the way Windows writes them, whatever the checkout on this machine did to them.
foreach ($Name in 'ari-luxoft.cmd', 'ari-luxoft-window.cmd') {
    $Text = [System.IO.File]::ReadAllText((Join-Path $Source $Name)).Replace("`r`n", "`n").Replace("`n", "`r`n")
    [System.IO.File]::WriteAllText((Join-Path $AppWindows $Name), $Text, [System.Text.ASCIIEncoding]::new())
}
# The licensed typeface never goes into something that is handed out.
Get-ChildItem -Path $Stage -Recurse -Filter 'GT-Standard-*.otf' | Remove-Item -Force

$Zip = Join-Path $OutDir "ARI-Luxoft-$FullVersion-windows.zip"
if (Test-Path -LiteralPath $Zip) { Remove-Item -LiteralPath $Zip -Force }
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::CreateFromDirectory($Stage, $Zip, [System.IO.Compression.CompressionLevel]::Optimal, $true)

$Compiler = $null
$Setup = $null
if ($IsWindows) {
    $Candidates = @(
        $InnoSetupCompiler
        (Get-Command 'ISCC.exe' -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1 -ExpandProperty Source)
        $(if (${env:ProgramFiles(x86)}) { Join-Path ${env:ProgramFiles(x86)} 'Inno Setup 6' 'ISCC.exe' })
        $(if ($env:ProgramFiles) { Join-Path $env:ProgramFiles 'Inno Setup 6' 'ISCC.exe' })
        $(if ($env:LOCALAPPDATA) { Join-Path $env:LOCALAPPDATA 'Programs' 'Inno Setup 6' 'ISCC.exe' })
    )
    $Compiler = $Candidates | Where-Object { $_ -and (Test-Path -LiteralPath $_ -PathType Leaf) } | Select-Object -First 1
}
if ($Compiler) {
    $Setup = Join-Path $OutDir "ARI-Luxoft-$FullVersion-setup.exe"
    if (Test-Path -LiteralPath $Setup) { Remove-Item -LiteralPath $Setup -Force }
    $Log = & $Compiler '/Qp' "/DAppVersion=$FullVersion" "/DNumericVersion=$Numeric" "/DSourceDir=$Stage" "/DOutputDir=$OutDir" (Join-Path $Source 'installer.iss') 2>&1
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $Setup)) {
        $Log | ForEach-Object { Write-Host $_ }
        throw "The Inno Setup compiler failed with exit code $LASTEXITCODE."
    }
}
elseif ($RequireInstaller) {
    throw 'The installer was required, but the Inno Setup compiler (ISCC.exe) was not found. It runs on Windows only; install Inno Setup 6 or pass -InnoSetupCompiler.'
}
else {
    Write-Warning 'The installer was not built: it needs Windows and the Inno Setup 6 compiler (ISCC.exe). The zip was written.'
}

$Hash = { param($Path) if ($Path) { (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant() } }
[PSCustomObject]@{ Version = $FullVersion; Commit = $Commit; Stage = $Stage; Zip = $Zip; ZipSha256 = (& $Hash $Zip); Installer = $Setup; InstallerSha256 = (& $Hash $Setup); Compiler = $Compiler }

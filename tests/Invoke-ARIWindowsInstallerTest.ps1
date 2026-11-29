<#
.Synopsis
Installs the Windows installer of the Luxoft fork without questions, checks what it put on the machine, starts the
installed launcher, uninstalls, and checks that nothing is left.

.DESCRIPTION
The installer is run for the current user only, into a folder whose name contains a space, the way a person
without administrator rights would install it. The checks are: the files are there, Windows lists the program
with the right version, the Start menu entry points at the installed launcher, the launcher starts the guided
run from the installed folder, and after the uninstaller ran the folder, the Start menu entry and the list
entry are gone.

Before it is started, the installer file gets the mark Windows puts on a download. The script then checks that
none of the installed files carries that mark and that the launcher runs under the RemoteSigned execution
policy, which refuses unsigned scripts that do carry it.

The installer and the uninstaller are started directly, not through the Windows shell, so no SmartScreen or
"Open File" dialog appears; what those dialogs say to a person is outside what this script can check.

The script is meant for the CI workflow and for a test machine. It stops without doing anything when ARI Luxoft
is installed on the machine already, because the last thing it does is uninstall.

Exit code 0 when every check passes, 1 when one fails, 2 when it could not start.

.EXAMPLE
pwsh ./tests/Invoke-ARIWindowsInstallerTest.ps1 -Installer .\out\ARI-Luxoft-3.6.16-luxoft1-setup.exe
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Installer,
    [string]$WorkDir = (Join-Path ([System.IO.Path]::GetTempPath()) ('ari-installer-' + [guid]::NewGuid().ToString('N')))
)

$ErrorActionPreference = 'Stop'
if (-not $IsWindows) { Write-Warning 'The installer runs on Windows only. Nothing was tested.'; exit 2 }
$RepoRoot = Split-Path $PSScriptRoot -Parent
$Data = Import-PowerShellDataFile -LiteralPath (Join-Path $RepoRoot 'AzureResourceInventory.psd1')
$FullVersion = [string]$Data.ModuleVersion + $(if ($Data.PrivateData.PSData.Prerelease) { '-' + $Data.PrivateData.PSData.Prerelease })
$Script = [System.IO.File]::ReadAllText((Join-Path $RepoRoot 'app' 'windows' 'installer.iss'))
$AppId = [regex]::Match($Script, '(?m)^AppId=\{(\{[0-9A-Fa-f-]{36}\})').Groups[1].Value
if (-not $AppId) { Write-Warning 'The application ID could not be read from installer.iss.'; exit 2 }
$KeyName = 'Software\Microsoft\Windows\CurrentVersion\Uninstall\' + $AppId + '_is1'
if ((Test-Path -LiteralPath "HKCU:\$KeyName") -or (Test-Path -LiteralPath "HKLM:\$KeyName")) {
    Write-Warning 'ARI Luxoft is installed on this machine already. This test uninstalls at its end, so it does not run here.'
    exit 2
}
$Installer = (Resolve-Path -LiteralPath $Installer).Path
New-Item -ItemType Directory -Path $WorkDir -Force | Out-Null
$Target = Join-Path $WorkDir 'ARI Luxoft test'
$Shortcut = Join-Path ([Environment]::GetFolderPath('Programs')) 'ARI Luxoft.lnk'
$Failures = [System.Collections.Generic.List[string]]::new()
function Start-Quietly {
    # Starts a program without the shell and waits for it. Returns its exit code.
    param([string]$Path, [string]$Arguments)
    $StartInfo = [System.Diagnostics.ProcessStartInfo]::new($Path, $Arguments)
    $StartInfo.UseShellExecute = $false
    $Started = [System.Diagnostics.Process]::Start($StartInfo)
    if (-not $Started.WaitForExit(240000)) { try { $Started.Kill($true) } catch { }; return -1 }
    $Started.ExitCode
}
function Confirm-That {
    param($Condition, [string]$What)
    if ($Condition) { Write-Host ('  ok    ' + $What) } else { $Failures.Add($What); Write-Host ('  FAIL  ' + $What) -ForegroundColor Red }
}

Write-Host 'The installer file'
$Info = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($Installer)
$Numeric = '{0}.{1}.{2}.{3}' -f $Info.FileMajorPart, $Info.FileMinorPart, $Info.FileBuildPart, $Info.FilePrivatePart
Confirm-That ($Numeric.StartsWith([string]$Data.ModuleVersion + '.')) "its version resource, $Numeric, carries the module version"
# For the record: the installer is not signed, and this line says so in the log of every run.
Write-Host ('        Authenticode status: ' + (Get-AuthenticodeSignature -LiteralPath $Installer).Status)
Write-Host ('        SHA-256: ' + (Get-FileHash -LiteralPath $Installer -Algorithm SHA256).Hash.ToLowerInvariant())

Write-Host ('        Execution policy of this machine: ' + ((Get-ExecutionPolicy -List | ForEach-Object { '{0}={1}' -f $_.Scope, $_.ExecutionPolicy }) -join ', '))

Write-Host 'Installation for the current user, without questions, from a copy marked as downloaded'
$Marked = Join-Path $WorkDir (Split-Path $Installer -Leaf)
Copy-Item -LiteralPath $Installer -Destination $Marked
Set-Content -LiteralPath $Marked -Stream 'Zone.Identifier' -Value '[ZoneTransfer]', 'ZoneId=3'
Confirm-That ([bool](Get-Item -LiteralPath $Marked -Stream 'Zone.Identifier' -ErrorAction SilentlyContinue)) 'the copy of the installer carries the download mark'
$InstallLog = Join-Path $WorkDir 'install.log'
$ExitCode = Start-Quietly $Marked ('/VERYSILENT /SUPPRESSMSGBOXES /NORESTART /SP- /CURRENTUSER /DIR="' + $Target + '" /LOG="' + $InstallLog + '"')
Confirm-That ($ExitCode -eq 0) "the installer ended with exit code 0 (it was $ExitCode)"
foreach ($Relative in 'AzureResourceInventory.psd1', 'AzureResourceInventory.psm1', 'dependencies.lock.psd1', 'LICENSE', 'app\Start-ARILuxoft.ps1', 'app\windows\ari-luxoft.cmd', 'app\windows\ari-luxoft-window.cmd', 'app\windows\AppIcon.ico', 'tools\Install-ARIDependencies.ps1', 'Modules\Public\PublicFunctions\Invoke-ARI.ps1', 'Modules\Private\5.LuxoftFunctions\Data\checks.json', 'unins000.exe') {
    Confirm-That (Test-Path -LiteralPath (Join-Path $Target $Relative)) "installed: $Relative"
}
$Entry = Get-ItemProperty -LiteralPath "HKCU:\$KeyName" -ErrorAction SilentlyContinue
Confirm-That ($Entry -and $Entry.DisplayVersion -eq $FullVersion) "Windows lists the program for this user with version $FullVersion"
Confirm-That (-not (Test-Path -LiteralPath "HKLM:\$KeyName")) 'and not for the whole machine'
Confirm-That (Test-Path -LiteralPath $Shortcut) 'the Start menu entry exists'
if (Test-Path -LiteralPath $Shortcut) {
    $Link = (New-Object -ComObject WScript.Shell).CreateShortcut($Shortcut)
    Confirm-That ($Link.TargetPath -eq (Join-Path $Target 'app\windows\ari-luxoft-window.cmd')) 'and points at the installed launcher'
}

if (Test-Path -LiteralPath $Target) {
    $Installed = @(Get-ChildItem -LiteralPath $Target -Recurse -File)
    $WithMark = @($Installed | Where-Object { Get-Item -LiteralPath $_.FullName -Stream 'Zone.Identifier' -ErrorAction SilentlyContinue })
    Confirm-That ($Installed.Count -gt 150 -and $WithMark.Count -eq 0) "none of the $($Installed.Count) installed files carries the download mark"
}

Write-Host 'The installed launcher, under the RemoteSigned execution policy'
$Launcher = Join-Path $Target 'app\windows\ari-luxoft.cmd'
$SavedPolicy = $env:PSExecutionPolicyPreference
$env:PSExecutionPolicyPreference = 'RemoteSigned'
if (Test-Path -LiteralPath $Launcher) {
    $Out = & $Launcher -Version
    Confirm-That ($LASTEXITCODE -eq 0 -and [string]$Out -eq "ari-luxoft $FullVersion") "it reports its version: $Out"
    $Out = & $Launcher -TenantID 'not a tenant' -NonInteractive
    Confirm-That ($LASTEXITCODE -eq 2 -and ($Out -join ' ') -like '*neither a tenant ID nor a domain name*') 'it passes arguments with spaces on and returns the exit code of the guided run'
    $Policy = & (Get-Process -Id $PID).Path -NoLogo -NoProfile -Command 'Get-ExecutionPolicy'
    Confirm-That ([string]$Policy -eq 'RemoteSigned') "the policy in effect for these starts was $Policy"
}
$env:PSExecutionPolicyPreference = $SavedPolicy

Write-Host 'Removal'
$Uninstaller = Join-Path $Target 'unins000.exe'
if (Test-Path -LiteralPath $Uninstaller) {
    $ExitCode = Start-Quietly $Uninstaller '/VERYSILENT /SUPPRESSMSGBOXES /NORESTART'
    Confirm-That ($ExitCode -eq 0) "the uninstaller ended with exit code 0 (it was $ExitCode)"
    # The uninstaller finishes its work from a copy of itself; give that copy a moment.
    for ($i = 0; $i -lt 60 -and (Test-Path -LiteralPath $Target); $i++) { Start-Sleep -Seconds 1 }
}
Confirm-That (-not (Test-Path -LiteralPath $Target)) 'the installation folder is gone'
Confirm-That (-not (Test-Path -LiteralPath $Shortcut)) 'the Start menu entry is gone'
Confirm-That (-not (Test-Path -LiteralPath "HKCU:\$KeyName")) 'Windows no longer lists the program'

Write-Host ''
Write-Host ("{0} checks failed." -f $Failures.Count)
if ($Failures.Count -gt 0) {
    if (Test-Path -LiteralPath $InstallLog) { Write-Host '--- installer log'; Get-Content -LiteralPath $InstallLog | Select-Object -Last 60 | ForEach-Object { Write-Host $_ } }
    exit 1
}
Remove-Item -LiteralPath $WorkDir -Recurse -Force -ErrorAction SilentlyContinue
exit 0

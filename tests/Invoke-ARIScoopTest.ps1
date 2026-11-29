<#
.Synopsis
Installs the fork with Scoop from a bucket, checks what Scoop put on the machine, starts the command, and
uninstalls.

.DESCRIPTION
The bucket is added from a git repository, by default this checkout, under a name of its own, so the manifest
that is tested is the one in the checkout. Scoop then does what it does for a user: it downloads the archive of
the commit the manifest names from GitHub, compares its hash, installs PowerShell as a dependency, and creates
the command and the Start menu entry. The checks are: the files are there in the version of the manifest, none
carries the download mark, the command reports its version from PowerShell and from the classic command prompt,
it returns the exit code of the guided run, also when it is started with the PowerShell Scoop installed, and after the uninstallation the folder, the command and the Start
menu entry are gone.

The script needs Scoop and git. It is meant for the CI workflow and for a test machine, and it stops without
doing anything when ari-luxoft is installed with Scoop already, because the last thing it does is uninstall.

Exit code 0 when every check passes, 1 when one fails, 2 when it could not start.

.EXAMPLE
pwsh ./tests/Invoke-ARIScoopTest.ps1
#>
[CmdletBinding()]
param(
    # A git repository with the manifest in its bucket folder: a path or an address.
    [string]$BucketSource = (Split-Path $PSScriptRoot -Parent)
)

# Scoop runs inside this session and reports through its own messages; its results are checked one by one below.
$ErrorActionPreference = 'Continue'
if (-not $IsWindows) { Write-Warning 'Scoop runs on Windows only. Nothing was tested.'; exit 2 }
$ScoopRoot = if ($env:SCOOP) { $env:SCOOP } else { Join-Path $HOME 'scoop' }
$Shims = Join-Path $ScoopRoot 'shims'
if (($env:PATH -split ';') -notcontains $Shims) { $env:PATH = $Shims + ';' + $env:PATH }
if (-not (Get-Command scoop -ErrorAction SilentlyContinue)) { Write-Warning 'Scoop was not found. Nothing was tested.'; exit 2 }
$AppDir = Join-Path $ScoopRoot 'apps' 'ari-luxoft'
if (Test-Path -LiteralPath $AppDir) { Write-Warning 'ari-luxoft is installed with Scoop already. This test uninstalls at its end, so it does not run here.'; exit 2 }

$RepoRoot = Split-Path $PSScriptRoot -Parent
$Manifest = [System.IO.File]::ReadAllText((Join-Path $RepoRoot 'bucket' 'ari-luxoft.json')) | ConvertFrom-Json
$Bucket = 'ari-luxoft-ci'
$Shortcut = Join-Path ([Environment]::GetFolderPath('Programs')) 'Scoop Apps' 'ARI Luxoft.lnk'
$Failures = [System.Collections.Generic.List[string]]::new()
function Confirm-That {
    param($Condition, [string]$What)
    if ($Condition) { Write-Host ('  ok    ' + $What) } else { $Failures.Add($What); Write-Host ('  FAIL  ' + $What) -ForegroundColor Red }
}

# Scoop accepts addresses only, so a folder is handed over as a file address.
if (Test-Path -LiteralPath $BucketSource -PathType Container) { $BucketSource = ([System.Uri](Resolve-Path -LiteralPath $BucketSource).Path).AbsoluteUri }
Write-Host "Bucket from $BucketSource"
scoop bucket add $Bucket $BucketSource
Confirm-That (Test-Path -LiteralPath (Join-Path $ScoopRoot 'buckets' $Bucket 'bucket' 'ari-luxoft.json')) 'Scoop cloned the bucket and it holds the manifest'

Write-Host 'Installation'
scoop install "$Bucket/ari-luxoft"
$Current = Join-Path $AppDir 'current'
Confirm-That (Test-Path -LiteralPath (Join-Path $AppDir $Manifest.version)) "Scoop installed version $($Manifest.version)"
foreach ($Relative in 'AzureResourceInventory.psd1', 'dependencies.lock.psd1', 'app\Start-ARILuxoft.ps1', 'app\windows\ari-luxoft.cmd', 'tools\Install-ARIDependencies.ps1', 'Modules\Public\PublicFunctions\Invoke-ARI.ps1') {
    Confirm-That (Test-Path -LiteralPath (Join-Path $Current $Relative)) "installed: $Relative"
}
Confirm-That (Test-Path -LiteralPath (Join-Path $ScoopRoot 'apps' 'pwsh' 'current' 'pwsh.exe')) 'PowerShell came as a dependency'
if (Test-Path -LiteralPath $Current) {
    $Installed = @(Get-ChildItem -LiteralPath $Current -Recurse -File)
    $WithMark = @($Installed | Where-Object { Get-Item -LiteralPath $_.FullName -Stream 'Zone.Identifier' -ErrorAction SilentlyContinue })
    Confirm-That ($Installed.Count -gt 150 -and $WithMark.Count -eq 0) "none of the $($Installed.Count) installed files carries the download mark"
}
Confirm-That (Test-Path -LiteralPath $Shortcut) 'the Start menu entry exists'
if (Test-Path -LiteralPath $Shortcut) {
    $Link = (New-Object -ComObject WScript.Shell).CreateShortcut($Shortcut)
    Confirm-That ($Link.TargetPath -like (Join-Path $AppDir '*\app\windows\ari-luxoft-window.cmd')) 'and points at the installed launcher'
}

Write-Host 'The command'
$Command = Get-Command ari-luxoft -ErrorAction SilentlyContinue | Select-Object -First 1
Confirm-That ($Command -and $Command.Source -like (Join-Path $Shims '*')) "ari-luxoft resolves to $($Command.Source)"
$Found = (Get-Command pwsh.exe -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1).Source
Write-Host "        The first pwsh.exe in PATH, which the launcher will use, is $Found"
Write-Host ('        Execution policy of this machine: ' + ((Get-ExecutionPolicy -List | ForEach-Object { '{0}={1}' -f $_.Scope, $_.ExecutionPolicy }) -join ', '))
if ($Command) {
    $Out = ari-luxoft -Version
    Confirm-That ($LASTEXITCODE -eq 0 -and [string]$Out -eq "ari-luxoft $($Manifest.version)") "from PowerShell it reports its version: $Out"
    $Out = ari-luxoft -TenantID 'not a tenant' -NonInteractive
    Confirm-That ($LASTEXITCODE -eq 2 -and ($Out -join ' ') -like '*neither a tenant ID nor a domain name*') 'it passes arguments with spaces on and returns the exit code of the guided run'
    $Out = & $env:ComSpec /d /c 'ari-luxoft -Version'
    Confirm-That ($LASTEXITCODE -eq 0 -and [string]$Out -eq "ari-luxoft $($Manifest.version)") "from the command prompt it reports its version: $Out"
    # On a machine that has another PowerShell 7 earlier in PATH the starts above used that one. This start
    # names the PowerShell Scoop installed, which is the one a machine without another would use.
    $env:ARI_LUXOFT_PWSH = Join-Path $ScoopRoot 'apps' 'pwsh' 'current' 'pwsh.exe'
    try {
        $Out = ari-luxoft -TenantID 'not a tenant' -NonInteractive
        Confirm-That ($LASTEXITCODE -eq 2 -and ($Out -join ' ') -like '*neither a tenant ID nor a domain name*') 'started with the PowerShell that Scoop installed, it behaves the same'
    }
    finally { Remove-Item Env:ARI_LUXOFT_PWSH -ErrorAction SilentlyContinue }
}

Write-Host 'Removal'
scoop uninstall ari-luxoft
Confirm-That (-not (Test-Path -LiteralPath $AppDir)) 'the installation folder is gone'
Confirm-That (-not (Test-Path -LiteralPath (Join-Path $Shims 'ari-luxoft.cmd'))) 'the command is gone'
Confirm-That (-not (Test-Path -LiteralPath $Shortcut)) 'the Start menu entry is gone'
scoop bucket rm $Bucket

Write-Host ''
Write-Host ("{0} checks failed." -f $Failures.Count)
if ($Failures.Count -gt 0) { exit 1 }
exit 0

<#
.Synopsis
Runs PSScriptAnalyzer over the files the Luxoft fork added, and fails on errors.

.DESCRIPTION
Only fork-owned files are analysed. The upstream files carry several thousand findings of their own (review
finding F-09); linting them here would bury anything new. Warnings are printed, errors fail the run.
The script does not install PSScriptAnalyzer. When the module is not present it says so and exits with code 2.
#>
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$RepoRoot = Split-Path $PSScriptRoot -Parent
if (-not (Get-Module -ListAvailable -Name PSScriptAnalyzer)) {
    Write-Warning 'PSScriptAnalyzer is not installed. Nothing was analysed.'
    exit 2
}
$Targets = @(
    Get-ChildItem -Path (Join-Path $RepoRoot 'Modules' 'Private' '5.LuxoftFunctions') -Filter '*.ps1' -File
    Get-Item -LiteralPath (Join-Path $RepoRoot 'Modules' 'Private' '3.ReportingFunctions' 'Export-ARIHtmlReport.ps1')
    Get-ChildItem -Path (Join-Path $RepoRoot 'tools') -Filter '*.ps1' -File
    Get-ChildItem -Path (Join-Path $RepoRoot 'app') -Filter '*.ps1' -File
    Get-ChildItem -Path (Join-Path $RepoRoot 'tests') -Filter '*.ps1' -File
)
# Write-Host is how the upstream tool talks to its operator and the fork follows it; plural nouns and
# ShouldProcess on small private helpers are style choices, not defects.
$Exclude = 'PSAvoidUsingWriteHost', 'PSUseSingularNouns', 'PSUseShouldProcessForStateChangingFunctions', 'PSUseBOMForUnicodeEncodedFile'
$Findings = foreach ($Target in $Targets) { Invoke-ScriptAnalyzer -Path $Target.FullName -ExcludeRule $Exclude }
$Findings | Sort-Object Severity, ScriptName, Line | Format-Table Severity, RuleName, ScriptName, Line, Message -AutoSize -Wrap | Out-String -Width 220 | Write-Host
$Errors = @($Findings | Where-Object { $_.Severity -in 'Error', 'ParseError' })
Write-Host ("Files: {0}  findings: {1}  errors: {2}" -f $Targets.Count, @($Findings).Count, $Errors.Count)
if ($Errors.Count -gt 0) { exit 1 }

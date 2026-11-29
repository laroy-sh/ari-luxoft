<#
.Synopsis
Module for Reporting Results Output

.DESCRIPTION
This script outputs the results of the Azure Resource Inventory report generation.

.Link
https://github.com/microsoft/ARI/Modules/Private/3.ReportingFunctions/StyleFunctions/Out-ARIReportResults.ps1

.COMPONENT
This PowerShell Module is part of Azure Resource Inventory (ARI)

.NOTES
Version: 3.6.0
First Release Date: 15th Oct, 2024
Authors: Claudio Merola
#>

function Out-ARIReportResults {
    param (
        [string]$Measure,
        [string]$ResourcesCount,
        [string]$TotalRes,
        [string]$File,
        [string]$AdvisoryData,
        [string]$PolicyData,
        [string]$SecurityCenterData,
        [string]$DDFile,
        $SkipAdvisory,
        $SkipPolicy,
        $SecurityCenter,
        $SkipAPIs,
        $SkipDiagram,
        $Dxc
    )

    Write-Host ('Report Complete. Total Runtime was: ') -NoNewline -ForegroundColor Green
    Write-Host $Measure -ForegroundColor Cyan
    Write-Host ('Total Resources on Azure: ') -NoNewline
    Write-Host $ResourcesCount -ForegroundColor Cyan
    Write-Host $(if ([string]::IsNullOrEmpty($File)) { 'Total Resources in the report: ' } else { 'Total Resources on Excel: ' }) -NoNewline
    Write-Host $TotalRes -ForegroundColor Cyan
    if (!$SkipAdvisory.IsPresent)
        {
            if(![string]::IsNullOrEmpty($AdvisoryData))
            {
                Write-Host ('Total Advisories: ') -NoNewline
                write-host $AdvisoryData -ForegroundColor Cyan
            }
        }
    if (!$SkipPolicy.IsPresent -and !$SkipAPIs.IsPresent)
        {
            if(![string]::IsNullOrEmpty($PolicyData))
                {
                    Write-Host ('Total Policies: ') -NoNewline
                    write-host $PolicyData -ForegroundColor Cyan
                }
        }
    if ($SecurityCenter.IsPresent)
        {
            if(![string]::IsNullOrEmpty($SecurityCenterData))
                {
                    Write-Host ('Total Security Advisories: ' + $SecurityCenterData)
                }
        }

    Write-Host ''
    if (![string]::IsNullOrEmpty($File))
        {
            Write-Host ('Excel file saved at: ') -NoNewline
            write-host $File -ForegroundColor Cyan
            Write-Host ''
        }

    # DXC fork: outputs the fork adds to a run
    if ($Dxc)
        {
            if ($Dxc.Findings -or $Dxc.HtmlFile -or $Dxc.SnapshotFile)
                {
                    Write-Host ('Findings from checks: ') -NoNewline
                    Write-Host ([string]$Dxc.Findings) -ForegroundColor Cyan
                }
            Write-Host ('Collection gaps recorded: ') -NoNewline
            Write-Host ([string]$Dxc.Gaps) -ForegroundColor $(if ($Dxc.Gaps) { 'Yellow' } else { 'Cyan' })
            foreach ($Line in @(@('HTML report saved at: ', $Dxc.HtmlFile), @('Snapshot saved at: ', $Dxc.SnapshotFile), @('Drift report saved at: ', $Dxc.DriftFile), @('Evidence manifest saved at: ', $Dxc.ManifestFile), @('Manifest signature saved at: ', $Dxc.SignatureFile)))
                {
                    if ($Line[1])
                        {
                            Write-Host $Line[0] -NoNewline
                            Write-Host $Line[1] -ForegroundColor Cyan
                        }
                }
            Write-Host ''
        }

    if(!$SkipDiagram.IsPresent)
        {
            Write-Host ('Draw.io Diagram file saved at: ') -NoNewline
            write-host $DDFile -ForegroundColor Cyan
            Write-Host ''
        }
}
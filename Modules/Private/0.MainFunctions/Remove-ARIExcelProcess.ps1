<#
.Synopsis
Forcefully stops Excel process.

.DESCRIPTION
This module forcefully stops the Excel process.

.Link
https://github.com/microsoft/ARI/Modules/Private/0.MainFunctions/Remove-ARIExcelProcess.ps1

.COMPONENT
This PowerShell Module is part of Azure Resource Inventory (ARI)

.NOTES
Version: 3.6.0
First Release Date: 15th Oct, 2024
Authors: Claudio Merola

#>

function Set-ARIExcelBaseline {
    # Luxoft fork (F-10): remember the Excel processes that were already running before this run started one.
    $Script:ARIExcelBaseline = @(Get-Process -Name "excel" -ErrorAction Ignore | ForEach-Object { $_.Id })
}

function Remove-ARIExcelProcess {

    # Luxoft fork (F-10): stop only automation instances that appeared during this run. Upstream stopped every
    # Excel process started with /automation, including ones that belong to other tools.
    $Baseline = @($Script:ARIExcelBaseline)
    $Mine = Get-Process -Name "excel" -ErrorAction Ignore | Where-Object { $_.CommandLine -like '*/automation*' -and $Baseline -notcontains $_.Id }
    if ($Mine)
        {
            Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss') + ' - Stopping Excel process.')
            $Mine | Stop-Process -Force
        }
}

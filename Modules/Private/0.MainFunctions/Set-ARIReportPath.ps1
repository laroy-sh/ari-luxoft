<#
.Synopsis
Set the report path for Azure Resource Inventory

.DESCRIPTION
This module sets the default paths for report generation in Azure Resource Inventory.

.Link
https://github.com/microsoft/ARI/Modules/Private/0.MainFunctions/Set-ARIReportPath.ps1

.COMPONENT
This PowerShell Module is part of Azure Resource Inventory (ARI)

.NOTES
Version: 3.6.0
First Release Date: 15th Oct, 2024
Authors: Claudio Merola

#>
function Set-ARIReportPath {
    Param($ReportDir)

    # Luxoft fork (F-04): the default is the user's profile on every platform. Upstream used C:\AzureResourceInventory,
    # which other local users of a shared Windows host can read and modify.
    $IsDefault = $false
    if ($ReportDir)
        {
            $DefaultPath = $ReportDir
        }
    else
        {
            $DefaultPath = Join-Path "$HOME" "AzureResourceInventory"
            $IsDefault = $true
        }
    $DiagramCache = Join-Path $DefaultPath "DiagramCache"
    $ReportCache = Join-Path $DefaultPath 'ReportCache'

    $ReportPath = @{
        'DefaultPath' = $DefaultPath;
        'DiagramCache' = $DiagramCache;
        'ReportCache' = $ReportCache;
        'IsDefault' = $IsDefault
    }

    return $ReportPath
}

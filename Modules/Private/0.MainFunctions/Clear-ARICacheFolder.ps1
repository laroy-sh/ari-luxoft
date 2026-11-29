<#
.Synopsis
Clear cache folder for Azure Resource Inventory

.DESCRIPTION
This module clears the cache folder for Azure Resource Inventory.

.Link
https://github.com/microsoft/ARI/Modules/Private/0.MainFunctions/Clear-ARICacheFolder.ps1

.COMPONENT
This PowerShell Module is part of Azure Resource Inventory (ARI)

.NOTES
Version: 3.6.0
First Release Date: 15th Oct, 2024
Authors: Claudio Merola

#>

function Clear-ARICacheFolder {
    Param($ReportCache)

    # Luxoft fork (F-10): remove only the cache files this tool writes, and only directly in the cache folder.
    # Upstream force-deleted everything below it, whatever the folder happened to contain.
    Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Clearing Cache Folder.')
    $CacheFiles = Get-ChildItem -Path $ReportCache -File -ErrorAction SilentlyContinue | Where-Object { $_.Extension -in '.json', '.htmlextra' }
    Foreach ($CacheFile in $CacheFiles)
        {
            Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Removing Cache File: '+$CacheFile.FullName)
            Remove-Item -LiteralPath $CacheFile.FullName -Force
        }
}

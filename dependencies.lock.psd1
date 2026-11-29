# Pinned dependencies of the Luxoft fork of Azure Resource Inventory.
#
# These are the versions that were current on the PowerShell Gallery on 2026-11-29. The CI workflow installs
# them and runs the simulated run with them; no run against a live tenant has been made with this set yet. Change a version here
# only together with a test run, and commit both.
#
# tools/Install-ARIDependencies.ps1 installs exactly these versions. Invoke-ARI warns when a different version
# is loaded, and the evidence manifest records the versions that were actually used.
@{
    Repository = 'PSGallery'
    Modules    = @(
        @{ Name = 'Az.Accounts';       Version = '5.5.5' }
        @{ Name = 'Az.ResourceGraph';  Version = '1.3.0' }
        @{ Name = 'Az.Storage';        Version = '9.8.0' }
        @{ Name = 'Az.Compute';        Version = '11.12.0' }
        @{ Name = 'Az.Monitor';        Version = '8.1.0' }
        @{ Name = 'Az.CostManagement'; Version = '0.4.2' }
        # Needed for the Excel workbook only. A run with -SkipExcel does not load it.
        @{ Name = 'ImportExcel';       Version = '7.8.10'; Optional = $true }
    )
}

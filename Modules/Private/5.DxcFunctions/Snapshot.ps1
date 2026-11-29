<#
.Synopsis
Run snapshots and run-to-run drift for the DXC Luxoft fork.

.DESCRIPTION
Export-ARISnapshot writes the inventory of a run as one JSON file: the sheets as they appear in the report,
the findings of the declarative checks and the collection gaps. Compare-ARISnapshot reads an earlier snapshot
and reports what was added, removed or changed since, and which findings are new or gone.

A snapshot holds the whole inventory. It needs the same handling as the report itself.

.COMPONENT
This PowerShell Module is part of Azure Resource Inventory (ARI) - DXC Luxoft fork.
#>

function New-ARISnapshot {
    <# Builds the snapshot object. Only inventory and governance sheets are kept; derived sheets are left out. #>
    Param($Sheets, $Findings, $Coverage, [string]$TenantID, [string]$Scope, [string]$ModuleVersion, [datetime]$Generated = (Get-Date))

    $Kept = foreach ($Sheet in $Sheets) {
        if ($Sheet.kind -notin 'inventory', 'governance') { continue }
        [ordered]@{ name = $Sheet.name; cat = $Sheet.cat; kind = $Sheet.kind; cols = @($Sheet.cols); rows = @($Sheet.rows) }
    }
    $Compact = foreach ($Finding in @($Findings)) {
        [ordered]@{ check = $Finding.'Check ID'; severity = $Finding.Severity; sheet = $Finding.Sheet; id = $Finding.ID; name = $Finding.Name; group = $Finding.'Resource Group'; subscription = $Finding.Subscription; column = $Finding.Column; value = $Finding.Value; title = $Finding.Check }
    }
    return [ordered]@{
        schema        = 'ari-snapshot/1'
        generated     = $Generated.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
        tenantId      = $TenantID
        scope         = $Scope
        moduleVersion = $ModuleVersion
        sheets        = @($Kept)
        findings      = @($Compact)
        coverage      = @($Coverage)
    }
}

function Export-ARISnapshot {
    Param([Parameter(Mandatory)]$Snapshot, [Parameter(Mandatory)][string]$File)
    $Json = $Snapshot | ConvertTo-Json -Depth 8 -Compress
    [System.IO.File]::WriteAllText($File, $Json, [System.Text.UTF8Encoding]::new($false))
    return $File
}

function Get-ARISnapshotIndex {
    <# Sheet name -> resource ID (lower case) -> list of rows as ordered column/value maps. Sheets without an ID column are skipped. #>
    Param($Snapshot, [string[]]$IgnoreColumns)

    $Index = @{}; $Skipped = [System.Collections.Generic.List[string]]::new()
    foreach ($Sheet in @($Snapshot.sheets)) {
        if ($Sheet.kind -ne 'inventory') { continue }
        $Columns = @($Sheet.cols)
        $IdAt = [array]::IndexOf($Columns, 'ID')
        if ($IdAt -lt 0) { $Skipped.Add([string]$Sheet.name); continue }
        $Map = @{}
        foreach ($Row in @($Sheet.rows)) {
            $Key = ([string]$Row[$IdAt]).ToLowerInvariant()
            if ($Key -eq '') { continue }
            $Record = [ordered]@{}
            for ($i = 0; $i -lt $Columns.Count; $i++) {
                if ($IgnoreColumns -contains $Columns[$i]) { continue }
                $Value = $Row[$i]
                $Record[$Columns[$i]] = if ($null -eq $Value) { '' } elseif ($Value -is [bool]) { if ($Value) { 'true' } else { 'false' } } else { [string]$Value }
            }
            if (-not $Map.ContainsKey($Key)) { $Map[$Key] = [System.Collections.Generic.List[object]]::new() }
            $Map[$Key].Add($Record)
        }
        $Index[[string]$Sheet.name] = $Map
    }
    return [PSCustomObject]@{ Index = $Index; Skipped = @($Skipped) }
}

function Compare-ARISnapshot {
    <#
    Compares two snapshots of the same tenant. Returns a summary and one row per change.
    A resource with several rows (one per tag or per rule) is compared as a set of rows.
    #>
    [CmdletBinding()]
    Param(
        [Parameter(Mandatory)]$Baseline,
        [Parameter(Mandatory)]$Current,
        [string[]]$IgnoreColumns = @('Resource U', 'Used Capacity (GB)', 'Consumed IPs', 'Available IPs', 'Remaining Quota', 'Remaining Quota (vCPUs)', 'Power State', 'Cluster Power State', 'Node Pool Power State'),
        [switch]$Force
    )

    $BaselineName = ''
    if ($Baseline -is [string]) {
        if (-not (Test-Path -LiteralPath $Baseline)) { throw "Baseline snapshot not found: $Baseline" }
        $BaselineName = Split-Path $Baseline -Leaf
        $Baseline = [System.IO.File]::ReadAllText($Baseline) | ConvertFrom-Json -AsHashtable
    }
    if ($Current -is [string]) {
        if (-not (Test-Path -LiteralPath $Current)) { throw "Snapshot not found: $Current" }
        $Current = [System.IO.File]::ReadAllText($Current) | ConvertFrom-Json -AsHashtable
    }
    if ($Baseline.schema -ne 'ari-snapshot/1') { throw "Baseline is not an ARI snapshot (schema '$($Baseline.schema)')." }
    if ($Current.schema -ne 'ari-snapshot/1') { throw "The snapshot to compare is not an ARI snapshot (schema '$($Current.schema)')." }
    if ($Baseline.tenantId -and $Current.tenantId -and $Baseline.tenantId -ne $Current.tenantId -and -not $Force) {
        throw "Baseline snapshot belongs to tenant $($Baseline.tenantId), this run is tenant $($Current.tenantId). Comparing them would report every resource as changed."
    }

    # ConvertFrom-Json turns the ISO time stamp into a DateTime; print it the same way on every machine.
    $BaselineTime = if ($Baseline.generated -is [datetime]) { $Baseline.generated.ToUniversalTime().ToString('yyyy-MM-dd HH:mm') + ' UTC' } else { [string]$Baseline.generated }

    $Old = Get-ARISnapshotIndex -Snapshot $Baseline -IgnoreColumns $IgnoreColumns
    $New = Get-ARISnapshotIndex -Snapshot $Current -IgnoreColumns $IgnoreColumns
    $Changes = [System.Collections.Generic.List[object]]::new()
    $Count = @{ Added = 0; Removed = 0; Changed = 0 }

    $Describe = {
        param($Change, $SheetName, $Key, $Record, $Field, $Before, $After)
        [PSCustomObject][ordered]@{ 'Change' = $Change; 'Sheet' = $SheetName; 'Name' = $Record['Name']; 'Resource Group' = $Record['Resource Group']; 'Subscription' = $Record['Subscription']; 'Field' = $Field; 'Before' = $Before; 'After' = $After; 'ID' = $Record['ID'] }
    }
    $Canonical = { param($Records, $Fields) @(foreach ($Record in $Records) { (@(foreach ($Field in $Fields) { [string]$Record[$Field] }) -join [char]31) }) | Sort-Object }

    $SheetNames = @($Old.Index.Keys) + @($New.Index.Keys) | Sort-Object -Unique
    foreach ($SheetName in $SheetNames) {
        $Was = if ($Old.Index.ContainsKey($SheetName)) { $Old.Index[$SheetName] } else { @{} }
        $Is = if ($New.Index.ContainsKey($SheetName)) { $New.Index[$SheetName] } else { @{} }
        foreach ($Key in $Is.Keys) {
            if (-not $Was.ContainsKey($Key)) { $Count.Added++; $Changes.Add((& $Describe 'Added' $SheetName $Key $Is[$Key][0] '' '' '')) ; continue }
            $Before = $Was[$Key]; $After = $Is[$Key]
            # Compare on the columns both snapshots know, so a new column in a later version is not a change.
            $Fields = @($After[0].Keys | Where-Object { $Before[0].Contains($_) })
            if (((& $Canonical $Before $Fields) -join [char]30) -eq ((& $Canonical $After $Fields) -join [char]30)) { continue }
            $Count.Changed++
            if ($Before.Count -eq 1 -and $After.Count -eq 1) {
                foreach ($Field in $Fields) {
                    if ([string]$Before[0][$Field] -cne [string]$After[0][$Field]) { $Changes.Add((& $Describe 'Changed' $SheetName $Key $After[0] $Field $Before[0][$Field] $After[0][$Field])) }
                }
            }
            else {
                # A resource with one row per tag, rule or address has no stable row order, so each field is compared
                # as the set of values it has across the rows of that resource.
                $Listed = $false
                foreach ($Field in $Fields) {
                    $ValuesBefore = @($Before | ForEach-Object { [string]$_[$Field] } | Sort-Object -Unique -CaseSensitive)
                    $ValuesAfter = @($After | ForEach-Object { [string]$_[$Field] } | Sort-Object -Unique -CaseSensitive)
                    if (($ValuesBefore -join [char]31) -cne ($ValuesAfter -join [char]31)) {
                        $Changes.Add((& $Describe 'Changed' $SheetName $Key $After[0] $Field ($ValuesBefore -join ' | ') ($ValuesAfter -join ' | ')))
                        $Listed = $true
                    }
                }
                # Same values per field but paired differently, or only the number of rows changed.
                if (-not $Listed) { $Changes.Add((& $Describe 'Changed' $SheetName $Key $After[0] 'rows' ("$($Before.Count) rows") ("$($After.Count) rows, values paired differently"))) }
            }
        }
        foreach ($Key in $Was.Keys) {
            if (-not $Is.ContainsKey($Key)) { $Count.Removed++; $Changes.Add((& $Describe 'Removed' $SheetName $Key $Was[$Key][0] '' '' '')) }
        }
    }

    # Findings: new and resolved, keyed by check, sheet, resource and column.
    $FindingKey = { param($F) (@($F.check, $F.sheet, $F.id, $F.column) -join '|').ToLowerInvariant() }
    $WasFinding = @{}; foreach ($Finding in @($Baseline.findings)) { $WasFinding[(& $FindingKey $Finding)] = $Finding }
    $IsFinding = @{}; foreach ($Finding in @($Current.findings)) { $IsFinding[(& $FindingKey $Finding)] = $Finding }
    $NewFindings = 0; $ResolvedFindings = 0
    foreach ($Key in $IsFinding.Keys) {
        if ($WasFinding.ContainsKey($Key)) { continue }
        $Finding = $IsFinding[$Key]; $NewFindings++
        $Changes.Add([PSCustomObject][ordered]@{ 'Change' = 'New finding'; 'Sheet' = $Finding.sheet; 'Name' = $Finding.name; 'Resource Group' = [string]$Finding.group; 'Subscription' = [string]$Finding.subscription; 'Field' = $Finding.column; 'Before' = ''; 'After' = ($Finding.check + ' ' + $Finding.title); 'ID' = $Finding.id })
    }
    foreach ($Key in $WasFinding.Keys) {
        if ($IsFinding.ContainsKey($Key)) { continue }
        $Finding = $WasFinding[$Key]; $ResolvedFindings++
        $Changes.Add([PSCustomObject][ordered]@{ 'Change' = 'Finding gone'; 'Sheet' = $Finding.sheet; 'Name' = $Finding.name; 'Resource Group' = [string]$Finding.group; 'Subscription' = [string]$Finding.subscription; 'Field' = $Finding.column; 'Before' = ($Finding.check + ' ' + $Finding.title); 'After' = ''; 'ID' = $Finding.id })
    }

    $Order = @{ 'New finding' = 0; 'Added' = 1; 'Removed' = 2; 'Changed' = 3; 'Finding gone' = 4 }
    return [PSCustomObject]@{
        Summary = [ordered]@{
            baseline         = $BaselineTime
            baselineFile     = $BaselineName
            scopeDiffers     = ([string]$Baseline.scope -ne [string]$Current.scope)
            added            = $Count.Added
            removed          = $Count.Removed
            changed          = $Count.Changed
            newFindings      = $NewFindings
            resolvedFindings = $ResolvedFindings
            notCompared      = @(@($Old.Skipped) + @($New.Skipped) | Sort-Object -Unique)
        }
        Changes = @($Changes | Sort-Object { $Order[$_.Change] }, 'Sheet', 'Name', 'Field')
    }
}

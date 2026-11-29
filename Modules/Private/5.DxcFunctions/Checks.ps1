<#
.Synopsis
Declarative configuration checks for the DXC Luxoft fork.

.DESCRIPTION
Upstream ARI marks noteworthy values with Excel conditional formatting: a text to look for and a column letter,
repeated in each of the 87 inventory modules. That works for a coloured cell and for nothing else.

Invoke-ARIChecks evaluates a checks file (Data/checks.json by default) against the report sheets. A check names
a sheet, a column, a comparison and a value, and carries a severity, a rationale and the controls it relates to.
Rows that match become findings. The highlight rules of the Excel report are kept for every column that no check
covers, at severity "info", so nothing the workbook colours is lost.

All evaluation happens here. The HTML page receives finished flags and does not evaluate rules itself.

.COMPONENT
This PowerShell Module is part of Azure Resource Inventory (ARI) - DXC Luxoft fork.
#>

function Get-ARIChecks {
    <# Loads and validates a checks file. Throws on a malformed file; an unknown sheet or column is not an error here. #>
    Param([string]$Path)

    if (-not $Path) { $Path = Join-Path $PSScriptRoot 'Data' 'checks.json' }
    if (-not (Test-Path -LiteralPath $Path)) { throw "Checks file not found: $Path" }
    $Document = [System.IO.File]::ReadAllText($Path) | ConvertFrom-Json -AsHashtable
    if ($Document.schema -ne 'ari-checks/1') { throw "Unsupported checks file schema '$($Document.schema)' in $Path. Expected 'ari-checks/1'." }

    $Operators = 'eq', 'ne', 'in', 'contains', 'gt', 'lt', 'notempty'
    $Severities = 'high', 'medium', 'low', 'info'
    $Seen = @{}
    foreach ($Check in $Document.checks) {
        foreach ($Field in 'id', 'sheet', 'column', 'op', 'severity', 'title') {
            if ([string]::IsNullOrWhiteSpace([string]$Check[$Field])) { throw "Checks file ${Path}: a check is missing '$Field' (id '$($Check.id)')." }
        }
        if ($Seen.ContainsKey($Check.id)) { throw "Checks file ${Path}: duplicate check id '$($Check.id)'." }
        $Seen[$Check.id] = $true
        if ($Operators -notcontains $Check.op) { throw "Checks file ${Path}: check '$($Check.id)' uses unknown operator '$($Check.op)'." }
        if ($Severities -notcontains $Check.severity) { throw "Checks file ${Path}: check '$($Check.id)' uses unknown severity '$($Check.severity)'." }
        if ($Check.op -ne 'notempty' -and -not $Check.ContainsKey('value')) { throw "Checks file ${Path}: check '$($Check.id)' needs a value." }
        foreach ($Control in @($Check.mcsb)) {
            if ($Control -and -not $Document.controls.ContainsKey($Control)) { throw "Checks file ${Path}: check '$($Check.id)' refers to control '$Control', which is not listed under 'controls'." }
        }
        foreach ($Point in @($Check.nis2)) {
            if ($Point -and -not $Document.nis2.ContainsKey($Point)) { throw "Checks file ${Path}: check '$($Check.id)' refers to NIS 2 point '$Point', which is not listed under 'nis2'." }
        }
    }
    return $Document
}

function Test-ARICheckValue {
    <# One comparison. Booleans compare as "true"/"false"; text compares without regard to case. #>
    Param([string]$Operator, $Expected, $Cell)

    $Text = if ($null -eq $Cell) { '' } elseif ($Cell -is [bool]) { if ($Cell) { 'true' } else { 'false' } } else { [string]$Cell }
    switch ($Operator) {
        'notempty' { return ($Text -ne '') }
        'ne'       { return ($Text -ine [string]$Expected) }
        'eq'       { return ($Text -ne '' -and $Text -ieq [string]$Expected) }
        'in'       { if ($Text -eq '') { return $false }; foreach ($Item in @($Expected)) { if ($Text -ieq [string]$Item) { return $true } }; return $false }
        'contains' { return ($Text -ne '' -and $Text.IndexOf([string]$Expected, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) }
        'gt'       { $Number = 0.0; return ([double]::TryParse($Text, [System.Globalization.NumberStyles]::Float, [cultureinfo]::InvariantCulture, [ref]$Number) -and $Number -gt [double]$Expected) }
        'lt'       { $Number = 0.0; return ([double]::TryParse($Text, [System.Globalization.NumberStyles]::Float, [cultureinfo]::InvariantCulture, [ref]$Number) -and $Number -lt [double]$Expected) }
    }
    return $false
}

function Test-ARILegacyRule {
    <# The Excel highlight rule as Excel applies it: "contains", with a numeric rule on a numeric cell meaning "equals". #>
    Param($Rule, $Cell)
    if ($null -eq $Cell -or ($Cell -is [string] -and $Cell -eq '')) { return $false }
    switch ($Rule.op) {
        'any' { return $true }
        'gt'  { return (Test-ARICheckValue -Operator 'gt' -Expected $Rule.v -Cell $Cell) }
        default {
            $RuleNumber = 0.0
            if ($Cell -is [ValueType] -and $Cell -isnot [bool] -and [double]::TryParse([string]$Rule.v, [System.Globalization.NumberStyles]::Float, [cultureinfo]::InvariantCulture, [ref]$RuleNumber)) { return ([double]$Cell -eq $RuleNumber) }
            return (Test-ARICheckValue -Operator 'contains' -Expected $Rule.v -Cell $Cell)
        }
    }
}

function Invoke-ARIChecks {
    <#
    Sets 'checks' and 'flags' on every sheet and returns the findings, the checks that could not be resolved
    against the sheets of this run, and the framework catalogue of the checks file.
    A flag is a pair: row index, index into the sheet's checks. A check's 'n' is the number of resources it found.
    #>
    [CmdletBinding()]
    Param(
        [Parameter(Mandatory)]$Sheets,
        [string]$ChecksFile,
        [switch]$LegacyOnly
    )

    $Document = $null
    if (-not $LegacyOnly) { $Document = Get-ARIChecks -Path $ChecksFile }
    $BySheet = @{}
    if ($Document) { foreach ($Check in $Document.checks) { if (-not $BySheet.ContainsKey($Check.sheet)) { $BySheet[$Check.sheet] = [System.Collections.Generic.List[object]]::new() }; $BySheet[$Check.sheet].Add($Check) } }

    $Findings = [System.Collections.Generic.List[object]]::new()
    $Unresolved = [System.Collections.Generic.List[object]]::new()
    $SheetNames = @($Sheets | ForEach-Object { $_.name })

    foreach ($Sheet in $Sheets) {
        if (-not $Sheet.Contains('legacy')) { continue }
        $Columns = [System.Collections.Generic.List[string]]$Sheet.cols
        $Active = [System.Collections.Generic.List[object]]::new()
        $Evaluate = [System.Collections.Generic.List[object]]::new()
        $Covered = @{}

        if ($BySheet.ContainsKey($Sheet.name)) {
            foreach ($Check in $BySheet[$Sheet.name]) {
                $At = $Columns.IndexOf([string]$Check.column)
                if ($At -lt 0) { $Unresolved.Add([PSCustomObject]@{ Check = $Check.id; Sheet = $Check.sheet; Column = $Check.column; Reason = 'column not in this sheet' }); continue }
                $Cis = @(foreach ($Control in @($Check.mcsb)) { $Document.controls[$Control].cis } ) | Where-Object { $_ } | Select-Object -Unique
                $Active.Add([ordered]@{ id = $Check.id; t = $Check.title; s = $Check.severity; c = $At; n = 0; why = [string]$Check.why; mcsb = @($Check.mcsb | Where-Object { $_ }); cis = @($Cis); nis2 = @($Check.nis2 | Where-Object { $_ }); legacy = $false })
                $Evaluate.Add(@{ Kind = 'check'; Check = $Check; At = $At })
                $Covered[$At] = $true
            }
        }
        foreach ($Rule in @($Sheet.legacy)) {
            $At = $Columns.IndexOf([string]$Rule.col)
            if ($At -lt 0 -or $Covered.ContainsKey($At)) { continue }
            $Label = switch ($Rule.op) { 'any' { 'has a value' } 'gt' { 'is greater than ' + $Rule.v } default { 'contains "' + $Rule.v + '"' } }
            $Severity = if ($Rule.s) { [string]$Rule.s } else { 'info' }
            $Active.Add([ordered]@{ id = 'HIGHLIGHT'; t = ($Rule.col + ' ' + $Label); s = $Severity; c = $At; why = 'Highlight rule carried over from the Excel report.'; mcsb = @(); cis = @(); nis2 = @(); legacy = $true })
            $Evaluate.Add(@{ Kind = 'legacy'; Rule = $Rule; At = $At })
        }

        $Flags = [System.Collections.Generic.List[object]]::new()
        $Counted = [System.Collections.Generic.HashSet[string]]::new()
        if ($Evaluate.Count -gt 0) {
            $NameAt = $Columns.IndexOf('Name'); $GroupAt = $Columns.IndexOf('Resource Group'); $SubAt = $Columns.IndexOf('Subscription'); $IdAt = $Columns.IndexOf('ID')
            $Rows = $Sheet.rows
            for ($r = 0; $r -lt $Rows.Count; $r++) {
                $Row = $Rows[$r]
                for ($k = 0; $k -lt $Evaluate.Count; $k++) {
                    $Item = $Evaluate[$k]
                    $Cell = $Row[$Item.At]
                    $Hit = if ($Item.Kind -eq 'check') { Test-ARICheckValue -Operator $Item.Check.op -Expected $Item.Check.value -Cell $Cell } else { Test-ARILegacyRule -Rule $Item.Rule -Cell $Cell }
                    if (-not $Hit) { continue }
                    $Flags.Add(@($r, $k))
                    if ($Item.Kind -eq 'check') {
                        # A resource that spans several rows (one per tag or per rule) is one finding, flagged on each row.
                        $Resource = if ($IdAt -ge 0 -and $Row[$IdAt]) { [string]$Row[$IdAt] } else { 'row ' + $r }
                        if (-not $Counted.Add($Item.Check.id + '|' + $Resource.ToLowerInvariant())) { continue }
                        $Active[$k].n++
                        $Findings.Add([PSCustomObject][ordered]@{
                            'Severity' = [cultureinfo]::InvariantCulture.TextInfo.ToTitleCase($Item.Check.severity); 'Check ID' = $Item.Check.id; 'Check' = $Item.Check.title
                            'Sheet' = $Sheet.name; 'Name' = $(if ($NameAt -ge 0) { $Row[$NameAt] }); 'Resource Group' = $(if ($GroupAt -ge 0) { $Row[$GroupAt] }); 'Subscription' = $(if ($SubAt -ge 0) { $Row[$SubAt] })
                            'Column' = $Item.Check.column; 'Value' = $(if ($Cell -is [bool]) { if ($Cell) { 'true' } else { 'false' } } else { $Cell })
                            'MCSB' = (@($Item.Check.mcsb) -join ', '); 'CIS Controls' = (@($Active[$k].cis) -join ', '); 'NIS 2 Art. 21(2)' = ((@($Item.Check.nis2) | ForEach-Object { "($_)" }) -join ', ')
                            'ID' = $(if ($IdAt -ge 0) { $Row[$IdAt] })
                        })
                    }
                }
            }
        }
        $Sheet.checks = @($Active)
        $Sheet.flags = @($Flags)
        $Sheet.Remove('legacy')
    }

    if ($Document) {
        foreach ($Check in $Document.checks) {
            if ($SheetNames -notcontains $Check.sheet) { $Unresolved.Add([PSCustomObject]@{ Check = $Check.id; Sheet = $Check.sheet; Column = $Check.column; Reason = 'no rows of this type in this run' }) }
        }
    }

    $Rank = @{ 'High' = 0; 'Medium' = 1; 'Low' = 2; 'Info' = 3 }
    $Sorted = @($Findings | Sort-Object { $Rank[$_.Severity] }, 'Check ID', 'Sheet', 'Name')
    return [PSCustomObject]@{
        Findings   = $Sorted
        Unresolved = @($Unresolved)
        Frameworks = $(if ($Document) { [ordered]@{ frameworks = $Document.frameworks; controls = $Document.controls; nis2 = $Document.nis2 } })
        ChecksFile = $(if ($Document) { if ($ChecksFile) { $ChecksFile } else { Join-Path $PSScriptRoot 'Data' 'checks.json' } })
        CheckCount = $(if ($Document) { @($Document.checks).Count } else { 0 })
    }
}

function New-ARIStatusSheet {
    <#
    Builds an assurance sheet (Findings, Collection gaps, Changes) from objects and styles one column by value.
    -Tone maps a cell value of -ToneColumn to a severity used only for the badge colour.
    #>
    Param([string]$Name, $Rows, [string]$ToneColumn, [hashtable]$Tone = @{}, [string]$Note)

    $Rows = @($Rows | Where-Object { $null -ne $_ })
    if ($Rows.Count -eq 0) { return $null }
    $Columns = @($Rows[0].PSObject.Properties.Name)
    $Sheet = New-ARIHtmlSheet -Name $Name -Category 'Assurance' -Kind 'assurance' -Columns $Columns -Rules @() -Rows $Rows -Note $Note
    $At = [array]::IndexOf($Sheet.cols, $ToneColumn)
    $Checks = [System.Collections.Generic.List[object]]::new(); $Index = @{}; $Flags = [System.Collections.Generic.List[object]]::new()
    if ($At -ge 0) {
        for ($r = 0; $r -lt $Sheet.rows.Count; $r++) {
            $Value = [string]$Sheet.rows[$r][$At]
            if (-not $Tone.ContainsKey($Value)) { continue }
            if (-not $Index.ContainsKey($Value)) { $Index[$Value] = $Checks.Count; $Checks.Add([ordered]@{ id = 'STATUS'; t = $Value; s = $Tone[$Value]; c = $At; why = ''; mcsb = @(); cis = @(); nis2 = @(); legacy = $true }) }
            $Flags.Add(@($r, $Index[$Value]))
        }
    }
    $Sheet.checks = @($Checks); $Sheet.flags = @($Flags); $Sheet.Remove('legacy')
    return $Sheet
}

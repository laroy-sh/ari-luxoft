<#
.Synopsis
Input and output hardening helpers for the DXC Luxoft fork.

.DESCRIPTION
Protect-ARISpreadsheetRows stops tenant-controlled text from becoming a live formula in the Excel report
(review finding F-02). ConvertTo-ARIKqlLiteral makes a parameter value safe to place inside a Resource Graph
query string (review finding F-07). Test-ARITrustedArmUri checks a pagination link before a bearer token is
sent to it (review finding F-06).

.COMPONENT
This PowerShell Module is part of Azure Resource Inventory (ARI) - DXC Luxoft fork.
#>

function Protect-ARISpreadsheetValue {
    <#
    ImportExcel writes any string that starts with "=" as a formula. Prefixing an apostrophe keeps it a string.
    The other characters matter when the data is later saved as CSV and reopened in a spreadsheet.
    #>
    Param($Value)
    if ($Value -isnot [string] -or $Value.Length -eq 0) { return $Value }
    $First = $Value[0]
    if ('=+-@'.IndexOf($First) -lt 0 -and $First -ne "`t" -and $First -ne "`r") { return $Value }
    # A plain negative or signed number is data, not a formula.
    $Number = 0.0
    if ([double]::TryParse($Value, [System.Globalization.NumberStyles]::Float, [cultureinfo]::InvariantCulture, [ref]$Number)) { return $Value }
    return "'" + $Value
}

function Protect-ARISpreadsheetRows {
    <#
    Neutralises every string cell of the given rows in place and returns the number of cells changed.
    -Except names columns whose formula text is produced by ARI itself and must stay a formula.
    #>
    Param($Rows, [string[]]$Except = @())

    $Changed = 0
    foreach ($Row in @($Rows)) {
        if ($null -eq $Row) { continue }
        if ($Row -is [System.Collections.IDictionary]) {
            foreach ($Key in @($Row.Keys)) {
                if ($Except -contains [string]$Key) { continue }
                $Old = $Row[$Key]
                if ($Old -is [string]) {
                    $New = Protect-ARISpreadsheetValue $Old
                    if (-not [object]::ReferenceEquals($New, $Old) -and $New -ne $Old) { $Row[$Key] = $New; $Changed++ }
                }
            }
        }
        else {
            foreach ($Property in $Row.PSObject.Properties) {
                if ($Except -contains $Property.Name -or -not $Property.IsSettable) { continue }
                $Old = $Property.Value
                if ($Old -is [string]) {
                    $New = Protect-ARISpreadsheetValue $Old
                    if ($New -ne $Old) { $Property.Value = $New; $Changed++ }
                }
            }
        }
    }
    return $Changed
}

function ConvertTo-ARIKqlLiteral {
    <# Escapes a value for use between single quotes in a Kusto string literal. #>
    Param([Parameter(Mandatory)][AllowEmptyString()][string]$Value)
    if ($Value -match '[\x00-\x1F]') { throw "Value contains control characters and cannot be used in a Resource Graph query: '$($Value -replace '[\x00-\x1F]', '?')'" }
    return $Value.Replace('\', '\\').Replace("'", "\'")
}

function Test-ARITrustedArmUri {
    <# True when the URI is HTTPS and points at the expected Azure Resource Manager host. #>
    Param([string]$Uri, [string]$ExpectedHost)
    $Parsed = $null
    if (-not [uri]::TryCreate($Uri, [System.UriKind]::Absolute, [ref]$Parsed)) { return $false }
    return ($Parsed.Scheme -eq 'https' -and $Parsed.Host -ieq $ExpectedHost)
}

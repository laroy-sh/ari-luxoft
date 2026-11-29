<#
.Synopsis
Builds the self-contained DXC Luxoft HTML report from the ARI report cache.

.DESCRIPTION
Reads the per-category JSON files that the processing phase leaves in the ReportCache folder (the same data the
Excel report is built from) and writes one HTML file with everything inlined: styles, script, fonts, logo and data.

Design constraints, all deliberate:
  - The inventory modules are never executed here. Sheet names, column order and highlight rules are read from the
    module source as text, so the Excel and HTML reports stay in step without a second code path per module.
  - Every inventory value is treated as untrusted text. Data is embedded as an inert JSON block with HTML-significant
    characters escaped, and the page script only ever writes it with textContent.
  - The page makes no network request. A Content-Security-Policy with default-src 'none' and SHA-256 hashes for the
    one style block and the one script block is computed for each file.

.Link
https://github.com/microsoft/ARI/Modules/Private/3.ReportingFunctions/Export-ARIHtmlReport.ps1

.COMPONENT
This PowerShell Module is part of Azure Resource Inventory (ARI) - DXC Luxoft fork.

.NOTES
Version: 0.1.0
First Release Date: 29th Nov, 2026
#>

function Get-ARIHtmlModuleMeta {
    <# Reads sheet name, column order and highlight rules from an inventory module without running it. #>
    Param([Parameter(Mandatory)][string]$Path)

    $Source = [System.IO.File]::ReadAllText($Path)
    $Code = ($Source -split "`r?`n" | Where-Object { $_ -notmatch '^\s*#' }) -join "`n"

    $Columns = [System.Collections.Generic.List[string]]::new()
    foreach ($Match in [regex]::Matches($Code, "\`$Exc\.Add\(\s*'([^']+)'\s*\)")) {
        if (-not $Columns.Contains($Match.Groups[1].Value)) { $Columns.Add($Match.Groups[1].Value) }
    }

    $SheetName = [System.IO.Path]::GetFileNameWithoutExtension($Path)
    $Named = [regex]::Match($Code, "\`$SheetName\s*=\s*'([^']+)'")
    if (-not $Named.Success) { $Named = [regex]::Match($Code, "-WorksheetName\s+'([^']+)'") }
    if ($Named.Success) { $SheetName = $Named.Groups[1].Value }

    # Excel column letters refer to positions in the exported column list.
    $Rules = [System.Collections.Generic.List[object]]::new()
    $Letter = { param($L) $n = 0; foreach ($ch in $L.ToCharArray()) { $n = $n * 26 + ([int]$ch - 64) }; $n - 1 }
    foreach ($Line in ($Code -split "`n")) {
        if ($Line -notmatch 'New-ConditionalText' -or $Line -match '-BackgroundColor') { continue }
        $Range = [regex]::Match($Line, '-Range\s+([A-Z]+)\d*:[A-Z]+\d*')
        if (-not $Range.Success) { continue }
        $Index = & $Letter $Range.Groups[1].Value
        if ($Index -lt 0 -or $Index -ge $Columns.Count) { continue }
        $Column = $Columns[$Index]

        $Greater = [regex]::Match($Line, '-ConditionalType\s+GreaterThan\s+(-?\d+(?:\.\d+)?)')
        $Text = [regex]::Match($Line, "New-ConditionalText\s+(?:-Text\s+)?(?:'([^']*)'|`"([^`"]*)`"|([^\s-][^\s]*))")
        if ($Greater.Success) {
            $Rules.Add(@{ col = $Column; op = 'gt'; v = $Greater.Groups[1].Value })
        }
        elseif ($Text.Success) {
            $Value = @($Text.Groups[1].Value, $Text.Groups[2].Value, $Text.Groups[3].Value | Where-Object { $_ -ne '' })[0]
            if (-not [string]::IsNullOrEmpty($Value)) { $Rules.Add(@{ col = $Column; op = 'contains'; v = [string]$Value }) }
        }
        elseif ($Line -match '-ConditionalType\s+ContainsText') {
            # No text given: Excel highlights any non-empty cell (used for the Retiring Feature columns).
            $Rules.Add(@{ col = $Column; op = 'any'; v = 'any value' })
        }
    }

    return [PSCustomObject]@{ SheetName = $SheetName; Columns = $Columns; Rules = $Rules }
}

function ConvertTo-ARIHtmlCell {
    <# Flattens one cache value to a JSON scalar the page can show as text. #>
    Param($Value)
    if ($null -eq $Value) { return $null }
    if ($Value -is [string]) { if ($Value -eq ' ') { return '' } else { return $Value } }
    if ($Value -is [bool]) { return $Value }
    if ($Value -is [datetime]) { return $Value.ToString('yyyy-MM-dd HH:mm') }
    if ($Value -is [ValueType]) { return $Value }
    if ($Value -is [System.Collections.IEnumerable]) {
        return (@($Value | ForEach-Object { if ($null -eq $_) { '' } elseif ($_ -is [string] -or $_ -is [ValueType]) { [string]$_ } else { $_ | ConvertTo-Json -Depth 4 -Compress } }) -join ', ')
    }
    return ($Value | ConvertTo-Json -Depth 4 -Compress)
}

function New-ARIHtmlSheet {
    <# Turns rows (objects or hashtables) into the compact sheet shape the page expects. #>
    Param([string]$Name, [string]$Category, [string]$Kind, [string[]]$Columns, $Rules, $Rows, [string]$Note)

    $Rows = @($Rows | Where-Object { $null -ne $_ })
    if ($Rows.Count -eq 0) { return $null }

    $First = $Rows[0]
    $Present = if ($First -is [System.Collections.IDictionary]) { @($First.Keys | ForEach-Object { [string]$_ }) } else { @($First.PSObject.Properties.Name) }
    $Cols = [System.Collections.Generic.List[string]]::new()
    foreach ($Column in $Columns) { if ($Present -contains $Column -and -not $Cols.Contains($Column)) { $Cols.Add($Column) } }
    if ($Cols.Count -eq 0) { foreach ($Column in $Present) { $Cols.Add($Column) } }
    foreach ($Column in @('ID', 'Resource U')) { if ($Present -contains $Column -and -not $Cols.Contains($Column)) { $Cols.Add($Column) } }

    $Data = [System.Collections.Generic.List[object]]::new($Rows.Count)
    $HasTag = $false
    foreach ($Row in $Rows) {
        $Cells = [object[]]::new($Cols.Count)
        for ($i = 0; $i -lt $Cols.Count; $i++) {
            $Raw = if ($Row -is [System.Collections.IDictionary]) { $Row[$Cols[$i]] } else { $Row.PSObject.Properties[$Cols[$i]].Value }
            $Cells[$i] = ConvertTo-ARIHtmlCell $Raw
            if ($Cols[$i] -eq 'Tag Name' -and -not [string]::IsNullOrEmpty([string]$Cells[$i])) { $HasTag = $true }
        }
        $Data.Add($Cells)
    }

    $Legacy = [System.Collections.Generic.List[object]]::new()
    foreach ($Rule in @($Rules)) {
        if ($Cols.Contains([string]$Rule.col)) { $Legacy.Add(@{ col = [string]$Rule.col; op = $Rule.op; v = $Rule.v; s = $Rule.s }) }
    }
    $UniqueAt = $Cols.IndexOf('Resource U')
    $Unique = if ($UniqueAt -ge 0) { $Total = 0; foreach ($Cells in $Data) { $Total += [int]$Cells[$UniqueAt] }; $Total } else { $Data.Count }

    $Sheet = [ordered]@{ name = $Name; cat = $Category; kind = $Kind; cols = @($Cols); rows = @($Data); unique = $Unique; checks = @(); flags = @(); legacy = @($Legacy) }
    if ($Note) { $Sheet.note = $Note }
    if (-not $HasTag -and $Cols.Contains('Tag Name')) { $Sheet.note = (@($Sheet.note, 'Run with -IncludeTags to fill the tag columns') | Where-Object { $_ }) -join ' - ' }
    return $Sheet
}

function Get-ARIReportData {
    <#
    Reads the report cache and returns one sheet per inventory module that produced rows, followed by the
    governance datasets (Advisor, Defender for Cloud, Policy, Subscriptions, Quota). Each sheet carries the
    highlight rules of the Excel report under the key 'legacy'; Invoke-ARIChecks turns them into flags.
    #>
    [CmdletBinding()]
    Param(
        [Parameter(Mandatory)][string]$ReportCache,
        [string]$InventoryModulesPath
    )

    if (-not $InventoryModulesPath) {
        $InventoryModulesPath = Join-Path (Get-Item $PSScriptRoot).Parent.Parent.FullName 'Public' 'InventoryModules'
    }
    $CategoryNames = @{
        'AI' = 'AI'; 'APIs' = 'Platform signals'; 'Analytics' = 'Analytics'; 'Compute' = 'Compute'; 'Container' = 'Containers'
        'Database' = 'Databases'; 'Hybrid' = 'Hybrid'; 'Integration' = 'Integration'; 'IoT' = 'IoT'; 'Management' = 'Management'
        'Monitoring' = 'Monitoring'; 'Network_1' = 'Network'; 'Network_2' = 'Network'; 'Security' = 'Security'; 'Storage' = 'Storage'; 'Web' = 'Web'
    }

    Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Reading report cache: ' + $ReportCache)
    $Inventory = [System.Collections.Generic.List[object]]::new()
    $CacheFiles = @(Get-ChildItem -Path $ReportCache -Filter '*.json' -File -ErrorAction SilentlyContinue)

    foreach ($Folder in (Get-ChildItem -Path $InventoryModulesPath -Directory | Sort-Object Name)) {
        $CacheFile = $CacheFiles | Where-Object { $_.Name -eq ($Folder.Name + '.json') } | Select-Object -First 1
        if (-not $CacheFile) { continue }
        $Cache = [System.IO.File]::ReadAllText($CacheFile.FullName) | ConvertFrom-Json
        $Category = if ($CategoryNames.ContainsKey($Folder.Name)) { $CategoryNames[$Folder.Name] } else { $Folder.Name }

        foreach ($Module in (Get-ChildItem -Path $Folder.FullName -Filter '*.ps1' -File | Sort-Object Name)) {
            $Rows = $Cache.($Module.BaseName)
            if (-not $Rows) { continue }
            $ModuleMeta = Get-ARIHtmlModuleMeta -Path $Module.FullName
            $Sheet = New-ARIHtmlSheet -Name $ModuleMeta.SheetName -Category $Category -Kind 'inventory' -Columns $ModuleMeta.Columns -Rules $ModuleMeta.Rules -Rows $Rows
            if ($Sheet) { $Inventory.Add($Sheet) }
        }
    }
    $Sheets = [System.Collections.Generic.List[object]]::new()
    foreach ($Sheet in @($Inventory | Sort-Object { $_.cat }, { $_.name })) { $Sheets.Add($Sheet) }

    # Advisor, Policy, Defender for Cloud, Subscriptions and Quota are saved next to the cache by Start-ARIExtraReports.
    $Governance = @(
        @{ File = 'Advisor';        Name = 'Advisor';            Rules = @(@{ col = 'Impact'; op = 'contains'; v = 'High'; s = 'high' })
           Columns = 'Subscription','Resource Group','Resource Type','Name','Detailed Type','Detailed Name','Category','Impact','Description','SKU','Term','Look-back Period','Quantity','Savings Currency','Annual Savings','Savings Region' }
        @{ File = 'SecurityCenter'; Name = 'Defender for Cloud'; Rules = @(@{ col = 'Severity'; op = 'contains'; v = 'High'; s = 'high' })
           Columns = 'Subscription','Resource Group','Resource Type','Resource Name','Categories','Control','Severity','Status','Remediation','Remediation Effort','User Impact','Threats' }
        @{ File = 'Policy';         Name = 'Policy';             Rules = @(@{ col = 'Non Compliance Resources'; op = 'gt'; v = '0'; s = 'medium' })
           Columns = 'Initiative','Initiative Non Compliance Resources','Initiative Non Compliance Policies','Policy','Policy Type','Effect','Compliance Resources','Non Compliance Resources','Unknown Resources','Exempt Resources','Policy Mode','Policy Version','Policy Deprecated','Policy Category' }
        @{ File = 'Subscriptions';  Name = 'Subscriptions';      Rules = @()
           Columns = 'Subscription','SubscriptionId','Resource Group','Location','Resource Type','Resources Count','Service Name','Currency','Cost','Detailed Cost','Year','Month' }
        @{ File = 'Quota';          Name = 'Quota usage';        Rules = @(); Columns = 'Subscription','Region','Quota','Current Usage','Limit' }
    )
    foreach ($Item in $Governance) {
        $Path = Join-Path $ReportCache ($Item.File + '.htmlextra')
        if (-not (Test-Path -LiteralPath $Path)) { continue }
        $Rows = @([System.IO.File]::ReadAllText($Path) | ConvertFrom-Json)
        if ($Item.File -eq 'Advisor') {
            # The Advisor job stores savings as an Excel formula string ("=1234.5"); show the number.
            foreach ($Row in $Rows) {
                $Savings = [string]$Row.'Annual Savings'
                if ($Savings.StartsWith('=')) { $Number = 0.0; if ([double]::TryParse($Savings.Substring(1), [System.Globalization.NumberStyles]::Float, [cultureinfo]::InvariantCulture, [ref]$Number)) { $Row.'Annual Savings' = $Number } else { $Row.'Annual Savings' = $null } }
            }
        }
        $Sheet = New-ARIHtmlSheet -Name $Item.Name -Category 'Governance' -Kind 'governance' -Columns $Item.Columns -Rules $Item.Rules -Rows $Rows
        if ($Sheet) { $Sheets.Add($Sheet) }
    }
    return , $Sheets
}

function Export-ARIHtmlReport {
    <#
    Writes the HTML file from sheets prepared by Get-ARIReportData and, optionally, Invoke-ARIChecks.
    When -Sheets is not given the cache is read here, which keeps the simple two-argument call working.
    #>
    [CmdletBinding()]
    Param(
        [Parameter(Mandatory)][string]$File,
        [string]$ReportCache,
        [string]$InventoryModulesPath,
        $Sheets,
        [string]$Title = 'Azure Resource Inventory',
        [ValidateSet('DXC Public', 'DXC Internal', 'DXC Confidential', 'DXC Restricted')]
        [string]$Sensitivity = 'DXC Confidential',
        [ValidateSet('DXC Luxoft', 'DXC')]
        [string]$Brand = 'DXC Luxoft',
        [string]$TenantID,
        [string]$TenantName,
        [string]$Scope,
        [string]$RunBy,
        [int]$SubscriptionCount,
        [string]$Duration,
        [string]$ModuleVersion,
        $Drift,
        $Coverage,
        $Frameworks,
        [datetime]$Generated = (Get-Date)
    )

    $Root = Join-Path $PSScriptRoot 'HtmlReport'
    $Template = [System.IO.File]::ReadAllText((Join-Path $Root 'template.html'))

    if ($null -eq $Sheets) {
        if (-not $ReportCache) { throw 'Export-ARIHtmlReport needs -Sheets or -ReportCache.' }
        $Sheets = Get-ARIReportData -ReportCache $ReportCache -InventoryModulesPath $InventoryModulesPath
    }
    # The page takes flags computed here. Sheets that never went through Invoke-ARIChecks still get their highlight rules.
    if (Get-Command Invoke-ARIChecks -ErrorAction SilentlyContinue) {
        if (@($Sheets | Where-Object { $_.Contains('legacy') }).Count -gt 0) { $null = Invoke-ARIChecks -Sheets $Sheets -LegacyOnly }
    }
    $Output = foreach ($Sheet in $Sheets) {
        $Copy = [ordered]@{}
        foreach ($Key in $Sheet.Keys) { if ($Key -ne 'legacy') { $Copy[$Key] = $Sheet[$Key] } }
        $Copy
    }

    # Each fact is label, value, monospace flag
    $Facts = [System.Collections.Generic.List[object]]::new()
    $TenantText = (@($TenantName, $TenantID) | Where-Object { $_ }) -join ' - '
    $GeneratedText = $Generated.ToUniversalTime().ToString('yyyy-MM-dd HH:mm') + ' UTC'
    if ($TenantText) { $Facts.Add(@('Tenant', $TenantText, $false)) }
    if ($Scope) { $Facts.Add(@('Scope', $Scope, $false)) }
    $Facts.Add(@('Generated', $GeneratedText, $false))
    if ($RunBy) { $Facts.Add(@('Run by', $RunBy, $false)) }
    if ($Duration) { $Facts.Add(@('Run time', $Duration, $false)) }
    if ($ModuleVersion) { $Facts.Add(@('ARI version', $ModuleVersion, $true)) }

    $Advisor = $Output | Where-Object { $_.name -eq 'Advisor' } | Select-Object -First 1
    $Kpis = @()
    if ($Advisor) {
        $ImpactAt = [array]::IndexOf($Advisor.cols, 'Impact')
        $High = @($Advisor.rows | Where-Object { [string]$_[$ImpactAt] -eq 'High' }).Count
        $Kpis += , @('Advisor', $Advisor.rows.Count.ToString('N0', [cultureinfo]::InvariantCulture), "$High high impact")
    }

    $BrandSet = @{
        'DXC Luxoft' = @{ Logo = 'dxc-luxoft-color-horizontal.svg'; Alt = 'DXC Luxoft'; Eyebrow = 'DXC Luxoft / Cloud inventory'; Rule = $true }
        'DXC'        = @{ Logo = 'dxc-full-color.svg';              Alt = 'DXC';        Eyebrow = 'DXC / Cloud inventory';        Rule = $false }
    }[$Brand]

    $Meta = [ordered]@{
        title         = $Title
        brand         = $Brand
        logoAlt       = $BrandSet.Alt
        eyebrow       = $BrandSet.Eyebrow
        eyebrowRule   = $BrandSet.Rule
        lede          = 'A point-in-time inventory of the Azure estate, read from Azure Resource Graph and the Azure Resource Manager API with read-only access.'
        sensitivity   = $Sensitivity
        generated     = $Generated.ToUniversalTime().ToString('yyyy-MM-dd')
        copyright     = [char]0x00A9 + ' ' + $Generated.Year + ' DXC Technology Company. All rights reserved.'
        tool          = 'Azure Resource Inventory' + $(if ($ModuleVersion) { ' ' + $ModuleVersion } else { '' }) + ', ' + $Brand + ' HTML report'
        subscriptions = $SubscriptionCount
        facts         = @($Facts)
        kpis          = @($Kpis)
    }
    if ($null -ne $Drift) { $Meta.drift = $Drift }
    if ($null -ne $Coverage) { $Meta.coverage = $Coverage }
    if ($null -ne $Frameworks) { $Meta.frameworks = $Frameworks }

    $Payload = [ordered]@{ meta = $Meta; sheets = @($Output) }
    $Json = $Payload | ConvertTo-Json -Depth 8 -Compress -EscapeHandling EscapeHtml
    if ($Json.Contains('</') -or $Json.Contains('<!--')) { throw 'HTML report: data block failed the escaping check. Report not written.' }

    # Fonts and logo are inlined so the file opens offline and never calls out.
    $FontCss = [System.Text.StringBuilder]::new()
    $Inter = Join-Path $Root 'fonts' 'Inter-Variable-latin.woff2'
    if (Test-Path -LiteralPath $Inter) {
        [void]$FontCss.Append('@font-face{font-family:"Inter";font-style:normal;font-weight:100 900;font-display:swap;src:url(data:font/woff2;base64,' + [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($Inter)) + ') format("woff2");}' + "`n")
    }
    foreach ($Face in @(@{ File = 'GT-Standard-L-Extended-Medium.otf'; Weight = 500 }, @{ File = 'GT-Standard-L-Extended-Bold.otf'; Weight = 700 })) {
        # Licensed brand typeface: embedded only when the files have been placed in HtmlReport/fonts.
        $FacePath = Join-Path $Root 'fonts' $Face.File
        if (Test-Path -LiteralPath $FacePath) {
            [void]$FontCss.Append('@font-face{font-family:"GT Standard L Extended";font-style:normal;font-weight:' + $Face.Weight + ';font-display:swap;src:url(data:font/otf;base64,' + [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($FacePath)) + ') format("opentype");}' + "`n")
        }
    }
    $Logo = 'data:image/svg+xml;base64,' + [Convert]::ToBase64String([System.IO.File]::ReadAllBytes((Join-Path $Root 'assets' $BrandSet.Logo)))

    $Html = $Template.Replace('/*__ARI_FONT_FACES__*/', $FontCss.ToString()).Replace('__ARI_LOGO__', $Logo).Replace('__ARI_LOGO_ALT__', [System.Net.WebUtility]::HtmlEncode($BrandSet.Alt)).Replace('__ARI_TITLE__', [System.Net.WebUtility]::HtmlEncode("$Title - $Sensitivity")).Replace('__ARI_DATA__', $Json)

    $Sha = [System.Security.Cryptography.SHA256]::Create()
    $Hash = { param($Text) "'sha256-" + [Convert]::ToBase64String($Sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($Text))) + "'" }
    $Style = [regex]::Match($Html, '(?s)<style>(.*?)</style>').Groups[1].Value
    $ScriptText = [regex]::Match($Html, '(?s)<script>(.*?)</script>').Groups[1].Value
    $Csp = "default-src 'none'; script-src $(& $Hash $ScriptText); style-src $(& $Hash $Style); img-src data:; font-src data:; base-uri 'none'; form-action 'none'"
    $Html = $Html.Replace('__ARI_CSP__', $Csp)
    $Sha.Dispose()

    [System.IO.File]::WriteAllText($File, $Html, [System.Text.UTF8Encoding]::new($false))

    $Inventory = @($Output | Where-Object { $_.kind -eq 'inventory' })
    return [PSCustomObject]@{
        File      = $File
        Sheets    = @($Output).Count
        Rows      = ($Output | ForEach-Object { $_.rows.Count } | Measure-Object -Sum).Sum
        Resources = ($Inventory | ForEach-Object { $_.unique } | Measure-Object -Sum).Sum
        SizeKB    = [math]::Round((Get-Item -LiteralPath $File).Length / 1KB)
    }
}

function Save-ARIHtmlExtra {
    <# Keeps a copy of a non-inventory dataset (Advisor, Policy, ...) next to the cache for the HTML report. #>
    Param([Parameter(Mandatory)][string]$ReportCache, [Parameter(Mandatory)][string]$Name, $Data)
    if ($null -eq $Data) { return }
    try {
        ConvertTo-Json -InputObject @($Data) -Depth 6 -Compress | Out-File -FilePath (Join-Path $ReportCache ($Name + '.htmlextra')) -Encoding utf8
    }
    catch {
        Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'HTML report: could not save ' + $Name + ': ' + $_.Exception.Message)
    }
}

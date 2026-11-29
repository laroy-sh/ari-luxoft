<#
.Synopsis
Renders the fork's outputs from synthetic data, with no Azure sign-in and no Az modules.

.DESCRIPTION
Development aid for the DXC Luxoft fork. It reads the real inventory modules for their sheet names and columns
and the real checks file, fills a temporary report cache with invented rows in the shape the processing phase
writes, and runs the same code path as Invoke-ARI -HtmlReport -Snapshot -CompareWith: checks, snapshot, drift,
HTML report and evidence manifest. A second, slightly different data set serves as the earlier run, so the
drift view has something to show. Every name, ID and number is fictional.

.EXAMPLE
pwsh ./tools/New-ARISampleReport.ps1 -OutDir ./sample
#>
[CmdletBinding()]
param(
    [string]$OutDir = (Join-Path $PWD 'ARI_Sample'),
    [int]$Seed = 20261129,
    # Multiplies the row counts, to try the report at the size of a large estate
    [int]$Scale = 1,
    [ValidateSet('DXC Public', 'DXC Internal', 'DXC Confidential', 'DXC Restricted')]
    [string]$Sensitivity = 'DXC Internal',
    [ValidateSet('DXC Luxoft', 'DXC')]
    [string]$Brand = 'DXC Luxoft'
)

$ErrorActionPreference = 'Stop'
$RepoRoot = Split-Path $PSScriptRoot -Parent
. (Join-Path $RepoRoot 'Modules' 'Private' '3.ReportingFunctions' 'Export-ARIHtmlReport.ps1')
Get-ChildItem (Join-Path $RepoRoot 'Modules' 'Private' '5.DxcFunctions') -Filter '*.ps1' | ForEach-Object { . $_.FullName }
$ModulesPath = Join-Path $RepoRoot 'Modules' 'Public' 'InventoryModules'
$Work = Join-Path ([System.IO.Path]::GetTempPath()) ('ari-sample-' + [guid]::NewGuid().ToString('N'))
$Cache = Join-Path $Work 'ReportCache'
New-Item -ItemType Directory -Path $Cache -Force | Out-Null
New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
$ChecksBySheet = @{}
foreach ($Check in (Get-ARIChecks).checks) { $ChecksBySheet[$Check.sheet + '|' + $Check.column] = $Check }

$null = Get-Random -SetSeed $Seed
function Pick { param([object[]]$From) $From[(Get-Random -Maximum $From.Count)] }
function Chance { param([int]$Percent) (Get-Random -Maximum 100) -lt $Percent }

$Subs = @(
    @{ n = 'nwm-prod-platform'; w = 26 }, @{ n = 'nwm-prod-vehicle-data'; w = 22 }, @{ n = 'nwm-prod-connectivity'; w = 14 },
    @{ n = 'nwm-nonprod-engineering'; w = 20 }, @{ n = 'nwm-shared-services'; w = 12 }, @{ n = 'nwm-sandbox'; w = 6 }
)
$SubBag = foreach ($s in $Subs) { 1..$s.w | ForEach-Object { $s.n } }
$RegionBag = @('germanywestcentral') * 46 + @('westeurope') * 24 + @('northeurope') * 12 + @('swedencentral') * 10 + @('eastus2') * 8
$RegionCode = @{ germanywestcentral = 'gwc'; westeurope = 'weu'; northeurope = 'neu'; swedencentral = 'sdc'; eastus2 = 'eus2' }
$Workloads = 'telemetry', 'ota', 'fleet', 'billing', 'identity', 'maps', 'diag', 'portal', 'ingest', 'analytics', 'hub', 'backoffice'

# Rows per sheet for the busy types; everything else gets a small number or none.
$Volume = @{
    'Virtual Machines' = 148; 'Disks' = 236; 'Storage Accounts' = 64; 'Virtual Networks' = 38; 'Network Security Groups' = 58
    'Public IPs' = 37; 'Key Vaults' = 41; 'SQL DBs' = 26; 'SQL Servers' = 9; 'AKS' = 11; 'App Services' = 48; 'App Service Plan' = 17
    'Private Endpoint' = 96; 'Network Interface' = 171; 'Load Balancers' = 14; 'Container Registries' = 7; 'Log Analytics' = 12
    'Recovery Vaults' = 8; 'Private DNS' = 29; 'Route Tables' = 19; 'Application Gateways' = 6; 'PostgreSQL Flexible' = 13
    'SQL MI' = 4; 'MySQL Flexible' = 6; 'Databricks' = 3; 'Registries' = 7; 'Workspaces' = 12
    'Redis Cache' = 5; 'Event Hubs' = 9; 'Virtual Machine Scale Sets' = 6; 'Managed Identity' = 44; 'Cosmos DB' = 7
}
$Prefix = @{ 'Virtual Machines' = 'vm'; 'Disks' = 'disk'; 'Storage Accounts' = 'st'; 'Virtual Networks' = 'vnet'; 'Network Security Groups' = 'nsg'
    'Public IPs' = 'pip'; 'Key Vaults' = 'kv'; 'SQL DBs' = 'sqldb'; 'SQL Servers' = 'sql'; 'AKS' = 'aks'; 'App Services' = 'app'; 'App Service Plan' = 'asp'
    'Private Endpoint' = 'pep'; 'Network Interface' = 'nic'; 'Load Balancers' = 'lb'; 'Container Registries' = 'cr'; 'Log Analytics' = 'log' }

function New-Value {
    param([string]$Column, [hashtable]$Ctx, [object[]]$ColumnRules, $Check)

    # A column with a declarative check gets a failing value now and then and a passing one otherwise.
    if ($Check) {
        $Fail = Chance 12
        switch ($Check.op) {
            'eq' {
                $Value = [string]$Check.value
                if ($Value -in 'true', 'false') { $Bad = ($Value -eq 'true'); return $(if ($Fail) { $Bad } else { -not $Bad }) }
                if ($Fail) { return $Value }
                if ($Value -eq 'Enabled') { return 'Disabled' }
                if ($Value -eq 'Disabled') { return 'Enabled' }
                if ($Value -eq 'None') { return ('nsg-' + $Ctx.Workload + '-' + $Ctx.Env) }
                return 'Standard'
            }
            'ne' { return $(if ($Fail) { $false } else { $true }) }
            'in' {
                if ($Fail) { return (Pick @($Check.value)) }
                $First = [string]@($Check.value)[0]
                if ($First -like 'TLS*') { return 'TLS 1.2' }
                if ($First -match '^\d') { return '1.2' }
                return 'FtpsOnly'
            }
            'contains' { return $(if ($Fail) { 'Enabled from all networks' } else { Pick 'Disabled', 'Enabled from selected virtual networks and IP addresses' }) }
        }
    }

    foreach ($Rule in $ColumnRules) {
        $FlagRate = if ($Rule.op -eq 'any') { 4 } else { 11 }
        if (Chance $FlagRate) {
            switch ($Rule.op) {
                'any' { return (Pick 'Basic SKU retirement', 'Default outbound access retirement', 'TLS 1.0 and 1.1 retirement') }
                'gt'  { return ([int]$Rule.v + (Get-Random -Minimum 1 -Maximum 20)) }
                default {
                    if ($Rule.v -match '^(true|false)$') { return ($Rule.v -eq 'true') }
                    if ($Column -match 'TLS') { return 'TLS ' + $Rule.v }
                    return $Rule.v
                }
            }
        }
    }
    if ($ColumnRules.Count) {
        $Rule = $ColumnRules[0]
        if ($Rule.op -eq 'any') { return $null }
        if ($Rule.op -eq 'gt') { return (Get-Random -Maximum ([math]::Max(1, [int]$Rule.v))) }
        if ($Rule.v -match '^(true|false)$') { return ($Rule.v -ne 'true') }
        if ($Column -match 'TLS') { return 'TLS 1.2' }
        if ($Rule.v -match '^(?i)enabled$') { return 'Disabled' }
        if ($Rule.v -match '^(?i)(disabled|none|notenabled|stopped|offline|unavailable|failed|notprotected|inactive|disconnected)$') { return (Pick 'Enabled', 'Enabled', 'Succeeded') }
        if ($Rule.v -match '^(?i)basic|^F0$|^VpnGw') { return (Pick 'Standard', 'Premium') }
        return 'Standard'
    }
    switch -Regex -CaseSensitive ($Column) {
        '^ID$'                         { return $Ctx.Id }
        '^Subscription$'               { return $Ctx.Sub }
        '^Resource Group$'             { return $Ctx.Rg }
        '^Name$'                       { return $Ctx.Name }
        '^(Location|Region|Primary Location)$' { return $Ctx.Region }
        '^Resource U$'                 { return 1 }
        '^Tag (Name|Value)$'           { return '' }
        'Secondary Location'           { return $(if ($Ctx.Region -eq 'germanywestcentral') { 'germanynorth' } else { '' }) }
        '^(Zone|Zones|Availability Zone)' { return (Pick '1', '2', '3', '', '') }
        'Created|Creation'             { return (Get-Date '2026-11-01').AddDays( - (Get-Random -Maximum 1400)).ToString('yyyy-MM-dd HH:mm') }
        'Retir'                        { return $null }
        'Authori[sz]ation|Authentication' { return (Chance 75) }
        '\(GB\)|Size|Capacity' { return (Pick 32, 64, 128, 256, 512, 1024) }
        'Cores|vCPU'                   { return (Pick 2, 4, 8, 16) }
        'Memory'                       { return (Pick 8, 16, 32, 64) }
        'Count|Instances|Nodes|Days|Retention' { return (Get-Random -Minimum 1 -Maximum 30) }
        'Private IP|IP Address$'       { return ('10.' + (Get-Random -Maximum 60) + '.' + (Get-Random -Maximum 250) + '.' + (Get-Random -Minimum 4 -Maximum 250)) }
        'Public IP'                    { return $(if (Chance 20) { '203.0.113.' + (Get-Random -Minimum 2 -Maximum 250) } else { '' }) }
        'Prefix|Address Space'         { return ('10.' + (Get-Random -Maximum 60) + '.' + (Get-Random -Maximum 16) * 16 + '.0/24') }
        'Virtual Network|VNET'         { return ('vnet-nwm-' + $Ctx.Env + '-' + $Ctx.Rc + '-0' + (Get-Random -Minimum 1 -Maximum 4)) }
        'Subnet'                       { return ('snet-' + $Ctx.Workload) }
        'SKU'                          { return (Pick 'Standard_LRS', 'Standard_ZRS', 'Standard_GRS', 'Standard_D4s_v5', 'Standard_E8s_v5', 'Premium_LRS') }
        'Tier'                         { return (Pick 'Standard', 'Standard', 'Premium') }
        'Kind'                         { return (Pick 'StorageV2', 'StorageV2', 'BlockBlobStorage', 'FileStorage') }
        'Type'                         { return (Pick 'Regional', 'Standard', 'Linux', 'Windows') }
        'Version'                      { return (Pick '1.31.2', '1.30.6', '16', '8.0', '12.0') }
        'State|Status'                 { return (Pick 'Succeeded', 'Succeeded', 'Running', 'Ready', 'Available') }
        '\bOS\b|Operating System'      { return (Pick 'Ubuntu 24.04 LTS', 'Windows Server 2022', 'Azure Linux 3') }
        'Enabled|Allow|Required|Disable|^Is |Has ' { return (Chance 70) }
        'Identity'                     { return (Pick 'SystemAssigned', 'UserAssigned', '') }
        default                        { return $(if (Chance 45) { '' } else { Pick 'Default', 'Standard', 'None', 'Automatic' }) }
    }
}

$Total = 0
$Data = [ordered]@{}
foreach ($Folder in (Get-ChildItem -Path $ModulesPath -Directory | Sort-Object Name)) {
    $Bag = [ordered]@{}
    foreach ($Module in (Get-ChildItem -Path $Folder.FullName -Filter '*.ps1' | Sort-Object Name)) {
        $Meta = Get-ARIHtmlModuleMeta -Path $Module.FullName
        if ($Meta.Columns.Count -eq 0) { continue }
        $Count = if ($Volume.ContainsKey($Meta.SheetName)) { $Volume[$Meta.SheetName] * $Scale } elseif (Chance 45) { Get-Random -Minimum 1 -Maximum 12 } else { 0 }
        if ($Count -eq 0) { continue }
        $Columns = @($Meta.Columns) + @('ID') | Select-Object -Unique
        $Short = if ($Prefix.ContainsKey($Meta.SheetName)) { $Prefix[$Meta.SheetName] } else { (($Meta.SheetName -split '\s+' | ForEach-Object { $_.Substring(0, 1) }) -join '').ToLower() }
        $Rows = for ($i = 1; $i -le $Count; $i++) {
            $Sub = Pick $SubBag; $Region = Pick $RegionBag; $Workload = Pick $Workloads
            $Env = if ($Sub -match 'nonprod|sandbox') { 'dev' } else { 'prod' }
            $Rc = $RegionCode[$Region]
            $Name = if ($Short -in 'st', 'cr', 'kv') { "$Short" + 'nwm' + $Workload + $Env + ('{0:d2}' -f ($i % 90)) } else { "$Short-nwm-$Workload-$Env-$Rc-" + ('{0:d3}' -f $i) }
            $Rg = "rg-$Workload-$Env-$Rc"
            $Ctx = @{ Sub = $Sub; Region = $Region; Rc = $Rc; Env = $Env; Workload = $Workload; Name = $Name; Rg = $Rg
                Id = ('/subscriptions/00000000-0000-4000-8000-' + ('{0:d12}' -f ([array]::IndexOf($Subs.n, $Sub) + 1)) + "/resourceGroups/$Rg/providers/Example.Provider/items/$Name") }
            $Row = [ordered]@{}
            foreach ($Column in $Columns) { $Row[$Column] = New-Value -Column $Column -Ctx $Ctx -ColumnRules @($Meta.Rules | Where-Object { $_.col -eq $Column }) -Check $ChecksBySheet[$Meta.SheetName + '|' + $Column] }
            $Row
        }
        $Bag[$Module.BaseName] = @($Rows)
        $Total += $Count
    }
    if ($Bag.Count) { $Data[$Folder.Name] = $Bag }
}

function Write-SampleCache {
    Get-ChildItem $Cache -Filter '*.json' | Remove-Item -Force
    foreach ($Name in $Data.Keys) { $Data[$Name] | ConvertTo-Json -Depth 40 | Out-File (Join-Path $Cache ($Name + '.json')) }
}

# Governance datasets, in the shapes the Advisor, Policy, Defender for Cloud and Subscription jobs return.
$Advice = @(
    @('Cost', 'Right-size or shut down underutilized virtual machines', 'High'), @('Cost', 'Buy reserved instances to save over pay-as-you-go', 'Medium'),
    @('Security', 'Storage accounts should restrict network access', 'High'), @('Security', 'Management ports should be closed on virtual machines', 'High'),
    @('HighAvailability', 'Use availability zones for better resiliency', 'Medium'), @('HighAvailability', 'Enable soft delete for recovery services vaults', 'Medium'),
    @('OperationalExcellence', 'Upgrade to the latest AKS version', 'Medium'), @('Performance', 'Use premium disks for IO-intensive workloads', 'Medium')
)
$Adv = 1..74 | ForEach-Object {
    $a = Pick $Advice; $w = Pick $Workloads; $s = Pick $SubBag
    [ordered]@{ 'Subscription' = $s; 'Resource Group' = "rg-$w-prod-gwc"; 'Resource Type' = (Pick 'virtualMachines', 'storageAccounts', 'managedClusters', 'vaults'); 'Name' = "$w-" + ('{0:d3}' -f $_)
        'Detailed Type' = ''; 'Detailed Name' = ''; 'Category' = $a[0]; 'Impact' = $a[2]; 'Description' = $a[1]; 'SKU' = ''; 'Term' = ''; 'Look-back Period' = ''; 'Quantity' = ''
        'Savings Currency' = $(if ($a[0] -eq 'Cost') { 'EUR' } else { '' }); 'Annual Savings' = $(if ($a[0] -eq 'Cost') { '=' + (Get-Random -Minimum 300 -Maximum 9000) } else { '' }); 'Savings Region' = '' }
}
ConvertTo-Json -InputObject @($Adv) -Depth 4 | Out-File (Join-Path $Cache 'Advisor.htmlextra')

$Controls = 'Storage accounts should prevent shared key access', 'Machines should have vulnerability findings resolved', 'Key vaults should have purge protection enabled',
    'Subnets should be associated with a network security group', 'SQL servers should have auditing enabled', 'Kubernetes clusters should disable local accounts'
$Sec = 1..52 | ForEach-Object {
    $w = Pick $Workloads
    [ordered]@{ 'Subscription' = (Pick $SubBag); 'Resource Group' = "rg-$w-prod-gwc"; 'Resource Type' = (Pick 'storageAccounts', 'virtualMachines', 'vaults', 'virtualNetworks'); 'Resource Name' = "$w-" + ('{0:d3}' -f $_)
        'Categories' = (Pick 'Data', 'Compute', 'Networking', 'IdentityAndAccess'); 'Control' = (Pick $Controls); 'Severity' = (Pick 'High', 'Medium', 'Medium', 'Low'); 'Status' = 'Unhealthy'
        'Remediation' = 'Follow the remediation steps for this recommendation in Defender for Cloud.'; 'Remediation Effort' = (Pick 'Low', 'Moderate'); 'User Impact' = (Pick 'Low', 'Moderate'); 'Threats' = (Pick 'DataExfiltration', 'AccountBreach', 'MaliciousInsider') }
}
ConvertTo-Json -InputObject @($Sec) -Depth 4 | Out-File (Join-Path $Cache 'SecurityCenter.htmlextra')

$Pol = 1..36 | ForEach-Object {
    $Bad = if (Chance 40) { Get-Random -Minimum 1 -Maximum 40 } else { 0 }
    [ordered]@{ 'Initiative' = (Pick 'Microsoft cloud security benchmark', 'NWM landing zone baseline', 'ISO 27001:2022'); 'Initiative Non Compliance Resources' = $Bad; 'Initiative Non Compliance Policies' = [int]($Bad -gt 0)
        'Policy' = (Pick $Controls); 'Policy Type' = (Pick 'BuiltIn', 'BuiltIn', 'Custom'); 'Effect' = (Pick 'Audit', 'AuditIfNotExists', 'Deny'); 'Compliance Resources' = (Get-Random -Minimum 5 -Maximum 400)
        'Non Compliance Resources' = $Bad; 'Unknown Resources' = 0; 'Exempt Resources' = (Pick 0, 0, 0, 2); 'Policy Mode' = 'Indexed'; 'Policy Version' = '1.0.0'; 'Policy Deprecated' = $false; 'Policy Category' = (Pick 'Storage', 'Compute', 'Network', 'Key Vault', 'SQL') }
}
ConvertTo-Json -InputObject @($Pol) -Depth 4 | Out-File (Join-Path $Cache 'Policy.htmlextra')

$Tenant = '00000000-0000-4000-8000-000000000000'
$ScopeText = "$($Subs.Count) subscriptions, all resource groups - synthetic sample data"
$Version = '3.6.16-dxc1'

try {
    # ---- The earlier run: its snapshot is the baseline for the drift view ----
    Write-SampleCache
    $Before = Get-ARIReportData -ReportCache $Cache -InventoryModulesPath $ModulesPath
    $BeforeChecks = Invoke-ARIChecks -Sheets $Before
    $BaselineFile = Join-Path $Work 'Baseline_Snapshot.json'
    $null = Export-ARISnapshot -File $BaselineFile -Snapshot (New-ARISnapshot -Sheets $Before -Findings $BeforeChecks.Findings -Coverage @() -TenantID $Tenant -Scope $ScopeText -ModuleVersion $Version -Generated ([datetime]'2026-11-01T09:30:00Z'))

    # ---- Four weeks of change ----
    $Storage = [System.Collections.Generic.List[object]]@($Data['Storage']['StorageAccounts'])
    foreach ($Row in $Storage[0..3]) { $Row['Secure Transfer Required'] = $false; $Row['Minimum TLS Version'] = 'TLS 1.0' }
    foreach ($Row in ($Storage | Where-Object { $_['Allow Blob Anonymous Access'] -eq $true } | Select-Object -First 3)) { $Row['Allow Blob Anonymous Access'] = $false }
    foreach ($i in 1..5) {
        $Clone = [ordered]@{}; foreach ($Key in $Storage[10].Keys) { $Clone[$Key] = $Storage[10][$Key] }
        $Clone['Name'] = 'stnwmlakehouseprod0' + $i; $Clone['ID'] = ($Clone['ID'] -replace '[^/]+$', $Clone['Name']); $Clone['Resource Group'] = 'rg-lakehouse-prod-gwc'; $Clone['Allow Storage Account Key Access'] = ($i -le 2)
        $Storage.Add($Clone)
    }
    $Data['Storage']['StorageAccounts'] = @($Storage)
    $Machines = [System.Collections.Generic.List[object]]@($Data['Compute']['VirtualMachine'])
    $Machines.RemoveRange(0, 6)
    foreach ($Row in $Machines[0..7]) { $Row['VM Size'] = 'Standard_D8s_v5' }
    $Data['Compute']['VirtualMachine'] = @($Machines)
    $Vaults = @($Data['Security']['Vault'])
    foreach ($Row in $Vaults[0..2]) { $Row['Public Network Access'] = 'Enabled' }
    Write-SampleCache

    # ---- Gaps a real run would record ----
    Initialize-ARICoverage
    Add-ARICoverageEntry -Status 'Failed' -Area 'Microsoft.Consumption/reservationRecommendations' -Target '00000000-0000-4000-8000-000000000006' -Detail 'HTTP 403: The client does not have authorization to perform action Microsoft.Consumption/reservationRecommendations/read over this scope.'
    Add-ARICoverageEntry -Status 'Failed' -Area 'Microsoft.Storage/fileServices' -Target '00000000-0000-4000-8000-000000000002 rg-analytics-prod-weu/stnwmanalyticsprod42' -Detail 'HTTP 404: The requested service is not available for this account kind.'
    Add-ARICoverageEntry -Status 'Partial' -Area 'Processing' -Target 'Network_2' -Detail '2 errors were raised while processing this category; rows or cells may be missing. First: You cannot call a method on a null-valued expression.'
    Add-ARICoverageEntry -Status 'Partial' -Area 'Policy' -Target '00000000-0000-4000-8000-000000000006' -Detail 'One of the three policy calls failed, so no policy data is reported for this subscription.'
    Add-ARICoverageEntry -Status 'Skipped by option' -Area 'VM details' -Target 'all subscriptions' -Detail 'VM quotas, VM size details and storage used capacity were not read (-SkipVMDetails).'
    Add-ARICoverageEntry -Status 'Not requested' -Area 'Tags' -Target 'all resources' -Detail 'Resource tags are read only with -IncludeTags.'
    Add-ARICoverageEntry -Status 'Not requested' -Area 'Costs' -Target 'all subscriptions' -Detail 'Cost data is read only with -IncludeCosts.'

    # ---- The current run, through the same function Invoke-ARI calls ----
    $Pattern = Join-Path $OutDir 'ARI_Sample_{kind}_2026-11-29_09_30'
    $Result = Invoke-ARIDxcOutputs -ReportCache $Cache -NamePattern $Pattern -HtmlReport $true -Snapshot $true -CompareWith $BaselineFile -Sensitivity $Sensitivity -Brand $Brand `
        -TenantID $Tenant -Scope $ScopeText -RunBy 'inventory-reader@northwind-mobility.example' -SubscriptionCount $Subs.Count -Duration '00:07:42' -ModuleVersion $Version
    $Manifest = New-ARIEvidenceManifest -Files @($Result.HtmlFile, $Result.SnapshotFile, $Result.DriftFile) -File ($Pattern.Replace('{kind}', 'Manifest') + '.json') `
        -Run ([ordered]@{ tool = "AzureResourceInventory $Version"; tenantId = $Tenant; scope = $ScopeText; note = 'Synthetic sample data. No Azure tenant was read.' })
    [PSCustomObject]@{
        HtmlFile = $Result.HtmlFile; SnapshotFile = $Result.SnapshotFile; DriftFile = $Result.DriftFile; ManifestFile = $Manifest.File
        Resources = $Result.Resources; Findings = $Result.Findings; Gaps = $Result.Gaps; HtmlSizeKB = [math]::Round((Get-Item $Result.HtmlFile).Length / 1KB)
    }
}
finally {
    Remove-Item -LiteralPath $Work -Recurse -Force
}

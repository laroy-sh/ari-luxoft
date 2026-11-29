<#
.Synopsis
Renders the HTML report from synthetic data, with no Azure sign-in and no Az modules.

.DESCRIPTION
Development aid for the DXC Luxoft HTML report. It reads the real inventory modules for their sheet names, columns
and highlight rules, fills a temporary report cache with invented rows in the same shape the processing phase
writes, and calls Export-ARIHtmlReport. Every name, ID and number it produces is fictional.

.EXAMPLE
pwsh ./tools/New-ARISampleReport.ps1 -OutFile ./sample-report.html
#>
[CmdletBinding()]
param(
    [string]$OutFile = (Join-Path $PWD 'ARI_Sample_Report.html'),
    [int]$Seed = 20261129,
    # Multiplies the row counts, to try the report at the size of a large estate
    [int]$Scale = 1,
    [string]$Sensitivity = 'DXC Internal'
)

$ErrorActionPreference = 'Stop'
$RepoRoot = Split-Path $PSScriptRoot -Parent
. (Join-Path $RepoRoot 'Modules' 'Private' '3.ReportingFunctions' 'Export-ARIHtmlReport.ps1')
$ModulesPath = Join-Path $RepoRoot 'Modules' 'Public' 'InventoryModules'
$Cache = Join-Path ([System.IO.Path]::GetTempPath()) ('ari-sample-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $Cache | Out-Null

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
    'Redis Cache' = 5; 'Event Hubs' = 9; 'Virtual Machine Scale Sets' = 6; 'Managed Identity' = 44; 'Cosmos DB' = 7
}
$Prefix = @{ 'Virtual Machines' = 'vm'; 'Disks' = 'disk'; 'Storage Accounts' = 'st'; 'Virtual Networks' = 'vnet'; 'Network Security Groups' = 'nsg'
    'Public IPs' = 'pip'; 'Key Vaults' = 'kv'; 'SQL DBs' = 'sqldb'; 'SQL Servers' = 'sql'; 'AKS' = 'aks'; 'App Services' = 'app'; 'App Service Plan' = 'asp'
    'Private Endpoint' = 'pep'; 'Network Interface' = 'nic'; 'Load Balancers' = 'lb'; 'Container Registries' = 'cr'; 'Log Analytics' = 'log' }

function New-Value {
    param([string]$Column, [hashtable]$Ctx, [object[]]$ColumnRules)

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
            foreach ($Column in $Columns) { $Row[$Column] = New-Value -Column $Column -Ctx $Ctx -ColumnRules @($Meta.Rules | Where-Object { $_.col -eq $Column }) }
            $Row
        }
        $Bag[$Module.BaseName] = @($Rows)
        $Total += $Count
    }
    if ($Bag.Count) { $Bag | ConvertTo-Json -Depth 40 | Out-File (Join-Path $Cache ($Folder.Name + '.json')) }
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

try {
    $Result = Export-ARIHtmlReport -ReportCache $Cache -File $OutFile -InventoryModulesPath $ModulesPath -Sensitivity $Sensitivity `
        -TenantName 'Northwind Mobility GmbH (sample data)' -TenantID '00000000-0000-4000-8000-000000000000' -Scope "$($Subs.Count) subscriptions, all resource groups" `
        -RunBy 'inventory-reader@northwind-mobility.example' -SubscriptionCount $Subs.Count -Duration '00:07:42' -ModuleVersion '3.6.16+dxc.1' -Generated ([datetime]'2026-11-29T09:30:00Z')
    $Result
}
finally {
    Remove-Item -LiteralPath $Cache -Recurse -Force
}

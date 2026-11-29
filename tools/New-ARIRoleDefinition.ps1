<#
.Synopsis
Generates a custom Azure role for the inventory identity that is narrower than the built-in Reader role.

.DESCRIPTION
Reader grants */read on every resource provider, present and future. This script reads the resource types the
inventory modules, the diagram code and the extraction functions actually refer to, and writes a role definition
that grants read on those providers only, plus the specific read actions the REST calls need.

The result is derived from the source code. It has not been validated against a live tenant. Resource Graph
returns only what the identity can read and says nothing about the rest, so a missing action shows up as missing
rows, not as an error. Compare a run under this role with a run under Reader before relying on it.

.EXAMPLE
pwsh ./tools/New-ARIRoleDefinition.ps1 -AssignableScope /providers/Microsoft.Management/managementGroups/contoso
#>
[CmdletBinding()]
param(
    [string]$OutFile = (Join-Path (Split-Path $PSScriptRoot -Parent) 'deploy' 'ari-inventory-reader.role.json'),
    [string[]]$AssignableScope = @('/subscriptions/00000000-0000-0000-0000-000000000000'),
    [string]$RoleName = 'ARI Inventory Reader'
)

$ErrorActionPreference = 'Stop'
$RepoRoot = Split-Path $PSScriptRoot -Parent
$Providers = [System.Collections.Generic.SortedSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$Sources = Get-ChildItem -Path (Join-Path $RepoRoot 'Modules') -Recurse -Include '*.ps1', '*.kql' -File
foreach ($File in $Sources) {
    # Comments are removed first so that a provider named only in a comment does not earn a permission.
    $Text = [System.IO.File]::ReadAllText($File.FullName)
    $Text = [regex]::Replace($Text, '(?s)<#.*?#>', '')
    $Text = [regex]::Replace($Text, '(?m)^\s*(#|//).*$', '')
    foreach ($Match in [regex]::Matches($Text, "(?i)['""/\s](microsoft\.[a-z0-9]+)/[a-z]")) {
        [void]$Providers.Add($Match.Groups[1].Value.ToLowerInvariant())
    }
}
# Providers that are read through narrower actions below, or that are query surfaces and not resource types.
$Narrow = 'microsoft.resources', 'microsoft.authorization', 'microsoft.management', 'microsoft.costmanagement', 'microsoft.resourcegraph', 'microsoft.insights'
# Azure compares action strings without regard to case. The spelling below follows the provider's own documentation
# so that the file reads the way an Azure administrator expects; a provider not in the list keeps a plain capital.
$Spelling = @{}
foreach ($Known in 'AlertsManagement', 'AnalysisServices', 'ApiManagement', 'AppConfiguration', 'AVS', 'AzureActiveDirectory', 'BotService', 'ClassicCompute',
    'ClassicNetwork', 'ClassicStorage', 'CognitiveServices', 'ConnectedVMwarevSphere', 'ContainerInstance', 'ContainerRegistry', 'ContainerService', 'DataCatalog',
    'DataFactory', 'DataLakeAnalytics', 'DataLakeStore', 'DataMigration', 'DataProtection', 'DBforMariaDB', 'DBforMySQL', 'DBforPostgreSQL', 'DesktopVirtualization',
    'DevCenter', 'DevTestLab', 'DigitalTwins', 'DocumentDB', 'EventGrid', 'EventHub', 'HDInsight', 'HybridCompute', 'IoTCentral', 'KeyVault', 'LabServices',
    'LoadTestService', 'MachineLearningServices', 'ManagedIdentity', 'NetApp', 'NotificationHubs', 'OperationalInsights', 'OperationsManagement', 'PolicyInsights',
    'PowerBIDedicated', 'RecoveryServices', 'RedHatOpenShift', 'ResourceHealth', 'SecurityInsights', 'ServiceBus', 'ServiceFabric', 'SignalRService', 'SqlVirtualMachine',
    'StorageSync', 'StreamAnalytics', 'TimeSeriesInsights', 'VirtualMachineImages', 'VMwareCloudSimple', 'WebPubSub', 'DataShare', 'DomainRegistration',
    'ExtendedLocation', 'OffAzure', 'PowerPlatform', 'ResourceConnector', 'SaaS', 'SecurityDevOps', 'ServicesHub', 'VisualStudio') { $Spelling[$Known.ToLowerInvariant()] = $Known }
$Canonical = {
    param($Name)
    $Short = $Name.Split('.')[1]
    if ($Spelling.ContainsKey($Short)) { return 'Microsoft.' + $Spelling[$Short] }
    'Microsoft.' + $Short.Substring(0, 1).ToUpperInvariant() + $Short.Substring(1)
}

$Actions = [System.Collections.Generic.List[string]]::new()
foreach ($Action in @(
    'Microsoft.Resources/subscriptions/read'
    'Microsoft.Resources/subscriptions/resourceGroups/read'
    'Microsoft.Resources/subscriptions/locations/read'
    'Microsoft.Management/managementGroups/read'
    'Microsoft.ResourceGraph/*/read'
    'Microsoft.Authorization/policyAssignments/read'
    'Microsoft.Authorization/policyDefinitions/read'
    'Microsoft.Authorization/policySetDefinitions/read'
    'Microsoft.CostManagement/query/read'
    'Microsoft.Insights/metrics/read'
    'Microsoft.Insights/components/read'
    'Microsoft.Insights/metricAlerts/read'
    'Microsoft.Insights/dataCollectionRules/read'
)) { $Actions.Add($Action) }
foreach ($Provider in $Providers) {
    if ($Narrow -contains $Provider) { continue }
    $Actions.Add((& $Canonical $Provider) + '/*/read')
}

$Role = [ordered]@{
    Name             = $RoleName
    IsCustom         = $true
    Description      = 'Read access to the resource providers Azure Resource Inventory reports on. Generated by tools/New-ARIRoleDefinition.ps1 from the module source. No write, delete, action or data-plane permission.'
    Actions          = @($Actions | Sort-Object -Unique)
    NotActions       = @()
    DataActions      = @()
    NotDataActions   = @()
    AssignableScopes = @($AssignableScope)
}
$Unsafe = @($Role.Actions | Where-Object { $_ -notmatch '/read$' })
if ($Unsafe) { throw "Refusing to write a role with non-read actions: $($Unsafe -join ', ')" }

New-Item -ItemType Directory -Path (Split-Path $OutFile -Parent) -Force | Out-Null
[System.IO.File]::WriteAllText($OutFile, ($Role | ConvertTo-Json -Depth 4), [System.Text.UTF8Encoding]::new($false))
[PSCustomObject]@{ File = $OutFile; Actions = $Role.Actions.Count; Providers = $Providers.Count }

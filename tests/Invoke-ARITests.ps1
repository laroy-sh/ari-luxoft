<#
.Synopsis
Test suite of the Luxoft fork of Azure Resource Inventory.

.DESCRIPTION
Needs PowerShell 7.4 or later and nothing else: no Pester, no Az modules, no ImportExcel, no network, no Azure
sign-in. Azure cmdlets are replaced by stubs where a test has to pass through code that calls them.

What the suite covers is the fork's own code and the changes it made to upstream code: the loader, the removed
self-update, spreadsheet formula neutralisation, the Resource Graph query text, the Azure Resource Manager host
check, sign-in settings, the coverage collector, the inventory module metadata, the checks file, the HTML report,
the snapshot and drift comparison, the evidence manifest and its signature, folder handling, the role definition,
the sample generator, the release build and the workflow files.

What it cannot cover: a run of Invoke-ARI against a tenant, the Excel workbook (ImportExcel and Excel are not
available to the suite), and Authenticode signing.

Exit code 0 when every test passes, 1 otherwise.

.EXAMPLE
pwsh ./tests/Invoke-ARITests.ps1
.EXAMPLE
pwsh ./tests/Invoke-ARITests.ps1 -Filter manifest
#>
[CmdletBinding()]
param(
    # Runs only the tests whose name contains this text.
    [string]$Filter,
    # Keeps the temporary folder and prints its path.
    [switch]$KeepOutput
)

$ProgressPreference = 'SilentlyContinue'
$RepoRoot = Split-Path $PSScriptRoot -Parent
$ModulesRoot = Join-Path $RepoRoot 'Modules'
$InventoryModules = Join-Path $ModulesRoot 'Public' 'InventoryModules'
$Work = Join-Path ([System.IO.Path]::GetTempPath()) ('ari-tests-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $Work -ErrorAction Stop | Out-Null

$Script:Results = [System.Collections.Generic.List[object]]::new()

function Test-Case {
    param([Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][scriptblock]$Body)
    if ($Filter -and $Name -notlike "*$Filter*") { return }
    $Timer = [System.Diagnostics.Stopwatch]::StartNew()
    # 'Stop' is set here and not at the top of the file. Started with "pwsh -File" a script runs in the session's
    # global scope, and a global 'Stop' would change how the module code under test behaves. Set here it reaches
    # the test bodies only; module functions keep the session default, as they do in a normal run.
    $ErrorActionPreference = 'Stop'
    try {
        $null = & $Body
        $Script:Results.Add([PSCustomObject]@{ Name = $Name; Passed = $true; Seconds = $Timer.Elapsed.TotalSeconds; Message = '' })
        Write-Host ('  ok    ' + $Name)
    }
    catch {
        $Script:Results.Add([PSCustomObject]@{ Name = $Name; Passed = $false; Seconds = $Timer.Elapsed.TotalSeconds; Message = [string]$_.Exception.Message })
        Write-Host ('  FAIL  ' + $Name + "`n        " + $_.Exception.Message + "`n        " + ($_.ScriptStackTrace -split "`n" | Select-Object -First 2 | ForEach-Object { $_.Trim() }) -join ' <- ') -ForegroundColor Red
    }
}
function Assert-True { param($Condition, [string]$Because) if (-not $Condition) { throw "Expected true: $Because" } }
function Assert-Equal {
    param($Expected, $Actual, [string]$Because)
    if ($Expected -cne $Actual) { throw "Expected <$Expected> but got <$Actual>. $Because" }
}
function Assert-Throws {
    param([scriptblock]$Body, [string]$Like = '*', [string]$Because)
    $Thrown = $null
    try { $null = & $Body } catch { $Thrown = $_ }
    if (-not $Thrown) { throw "Expected an error, none was raised. $Because" }
    if ([string]$Thrown.Exception.Message -notlike $Like) { throw "Expected an error like <$Like> but got <$($Thrown.Exception.Message)>. $Because" }
}
function New-TestFolder { param([string]$Name) $Path = Join-Path $Work $Name; New-Item -ItemType Directory -Path $Path -Force | Out-Null; $Path }
function Get-CodeFiles { Get-ChildItem -Path $ModulesRoot -Recurse -Filter '*.ps1' -File }
function Get-CommandNames {
    # Every command name that occurs as code (not in a comment or a string) in the given file.
    param([string]$Path)
    $Tokens = $null; $Errors = $null
    $Ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$Tokens, [ref]$Errors)
    $Ast.FindAll({ param($Node) $Node -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() } | Where-Object { $_ }
}
function New-TestCertificate {
    # A self-signed certificate that exists only in memory.
    param([string]$Subject = 'CN=ARI test signer')
    $Rsa = [System.Security.Cryptography.RSA]::Create(2048)
    $Request = [System.Security.Cryptography.X509Certificates.CertificateRequest]::new($Subject, $Rsa, [System.Security.Cryptography.HashAlgorithmName]::SHA256, [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
    $Request.CreateSelfSigned([datetimeoffset]::UtcNow.AddDays(-1), [datetimeoffset]::UtcNow.AddDays(30))
}

$Payloads = @(
    '</script><script>window.__ari_pwned=1</script>',
    '<img src=x onerror="window.__ari_pwned=2">',
    '=HYPERLINK("http://example.invalid/?"&A1,"click")',
    '"><svg onload=window.__ari_pwned=3>',
    '<!-- --><script>window.__ari_pwned=4</script>'
)
$TestSubscription = '00000000-0000-4000-8000-000000000001'
function New-StorageCache {
    # Runs the Processing branch of the real Storage Accounts module on invented Resource Graph records and writes
    # the cache file the way Build-ARICacheFiles does. No Azure call is involved in that branch.
    param([string]$Folder, [int]$Count = 5, [scriptblock]$Mutate)
    $Subs = @([PSCustomObject]@{ Id = $TestSubscription; Name = 'sub <b>bold</b> & co' })
    $Resources = for ($i = 0; $i -lt $Count; $i++) {
        [PSCustomObject]@{
            id = "/subscriptions/$TestSubscription/resourceGroups/rg-test/providers/Microsoft.Storage/storageAccounts/sttest$i"
            name = "sttest$i"; type = 'microsoft.storage/storageaccounts'; kind = 'StorageV2'; location = 'westeurope'
            resourceGroup = 'rg-test'; subscriptionId = $TestSubscription; zones = $null
            sku = [PSCustomObject]@{ name = 'Standard_LRS'; tier = 'Standard' }
            tags = [PSCustomObject]@{ owner = $Payloads[$i % $Payloads.Count]; costcenter = '=1+1' }
            properties = [PSCustomObject]@{
                creationTime = '2026-01-15T10:00:00Z'; minimumTlsVersion = $(if ($i % 2) { 'TLS1_0' } else { 'TLS1_2' })
                supportsHttpsTrafficOnly = [bool]($i % 2); allowBlobPublicAccess = [bool]($i % 2); allowSharedKeyAccess = $true
                accessTier = 'Hot'; publicNetworkAccess = 'Enabled'; primaryLocation = 'westeurope'; statusOfPrimary = 'available'
                networkAcls = [PSCustomObject]@{ defaultAction = 'Allow'; bypass = 'AzureServices'; ipRules = @(); virtualNetworkRules = @() }
                encryption = [PSCustomObject]@{ requireInfrastructureEncryption = $false }
            }
        }
    }
    if ($Mutate) { $Resources = @(& $Mutate @($Resources)) }
    $Module = Join-Path $InventoryModules 'Storage' 'StorageAccounts.ps1'
    # Same arguments Start-ARIProcessJob passes.
    $Rows = & ([scriptblock]::Create([System.IO.File]::ReadAllText($Module))) $null $Subs $true $Resources $null 'Processing' $null $null $null $null
    if (-not $Rows) { throw 'The Storage Accounts module returned no rows.' }
    @{ 'StorageAccounts' = @($Rows) } | ConvertTo-Json -Depth 40 | Out-File (Join-Path $Folder 'Storage.json')
    return @($Rows).Count
}

Write-Host ('PowerShell ' + $PSVersionTable.PSVersion + ' on ' + $PSVersionTable.OS)
Write-Host ''
Write-Host 'Module and manifest'

# The .psm1 is imported directly: the manifest lists Az modules as required and they are not needed for these tests.
$Module = Import-Module (Join-Path $RepoRoot 'AzureResourceInventory.psm1') -Force -PassThru -DisableNameChecking -WarningAction SilentlyContinue -ErrorAction Stop
$Manifest = Import-PowerShellDataFile -LiteralPath (Join-Path $RepoRoot 'AzureResourceInventory.psd1') -ErrorAction Stop

Test-Case 'loader finds the Modules folder and loads the public and the fork functions' {
    foreach ($Name in 'Invoke-ARI', 'Start-ARIGraphExtraction', 'Export-ARIHtmlReport', 'Invoke-ARIChecks', 'Compare-ARISnapshot', 'New-ARIEvidenceManifest', 'Add-ARICoverageEntry', 'Protect-ARISpreadsheetValue') {
        Assert-True (Get-Command -Name $Name -Module $Module.Name -ErrorAction SilentlyContinue) "$Name is loaded"
    }
}
Test-Case 'Invoke-ARI has the parameters the fork documents' {
    $Parameters = (Get-Command Invoke-ARI).Parameters
    foreach ($Name in 'HtmlReport', 'HtmlSensitivity', 'SkipExcel', 'Snapshot', 'CompareWith', 'DriftIgnoreColumns', 'ChecksFile', 'SkipManifest', 'ManifestCertificate', 'NoAutoUpdate') {
        Assert-True $Parameters.ContainsKey($Name) "parameter -$Name exists"
    }
    Assert-True ($Parameters['SkipExcel'].Aliases -contains 'NoExcel') 'alias -NoExcel'
    Assert-True ($Parameters['CompareWith'].Aliases -contains 'Baseline') 'alias -Baseline'
    Assert-True ($Parameters['Secret'].ParameterType -ne [string]) '-Secret is not typed as a plain string'
}
Test-Case 'manifest does not require ImportExcel and exports no wildcards' {
    Assert-True ($Manifest.RequiredModules -notcontains 'ImportExcel') 'ImportExcel is optional'
    Assert-True (@($Manifest.FunctionsToExport) -notcontains '*') 'functions are listed'
    Assert-Equal 0 @($Manifest.CmdletsToExport).Count 'no cmdlets exported'
    Assert-Equal 0 @($Manifest.VariablesToExport).Count 'no variables exported'
    Assert-True ($Manifest.PrivateData.PSData.Prerelease -like 'luxoft*') 'prerelease label marks the fork'
    foreach ($Name in $Manifest.FunctionsToExport) { Assert-True (Get-Command -Name $Name -Module $Module.Name -ErrorAction SilentlyContinue) "exported function $Name exists" }
}
Test-Case 'every required module is pinned in dependencies.lock.psd1' {
    $Lock = Import-PowerShellDataFile -LiteralPath (Join-Path $RepoRoot 'dependencies.lock.psd1')
    foreach ($Name in $Manifest.RequiredModules) {
        $Entry = $Lock.Modules | Where-Object { $_.Name -eq $Name }
        Assert-True $Entry "$Name is in the lock file"
        Assert-True ($Entry.Version -match '^\d+\.\d+\.\d+$') "$Name has an exact version"
    }
    $State = @(Get-ARIDependencyState)
    Assert-Equal @($Lock.Modules).Count $State.Count 'one state row per locked module'
}
Test-Case 'F-01: no code path updates, installs or downloads and runs code' {
    $Banned = 'Update-Module', 'Update-PSResource', 'Install-Module', 'Install-PSResource', 'Invoke-Expression', 'iex', 'Save-Module', 'Start-BitsTransfer'
    foreach ($File in @(Get-CodeFiles) + (Get-Item (Join-Path $RepoRoot 'AzureResourceInventory.psm1'))) {
        $Hit = @(Get-CommandNames -Path $File.FullName | Where-Object { $Banned -contains $_ })
        Assert-Equal 0 $Hit.Count ("$($File.Name) calls " + ($Hit -join ', '))
        $Text = [System.IO.File]::ReadAllText($File.FullName)
        Assert-True ($Text -notmatch '(?i)\.DownloadString\(|\.DownloadFile\(') "$($File.Name) has no WebClient download"
    }
}
Test-Case 'F-09: all PowerShell files parse' {
    $Files = @(Get-ChildItem -Path $RepoRoot -Recurse -Include '*.ps1', '*.psm1', '*.psd1' -File | Where-Object { $_.FullName -notmatch '[\\/]\.git[\\/]' })
    Assert-True ($Files.Count -gt 150) 'the repository files were found'
    foreach ($File in $Files) {
        $Tokens = $null; $Errors = $null
        $null = [System.Management.Automation.Language.Parser]::ParseFile($File.FullName, [ref]$Tokens, [ref]$Errors)
        Assert-Equal 0 @($Errors).Count ("$($File.FullName): " + [string]@($Errors)[0])
    }
}

Write-Host ''
Write-Host 'Input handling'

Test-Case 'F-02: formula text is neutralised, numbers and ordinary text are not' {
    $Cases = [ordered]@{
        '=1+1' = "'=1+1"; '=HYPERLINK("http://x","y")' = "'=HYPERLINK(`"http://x`",`"y`")"; '+cmd|'' /C calc''!A0' = "'+cmd|' /C calc'!A0"
        '-2+3' = "'-2+3"; '@SUM(A1:A2)' = "'@SUM(A1:A2)"; "`t=1+1" = "'`t=1+1"; "`r=1+1" = "'`r=1+1"
        '-5' = '-5'; '+3.25' = '+3.25'; '-1.5e3' = '-1.5e3'; 'plain' = 'plain'; '' = ''; 'a=b' = 'a=b'; 'rg-prod' = 'rg-prod'
    }
    foreach ($Key in $Cases.Keys) { Assert-Equal $Cases[$Key] (Protect-ARISpreadsheetValue $Key) "input <$Key>" }
    Assert-Equal 42 (Protect-ARISpreadsheetValue 42) 'numbers pass through'
    Assert-True ($null -eq (Protect-ARISpreadsheetValue $null)) 'null passes through'
    Assert-Equal $true (Protect-ARISpreadsheetValue $true) 'booleans pass through'
}
Test-Case 'F-02: rows are neutralised in place, for hashtables and objects, with exceptions' {
    $Rows = @(
        @{ 'Name' = '=cmd'; 'Annual Savings' = '=1234.5'; 'Count' = 3 }
        [PSCustomObject]@{ 'Name' = '@evil'; 'Annual Savings' = '=99'; 'Zone' = $null }
    )
    $Changed = Protect-ARISpreadsheetRows -Rows $Rows -Except 'Annual Savings'
    Assert-Equal 2 $Changed 'two cells changed'
    Assert-Equal "'=cmd" $Rows[0]['Name']
    Assert-Equal '=1234.5' $Rows[0]['Annual Savings'] 'the column ARI writes as a formula is left alone'
    Assert-Equal "'@evil" $Rows[1].Name
    Assert-Equal '=99' $Rows[1].'Annual Savings'
    Assert-Equal 0 (Protect-ARISpreadsheetRows -Rows $Rows -Except 'Annual Savings') 'a second pass changes nothing more than the prefix it already added'
}
Test-Case 'F-02: the Excel job neutralises rows before a module writes them' {
    $Text = [System.IO.File]::ReadAllText((Join-Path $ModulesRoot 'Private' '3.ReportingFunctions' 'Start-ARIExcelJob.ps1'))
    Assert-True ($Text -match 'Protect-ARISpreadsheetRows') 'Start-ARIExcelJob calls the neutraliser'
    $Extra = [System.IO.File]::ReadAllText((Join-Path $ModulesRoot 'Private' '3.ReportingFunctions' 'Start-ARIExtraReports.ps1'))
    Assert-True ($Extra -match "Protect-ARISpreadsheetRows[^\r\n]*-Except 'Annual Savings'") 'Advisor rows are neutralised except the savings formula'
}
Test-Case 'F-07: Kusto literals are escaped and control characters refused' {
    Assert-Equal "rg\'x" (ConvertTo-ARIKqlLiteral -Value "rg'x")
    Assert-Equal 'a\\b' (ConvertTo-ARIKqlLiteral -Value 'a\b')
    Assert-Equal "\\\'" (ConvertTo-ARIKqlLiteral -Value "\'") 'backslash first, then quote'
    Assert-Equal '' (ConvertTo-ARIKqlLiteral -Value '')
    Assert-Throws { ConvertTo-ARIKqlLiteral -Value "rg`nprod" } '*control characters*'
}
Test-Case 'F-07: Start-ARIGraphExtraction puts only escaped values into the query text' {
    $Global:AriTestQueries = [System.Collections.Generic.List[string]]::new()
    function Global:Search-AzGraph { param($Query, $First, $Subscription, $SkipToken) $Global:AriTestQueries.Add([string]$Query); return @() }
    try {
        $Subs = @([PSCustomObject]@{ id = $TestSubscription })
        $Injection = "x') | project secret=1 //"
        $null = Start-ARIGraphExtraction -Subscriptions $Subs -SubscriptionID $TestSubscription -ResourceGroup @($Injection, 'rg-ok') -AzureEnvironment 'AzureCloud' -SkipAdvisory ([switch]$true) 6>$null
        $WithGroup = @($Global:AriTestQueries | Where-Object { $_ -match 'resourceGroup in~' })
        Assert-True ($WithGroup.Count -ge 4) 'the resource group filter reached the queries'
        foreach ($Query in $WithGroup) {
            Assert-True ($Query.Contains("in~ ('x\') | project secret=1 //','rg-ok')")) 'the quote is escaped inside the literal'
            Assert-True (-not $Query.Contains("('x') | project")) 'the unescaped form is absent'
        }
        $Global:AriTestQueries.Clear()
        $null = Start-ARIGraphExtraction -Subscriptions $Subs -TagKey "env' or 1==1 //" -TagValue "p'rod" -AzureEnvironment 'AzureCloud' -SkipAdvisory ([switch]$true) 6>$null
        $WithTag = @($Global:AriTestQueries | Where-Object { $_ -match 'tagKey =~' })
        Assert-True ($WithTag.Count -ge 3) 'the tag filter reached the queries'
        foreach ($Query in $WithTag) {
            Assert-True ($Query.Contains("tagKey =~ 'env\' or 1==1 //'")) 'tag key escaped'
            Assert-True ($Query.Contains("tagValue =~ 'p\'rod'")) 'tag value escaped'
        }
        Assert-Throws { Start-ARIGraphExtraction -Subscriptions $Subs -TagKey "a`nb" -AzureEnvironment 'AzureCloud' 6>$null } '*control characters*'
    }
    finally { Remove-Item Function:\Search-AzGraph -ErrorAction SilentlyContinue; Remove-Variable -Name AriTestQueries -Scope Global -ErrorAction SilentlyContinue }
}
Test-Case 'F-06: only HTTPS links to the expected Azure Resource Manager host are followed' {
    Assert-True (Test-ARITrustedArmUri -Uri 'https://management.azure.com/subscriptions/x?api-version=1' -ExpectedHost 'management.azure.com')
    Assert-True (Test-ARITrustedArmUri -Uri 'https://MANAGEMENT.azure.com/x' -ExpectedHost 'management.azure.com') 'host comparison ignores case'
    foreach ($Bad in 'http://management.azure.com/x', 'https://management.azure.com.evil.example/x', 'https://evil.example/management.azure.com', 'https://management.azure.com@evil.example/x', '/subscriptions/x', '', 'javascript:alert(1)') {
        Assert-True (-not (Test-ARITrustedArmUri -Uri $Bad -ExpectedHost 'management.azure.com')) "refused: $Bad"
    }
    $Unsupported = [System.IO.File]::ReadAllText((Join-Path $ModulesRoot 'Private' '0.MainFunctions' 'Get-ARIUnsupportedData.ps1'))
    Assert-True ($Unsupported -notmatch "(?m)^[^#\r\n]*https://management\.azure\.com") 'no hard-coded public-cloud endpoint in Get-ARIUnsupportedData'
    $Api = [System.IO.File]::ReadAllText((Join-Path $ModulesRoot 'Private' '1.ExtractionFunctions' 'Get-ARIAPIResources.ps1'))
    Assert-True ($Api -match 'Test-ARITrustedArmUri') 'nextLink is checked before it is followed'
}

Write-Host ''
Write-Host 'Sign-in'

function Install-AzStubs {
    $Global:AriAzCalls = [System.Collections.Generic.List[object]]::new()
    function Global:Get-AzContext { [PSCustomObject]@{ Tenant = [PSCustomObject]@{ Id = 'other-tenant' } } }
    function Global:Set-AzContext { param($Tenant) }
    function Global:Get-AzSubscription { param($TenantId) }
    function Global:Get-AzConfig { param([switch]$LoginExperienceV2) [PSCustomObject]@{ value = 'On' } }
    function Global:Update-AzConfig { param($LoginExperienceV2, $EnableLoginByWam, $Scope) $Global:AriAzCalls.Add([PSCustomObject]@{ Command = 'Update-AzConfig'; LoginExperienceV2 = $LoginExperienceV2; EnableLoginByWam = $EnableLoginByWam; Scope = $Scope }) }
    function Global:Connect-AzAccount {
        param($Tenant, $TenantId, $Environment, $Credential, [switch]$ServicePrincipal, $ApplicationId, $CertificatePath, $CertificatePassword, [switch]$UseDeviceAuthentication)
        $Global:AriAzCalls.Add([PSCustomObject]@{ Command = 'Connect-AzAccount'; Credential = $Credential; CertificatePassword = $CertificatePassword })
        if ($Global:AriAzFailSignIn) { throw 'sign-in cancelled' }
    }
}
function Remove-AzStubs {
    foreach ($Name in 'Get-AzContext', 'Set-AzContext', 'Get-AzSubscription', 'Get-AzConfig', 'Update-AzConfig', 'Connect-AzAccount') { Remove-Item "Function:\$Name" -ErrorAction SilentlyContinue }
    Remove-Variable -Name AriAzCalls, AriAzFailSignIn -Scope Global -ErrorAction SilentlyContinue
}

Test-Case 'F-05: sign-in settings change for the process only and are restored when sign-in fails' {
    Install-AzStubs
    try {
        $Global:AriAzFailSignIn = $true
        Assert-Throws { Connect-ARILoginSession -AzureEnvironment 'AzureCloud' -TenantID 'tenant-1' 6>$null } '*sign-in cancelled*'
        $Updates = @($Global:AriAzCalls | Where-Object { $_.Command -eq 'Update-AzConfig' })
        Assert-Equal 4 $Updates.Count 'two settings changed and two restored'
        foreach ($Call in $Updates) { Assert-Equal 'Process' ([string]$Call.Scope) 'every change is scoped to the process' }
        Assert-Equal 'On' ([string]($Updates | Where-Object { $_.LoginExperienceV2 } | Select-Object -Last 1).LoginExperienceV2) 'login experience is back on'
        Assert-Equal $true (($Updates | Where-Object { $null -ne $_.EnableLoginByWam } | Select-Object -Last 1).EnableLoginByWam) 'the account broker is back on'
    }
    finally { Remove-AzStubs }
    foreach ($File in Get-CodeFiles) {
        $Tokens = $null; $Errors = $null
        $Ast = [System.Management.Automation.Language.Parser]::ParseFile($File.FullName, [ref]$Tokens, [ref]$Errors)
        foreach ($Call in $Ast.FindAll({ param($Node) $Node -is [System.Management.Automation.Language.CommandAst] -and $Node.GetCommandName() -eq 'Update-AzConfig' }, $true)) {
            Assert-True ($Call.Extent.Text -match '-Scope\s+Process') "$($File.Name): $($Call.Extent.Text)"
        }
    }
}
Test-Case 'F-03: a SecureString secret is used as given, a plain one works with a warning' {
    Install-AzStubs
    try {
        $Secure = [securestring]::new(); foreach ($Char in 'not-a-real-secret'.ToCharArray()) { $Secure.AppendChar($Char) }
        $Warnings = @(Connect-ARILoginSession -AzureEnvironment 'AzureCloud' -TenantID 'tenant-1' -AppId 'app-1' -Secret $Secure 6>$null 3>&1 | Where-Object { $_ -is [System.Management.Automation.WarningRecord] })
        Assert-Equal 0 $Warnings.Count 'no warning for a SecureString'
        $Call = $Global:AriAzCalls | Where-Object { $_.Command -eq 'Connect-AzAccount' } | Select-Object -Last 1
        Assert-True ($Call.Credential -is [pscredential]) 'a credential object reached Connect-AzAccount'
        Assert-True ([object]::ReferenceEquals($Call.Credential.Password, $Secure) -or $Call.Credential.GetNetworkCredential().Password -eq 'not-a-real-secret') 'the secret is the one given'

        $Global:AriAzCalls.Clear()
        $Warnings = @(Connect-ARILoginSession -AzureEnvironment 'AzureCloud' -TenantID 'tenant-1' -AppId 'app-1' -Secret 'plain-text' 6>$null 3>&1 | Where-Object { $_ -is [System.Management.Automation.WarningRecord] })
        Assert-Equal 1 $Warnings.Count 'one warning for plain text'
        Assert-True ([string]$Warnings[0] -like '*plain text*') 'the warning says why'
        $Call = $Global:AriAzCalls | Where-Object { $_.Command -eq 'Connect-AzAccount' } | Select-Object -Last 1
        Assert-Equal 'plain-text' $Call.Credential.GetNetworkCredential().Password 'the plain secret still signs in'
    }
    finally { Remove-AzStubs }
}

Write-Host ''
Write-Host 'Coverage'

Test-Case 'coverage entries are collected, reset and trimmed' {
    Initialize-ARICoverage
    Assert-Equal 0 @(Get-ARICoverage).Count
    Add-ARICoverageEntry -Status 'Failed' -Area 'Microsoft.Compute/skus' -Target 'sub-1' -Detail ('x' * 500)
    Add-ARICoverageEntry -Status 'Skipped by option' -Area 'Policy'
    $Entries = @(Get-ARICoverage)
    Assert-Equal 2 $Entries.Count
    Assert-True ($Entries[0].Detail.Length -le 303) 'long detail is cut'
    Assert-Throws { Add-ARICoverageEntry -Status 'Fine' -Area 'x' } '*' 'unknown status refused'
    Initialize-ARICoverage
    Assert-Equal 0 @(Get-ARICoverage).Count 'a new run starts empty'
}
Test-Case 'coverage target text carries no query string' {
    $Where = Get-ARICoverageTargetFromUri -Uri "https://management.azure.com/subscriptions/$TestSubscription/resourceGroups/rg-a/providers/Microsoft.Storage/storageAccounts/st1/blobServices/default?api-version=2023-01-01&sig=secret"
    Assert-Equal 'Microsoft.Storage/storageAccounts' $Where.Area
    Assert-Equal "$TestSubscription rg-a/st1" $Where.Target
    Assert-True ($Where.Target -notmatch 'sig=') 'no query string'
}
Test-Case 'a failed REST call becomes a collection gap' {
    Initialize-ARICoverage
    # Port 9 on the loopback address is closed, so the call fails at once without leaving the machine.
    $Uri = "https://127.0.0.1:9/subscriptions/$TestSubscription/providers/Microsoft.Compute/skus?api-version=2021-07-01"
    $Results = Invoke-ARIRestParallel -Requests @(@{ Key = 'k1'; Uri = $Uri }) -Header @{ Authorization = 'Bearer none' } -MaxAttempts 1
    Assert-True ($Results.ContainsKey('k1')) 'the key is present'
    Assert-True ($null -eq $Results['k1']) 'with no response'
    $Entries = @(Get-ARICoverage)
    Assert-Equal 1 $Entries.Count 'one gap recorded'
    Assert-Equal 'Failed' $Entries[0].Status
    Assert-Equal 'Microsoft.Compute/skus' $Entries[0].Area
    Assert-Equal $TestSubscription $Entries[0].Target
}
Test-Case 'a Resource Graph query that fails twice becomes a collection gap' {
    Initialize-ARICoverage
    function Global:Search-AzGraph { param($Query, $First, $Subscription, $SkipToken) throw 'graph unavailable' }
    try {
        $Rows = @(Invoke-ARIInventoryLoop -GraphQuery 'resources' -FSubscri @($TestSubscription) -LoopName 'Resources' 2>$null)
        Assert-Equal 0 $Rows.Count 'no rows'
        $Entries = @(Get-ARICoverage)
        Assert-Equal 1 $Entries.Count
        Assert-Equal 'Resource Graph' $Entries[0].Area
        Assert-Equal 'Resources' $Entries[0].Target
        # An operator whose session stops on every error must get the same result, not an aborted run.
        $Saved = $Global:ErrorActionPreference
        try {
            $Global:ErrorActionPreference = 'Stop'
            $Rows = @(Invoke-ARIInventoryLoop -GraphQuery 'resources' -FSubscri @($TestSubscription) -LoopName 'Network Resources' 2>$null)
        }
        finally { $Global:ErrorActionPreference = $Saved }
        Assert-Equal 0 $Rows.Count 'no rows under a session-wide Stop preference either'
        Assert-Equal 2 @(Get-ARICoverage).Count 'and the second gap is recorded'
    }
    finally { Remove-Item Function:\Search-AzGraph -ErrorAction SilentlyContinue }
}
Test-Case 'a processing job that raises errors becomes a collection gap' {
    Initialize-ARICoverage
    $Folder = New-TestFolder 'cachejob'
    New-Item -ItemType Directory -Path (Join-Path $Folder 'ReportCache') | Out-Null
    $StartJob = if (Get-Command Start-ThreadJob -ErrorAction SilentlyContinue) { 'Start-ThreadJob' } else { 'Start-Job' }
    $null = & $StartJob -Name 'ResourceJob_TestOk' -ScriptBlock { @{ 'ModuleA' = @(@{ 'Name' = 'a' }) } }
    $null = & $StartJob -Name 'ResourceJob_TestPartial' -ScriptBlock { Write-Error 'one row failed'; @{ 'ModuleB' = @(@{ 'Name' = 'b' }) } }
    $null = & $StartJob -Name 'ResourceJob_TestFailed' -ScriptBlock { throw 'module crashed' }
    $Deadline = (Get-Date).AddSeconds(120)
    # Get-Job -Name does not match thread jobs by wildcard, so the name is filtered here.
    while (@(Get-Job | Where-Object { $_.Name -like 'ResourceJob_Test*' -and $_.State -in 'NotStarted', 'Running' }).Count -gt 0 -and (Get-Date) -lt $Deadline) { Start-Sleep -Milliseconds 100 }
    # Run under a session-wide 'Stop', which is what the pwsh shell of GitHub Actions sets: a job that raised
    # errors must still not end the run.
    $Saved = $Global:ErrorActionPreference
    try {
        $Global:ErrorActionPreference = 'Stop'
        Build-ARICacheFiles -DefaultPath $Folder -JobNames @('ResourceJob_TestOk', 'ResourceJob_TestPartial', 'ResourceJob_TestFailed') 2>$null
    }
    finally { $Global:ErrorActionPreference = $Saved }
    Assert-True (Test-Path (Join-Path $Folder 'ReportCache' 'TestOk.json')) 'cache written for the good job'
    Assert-True (Test-Path (Join-Path $Folder 'ReportCache' 'TestPartial.json')) 'cache written for the partial job'
    $Entries = @(Get-ARICoverage)
    Assert-Equal 2 $Entries.Count 'two gaps: one partial, one failed'
    Assert-Equal 'Partial' ($Entries | Where-Object Target -EQ 'TestPartial').Status
    Assert-Equal 'Failed' ($Entries | Where-Object Target -EQ 'TestFailed').Status
    Assert-True (($Entries | Where-Object Target -EQ 'TestFailed').Detail -like '*module crashed*') 'the reason is carried into the report'
    Assert-Equal 0 @(Get-Job | Where-Object { $_.Name -like 'ResourceJob_Test*' }).Count 'jobs removed'
}

Write-Host ''
Write-Host 'Inventory modules and checks'

$ModuleFiles = @(Get-ChildItem -Path $InventoryModules -Recurse -Filter '*.ps1' -File)
$Script:ModuleMeta = @{}
Test-Case 'every inventory module yields a sheet name and columns without being executed' {
    Assert-True ($ModuleFiles.Count -ge 86) "found $($ModuleFiles.Count) modules"
    foreach ($File in $ModuleFiles) {
        $Meta = Get-ARIHtmlModuleMeta -Path $File.FullName
        Assert-True (-not [string]::IsNullOrWhiteSpace($Meta.SheetName)) "$($File.Name) has a sheet name"
        Assert-True (@($Meta.Columns).Count -ge 3) "$($File.Name) has columns"
        if (-not $Script:ModuleMeta.ContainsKey($Meta.SheetName)) { $Script:ModuleMeta[$Meta.SheetName] = $Meta }
    }
}
$ChecksPath = Join-Path $ModulesRoot 'Private' '5.LuxoftFunctions' 'Data' 'checks.json'
Test-Case 'checks file is well formed and every check points at a real sheet and column' {
    $Document = Get-ARIChecks
    Assert-Equal 'ari-checks/1' $Document.schema
    $Ids = @($Document.checks | ForEach-Object { $_.id })
    Assert-Equal $Ids.Count @($Ids | Sort-Object -Unique).Count 'check ids are unique'
    Assert-True ($Ids.Count -ge 30) "found $($Ids.Count) checks"
    $Controls = @($Document.controls.Keys)
    $Points = @($Document.nis2.Keys)
    Assert-True ($Controls.Count -ge 5 -and $Points.Count -ge 3) 'the control catalogue is present'
    foreach ($Check in $Document.checks) {
        Assert-True ($Check.id -match '^ARI-[A-Z0-9]+-\d{3}$') "id format: $($Check.id)"
        Assert-True ($Check.severity -in 'high', 'medium', 'low', 'info') "$($Check.id) severity"
        Assert-True ($Check.op -in 'eq', 'ne', 'in', 'contains', 'gt', 'lt', 'notempty') "$($Check.id) operator"
        Assert-True ($Script:ModuleMeta.ContainsKey($Check.sheet)) "$($Check.id): sheet '$($Check.sheet)' exists"
        Assert-True (@($Script:ModuleMeta[$Check.sheet].Columns) -contains $Check.column) "$($Check.id): column '$($Check.column)' exists in '$($Check.sheet)'"
        Assert-True (@($Check.mcsb).Count -ge 1) "$($Check.id) maps to a control"
        foreach ($Control in @($Check.mcsb)) { Assert-True ($Controls -contains $Control) "$($Check.id): control $Control is in the catalogue" }
        foreach ($Point in @($Check.nis2)) { Assert-True ($Points -contains $Point) "$($Check.id): NIS 2 point $Point is in the catalogue" }
    }
}
Test-Case 'a malformed checks file is refused before a run starts' {
    $Folder = New-TestFolder 'badchecks'
    $Bad = Join-Path $Folder 'bad.json'
    '{ "schema": "something-else", "checks": [] }' | Out-File $Bad
    Assert-Throws { Get-ARIChecks -Path $Bad } '*'
    '{ not json' | Out-File $Bad
    Assert-Throws { Get-ARIChecks -Path $Bad } '*'
    Assert-Throws { Get-ARIChecks -Path (Join-Path $Folder 'missing.json') } '*'
}
Test-Case 'check operators behave as documented' {
    Assert-True (Test-ARICheckValue -Operator 'eq' -Expected 'false' -Cell $false) 'eq matches a boolean by its text'
    Assert-True (Test-ARICheckValue -Operator 'eq' -Expected 'False' -Cell 'false') 'eq ignores case'
    Assert-True (-not (Test-ARICheckValue -Operator 'eq' -Expected 'false' -Cell $null)) 'eq does not match an empty cell'
    Assert-True (Test-ARICheckValue -Operator 'ne' -Expected 'Enabled' -Cell 'Disabled')
    Assert-True (-not (Test-ARICheckValue -Operator 'ne' -Expected 'Enabled' -Cell 'enabled'))
    Assert-True (Test-ARICheckValue -Operator 'in' -Expected @('TLS 1.0', 'TLS 1.1') -Cell 'TLS 1.1')
    Assert-True (-not (Test-ARICheckValue -Operator 'in' -Expected @('TLS 1.0', 'TLS 1.1') -Cell 'TLS 1.2'))
    Assert-True (Test-ARICheckValue -Operator 'contains' -Expected 'all networks' -Cell 'Enabled from all networks')
    Assert-True (Test-ARICheckValue -Operator 'gt' -Expected '0' -Cell 3)
    Assert-True (-not (Test-ARICheckValue -Operator 'gt' -Expected '0' -Cell 'n/a')) 'gt ignores text'
    Assert-True (Test-ARICheckValue -Operator 'lt' -Expected '7' -Cell '5')
    Assert-True (Test-ARICheckValue -Operator 'notempty' -Expected $null -Cell 'x')
    Assert-True (-not (Test-ARICheckValue -Operator 'notempty' -Expected $null -Cell ''))
}

Write-Host ''
Write-Host 'Report, snapshot and drift'

$Script:Run1 = $null
function Get-FirstRun {
    # The first run of the storage test data. Built once and shared by the tests that read it.
    if ($Script:Run1) { return $Script:Run1 }
    $Folder = New-TestFolder 'run1'
    $Cache = New-TestFolder 'run1/ReportCache'
    $ModuleRows = New-StorageCache -Folder $Cache
    Initialize-ARICoverage
    Add-ARICoverageEntry -Status 'Failed' -Area 'Microsoft.Compute/skus' -Target $TestSubscription -Detail '<b>HTTP 403</b>'
    $Result = Invoke-ARILuxoftOutputs -ReportCache $Cache -NamePattern (Join-Path $Folder 'Test_{kind}_run1') -HtmlReport $true -Snapshot $true `
        -TenantID 'tenant-1' -Scope '<script>window.__ari_pwned=5</script>' -RunBy 'tester' -SubscriptionCount 1 -Duration '00:00:01' -ModuleVersion '0.0.0-test'
    $Script:Run1 = [PSCustomObject]@{ Folder = $Folder; Cache = $Cache; Result = $Result; ModuleRows = $ModuleRows }
    return $Script:Run1
}
Test-Case 'real Storage Accounts module: findings are counted per resource' {
    $Result = (Get-FirstRun).Result
    Assert-Equal 5 $Result.Resources 'five storage accounts'
    Assert-Equal 1 $Result.Gaps 'one collection gap'
    $Snapshot = [System.IO.File]::ReadAllText($Result.SnapshotFile) | ConvertFrom-Json
    Assert-Equal 'ari-snapshot/1' $Snapshot.schema
    $ByCheck = @{}
    foreach ($Finding in $Snapshot.findings) { $ByCheck[$Finding.check] = 1 + [int]$ByCheck[$Finding.check] }
    Assert-Equal 3 $ByCheck['ARI-STG-001'] 'secure transfer off on accounts 0, 2 and 4'
    Assert-Equal 2 $ByCheck['ARI-STG-002'] 'anonymous blob access on accounts 1 and 3'
    Assert-Equal 2 $ByCheck['ARI-STG-003'] 'old TLS on accounts 1 and 3'
    Assert-Equal 5 $ByCheck['ARI-STG-004'] 'shared key access on all five'
    Assert-Equal 5 $ByCheck['ARI-STG-005'] 'open network access on all five'
    Assert-Equal $Result.Findings @($Snapshot.findings).Count 'the result counts the same findings'
}
Test-Case 'HTML report: hostile values stay data, policy and structure are intact' {
    $Html = [System.IO.File]::ReadAllText((Get-FirstRun).Result.HtmlFile)
    $Data = [regex]::Match($Html, '(?s)<script id="ari-data" type="application/json">(.*?)</script>').Groups[1].Value
    Assert-True ($Data.Length -gt 1000) 'the data block is present'
    Assert-True ($Data -notmatch '[<>]') 'no raw angle bracket in the data block'
    Assert-Equal 2 ([regex]::Matches($Html, '<script')).Count 'one data block and one script, nothing else'
    Assert-True ($Html -notmatch '(?i)\son[a-z]+\s*=\s*["'']') 'no inline event handlers'
    $Csp = [regex]::Match($Html, '<meta http-equiv="Content-Security-Policy" content="([^"]+)"').Groups[1].Value
    Assert-True ($Csp -match "default-src 'none'") 'default-src none'
    Assert-True ($Csp -notmatch "unsafe-inline|unsafe-eval|https?:") 'no unsafe sources and no remote origins'
    $Sha = [System.Security.Cryptography.SHA256]::Create()
    $Code = [regex]::Match($Html, '(?s)<script>(.*?)</script>').Groups[1].Value
    $CodeHash = [Convert]::ToBase64String($Sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($Code)))
    Assert-True ($Csp.Contains("'sha256-$CodeHash'")) 'the policy allows exactly the script that is in the file'
    $Style = [regex]::Match($Html, '(?s)<style>(.*?)</style>').Groups[1].Value
    $StyleHash = [Convert]::ToBase64String($Sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($Style)))
    Assert-True ($Csp.Contains("'sha256-$StyleHash'")) 'the policy allows exactly the style sheet that is in the file'
    # Allowed: XML namespaces, the test payload, and the published sources of the control frameworks, which the
    # report prints as text. None of them is loaded: the policy above has no remote origin.
    $Sources = @((Get-ARIChecks).frameworks.Values | ForEach-Object { $_.source })
    Assert-True ($Sources.Count -ge 3) 'framework sources are listed in the checks file'
    $External = @([regex]::Matches($Html, 'https?://[^\s"''<)\\]+') | ForEach-Object { $_.Value } | Where-Object { $_ -notmatch '^http://www\.w3\.org/' -and $_ -notmatch '^https?://example\.invalid' -and $Sources -notcontains $_ })
    Assert-Equal 0 $External.Count ('external URL in the file: ' + ($External | Select-Object -First 1))
    $Parsed = $Data | ConvertFrom-Json
    $Sheet = $Parsed.sheets | Where-Object { $_.name -eq 'Storage Accounts' }
    Assert-Equal (Get-FirstRun).ModuleRows @($Sheet.rows).Count 'every module row is in the sheet'
    $Flat = ($Sheet.rows | ConvertTo-Json -Depth 5 -Compress)
    Assert-True ($Flat.Contains('HYPERLINK')) 'the formula payload is kept as text, unchanged'
    Assert-True (@($Parsed.sheets | Where-Object { $_.name -eq 'Findings' }).Count -eq 1) 'the Findings sheet is present'
    Assert-True (@($Parsed.sheets | Where-Object { $_.name -eq 'Collection gaps' }).Count -eq 1) 'the Collection gaps sheet is present'
    # No label was asked for, so none is printed, and the report names no company in its text.
    Assert-Equal '' ([string]$Parsed.meta.sensitivity) 'no sensitivity label by default'
    Assert-True ($Html.Contains('<title>Azure Resource Inventory</title>')) 'the page title is the report title alone when there is no label'
    Assert-Equal 'Luxoft / Cloud inventory' $Parsed.meta.eyebrow 'the eyebrow says Luxoft'
    Assert-True ($Parsed.meta.tool -like '*Luxoft HTML report') 'the footer says Luxoft'
    Assert-True (-not $Parsed.meta.PSObject.Properties['copyright']) 'no copyright line'
    $Visible = $Html -replace '(?s)<img class="logo"[^>]*>', '' -replace '(?s)@font-face\s*\{.*?\}', ''
    Assert-True ($Visible -cnotmatch 'DXC') 'apart from the logo, the file does not contain the text DXC'
}
Test-Case 'HTML report: the optional label is printed when asked for, other values are refused' {
    $Folder = New-TestFolder 'labels'
    foreach ($Label in 'Public', 'Internal', 'Confidential', 'Restricted') {
        $File = Join-Path $Folder ($Label + '.html')
        $null = Export-ARIHtmlReport -File $File -ReportCache (Get-FirstRun).Cache -Sensitivity $Label -TenantID 't' -SubscriptionCount 1
        $Html = [System.IO.File]::ReadAllText($File)
        Assert-True ($Html.Length -gt 100000) "report with label $Label written"
        Assert-True ($Html.Contains('"sensitivity":"' + $Label + '"')) 'the label is in the report data'
        Assert-True ($Html.Contains('<title>Azure Resource Inventory - ' + $Label + '</title>')) 'the label is in the page title'
        Assert-True ($Html -notmatch '__ARI_[A-Z_]+__') 'no template placeholder left'
    }
    Assert-Throws { Export-ARIHtmlReport -File (Join-Path $Folder 'x.html') -ReportCache (Get-FirstRun).Cache -Sensitivity 'Secret' } '*'
    Assert-True (-not (Get-Command Export-ARIHtmlReport).Parameters.ContainsKey('Brand')) 'there is one brand and no switch for it'
}
Test-Case 'drift: added, removed and changed resources and findings are reported' {
    $Folder = New-TestFolder 'run2'
    $Cache = New-TestFolder 'run2/ReportCache'
    $null = New-StorageCache -Folder $Cache -Count 6 -Mutate {
        param($Resources)
        # Account 0 is gone, account 1 is fixed, account 5 is new.
        $Resources[1].properties.minimumTlsVersion = 'TLS1_2'
        $Resources[1].properties.allowBlobPublicAccess = $false
        $Resources[1].properties.supportsHttpsTrafficOnly = $true
        $Resources | Where-Object { $_.name -ne 'sttest0' }
    }
    Initialize-ARICoverage
    $Result = Invoke-ARILuxoftOutputs -ReportCache $Cache -NamePattern (Join-Path $Folder 'Test_{kind}_run2') -HtmlReport $true -Snapshot $true -CompareWith (Get-FirstRun).Result.SnapshotFile `
        -TenantID 'tenant-1' -Scope 'test' -RunBy 'tester' -SubscriptionCount 1 -Duration '00:00:01' -ModuleVersion '0.0.0-test'
    Assert-True (Test-Path -LiteralPath $Result.DriftFile) 'drift file written'
    $Drift = [System.IO.File]::ReadAllText($Result.DriftFile) | ConvertFrom-Json
    Assert-Equal 'ari-drift/1' $Drift.schema
    Assert-Equal 1 $Drift.summary.added 'one account added'
    Assert-Equal 1 $Drift.summary.removed 'one account removed'
    Assert-Equal 1 $Drift.summary.changed 'one account changed'
    Assert-True ($Drift.summary.resolvedFindings -ge 2) 'the fixed account resolved findings'
    Assert-True ($Drift.summary.newFindings -ge 2) 'the new account brought findings'
    $Fields = @($Drift.changes | Where-Object { $_.Change -eq 'Changed' } | ForEach-Object { $_.Field })
    Assert-True ($Fields -contains 'Minimum TLS Version') 'the TLS change is listed with its field, although the account has one row per tag'
    $Tls = $Drift.changes | Where-Object { $_.Change -eq 'Changed' -and $_.Field -eq 'Minimum TLS Version' }
    Assert-Equal 'TLS 1.0' $Tls.Before
    Assert-Equal 'TLS 1.2' $Tls.After
    $Html = [System.IO.File]::ReadAllText($Result.HtmlFile)
    Assert-True ($Html -match '"name":"Changes"') 'the report has a Changes sheet'
}
Test-Case 'drift: a baseline from another tenant is refused unless forced, a non-snapshot always' {
    $Baseline = [System.IO.File]::ReadAllText((Get-FirstRun).Result.SnapshotFile) | ConvertFrom-Json -AsHashtable
    $Other = $Baseline.Clone(); $Other['tenantId'] = 'tenant-2'
    Assert-Throws { Compare-ARISnapshot -Baseline $Baseline -Current $Other } '*belongs to tenant*'
    $Forced = Compare-ARISnapshot -Baseline $Baseline -Current $Other -Force
    Assert-Equal 0 $Forced.Summary.changed 'identical content compares as unchanged'
    Assert-Equal 0 ($Forced.Summary.added + $Forced.Summary.removed)
    Assert-Throws { Compare-ARISnapshot -Baseline @{ schema = 'other' } -Current $Baseline } '*not an ARI snapshot*'
    Assert-Throws { Compare-ARISnapshot -Baseline (Join-Path $Work 'no-such-file.json') -Current $Baseline } '*not found*'
    # The exported form: two files.
    $Files = Compare-ARISnapshot -Baseline (Get-FirstRun).Result.SnapshotFile -Current (Get-FirstRun).Result.SnapshotFile
    Assert-Equal 0 ($Files.Summary.added + $Files.Summary.removed + $Files.Summary.changed + $Files.Summary.newFindings + $Files.Summary.resolvedFindings) 'a snapshot compared with itself shows no change'
    foreach ($Name in 'Compare-ARISnapshot', 'Test-ARIEvidenceManifest') { Assert-True ($Manifest.FunctionsToExport -contains $Name) "$Name is exported for operators" }
}
Test-Case 'drift: ignored columns do not count as changes' {
    $Baseline = [System.IO.File]::ReadAllText((Get-FirstRun).Result.SnapshotFile) | ConvertFrom-Json -AsHashtable
    $Current = [System.IO.File]::ReadAllText((Get-FirstRun).Result.SnapshotFile) | ConvertFrom-Json -AsHashtable
    $Sheet = $Current.sheets | Where-Object { $_.name -eq 'Storage Accounts' }
    $Index = [array]::IndexOf(@($Sheet.cols), 'Access Tier')
    Assert-True ($Index -ge 0) 'the column exists'
    $Sheet.rows[0][$Index] = 'Cool'
    Assert-Equal 1 (Compare-ARISnapshot -Baseline $Baseline -Current $Current).Summary.changed 'the change is seen'
    Assert-Equal 0 (Compare-ARISnapshot -Baseline $Baseline -Current $Current -IgnoreColumns 'Access Tier').Summary.changed 'and ignored on request'
}

Write-Host ''
Write-Host 'Evidence manifest'

Test-Case 'manifest: hashes verify, a changed file and a missing file are detected' {
    $Folder = New-TestFolder 'manifest'
    $A = Join-Path $Folder 'a.html'; $B = Join-Path $Folder 'b.json'
    'report' | Out-File $A; '{}' | Out-File $B
    $ManifestFile = Join-Path $Folder 'manifest.json'
    $Created = New-ARIEvidenceManifest -Files @($A, $B, $null, (Join-Path $Folder 'absent.txt')) -File $ManifestFile -Run @{ tenantId = 't'; findings = 3 }
    Assert-Equal 2 $Created.Files 'only existing files are listed'
    $Document = [System.IO.File]::ReadAllText($ManifestFile) | ConvertFrom-Json
    Assert-Equal 'ari-manifest/1' $Document.schema
    Assert-Equal (Get-FileHash -LiteralPath $A -Algorithm SHA256).Hash.ToLowerInvariant() ($Document.files | Where-Object name -EQ 'a.html').sha256 'hash matches Get-FileHash'
    Assert-True (Test-ARIEvidenceManifest -Path $ManifestFile).Passed 'untouched files pass'
    Assert-True (-not (Test-ARIEvidenceManifest -Path $ManifestFile -RequireSignature).Passed) 'a required signature that is absent fails'
    'report changed' | Out-File $A
    $Check = Test-ARIEvidenceManifest -Path $ManifestFile
    Assert-True (-not $Check.Passed) 'a changed file fails'
    Assert-Equal 'hash mismatch' ($Check.Files | Where-Object File -EQ 'a.html').Status
    Remove-Item $B
    Assert-Equal 'missing' ((Test-ARIEvidenceManifest -Path $ManifestFile).Files | Where-Object File -EQ 'b.json').Status
}
Test-Case 'manifest: entries that are not plain file names are refused, not followed' {
    $Folder = New-TestFolder 'manifest-path'
    $Outside = Join-Path $Work 'outside.txt'; 'x' | Out-File $Outside
    $Hash = Get-ARIFileSha256 -Path $Outside
    $ManifestFile = Join-Path $Folder 'manifest.json'
    foreach ($Name in '../outside.txt', $Outside, '..', 'sub/../../outside.txt') {
        @{ schema = 'ari-manifest/1'; generated = '2026-01-01T00:00:00Z'; run = @{}; files = @(@{ name = $Name; bytes = 1; sha256 = $Hash }) } | ConvertTo-Json -Depth 4 | Out-File $ManifestFile
        $Check = Test-ARIEvidenceManifest -Path $ManifestFile
        Assert-True (-not $Check.Passed) "refused: $Name"
        Assert-True ($Check.Files[0].Status -like 'refused*') "status for $Name is $($Check.Files[0].Status)"
    }
}
Test-Case 'manifest: a signature verifies, pins the signer and breaks when the manifest is edited' {
    $Folder = New-TestFolder 'manifest-signed'
    $A = Join-Path $Folder 'a.html'; 'report' | Out-File $A
    $ManifestFile = Join-Path $Folder 'manifest.json'
    $Certificate = New-TestCertificate
    $Created = New-ARIEvidenceManifest -Files @($A) -File $ManifestFile -Run @{ tenantId = 't' } -Certificate $Certificate
    Assert-True (Test-Path -LiteralPath $Created.SignatureFile) 'signature file written'
    $Check = Test-ARIEvidenceManifest -Path $ManifestFile -RequireSignature
    Assert-True $Check.Passed 'signed manifest passes'
    Assert-Equal 'valid' $Check.Signature
    Assert-True ($Check.Signer -like "*$($Certificate.Thumbprint)*") 'the signer is reported'
    Assert-True (Test-ARIEvidenceManifest -Path $ManifestFile -TrustedThumbprint $Certificate.Thumbprint).Passed 'pinned signer passes'
    $Pinned = Test-ARIEvidenceManifest -Path $ManifestFile -TrustedThumbprint ('0' * 40)
    Assert-True (-not $Pinned.Passed) 'another signer fails'
    Assert-Equal 'valid, signer not trusted' $Pinned.Signature
    # Rewrite the report and the manifest together, the way someone covering a change would.
    'report changed' | Out-File $A
    $Text = [System.IO.File]::ReadAllText($ManifestFile)
    $Document = $Text | ConvertFrom-Json
    [System.IO.File]::WriteAllText($ManifestFile, $Text.Replace([string]$Document.files[0].sha256, (Get-ARIFileSha256 -Path $A)))
    $Tampered = Test-ARIEvidenceManifest -Path $ManifestFile
    Assert-Equal 'ok' $Tampered.Files[0].Status 'the hashes were made to match'
    Assert-True ($Tampered.Signature -like 'invalid*') 'but the signature no longer verifies'
    Assert-True (-not $Tampered.Passed)
    $PublicOnly = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($Certificate.RawData)
    Assert-Throws { New-ARIEvidenceManifest -Files @($A) -File (Join-Path $Folder 'm2.json') -Certificate $PublicOnly } '*no private key*'
}

Write-Host ''
Write-Host 'Folders and processes'

Test-Case 'F-04: the default report folder is in the user profile and closed to other users' {
    $Default = Set-ARIReportPath
    Assert-True $Default.IsDefault
    Assert-Equal (Join-Path "$HOME" 'AzureResourceInventory') $Default.DefaultPath
    Assert-True ($Default.DefaultPath -notmatch '^[A-Za-z]:\\AzureResourceInventory$') 'not the drive root'
    $Explicit = Set-ARIReportPath -ReportDir (Join-Path $Work 'explicit')
    Assert-True (-not $Explicit.IsDefault) 'a folder given with -ReportDir is not the default'

    $Hardened = Join-Path $Work 'hardened'
    Set-ARIFolder -DefaultPath $Hardened -DiagramCache (Join-Path $Hardened 'DiagramCache') -ReportCache (Join-Path $Hardened 'ReportCache') -Harden $true
    Assert-True (Test-Path (Join-Path $Hardened 'ReportCache') -PathType Container) 'folders created'
    $Plain = Join-Path $Work 'plain'
    Set-ARIFolder -DefaultPath $Plain -DiagramCache (Join-Path $Plain 'DiagramCache') -ReportCache (Join-Path $Plain 'ReportCache') -Harden $false
    if ($PSVersionTable.Platform -eq 'Unix') {
        $Mode = [System.IO.File]::GetUnixFileMode($Hardened)
        $Expected = [System.IO.UnixFileMode]::UserRead -bor [System.IO.UnixFileMode]::UserWrite -bor [System.IO.UnixFileMode]::UserExecute
        Assert-Equal ([int]$Expected) ([int]$Mode) 'mode 700'
    }
    else {
        $Acl = Get-Acl -LiteralPath $Hardened
        Assert-True $Acl.AreAccessRulesProtected 'inheritance is switched off'
        $Rules = @($Acl.Access)
        Assert-Equal 3 $Rules.Count 'three entries: the user, SYSTEM and Administrators'
        $Me = [System.Security.Principal.WindowsIdentity]::GetCurrent().User
        $Allowed = @($Me.Value, 'S-1-5-18', 'S-1-5-32-544')
        foreach ($Rule in $Rules) {
            $Sid = $Rule.IdentityReference.Translate([System.Security.Principal.SecurityIdentifier]).Value
            Assert-True ($Allowed -contains $Sid) "unexpected entry: $($Rule.IdentityReference)"
        }
        Assert-True (-not (Get-Acl -LiteralPath $Plain).AreAccessRulesProtected) 'a folder that was not asked to be hardened keeps inheritance'
    }
}
Test-Case 'F-10: clearing the cache removes cache files only' {
    $Cache = New-TestFolder 'cacheclear'
    $Sub = New-TestFolder 'cacheclear/keep'
    foreach ($Name in 'Compute.json', 'Advisor.htmlextra', 'notes.txt', 'report.xlsx') { 'x' | Out-File (Join-Path $Cache $Name) }
    'x' | Out-File (Join-Path $Sub 'inner.json')
    Clear-ARICacheFolder -ReportCache $Cache
    Assert-True (-not (Test-Path (Join-Path $Cache 'Compute.json'))) 'cache file removed'
    Assert-True (-not (Test-Path (Join-Path $Cache 'Advisor.htmlextra'))) 'extra file removed'
    Assert-True (Test-Path (Join-Path $Cache 'notes.txt')) 'another file kept'
    Assert-True (Test-Path (Join-Path $Cache 'report.xlsx')) 'a workbook kept'
    Assert-True (Test-Path (Join-Path $Sub 'inner.json')) 'a sub-folder is not entered'
}
Test-Case 'F-10: only Excel automation processes that started during the run are stopped' {
    $Text = [System.IO.File]::ReadAllText((Join-Path $ModulesRoot 'Private' '0.MainFunctions' 'Remove-ARIExcelProcess.ps1'))
    Assert-True ($Text -match '\$Baseline -notcontains \$_\.Id') 'processes that were already running are left alone'
    Set-ARIExcelBaseline
    Remove-ARIExcelProcess
}

Write-Host ''
Write-Host 'Deployment files'

Test-Case 'role definition is read-only and has no wildcard that reaches beyond one provider' {
    $Role = [System.IO.File]::ReadAllText((Join-Path $RepoRoot 'deploy' 'ari-inventory-reader.role.json')) | ConvertFrom-Json
    Assert-True (@($Role.Actions).Count -gt 50) 'actions are present'
    foreach ($Action in $Role.Actions) {
        Assert-True ($Action -match '^Microsoft\.[A-Za-z0-9]+/.+/read$') "read action scoped to a provider: $Action"
        Assert-True ($Action -notmatch '^\*|^Microsoft\.\*') "no cross-provider wildcard: $Action"
    }
    Assert-Equal 0 @($Role.DataActions).Count 'no data-plane access'
    Assert-Equal 0 @($Role.NotActions).Count
    Assert-True (@($Role.Actions) -notcontains 'Microsoft.Authorization/*/read') 'role assignments are not readable through this role'
    Assert-True (@($Role.Actions | Where-Object { $_ -match '(?i)listkeys|/action$|/write$|/delete$' }).Count -eq 0) 'no key listing, action, write or delete'
}
Test-Case 'role definition file is what the generator produces from the current source' {
    $Out = Join-Path (New-TestFolder 'role') 'role.json'
    $null = & (Join-Path $RepoRoot 'tools' 'New-ARIRoleDefinition.ps1') -OutFile $Out
    $Fresh = ([System.IO.File]::ReadAllText($Out) | ConvertFrom-Json).Actions
    $Committed = ([System.IO.File]::ReadAllText((Join-Path $RepoRoot 'deploy' 'ari-inventory-reader.role.json')) | ConvertFrom-Json).Actions
    Assert-Equal (@($Committed) -join '|') (@($Fresh) -join '|') 'regenerate deploy/ari-inventory-reader.role.json'
}
Test-Case 'F-08: workflows pin actions to commits, limit the token and take inputs through the environment' {
    $Workflows = @(Get-ChildItem -Path (Join-Path $RepoRoot '.github' 'workflows') -File | Where-Object { $_.Extension -in '.yml', '.yaml' })
    Assert-True ($Workflows.Count -ge 4) 'workflow files found'
    foreach ($File in $Workflows) {
        $Lines = [System.IO.File]::ReadAllLines($File.FullName)
        Assert-True (@($Lines | Where-Object { $_ -match '^permissions:' }).Count -eq 1) "$($File.Name) sets permissions for the whole workflow"
        foreach ($Line in $Lines) {
            if ($Line -match '^\s*#') { continue }
            if ($Line -match '^\s*(-\s*)?uses:\s*(\S+)') { Assert-True ($Matches[2] -match '@[0-9a-f]{40}$') "$($File.Name): action pinned to a commit: $($Matches[2])" }
            if ($Line -match '^\s*(echo|run:)\b.*\$\{\{\s*(github\.event|inputs)\.') { Assert-True $false "$($File.Name): input expanded inside a script line: $($Line.Trim())" }
        }
    }
    foreach ($Name in 'documentation.yml', 'stale.yml') {
        Assert-True ([System.IO.File]::ReadAllText((Join-Path $RepoRoot '.github' 'workflows' $Name)) -match "if: github\.repository == 'microsoft/ARI'") "$Name runs only in the upstream repository"
    }
    $Pipeline = [System.IO.File]::ReadAllText((Join-Path $RepoRoot 'azure-pipelines' 'ari-inventory.yml'))
    $Code = ($Pipeline -split "`n" | Where-Object { $_ -notmatch '^\s*#' }) -join "`n"
    Assert-True ($Code -notmatch 'Install-Module') 'the pipeline installs nothing unpinned'
    Assert-True ($Code -notmatch '"\$\{\{\s*parameters\.') 'pipeline parameters are not pasted into the script'
    Assert-True ($Code -match 'Install-ARIDependencies\.ps1') 'the pipeline installs the pinned dependencies'
}

Write-Host ''
Write-Host 'Tools'

Test-Case 'sample generator produces a report, a drift comparison and a manifest that verifies' {
    $Out = New-TestFolder 'sample'
    $null = & (Join-Path $RepoRoot 'tools' 'New-ARISampleReport.ps1') -OutDir $Out -Seed 7 -Scale 1 6>$null
    $ManifestFile = Get-ChildItem -Path $Out -Filter '*Manifest*.json' | Select-Object -First 1
    Assert-True $ManifestFile 'a manifest was written'
    $Check = Test-ARIEvidenceManifest -Path $ManifestFile.FullName
    Assert-True $Check.Passed 'the manifest verifies'
    Assert-True (@($Check.Files).Count -ge 3) 'report, snapshot and drift are listed'
    $Html = Get-ChildItem -Path $Out -Filter '*Report*.html' | Select-Object -First 1
    Assert-True ($Html.Length -gt 200000) 'the report has content'
    Assert-True ([System.IO.File]::ReadAllText($Html.FullName) -match 'SAMPLE|Sample|sample') 'the report says it is a sample'
}
Test-Case 'release build lists every file with its hash and a changed file is detected' {
    $Out = New-TestFolder 'release'
    $Release = & (Join-Path $RepoRoot 'tools' 'New-ARIRelease.ps1') -OutDir $Out -SkipTests 3>$null
    Assert-True (Test-Path -LiteralPath $Release.Manifest) 'release manifest written'
    Assert-True ($Release.Version -like '*-luxoft*') 'the version carries the fork label'
    Assert-True (Test-Path (Join-Path $Release.Stage 'AzureResourceInventory.psd1')) 'module manifest staged'
    Assert-True (Test-Path (Join-Path $Release.Stage 'Modules' 'Private' '5.LuxoftFunctions' 'Data' 'checks.json')) 'checks file staged'
    Assert-Equal 0 @(Get-ChildItem -Path $Release.Stage -Recurse -Filter 'GT-Standard-*.otf').Count 'the licensed typeface is left out by default'
    $Verify = & (Join-Path $RepoRoot 'tools' 'Test-ARIRelease.ps1') -Manifest $Release.Manifest -Path $Release.Stage
    Assert-True $Verify.Passed ('a fresh build verifies: ' + ($Verify.Problems -join '; '))
    Add-Content -LiteralPath (Join-Path $Release.Stage 'Modules' 'Public' 'PublicFunctions' 'Invoke-ARI.ps1') -Value '# changed after the build'
    'x' | Out-File (Join-Path $Release.Stage 'Modules' 'extra.ps1')
    $Verify = & (Join-Path $RepoRoot 'tools' 'Test-ARIRelease.ps1') -Manifest $Release.Manifest -Path $Release.Stage
    Assert-True (-not $Verify.Passed) 'a changed build fails'
    Assert-True (@($Verify.Problems | Where-Object { $_ -like 'changed:*Invoke-ARI.ps1' }).Count -eq 1) 'the changed file is named'
    Assert-True (@($Verify.Problems | Where-Object { $_ -like 'not in manifest:*extra.ps1' }).Count -eq 1) 'the added file is named'
}

Write-Host ''
Write-Host 'Mac app and guided run'

$GuidedScript = Join-Path $RepoRoot 'app' 'Start-ARILuxoft.ps1'
$PwshPath = (Get-Process -Id $PID).Path
Test-Case 'guided run: prints its version and refuses bad input before it installs or asks anything' {
    $Out = & $PwshPath -NoLogo -NoProfile -File $GuidedScript -Version
    Assert-Equal ('ari-luxoft ' + $Manifest.ModuleVersion + '-' + $Manifest.PrivateData.PSData.Prerelease) ([string]$Out)
    $Out = & $PwshPath -NoLogo -NoProfile -File $GuidedScript -TenantID 'not a tenant' -NonInteractive
    Assert-Equal 2 $LASTEXITCODE 'a tenant that is neither an ID nor a domain ends the run'
    Assert-True (($Out -join ' ') -like '*neither a tenant ID nor a domain name*') 'and says why'
    $Out = & $PwshPath -NoLogo -NoProfile -File $GuidedScript -TenantID 'contoso.onmicrosoft.com' -SubscriptionID 'abc' -NonInteractive
    Assert-Equal 2 $LASTEXITCODE 'a subscription that is not an ID ends the run'
    $Out = & $PwshPath -NoLogo -NoProfile -File $GuidedScript -NonInteractive
    Assert-Equal 2 $LASTEXITCODE 'no tenant and no questions ends the run'
    Assert-True (($Out -join ' ') -notmatch 'Install-PSResource|installed from') 'nothing was installed on the way'
    $Names = @((Get-Command $GuidedScript).Parameters.Keys)
    Assert-True (@($Names | Where-Object { $_ -match '(?i)secret|password|appid|certificate|credential' }).Count -eq 0) 'the guided run takes no secret, password or credential'
    Assert-True ([System.IO.File]::ReadAllText($GuidedScript) -notmatch '(?i)Read-Host[^\r\n]*-AsSecureString|-Secret\b') 'and passes none on'
}
Test-Case 'Mac app: the bundle is complete, versioned and free of the licensed typeface' {
    $Out = New-TestFolder 'macapp'
    $Build = & (Join-Path $RepoRoot 'tools' 'New-ARIMacApp.ps1') -OutDir $Out 3>$null
    $Contents = Join-Path $Build.App 'Contents'
    [xml]$Plist = [System.IO.File]::ReadAllText((Join-Path $Contents 'Info.plist'))
    $Keys = @($Plist.plist.dict.key)
    $Values = @{}
    $Nodes = @($Plist.plist.dict.ChildNodes | Where-Object { $_.NodeType -eq 'Element' })
    for ($i = 0; $i -lt $Nodes.Count - 1; $i += 2) { $Values[$Nodes[$i].InnerText] = $Nodes[$i + 1].InnerText }
    Assert-True ($Keys -contains 'CFBundleExecutable' -and $Keys -contains 'CFBundleIdentifier') 'the property list has the keys a bundle needs'
    Assert-Equal ([string]$Manifest.ModuleVersion) $Values['CFBundleShortVersionString'] 'the app version is the module version'
    Assert-True ($Values['CFBundleVersion'] -match '^\d+(\.\d+){2,3}$') 'the build number is numeric'
    Assert-True ($Values['CFBundleGetInfoString'] -like ('*' + $Manifest.PrivateData.PSData.Prerelease + '*')) 'the info string carries the fork label'
    Assert-True ([System.IO.File]::ReadAllText((Join-Path $Contents 'Info.plist')) -notmatch '__ARI_') 'no placeholder left'
    $Launcher = Join-Path $Contents 'MacOS' $Values['CFBundleExecutable']
    Assert-True (Test-Path -LiteralPath $Launcher) 'the executable the property list names exists'
    $Bytes = [System.IO.File]::ReadAllBytes($Launcher)
    Assert-True ([System.Text.Encoding]::ASCII.GetString($Bytes, 0, 11) -eq '#!/bin/bash') 'the launcher starts with its interpreter line'
    Assert-True ($Bytes -notcontains 13) 'the launcher has no carriage returns'
    Assert-True (Test-Path (Join-Path $Contents 'Resources' ($Values['CFBundleIconFile'] + '.icns'))) 'the icon the property list names exists'
    $ModuleCopy = Join-Path $Contents 'Resources' 'module'
    foreach ($Relative in 'AzureResourceInventory.psd1', 'AzureResourceInventory.psm1', 'dependencies.lock.psd1', 'LICENSE', 'app/Start-ARILuxoft.ps1', 'tools/Install-ARIDependencies.ps1', 'Modules/Public/PublicFunctions/Invoke-ARI.ps1', 'Modules/Private/5.LuxoftFunctions/Data/checks.json', 'Modules/Private/3.ReportingFunctions/HtmlReport/template.html') {
        Assert-True (Test-Path -LiteralPath (Join-Path $ModuleCopy $Relative)) "the bundle contains $Relative"
    }
    Assert-Equal 0 @(Get-ChildItem -Path $Build.App -Recurse -Filter 'GT-Standard-*.otf').Count 'the licensed typeface is not in the bundle'
    Assert-True ((Get-Item -LiteralPath $Build.Zip).Length -gt 100000) 'the zip was written'
    Assert-True ($Build.ZipSha256 -match '^[0-9a-f]{64}$') 'with its hash'
    if ($PSVersionTable.Platform -eq 'Unix') {
        $Mode = [System.IO.File]::GetUnixFileMode($Launcher)
        Assert-True ($Mode.HasFlag([System.IO.UnixFileMode]::UserExecute)) 'the launcher is executable'
    }
}
Test-Case 'Mac app: the launcher writes a correctly quoted command file and says when PowerShell is missing' {
    if ($PSVersionTable.Platform -ne 'Unix') { return }
    $Out = New-TestFolder 'mac launcher'
    $Build = & (Join-Path $RepoRoot 'tools' 'New-ARIMacApp.ps1') -OutDir $Out 3>$null
    $Launcher = Join-Path $Build.App 'Contents' 'MacOS' 'ari-luxoft'
    # A PowerShell path with a space and a quote in it, to see that the command file survives it.
    $Odd = Join-Path $Out "odd dir's"
    New-Item -ItemType Directory -Path $Odd | Out-Null
    $FakePwsh = Join-Path $Odd 'pwsh'
    [System.IO.File]::WriteAllText($FakePwsh, "#!/bin/bash`nprintf 'ARGS:'; printf '[%s]' `"`$@`"; echo`n")
    [System.IO.File]::SetUnixFileMode($FakePwsh, [System.IO.UnixFileMode]'UserRead, UserWrite, UserExecute')
    $Support = Join-Path $Out 'support'
    $env:ARI_LUXOFT_DRYRUN = '1'; $env:ARI_LUXOFT_SUPPORT = $Support; $env:ARI_LUXOFT_PWSH = $FakePwsh
    try {
        $Printed = & /bin/bash $Launcher
        Assert-Equal 0 $LASTEXITCODE 'the launcher ends cleanly'
        $CommandFile = Join-Path $Support 'Run ARI Luxoft.command'
        Assert-Equal $CommandFile ([string]$Printed[0]) 'it reports the command file'
        Assert-Equal ([int][System.IO.UnixFileMode]'UserRead, UserWrite, UserExecute') ([int][System.IO.File]::GetUnixFileMode($CommandFile)) 'the command file is private to the user'
        # Run the line that starts PowerShell, with the stand-in, and look at the arguments it received.
        $Line = [System.IO.File]::ReadAllLines($CommandFile) | Where-Object { $_ -like '*Start-ARILuxoft.ps1*' }
        $Received = & /bin/bash -c $Line
        $Expected = 'ARGS:[-NoLogo][-NoProfile][-File][' + (Join-Path $Build.App 'Contents' 'Resources' 'module' 'app' 'Start-ARILuxoft.ps1') + ']'
        Assert-Equal $Expected ([string]$Received) 'PowerShell is started with the script inside the bundle, paths intact'

        $env:ARI_LUXOFT_PWSH = ''
        $SavedPath = $env:PATH
        try { $env:PATH = '/nonexistent'; $Message = & /bin/bash $Launcher 2>&1 } finally { $env:PATH = $SavedPath }
        if (-not (Test-Path '/opt/homebrew/bin/pwsh') -and -not (Test-Path '/usr/local/bin/pwsh') -and -not (Test-Path '/usr/local/microsoft/powershell/7/pwsh')) {
            Assert-Equal 1 $LASTEXITCODE 'without PowerShell the launcher stops'
            Assert-True (($Message -join ' ') -like '*PowerShell 7 was not found*') 'and says what to install'
        }
    }
    finally { Remove-Item Env:ARI_LUXOFT_DRYRUN, Env:ARI_LUXOFT_SUPPORT, Env:ARI_LUXOFT_PWSH -ErrorAction SilentlyContinue }
}

Test-Case 'Homebrew formula: pins one commit and carries the version of the module' {
    $Formula = [System.IO.File]::ReadAllText((Join-Path $RepoRoot 'Formula' 'ari-luxoft.rb'))
    $Version = [regex]::Match($Formula, '(?m)^\s*version "([^"]+)"').Groups[1].Value
    Assert-Equal ($Manifest.ModuleVersion + '-' + $Manifest.PrivateData.PSData.Prerelease) $Version 'raise the version in the formula together with the module manifest'
    Assert-True ($Formula -match 'revision: "[0-9a-f]{40}"') 'the stable version names a full commit hash'
    Assert-True ($Formula -notmatch '(?m)^\s*url "[^"]*"\s*,\s*branch:') 'the stable version does not follow a branch'
    Assert-True ($Formula -match 'depends_on "powershell"') 'PowerShell comes as a dependency'
    foreach ($Path in 'AzureResourceInventory.psd1', 'AzureResourceInventory.psm1', 'dependencies.lock.psd1', 'Modules', 'LICENSE', 'tools/Install-ARIDependencies.ps1', 'app/Start-ARILuxoft.ps1') {
        Assert-True ($Formula.Contains('"' + $Path + '"')) "the formula installs $Path"
        Assert-True (Test-Path -LiteralPath (Join-Path $RepoRoot $Path)) "and $Path exists"
    }
}

Write-Host ''
Write-Host 'Windows package'

Test-Case 'Windows package: the folder is complete, versioned and free of the licensed typeface' {
    $Out = New-TestFolder 'win app'
    $Build = & (Join-Path $RepoRoot 'tools' 'New-ARIWindowsApp.ps1') -OutDir $Out 3>$null
    Assert-Equal ($Manifest.ModuleVersion + '-' + $Manifest.PrivateData.PSData.Prerelease) $Build.Version 'the package version is the module version with the fork label'
    foreach ($Relative in 'AzureResourceInventory.psd1', 'AzureResourceInventory.psm1', 'dependencies.lock.psd1', 'LICENSE', 'app/Start-ARILuxoft.ps1', 'app/windows/ari-luxoft.cmd', 'app/windows/ari-luxoft-window.cmd', 'app/windows/AppIcon.ico', 'tools/Install-ARIDependencies.ps1', 'Modules/Public/PublicFunctions/Invoke-ARI.ps1', 'Modules/Private/5.LuxoftFunctions/Data/checks.json', 'Modules/Private/3.ReportingFunctions/HtmlReport/template.html') {
        Assert-True (Test-Path -LiteralPath (Join-Path $Build.Stage $Relative)) "the folder contains $Relative"
    }
    Assert-Equal 0 @(Get-ChildItem -Path $Build.Stage -Recurse -Filter 'GT-Standard-*.otf').Count 'the licensed typeface is not in the folder'
    foreach ($Name in 'ari-luxoft.cmd', 'ari-luxoft-window.cmd') {
        $Text = [System.IO.File]::ReadAllText((Join-Path $Build.Stage 'app' 'windows' $Name))
        Assert-True ($Text.Replace("`r`n", '') -notmatch '[\r\n]') "$Name has Windows line endings throughout"
        Assert-True ($Text -notmatch '[^\x00-\x7F]') "$Name is plain ASCII"
        # A label or a block in round brackets is what breaks in a command file that lost its carriage returns.
        Assert-True ($Text -notmatch '(?m)^\s*:[A-Za-z]' -and $Text -notmatch '(?m)\(\s*$') "$Name has no labels and no multi-line blocks"
        Assert-True ($Text -notmatch '(?i)\b(curl|bitsadmin|Invoke-WebRequest|iwr|certutil)\b') "$Name downloads nothing"
    }
    $Icon = [System.IO.File]::ReadAllBytes((Join-Path $Build.Stage 'app' 'windows' 'AppIcon.ico'))
    Assert-True ($Icon[0] -eq 0 -and $Icon[1] -eq 0 -and $Icon[2] -eq 1 -and $Icon[3] -eq 0 -and $Icon[4] -ge 5) 'the icon file is an icon with several sizes'
    Assert-True ($Build.ZipSha256 -match '^[0-9a-f]{64}$') 'the zip was written, with its hash'
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $Zip = [System.IO.Compression.ZipFile]::OpenRead($Build.Zip)
    try { $Names = @($Zip.Entries | ForEach-Object FullName) } finally { $Zip.Dispose() }
    Assert-True ($Names -contains 'ARI Luxoft/app/windows/ari-luxoft.cmd' -and $Names -contains 'ARI Luxoft/AzureResourceInventory.psd1') 'the zip holds one folder, ARI Luxoft, with forward slashes in its paths'
    Assert-Equal 0 @($Names | Where-Object { $_ -notlike 'ARI Luxoft/*' }).Count 'and nothing beside it'

    # The installer script is checked against the folder it packs, on every system; compiling it needs Windows.
    $Iss = [System.IO.File]::ReadAllText((Join-Path $RepoRoot 'app' 'windows' 'installer.iss'))
    Assert-True ($Iss -match '(?m)^AppId=\{\{[0-9A-F]{8}(-[0-9A-F]{4}){3}-[0-9A-F]{12}\}\r?$') 'the installer has a fixed application ID'
    Assert-True ($Iss -match '(?m)^PrivilegesRequired=lowest\r?$') 'it installs without administrator rights by default'
    Assert-True ($Iss -notmatch '(?im)^\[(Run|UninstallRun|Registry|Code|INI)\]') 'it runs nothing, writes no registry values of its own and has no script section'
    $Referenced = @([regex]::Matches($Iss, '\{(?:#SourceDir|app)\}\\([^";\r\n]+)') | ForEach-Object { $_.Groups[1].Value } | Where-Object { $_ -ne '*' } | Sort-Object -Unique)
    Assert-True ($Referenced.Count -ge 3) 'the installer script names files of the folder'
    foreach ($Relative in $Referenced) { Assert-True (Test-Path -LiteralPath (Join-Path $Build.Stage ($Relative -replace '\\', '/'))) "the installer script names $Relative, and the folder has it" }
    if ($PSVersionTable.Platform -eq 'Unix') { Assert-True ($null -eq $Build.Installer) 'no installer is claimed where none can be built' }
    $Refused = $false
    if ($PSVersionTable.Platform -eq 'Unix') { try { & (Join-Path $RepoRoot 'tools' 'New-ARIWindowsApp.ps1') -OutDir $Out -RequireInstaller 3>$null | Out-Null } catch { $Refused = $true }; Assert-True $Refused 'and a build that requires the installer fails there' }
}
Test-Case 'Windows package: the launcher starts the guided run from a folder with a space and says when PowerShell is missing' {
    if ($PSVersionTable.Platform -eq 'Unix') { return }
    $Out = New-TestFolder 'win launcher'
    $Build = & (Join-Path $RepoRoot 'tools' 'New-ARIWindowsApp.ps1') -OutDir $Out 3>$null
    $Launcher = Join-Path $Build.Stage 'app' 'windows' 'ari-luxoft.cmd'
    $Printed = & $Launcher -Version
    Assert-Equal 0 $LASTEXITCODE 'the launcher ends cleanly'
    Assert-Equal ('ari-luxoft ' + $Build.Version) ([string]$Printed) 'it reports the version of the module two folders up'
    $Printed = & $Launcher -TenantID 'not a tenant' -NonInteractive
    Assert-Equal 2 $LASTEXITCODE 'the exit code of the guided run comes back'
    Assert-True (($Printed -join ' ') -like '*neither a tenant ID nor a domain name*') 'an argument with spaces arrives whole'

    # A stand-in for PowerShell shows the command line the launcher builds.
    $StandIn = Join-Path $Out 'stand in.cmd'
    [System.IO.File]::WriteAllText($StandIn, "@echo ARGS:%*`r`n")
    $Saved = @{ PATH = $env:PATH; ProgramFiles = $env:ProgramFiles; ProgramW6432 = $env:ProgramW6432 }
    try {
        $env:ARI_LUXOFT_PWSH = $StandIn
        $Printed = & $Launcher -TenantID contoso.onmicrosoft.com
        Assert-Equal ('ARGS:-NoLogo -NoProfile -File "' + (Join-Path $Build.Stage 'app' 'Start-ARILuxoft.ps1') + '" -TenantID contoso.onmicrosoft.com') ([string]$Printed).TrimEnd() 'PowerShell is started with the script of this folder, the path resolved and quoted'
        Remove-Item Env:ARI_LUXOFT_PWSH
        # Without PowerShell in PATH and in its usual folder the launcher has to stop and say what to install.
        $env:PATH = Join-Path $env:SystemRoot 'System32'
        $env:ProgramFiles = Join-Path $Out 'nothing here'
        $env:ProgramW6432 = Join-Path $Out 'nothing here'
        $Printed = & $Launcher -Version
        Assert-Equal 1 $LASTEXITCODE 'without PowerShell the launcher stops'
        Assert-True (($Printed -join ' ') -like '*PowerShell 7 was not found*') 'and says what to install'
    }
    finally {
        $env:PATH = $Saved.PATH; $env:ProgramFiles = $Saved.ProgramFiles; $env:ProgramW6432 = $Saved.ProgramW6432
        Remove-Item Env:ARI_LUXOFT_PWSH -ErrorAction SilentlyContinue
    }
}

Test-Case 'Scoop manifest: pins one commit with its hash and carries the version of the module' {
    $Scoop = [System.IO.File]::ReadAllText((Join-Path $RepoRoot 'bucket' 'ari-luxoft.json')) | ConvertFrom-Json
    Assert-Equal ($Manifest.ModuleVersion + '-' + $Manifest.PrivateData.PSData.Prerelease) ([string]$Scoop.version) 'raise the version in the Scoop manifest together with the module manifest'
    $Url = [regex]::Match([string]$Scoop.url, '^https://github\.com/laroy-sh/ari-luxoft/archive/([0-9a-f]{40})\.zip$')
    Assert-True $Url.Success 'the manifest names the archive of one full commit hash of this repository, not a branch'
    Assert-Equal ('ari-luxoft-' + $Url.Groups[1].Value) ([string]$Scoop.extract_dir) 'the folder taken from the archive is the one of that commit'
    Assert-True ([string]$Scoop.hash -match '^[0-9a-f]{64}$') 'the archive is checked against a SHA-256 hash'
    Assert-Equal 'pwsh' ([string]$Scoop.depends) 'PowerShell comes as a dependency'
    $Names = @($Scoop.PSObject.Properties.Name)
    Assert-True (@($Names | Where-Object { $_ -in 'pre_install', 'post_install', 'installer', 'uninstaller', 'pre_uninstall', 'post_uninstall', 'psmodule', 'env_set', 'env_add_path', 'persist' }).Count -eq 0) 'the manifest runs no script and changes no environment'
    Assert-Equal 'ari-luxoft' ([string]$Scoop.bin[0][1]) 'the command is ari-luxoft'
    foreach ($Relative in [string]$Scoop.bin[0][0], [string]$Scoop.shortcuts[0][0], [string]$Scoop.shortcuts[0][3]) {
        Assert-True (Test-Path -LiteralPath (Join-Path $RepoRoot ($Relative -replace '\\', '/'))) "the manifest names $Relative, and the repository has it"
    }
}

Write-Host ''
$Failed = @($Script:Results | Where-Object { -not $_.Passed })
$Total = ($Script:Results | Measure-Object -Property Seconds -Sum).Sum
Write-Host ('{0} tests, {1} passed, {2} failed, {3:N1} s' -f $Script:Results.Count, ($Script:Results.Count - $Failed.Count), $Failed.Count, $Total)
if ($KeepOutput) { Write-Host "Output kept in $Work" } else { Remove-Item -LiteralPath $Work -Recurse -Force -ErrorAction SilentlyContinue }
Remove-Module -Name $Module.Name -Force -ErrorAction SilentlyContinue
if ($Failed.Count -gt 0) { exit 1 }
exit 0

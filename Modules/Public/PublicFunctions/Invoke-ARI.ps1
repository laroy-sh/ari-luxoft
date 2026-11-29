<#
.SYNOPSIS
    This script creates Excel file to Analyze Azure Resources inside a Tenant

.DESCRIPTION
    Do you want to analyze your Azure Advisories in a table format? Document it in xlsx format.

.PARAMETER TenantID
    Specify the tenant ID you want to create a Resource Inventory.

    >>> IMPORTANT: YOU NEED TO USE THIS PARAMETER FOR TENANTS WITH MULTI-FACTOR AUTHENTICATION. <<<

.PARAMETER SubscriptionID
    Use this parameter to collect a specific Subscription in a Tenant

.PARAMETER ManagementGroup
    Use this parameter to collect all Subscriptions in a Specific Management Group in a Tenant

.PARAMETER Lite
    Use this parameter to use only the Import-Excel module and don't create the charts (using Excel's API)

.PARAMETER SecurityCenter
    Use this parameter to collect Security Center Advisories

.PARAMETER SkipAdvisory
    Use this parameter to skip the capture of Azure Advisories

.PARAMETER SkipPolicy
    Use this parameter to skip the capture of Azure Policies

.PARAMETER QuotaUsage
    Use this parameter to include Quota information

.PARAMETER IncludeTags
    Use this parameter to include Tags of every Azure Resources. Each tag is written as its own row, and Heavy mode batching is enabled automatically to limit memory use.

.PARAMETER Debug
    Output detailed debug information.

.PARAMETER AzureEnvironment
    Specifies the Azure Cloud Environment to use. Default is 'AzureCloud'.

.PARAMETER Overview
    Specifies the Excel overview sheet design. Each value will change the main charts in the Overview sheet. Valid values are 1, 2, or 3. Default is 1.

.PARAMETER AppId
    Specifies the Application ID used to connect to Azure as a service principal. Requires TenantID and Secret.

.PARAMETER Secret
    Specifies the Secret used with the Application ID to connect to Azure as a service principal. Requires TenantID and AppId.
    DXC fork: pass a SecureString. A plain string is still accepted, with a warning.

.PARAMETER CertificatePath
    Specifies the Certificate path used with the Application ID to connect to Azure as a service principal. Requires TenantID, AppId, and Secret.

.PARAMETER ResourceGroup
    Specifies one or more unique Resource Groups to be inventoried. Requires SubscriptionID.

.PARAMETER TagKey
    Specifies the tag key to be inventoried. Requires SubscriptionID.

.PARAMETER TagValue
    Specifies the tag value to be inventoried. Requires SubscriptionID.

.PARAMETER Heavy
    Use this parameter to enable heavy mode. This will force the job's load to be split into smaller batches. Avoiding CPU overload.

.PARAMETER NoAutoUpdate
    DXC fork: has no effect. The module no longer updates itself; the parameter is kept so existing command lines keep working.

.PARAMETER SkipAPIs
    Use this parameter to skip the capture of resources trough REST API.

.PARAMETER Automation
    Use this parameter to run in automation mode.

.PARAMETER StorageAccount
    Specifies the Storage Account name for storing the report.

.PARAMETER StorageContainer
    Specifies the Storage Container name for storing the report.

.PARAMETER Help
    Use this parameter to display the help information.

.PARAMETER DeviceLogin
    Use this parameter to enable device login.

.PARAMETER DiagramFullEnvironment
    Use this parameter to include the full environment in the diagram. By default the Network Topology Diagram will only include VNETs that are peered with other VNETs, this parameter will force the diagram to include all VNETs.

.PARAMETER ReportName
    Specifies the name of the report. Default is 'AzureResourceInventory'.

.PARAMETER ReportDir
    Specifies the directory where the report will be saved.

.PARAMETER HtmlReport
    Also writes a self-contained HTML report (DXC Luxoft design) next to the Excel file. The file inlines its data, styles, fonts and logo and makes no network request.

.PARAMETER HtmlSensitivity
    Sensitivity label printed on the HTML report. Valid values are 'DXC Public', 'DXC Internal', 'DXC Confidential' and 'DXC Restricted'. Default is 'DXC Confidential'.

.PARAMETER HtmlBrand
    Brand of the HTML report: 'DXC Luxoft' (co-brand lockup, default) or 'DXC' (parent mark).

.PARAMETER SkipExcel
    Does not build the Excel workbook. Implies -HtmlReport. ImportExcel and Excel itself are not needed for such a run.

.PARAMETER Snapshot
    Writes the inventory, the findings and the collection gaps of this run as one JSON snapshot file.

.PARAMETER CompareWith
    Path of a snapshot from an earlier run of the same tenant. Reports added, removed and changed resources and new or resolved findings. Implies -Snapshot.

.PARAMETER DriftIgnoreColumns
    Column names left out of the comparison. Defaults to counters and power states that change without anyone changing the configuration.

.PARAMETER ChecksFile
    Path of a checks file to use in place of the one shipped with the module.

.PARAMETER SkipManifest
    Does not write the evidence manifest (SHA-256 of every output file plus run metadata).

.PARAMETER ManifestCertificate
    Certificate with a private key used to sign the evidence manifest (detached CMS signature, .p7s).

.EXAMPLE
    Default utilization. Read all tenants you have privileges, select a tenant in menu and collect from all subscriptions:
    PS C:\> Invoke-ARI

    Define the Tenant ID:
    PS C:\> Invoke-ARI -TenantID <your-Tenant-Id>

    Define the Tenant ID and for a specific Subscription:
    PS C:\> Invoke-ARI -TenantID <your-Tenant-Id> -SubscriptionID <your-Subscription-Id>

.NOTES
    AUTHORS: Claudio Merola and Renato Gregio | Azure Infrastucture/Automation/Devops/Governance

    Copyright (c) 2018 Microsoft Corporation. All rights reserved.

    THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
    IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
    FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
    AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
    LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
    OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN
    THE SOFTWARE.

.LINK
    Official Repository: https://github.com/microsoft/ARI
#>
Function Invoke-ARI {
    [CmdletBinding(PositionalBinding=$false)]
    param (
        [ValidateSet(1, 2, 3)]
        [int]$Overview = 1,
        [ValidateSet('AzureCloud', 'AzureUSGovernment', 'AzureChinaCloud')]
        [string]$AzureEnvironment = 'AzureCloud',
        [string]$TenantID,
        [string]$AppId,
        $Secret,
        [string]$CertificatePath,
        [string]$ReportName = 'AzureResourceInventory',
        [string]$ReportDir,
        [string]$StorageAccount,
        [string]$StorageContainer,
        [String[]]$SubscriptionID,
        [string[]]$ManagementGroup,
        [string[]]$ResourceGroup,
        [string[]]$TagKey,
        [string[]]$TagValue,
        [switch]$SecurityCenter,
        [switch]$Heavy,
        [Alias("SkipAdvisories","NoAdvisory","SkipAdvisor")]
        [switch]$SkipAdvisory,
        [Alias("DisableAutoUpdate","SkipAutoUpdate")]
        [switch]$NoAutoUpdate,
        [Alias("NoPolicy","SkipPolicies")]
        [switch]$SkipPolicy,
        [Alias("NoAPI","SkipAPI")]
        [switch]$SkipAPIs,
        [Alias("IncludeTag","AddTags")]
        [switch]$IncludeTags,
        [Alias("SkipVMDetail","NoVMDetails")]
        [switch]$SkipVMDetails,
        [Alias("Costs","IncludeCost")]
        [switch]$IncludeCosts,
        [switch]$QuotaUsage,
        [switch]$SkipDiagram,
        [switch]$Automation,
        [Alias("Low","Light")]
        [switch]$Lite,
        [switch]$Help,
        [switch]$DeviceLogin,
        [switch]$DiagramFullEnvironment,
        [Alias("Html")]
        [switch]$HtmlReport,
        [ValidateSet('DXC Public', 'DXC Internal', 'DXC Confidential', 'DXC Restricted')]
        [string]$HtmlSensitivity = 'DXC Confidential',
        [ValidateSet('DXC Luxoft', 'DXC')]
        [string]$HtmlBrand = 'DXC Luxoft',
        [Alias("NoExcel")]
        [switch]$SkipExcel,
        [switch]$Snapshot,
        [Alias("Baseline")]
        [string]$CompareWith,
        [string[]]$DriftIgnoreColumns,
        [string]$ChecksFile,
        [switch]$SkipManifest,
        [System.Security.Cryptography.X509Certificates.X509Certificate2]$ManifestCertificate
        )

    Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Debugging Mode: On. ErrorActionPreference was set to "Continue", every error will be presented.')

    if ($DebugPreference -eq 'SilentlyContinue')
        {
            Write-Host 'Debugging Mode: ' -nonewline
            Write-Host 'Off' -ForegroundColor Yellow
            Write-Host 'Use the parameter ' -nonewline
            Write-Host '-Debug' -nonewline -ForegroundColor Yellow
            Write-Host ' to see debugging information during the inventory execution.'
            Write-Host 'For large environments, it is recommended to use the -Debug parameter to monitor the progress.' -ForegroundColor Yellow
        }

    if ($IncludeTags.IsPresent) { $InTag = $true } else { $InTag = $false }

    if ($Lite.IsPresent) { $RunLite = $true }else { $RunLite = $false }
    if ($DiagramFullEnvironment.IsPresent) {$FullEnv = $true}else{$FullEnv = $false}
    if ($Automation.IsPresent)
        {
            $SkipAPIs = $true
            $RunLite = $true
            if (!$StorageAccount -or !$StorageContainer)
                {
                    throw "Storage Account and Container are required for Automation mode. Aborting."
                }
        }
    if ($Overview -eq 1 -and $SkipAPIs)
        {
            $Overview = 2
        }
    $TableStyle = "Light19"

    $TotalRunTime = [System.Diagnostics.Stopwatch]::StartNew()

    if ($Help.IsPresent) {
        Get-Help Invoke-ARI -Full
        return
    }

    # DXC fork: fail before sign-in and a long extraction, not after it
    $RunStarted = Get-Date
    Initialize-ARICoverage
    Set-ARIExcelBaseline
    if ($SkipExcel.IsPresent) { $HtmlReport = [switch]$true }
    $DxcData = ($HtmlReport.IsPresent -or $Snapshot.IsPresent -or ![string]::IsNullOrEmpty($CompareWith))
    if (![string]::IsNullOrEmpty($CompareWith) -and !(Test-Path -LiteralPath $CompareWith -PathType Leaf)) { throw "Baseline snapshot not found: $CompareWith" }
    if ($DxcData) { $null = Get-ARIChecks -Path $ChecksFile }
    foreach ($Dependency in @(Get-ARIDependencyState | Where-Object { !$_.matches -and $_.actual -and !($_.optional -and $SkipExcel.IsPresent) }))
        {
            Write-Warning ($Dependency.name + ' ' + $Dependency.actual + ' is ' + $Dependency.source + ', the fork is pinned to ' + $Dependency.locked + ' (dependencies.lock.psd1).')
        }
    if ($ManifestCertificate -and !$ManifestCertificate.HasPrivateKey) { throw 'The manifest certificate has no private key available to this session.' }
    if (!$SkipExcel.IsPresent -and !(Get-Module -ListAvailable -Name ImportExcel))
        {
            throw 'The ImportExcel module is needed for the Excel report. Install the pinned version with tools/Install-ARIDependencies.ps1, or run with -SkipExcel.'
        }

    $PlatOS = Test-ARIPS

    if ($PlatOS -ne 'Azure CloudShell' -and !$Automation.IsPresent)
        {
            $TenantID = Connect-ARILoginSession -AzureEnvironment $AzureEnvironment -TenantID $TenantID -SubscriptionID $SubscriptionID -DeviceLogin $DeviceLogin -AppId $AppId -Secret $Secret -CertificatePath $CertificatePath

            # DXC fork (F-01): the module does not update itself. Upstream ran Update-Module from the PowerShell
            # Gallery here on every run, after sign-in. A reviewed version stays the version that runs; new
            # versions arrive through a reviewed merge and a pinned release (see docs/dxc/release.md).
        }
    elseif ($Automation.IsPresent)
        {
            try {
                $AzureConnection = (Connect-AzAccount -Identity).context

                Set-AzContext -SubscriptionName $AzureConnection.Subscription -DefaultProfile $AzureConnection
            }
            catch {
                throw "Failed to set Automation Account requirements. Aborting. $_"
            }
        }

    if ($PlatOS -eq 'Azure CloudShell')
        {
            $Heavy = $true
            $SkipAPIs = $true
        }

    if ($StorageAccount)
        {
            $StorageContext = New-AzStorageContext -StorageAccountName $StorageAccount -UseConnectedAccount
        }

    # DXC fork: what this run leaves out by choice is part of the report too
    if ($SkipAPIs) { Add-ARICoverageEntry -Status 'Skipped by option' -Area 'API inventory' -Target 'all subscriptions' -Detail 'Resource health, managed identities, Advisor score, reservation recommendations and policy state were not read (-SkipAPIs, or forced by Cloud Shell or automation mode).' }
    if ($SkipAdvisory.IsPresent) { Add-ARICoverageEntry -Status 'Skipped by option' -Area 'Advisor' -Target 'all subscriptions' -Detail 'Advisor recommendations were not read (-SkipAdvisory).' }
    if ($SkipPolicy.IsPresent) { Add-ARICoverageEntry -Status 'Skipped by option' -Area 'Policy' -Target 'all subscriptions' -Detail 'Policy state was not read (-SkipPolicy).' }
    if ($SkipVMDetails.IsPresent) { Add-ARICoverageEntry -Status 'Skipped by option' -Area 'VM details' -Target 'all subscriptions' -Detail 'VM quotas, VM size details and storage used capacity were not read (-SkipVMDetails).' }
    if (!$SecurityCenter.IsPresent) { Add-ARICoverageEntry -Status 'Not requested' -Area 'Defender for Cloud' -Target 'all subscriptions' -Detail 'Unhealthy Defender for Cloud assessments are read only with -SecurityCenter.' }
    if (!$IncludeTags.IsPresent) { Add-ARICoverageEntry -Status 'Not requested' -Area 'Tags' -Target 'all resources' -Detail 'Resource tags are read only with -IncludeTags.' }
    if (!$IncludeCosts.IsPresent) { Add-ARICoverageEntry -Status 'Not requested' -Area 'Costs' -Target 'all subscriptions' -Detail 'Cost data is read only with -IncludeCosts.' }

    $Subscriptions = Get-ARISubscriptions -TenantID $TenantID -SubscriptionID $SubscriptionID -PlatOS $PlatOS

    $ReportingPath = Set-ARIReportPath -ReportDir $ReportDir

    $DefaultPath = $ReportingPath.DefaultPath
    $DiagramCache = $ReportingPath.DiagramCache
    $ReportCache = $ReportingPath.ReportCache

    if ($Automation.IsPresent)
        {
            $ReportName = 'ARI_Automation'
        }

    Set-ARIFolder -DefaultPath $DefaultPath -DiagramCache $DiagramCache -ReportCache $ReportCache -Harden $ReportingPath.IsDefault

    Clear-ARICacheFolder -ReportCache $ReportCache

    Get-Job | Where-Object {$_.name -like 'ResourceJob_*'} | Remove-Job -Force | Out-Null

    $ExtractionRuntime = [System.Diagnostics.Stopwatch]::StartNew()

        $ExtractionData = Start-ARIExtractionOrchestration -ManagementGroup $ManagementGroup -Subscriptions $Subscriptions -SubscriptionID $SubscriptionID -ResourceGroup $ResourceGroup -SecurityCenter $SecurityCenter -SkipAdvisory $SkipAdvisory -SkipPolicy $SkipPolicy -IncludeTags $IncludeTags -TagKey $TagKey -TagValue $TagValue -SkipAPIs $SkipAPIs -SkipVMDetails $SkipVMDetails -IncludeCosts $IncludeCosts -Automation $Automation -AzureEnvironment $AzureEnvironment

    $ExtractionRuntime.Stop()

    $Resources = $ExtractionData.Resources
    # The Quota Usage sheet is opt-in, as documented for -QuotaUsage
    $Quotas = if ($QuotaUsage) { $ExtractionData.Quotas }
    $CostData = $ExtractionData.Costs
    $ResourceContainers = $ExtractionData.ResourceContainers
    $Advisories = $ExtractionData.Advisories
    $ResourcesCount = $ExtractionData.ResourcesCount
    $AdvisoryCount = $ExtractionData.AdvisoryCount
    $SecCenterCount = $ExtractionData.SecCenterCount
    $Security = $ExtractionData.Security
    $Retirements = $ExtractionData.Retirements
    $PolicyCount = $ExtractionData.PolicyCount
    $PolicyAssign = $ExtractionData.PolicyAssign
    $PolicyDef = $ExtractionData.PolicyDef
    $PolicySetDef = $ExtractionData.PolicySetDef

    Remove-Variable -Name ExtractionData -ErrorAction SilentlyContinue

    $ExtractionTotalTime = $ExtractionRuntime.Elapsed.ToString("dd\:hh\:mm\:ss\:fff")

    Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Extraction phase memory (this process only, not job processes): current '+[math]::Round([System.Diagnostics.Process]::GetCurrentProcess().WorkingSet64/1MB)+' MB, peak since pwsh started '+[math]::Round([System.Diagnostics.Process]::GetCurrentProcess().PeakWorkingSet64/1MB)+' MB')

    if ($Automation.IsPresent)
        {
            Write-Output "Extraction Phase Finished"
            Write-Output ('Total Extraction Time: ' + $ExtractionTotalTime)
        }
    else
        {
            Write-Host "Extraction Phase Finished: " -ForegroundColor Green -NoNewline
            Write-Host $ExtractionTotalTime -ForegroundColor Cyan
        }

    #### Creating Excel file variable:
    $Stamp = (get-date -Format "yyyy-MM-dd_HH_mm")
    $FileName = ($ReportName + "_Report_" + $Stamp + ".xlsx")
    $File = Join-Path $DefaultPath $FileName
    # DXC fork: the other outputs of a run share the name and the time stamp of the workbook
    $DxcNamePattern = Join-Path $DefaultPath ($ReportName + '_{kind}_' + $Stamp)
    #$DFile = ($DefaultPath + $Global:ReportName + "_Diagram_" + (get-date -Format "yyyy-MM-dd_HH_mm") + ".vsdx")
    $DDName = ($ReportName + "_Diagram_" + $Stamp + ".xml")
    $DDFile = Join-Path $DefaultPath $DDName

    Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Excel file: ' + $File)

    Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Starting Default Jobs.')

    $ProcessingRunTime = [System.Diagnostics.Stopwatch]::StartNew()

        Start-ARIExtraJobs -SkipDiagram $SkipDiagram -SkipAdvisory $SkipAdvisory -SkipPolicy $SkipPolicy -SecurityCenter $Security -Subscriptions $Subscriptions -Resources $Resources -Advisories $Advisories -DDFile $DDFile -DiagramCache $DiagramCache -FullEnv $FullEnv -ResourceContainers $ResourceContainers -Security $Security -PolicyAssign $PolicyAssign -PolicySetDef $PolicySetDef -PolicyDef $PolicyDef -IncludeCosts $IncludeCosts -CostData $CostData -Automation $Automation

        Start-ARIProcessOrchestration -Subscriptions $Subscriptions -Resources $Resources -Retirements $Retirements -DefaultPath $DefaultPath -Heavy $Heavy -File $File -InTag $InTag -Automation $Automation

    $ProcessingRunTime.Stop()

    $ProcessingTotalTime = $ProcessingRunTime.Elapsed.ToString("dd\:hh\:mm\:ss\:fff")

    Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Processing phase memory (this process only, not job processes): current '+[math]::Round([System.Diagnostics.Process]::GetCurrentProcess().WorkingSet64/1MB)+' MB, peak since pwsh started '+[math]::Round([System.Diagnostics.Process]::GetCurrentProcess().PeakWorkingSet64/1MB)+' MB')

    if ($Automation.IsPresent)
        {
            Write-Output "Processing Phase Finished"
            Write-Output ('Total Processing Time: ' + $ProcessingTotalTime)
        }
    else
        {
            Write-Host "Processing Phase Finished: " -ForegroundColor Green -NoNewline
            Write-Host $ProcessingTotalTime -ForegroundColor Cyan
        }

    Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Starting Resources Report Function.')
    Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Excel Table Style used: ' + $TableStyle)

    $ReportingRunTime = [System.Diagnostics.Stopwatch]::StartNew()

        if ($SkipExcel.IsPresent)
            {
                # DXC fork: no workbook. The Advisor, Policy, Defender for Cloud and Subscription jobs are still received.
                Start-ARIExtraReports -File $null -Quotas $Quotas -SecurityCenter $SecurityCenter -SkipPolicy $SkipPolicy -SkipAdvisory $SkipAdvisory -IncludeCosts $IncludeCosts -TableStyle $TableStyle -HtmlReport $DxcData -ReportCache $ReportCache -SkipExcel $true
                $File = $null
                $TotalRes = $null
            }
        else
            {
                Start-ARIReporOrchestration -ReportCache $ReportCache -SecurityCenter $SecurityCenter -File $File -Quotas $Quotas -SkipPolicy $SkipPolicy -SkipAdvisory $SkipAdvisory -IncludeCosts $IncludeCosts -Automation $Automation -TableStyle $TableStyle -HtmlReport $DxcData

                Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Generating Overview sheet (Charts).')

                $TotalRes = Start-ARIExcelCustomization -File $File -TableStyle $TableStyle -PlatOS $PlatOS -Subscriptions $Subscriptions -ExtractionRunTime $ExtractionRuntime -ProcessingRunTime $ProcessingRunTime -ReportingRunTime $ReportingRunTime -IncludeCosts $IncludeCosts -RunLite $RunLite -Overview $Overview
            }

        Write-Progress -activity 'Azure Inventory' -Status "95% Complete." -PercentComplete 95 -CurrentOperation "Report Building Completed.."

    $ReportingRunTime.Stop()

    $ReportingTotalTime = $ReportingRunTime.Elapsed.ToString("dd\:hh\:mm\:ss\:fff")

    Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Reporting phase memory (this process only, not job processes): current '+[math]::Round([System.Diagnostics.Process]::GetCurrentProcess().WorkingSet64/1MB)+' MB, peak since pwsh started '+[math]::Round([System.Diagnostics.Process]::GetCurrentProcess().PeakWorkingSet64/1MB)+' MB')

    if ($Automation.IsPresent)
        {
            Write-Output "Report Building Finished"
            Write-Output ('Total Processing Time: ' + $ReportingTotalTime)
        }
    else
        {
            Write-Host "Report Building Finished: " -ForegroundColor Green -NoNewline
            Write-Host $ReportingTotalTime -ForegroundColor Cyan
        }

        # DXC fork: findings, snapshot, drift and the HTML report read the same cache files as the Excel report,
        # so they have to be produced before the cache is cleared
        $DxcVersion = Get-ARIForkVersion -Module $MyInvocation.MyCommand.Module
        $DxcScope = ([string]@($Subscriptions).Count + ' subscriptions')
        if ($ManagementGroup) { $DxcScope += (', management group ' + ($ManagementGroup -join ', ')) }
        if ($ResourceGroup) { $DxcScope += (', resource groups ' + ($ResourceGroup -join ', ')) }
        if ($TagKey -or $TagValue) { $DxcScope += (', tag filter ' + (@($TagKey) -join ', ') + ' ' + (@($TagValue) -join ', ')).TrimEnd() }
        $DxcRunBy = [string](Get-AzContext -ErrorAction SilentlyContinue -Debug:$false).Account.Id
        $Dxc = [PSCustomObject]@{ HtmlFile = $null; SnapshotFile = $null; DriftFile = $null; ManifestFile = $null; SignatureFile = $null; Resources = 0; Findings = 0; Gaps = @(Get-ARICoverage | Where-Object { $_.Status -in 'Failed', 'Partial' }).Count }
        if ($DxcData)
            {
                try
                    {
                        $DxcResult = Invoke-ARIDxcOutputs -ReportCache $ReportCache -NamePattern $DxcNamePattern -HtmlReport $HtmlReport.IsPresent -Snapshot $Snapshot.IsPresent -CompareWith $CompareWith -ChecksFile $ChecksFile -DriftIgnoreColumns $DriftIgnoreColumns -Sensitivity $HtmlSensitivity -Brand $HtmlBrand -TenantID $TenantID -Scope $DxcScope -RunBy $DxcRunBy -SubscriptionCount @($Subscriptions).Count -Duration $TotalRunTime.Elapsed.ToString("hh\:mm\:ss") -ModuleVersion $DxcVersion
                        foreach ($Name in 'HtmlFile', 'SnapshotFile', 'DriftFile', 'Resources', 'Findings', 'Gaps') { $Dxc.$Name = $DxcResult.$Name }
                        if ($SkipExcel.IsPresent) { $TotalRes = $Dxc.Resources }
                    }
                catch
                    {
                        if ($SkipExcel.IsPresent) { throw }
                        Write-Warning ('The HTML report, snapshot or drift report was not created: ' + $_.Exception.Message)
                    }
            }

        # Clear memory to remove as many memory footprint as possible
        Clear-ARIMemory

        # Clear Cache Folder for future runs
        Clear-ARICacheFolder -ReportCache $ReportCache

        # Kills any automated Excel process that this run started
        if (!$SkipExcel.IsPresent) { Remove-ARIExcelProcess }

    Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Finished Charts Phase.')

    if(!$SkipDiagram.IsPresent -and !$Automation.IsPresent)
    {
        Write-Progress -activity 'Diagrams' -Status "Completing Diagram" -PercentComplete 70 -CurrentOperation "Consolidating Diagram"

        $JobNames = (Get-Job | Where-Object {$_.name -eq 'DrawDiagram'}).Name

        Wait-ARIJob -JobNames $JobNames -JobType 'Diagram' -LoopTime 5

        Remove-Job -Name 'DrawDiagram' | Out-Null

        Write-Progress -activity 'Diagrams' -Status "Closing Diagram File" -Completed
    }


    # DXC fork: the evidence manifest lists every output with its SHA-256 hash. It is written last, when the
    # diagram is complete, and before anything is uploaded so that it travels with the files it describes.
    if (!$SkipManifest.IsPresent)
        {
            try
                {
                    $ManifestRun = [ordered]@{
                        tool        = 'AzureResourceInventory ' + $DxcVersion
                        tenantId    = $TenantID
                        scope       = $DxcScope
                        runBy       = $DxcRunBy
                        environment = $AzureEnvironment
                        platform    = $PlatOS
                        started     = $RunStarted.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
                        finished    = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
                        options     = @($PSBoundParameters.Keys | Where-Object { $_ -notin 'Secret', 'ManifestCertificate' } | Sort-Object)
                        resources   = [string]$ResourcesCount
                        findings    = $Dxc.Findings
                        gaps        = @(Get-ARICoverage | Where-Object { $_.Status -in 'Failed', 'Partial' }).Count
                        modules     = @(Get-ARIDependencyState | Where-Object { $_.actual } | ForEach-Object { [ordered]@{ name = $_.name; version = $_.actual; pinned = $_.locked } })
                    }
                    $ManifestArgs = @{}
                    if ($ManifestCertificate) { $ManifestArgs.Certificate = $ManifestCertificate }
                    $ManifestResult = New-ARIEvidenceManifest -Files @($File, $Dxc.HtmlFile, $(if (!$SkipDiagram.IsPresent) { $DDFile }), $Dxc.SnapshotFile, $Dxc.DriftFile) -File ($DxcNamePattern.Replace('{kind}', 'Manifest') + '.json') -Run $ManifestRun @ManifestArgs
                    $Dxc.ManifestFile = $ManifestResult.File
                    $Dxc.SignatureFile = $ManifestResult.SignatureFile
                }
            catch
                {
                    Write-Warning ('The evidence manifest was not created: ' + $_.Exception.Message)
                }
        }

    if ($StorageAccount)
        {
            if ($File)
                {
                    Write-Output "Sending Excel file to Storage Account:"
                    Write-Output $File
                    Set-AzStorageBlobContent -File $File -Container $StorageContainer -Context $StorageContext | Out-Null
                }
            foreach ($DxcFile in @($Dxc.HtmlFile, $Dxc.SnapshotFile, $Dxc.DriftFile, $Dxc.ManifestFile, $Dxc.SignatureFile))
                {
                    if ($DxcFile)
                        {
                            Write-Output "Sending file to Storage Account:"
                            Write-Output $DxcFile
                            $BlobType = if ($DxcFile -like '*.html') { 'text/html' } elseif ($DxcFile -like '*.json') { 'application/json' } else { 'application/octet-stream' }
                            Set-AzStorageBlobContent -File $DxcFile -Container $StorageContainer -Context $StorageContext -Properties @{ ContentType = $BlobType } -Force | Out-Null
                        }
                }
            if(!$SkipDiagram.IsPresent)
                {
                    Write-Output "Sending Diagram file to Storage Account:"
                    Write-Output $DDFile
                    Set-AzStorageBlobContent -File $DDFile -Container $StorageContainer -Context $StorageContext | Out-Null
                    if($PSBoundParameters.ContainsKey('Debug'))
                        {
                            $LogFilePath = Join-Path $DefaultPath 'DiagramLogFile.log'
                            Set-AzStorageBlobContent -File $LogFilePath -Container $StorageContainer -Context $StorageContext -Force | Out-Null
                        }
                }
        }

    $TotalRunTime.Stop()

    $Measure = $TotalRunTime.Elapsed.ToString("dd\:hh\:mm\:ss\:fff")

Write-Progress -activity 'Azure Inventory' -Status "100% Complete." -Completed

Out-ARIReportResults -Measure $Measure -ResourcesCount $ResourcesCount -TotalRes $TotalRes -SkipAdvisory $SkipAdvisory -AdvisoryData $AdvisoryCount -SkipPolicy $SkipPolicy -SkipAPIs $SkipAPIs -PolicyData $PolicyCount -SecurityCenter $SecurityCenter -SecurityCenterData $SecCenterCount -File $File -SkipDiagram $SkipDiagram -DDFile $DDFile -Dxc $Dxc

}
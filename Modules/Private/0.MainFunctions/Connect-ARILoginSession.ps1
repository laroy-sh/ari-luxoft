<#
.Synopsis
Azure Login Session Module for Azure Resource Inventory

.DESCRIPTION
This module is used to invoke the authentication process that is handle by Azure PowerShell.

.Link
https://github.com/microsoft/ARI/Modules/Private/0.MainFunctions/Connect-LoginSession.ps1

.COMPONENT
This powershell Module is part of Azure Resource Inventory (ARI)

.NOTES
Version: 3.6.12
First Release Date: 15th Oct, 2024
Authors: Claudio Merola

#>
function Connect-ARILoginSession {
    Param($AzureEnvironment, $TenantID, $SubscriptionID, $DeviceLogin, $AppId, $Secret, $CertificatePath, $Debug)
    $DebugPreference = 'silentlycontinue'
    $ErrorActionPreference = 'Continue'

    Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Starting Connect-LoginSession function')

    # Luxoft fork (F-03): -Secret takes a SecureString. A plain string still works, with a warning, because it has
    # already been exposed to the command history, transcripts and script block logging by the time it gets here.
    $SecureSecret = $null
    if ($Secret -is [securestring]) { $SecureSecret = $Secret }
    elseif (![string]::IsNullOrEmpty($Secret))
        {
            Write-Warning 'The secret was passed as plain text. Pass a SecureString, or use a certificate, a managed identity or a federated credential.'
            $SecureSecret = ConvertTo-SecureString -String ([string]$Secret) -AsPlainText -Force
        }
    Write-Host $AzureEnvironment -BackgroundColor Green
    $Context = Get-AzContext -ErrorAction SilentlyContinue
    if (!$TenantID) {
        Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Tenant ID not specified')
        write-host "Tenant ID not specified. Use -TenantID parameter if you want to specify directly. "
        write-host "Authenticating Azure"
        write-host ""

        if($DeviceLogin.IsPresent)
            {
                Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Logging with Device Login')
                Connect-AzAccount -UseDeviceAuthentication -Environment $AzureEnvironment | Out-Null
            }
        else
            {
                try 
                    {
                        Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Editing Login Experience')
                        $AZConfigNewLogin = Get-AzConfig -LoginExperienceV2 -WarningAction SilentlyContinue -InformationAction SilentlyContinue
                        if ($AZConfigNewLogin.value -eq 'On' )
                            {
                                # Luxoft fork (F-05): change the setting for this process only and always put it back.
                                # Upstream changed the user's saved configuration and left it changed when sign-in failed.
                                try
                                    {
                                        Update-AzConfig -LoginExperienceV2 Off -Scope Process | Out-Null
                                        Connect-AzAccount -Environment $AzureEnvironment | Out-Null
                                    }
                                finally
                                    {
                                        Update-AzConfig -LoginExperienceV2 On -Scope Process | Out-Null
                                    }
                            }
                        else
                            {
                                Connect-AzAccount -Environment $AzureEnvironment | Out-Null
                            }
                    }
                catch
                    {
                        Connect-AzAccount -Environment $AzureEnvironment | Out-Null
                    }
            }
        write-host ""
        write-host ""
        $Tenants = Get-AzTenant -WarningAction SilentlyContinue -InformationAction SilentlyContinue | Sort-Object -Unique
        if ($Tenants.Count -eq 1) {
            write-host "You have privileges only in One Tenant "
            write-host ""
            $TenantID = $Tenants.Id
        }
        else {
            write-host "Select the the Azure Tenant ID that you want to connect : "
            write-host ""
            $SequenceID = 1
            foreach ($Tenant in $Tenants) {
                $TenantName = $Tenant.name
                write-host "$SequenceID)  $TenantName"
                $SequenceID ++
            }
            write-host ""
            [int]$SelectTenant = read-host "Select Tenant ( default 1 )"
            $defaultTenant = --$SelectTenant
            $TenantID = ($Tenants[$defaultTenant]).Id
            if($DeviceLogin.IsPresent)
                {
                    Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Logging with Device Login')
                    Connect-AzAccount -Tenant $TenantID -UseDeviceAuthentication -Environment $AzureEnvironment | Out-Null
                }
            else
                {
                    Connect-AzAccount -Tenant $TenantID -Environment $AzureEnvironment | Out-Null
                }
        }
    }
    else {
        Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Tenant ID was informed.')

        if($Context.Tenant.Id -ne $TenantID)
        {
            Set-AzContext -Tenant $TenantID -ErrorAction SilentlyContinue | Out-Null
            $Context = Get-AzContext -ErrorAction SilentlyContinue
        }
        $Subs = Get-AzSubscription -TenantId $TenantID -ErrorAction SilentlyContinue -WarningAction SilentlyContinue

        if($DeviceLogin.IsPresent)
            {
                Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Logging with Device Login')
                Connect-AzAccount -Tenant $TenantID -UseDeviceAuthentication -Environment $AzureEnvironment | Out-Null
            }
        elseif($AppId -and $Secret -and $CertificatePath -and $TenantID)
            {
                Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Logging with AppID and CertificatePath')
                Connect-AzAccount -ServicePrincipal -TenantId $TenantId -ApplicationId $AppId -CertificatePath $CertificatePath -CertificatePassword $SecureSecret | Out-Null
            }            
        elseif($AppId -and $Secret -and $TenantID)
            {
                Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Logging with AppID and Secret')
                $Credential = New-Object -TypeName System.Management.Automation.PSCredential -ArgumentList $AppId, $SecureSecret
                Connect-AzAccount -ServicePrincipal -TenantId $TenantId -Credential $Credential | Out-Null
            }
        else
            {
                if([string]::IsNullOrEmpty($Subs))
                    {
                        try 
                            {
                                Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Editing Login Experience')
                                $AZConfig = Get-AzConfig -LoginExperienceV2 -WarningAction SilentlyContinue -InformationAction SilentlyContinue
                                if ($AZConfig.value -eq 'On')
                                    {
                                        # Luxoft fork (F-05): process scope and a finally block, so the Web Account Manager
                                        # broker is never left disabled in the user's saved configuration.
                                        try
                                            {
                                                Update-AzConfig -LoginExperienceV2 Off -Scope Process | Out-Null
                                                Update-AzConfig -EnableLoginByWam $false -Scope Process | Out-Null
                                                Connect-AzAccount -Tenant $TenantID -Environment $AzureEnvironment | Out-Null
                                            }
                                        finally
                                            {
                                                Update-AzConfig -LoginExperienceV2 On -Scope Process | Out-Null
                                                Update-AzConfig -EnableLoginByWam $true -Scope Process | Out-Null
                                            }
                                    }
                                else
                                    {
                                        Connect-AzAccount -Tenant $TenantID -Environment $AzureEnvironment | Out-Null
                                    }
                            }
                        catch
                            {
                                Connect-AzAccount -Tenant $TenantID -Environment $AzureEnvironment | Out-Null
                            }
                    }
                else
                    {
                        Write-Host "Already authenticated in Tenant $TenantID"
                    }
            }
    }
    return $TenantID
}
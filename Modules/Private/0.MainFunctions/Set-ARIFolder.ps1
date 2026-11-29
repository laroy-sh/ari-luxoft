<#
.Synopsis
Set up folders for Azure Resource Inventory

.DESCRIPTION
This module creates and validates the necessary folders for Azure Resource Inventory.

.Link
https://github.com/microsoft/ARI/Modules/Private/0.MainFunctions/Set-ARIFolder.ps1

.COMPONENT
This PowerShell Module is part of Azure Resource Inventory (ARI)

.NOTES
Version: 3.6.0
First Release Date: 15th Oct, 2024
Authors: Claudio Merola

#>
function Protect-ARIFolder {
    <# Restricts a folder this tool created to the current user (plus SYSTEM and Administrators on Windows). #>
    Param([string]$Path)
    try {
        if ($PSVersionTable.Platform -eq 'Unix') {
            $Mode = [System.IO.UnixFileMode]::UserRead -bor [System.IO.UnixFileMode]::UserWrite -bor [System.IO.UnixFileMode]::UserExecute
            [System.IO.File]::SetUnixFileMode($Path, $Mode)
        }
        else {
            $Inherit = [System.Security.AccessControl.InheritanceFlags]::ContainerInherit -bor [System.Security.AccessControl.InheritanceFlags]::ObjectInherit
            $Acl = [System.Security.AccessControl.DirectorySecurity]::new()
            $Acl.SetAccessRuleProtection($true, $false)
            $Sids = @(
                [System.Security.Principal.WindowsIdentity]::GetCurrent().User
                [System.Security.Principal.SecurityIdentifier]::new([System.Security.Principal.WellKnownSidType]::LocalSystemSid, $null)
                [System.Security.Principal.SecurityIdentifier]::new([System.Security.Principal.WellKnownSidType]::BuiltinAdministratorsSid, $null)
            )
            foreach ($Sid in $Sids) {
                $Acl.AddAccessRule([System.Security.AccessControl.FileSystemAccessRule]::new($Sid, [System.Security.AccessControl.FileSystemRights]::FullControl, $Inherit, [System.Security.AccessControl.PropagationFlags]::None, [System.Security.AccessControl.AccessControlType]::Allow))
            }
            [System.IO.FileSystemAclExtensions]::SetAccessControl([System.IO.DirectoryInfo]::new($Path), $Acl)
        }
    }
    catch {
        Write-Warning ('Could not restrict access to ' + $Path + ': ' + $_.Exception.Message + ' Check the folder permissions before sharing this host.')
    }
}

function Set-ARIFolder {
    Param($DefaultPath, $DiagramCache, $ReportCache, $Harden)

    Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Checking report folder: ' + $DefaultPath )
    try {
        if ((Test-Path -Path $DefaultPath -PathType Container) -eq $false) {
            New-Item -Type Directory -Force -Path $DefaultPath | Out-Null
            # Luxoft fork (F-04): a default folder this run creates is closed to other users. A folder passed with
            # -ReportDir, or one that already existed, is left as its owner set it up.
            if ($Harden) { Protect-ARIFolder -Path $DefaultPath }
        }
        if ((Test-Path -Path $DiagramCache -PathType Container) -eq $false) {
            New-Item -Type Directory -Force -Path $DiagramCache | Out-Null
        }
        if ((Test-Path -Path $ReportCache -PathType Container) -eq $false) {
            Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Creating Folder for Cache Files.')
            New-Item -Type Directory -Force -Path $ReportCache | Out-Null
        }
    }
    catch
        {
            Write-Output ($_.Exception.Message)
        }

}

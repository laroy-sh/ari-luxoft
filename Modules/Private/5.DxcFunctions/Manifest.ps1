<#
.Synopsis
Evidence manifest for the DXC Luxoft fork.

.DESCRIPTION
New-ARIEvidenceManifest writes a JSON file that lists every output of a run with its size and SHA-256 hash,
together with who ran it, against which tenant and scope, with which module version and options, and how many
collection gaps were recorded. With a certificate it also writes a detached CMS signature (.p7s) over the
manifest, so the outputs can later be shown to be the ones the run produced.

Test-ARIEvidenceManifest recomputes the hashes and, when a signature file is present, verifies it.

A hash proves that a file is unchanged since the manifest was written. Only the signature ties the manifest
to a signer; without one, anyone able to change a report can also rewrite the manifest.

.COMPONENT
This PowerShell Module is part of Azure Resource Inventory (ARI) - DXC Luxoft fork.
#>

function Get-ARIFileSha256 {
    Param([Parameter(Mandatory)][string]$Path)
    $Stream = [System.IO.File]::OpenRead($Path)
    try {
        $Sha = [System.Security.Cryptography.SHA256]::Create()
        try { return ([System.BitConverter]::ToString($Sha.ComputeHash($Stream)) -replace '-', '').ToLowerInvariant() } finally { $Sha.Dispose() }
    }
    finally { $Stream.Dispose() }
}

function New-ARIDetachedSignature {
    <# Detached CMS (PKCS #7) signature over the given bytes, with the signer certificate and the signing time included. #>
    Param([Parameter(Mandatory)][byte[]]$Bytes, [Parameter(Mandatory)][System.Security.Cryptography.X509Certificates.X509Certificate2]$Certificate, [datetime]$SigningTime = (Get-Date))
    if (-not $Certificate.HasPrivateKey) { throw 'The signing certificate has no private key available to this session.' }
    $Cms = [System.Security.Cryptography.Pkcs.SignedCms]::new([System.Security.Cryptography.Pkcs.ContentInfo]::new($Bytes), $true)
    $Signer = [System.Security.Cryptography.Pkcs.CmsSigner]::new($Certificate)
    $Signer.IncludeOption = [System.Security.Cryptography.X509Certificates.X509IncludeOption]::EndCertOnly
    $Signer.SignedAttributes.Add([System.Security.Cryptography.Pkcs.Pkcs9SigningTime]::new($SigningTime.ToUniversalTime())) | Out-Null
    $Cms.ComputeSignature($Signer)
    return , $Cms.Encode()
}

function Test-ARIDetachedSignature {
    <# Returns the signer certificate when the signature over the bytes is intact; throws otherwise. The chain is not judged here. #>
    Param([Parameter(Mandatory)][byte[]]$Bytes, [Parameter(Mandatory)][byte[]]$Signature)
    $Cms = [System.Security.Cryptography.Pkcs.SignedCms]::new([System.Security.Cryptography.Pkcs.ContentInfo]::new($Bytes), $true)
    $Cms.Decode($Signature)
    $Cms.CheckSignature($true)
    return $Cms.SignerInfos[0].Certificate
}

function New-ARIEvidenceManifest {
    [CmdletBinding()]
    Param(
        # Entries that are empty or do not exist are skipped, so a caller can pass every output it might have produced.
        [Parameter(Mandatory)][AllowNull()][AllowEmptyString()][AllowEmptyCollection()][string[]]$Files,
        [Parameter(Mandatory)][string]$File,
        [System.Collections.IDictionary]$Run = @{},
        [System.Security.Cryptography.X509Certificates.X509Certificate2]$Certificate,
        [datetime]$Generated = (Get-Date)
    )

    $Entries = foreach ($Path in $Files) {
        if (-not $Path -or -not (Test-Path -LiteralPath $Path -PathType Leaf)) { continue }
        $Item = Get-Item -LiteralPath $Path
        [ordered]@{ name = $Item.Name; bytes = $Item.Length; sha256 = (Get-ARIFileSha256 -Path $Item.FullName) }
    }
    $Manifest = [ordered]@{
        schema    = 'ari-manifest/1'
        generated = $Generated.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
        run       = $Run
        files     = @($Entries)
    }
    $Json = $Manifest | ConvertTo-Json -Depth 6
    $Bytes = [System.Text.UTF8Encoding]::new($false).GetBytes($Json)
    [System.IO.File]::WriteAllBytes($File, $Bytes)

    $SignatureFile = $null
    if ($Certificate) {
        $SignatureFile = $File + '.p7s'
        [System.IO.File]::WriteAllBytes($SignatureFile, (New-ARIDetachedSignature -Bytes $Bytes -Certificate $Certificate -SigningTime $Generated))
    }
    return [PSCustomObject]@{ File = $File; SignatureFile = $SignatureFile; Files = @($Entries).Count }
}

function Test-ARIEvidenceManifest {
    <#
    Verifies the files listed in a manifest, looked up next to it, and the detached signature if there is one.
    -TrustedThumbprint pins the signer. Without it the signature is checked for integrity only and the signer
    is reported, not judged.
    #>
    [CmdletBinding()]
    Param(
        [Parameter(Mandatory)][string]$Path,
        [switch]$RequireSignature,
        [string[]]$TrustedThumbprint
    )

    $Bytes = [System.IO.File]::ReadAllBytes($Path)
    $Manifest = [System.Text.Encoding]::UTF8.GetString($Bytes) | ConvertFrom-Json
    if ($Manifest.schema -ne 'ari-manifest/1') { throw "Not an ARI manifest: $Path" }
    $Folder = Split-Path (Resolve-Path -LiteralPath $Path) -Parent

    $Results = foreach ($Entry in @($Manifest.files)) {
        # A manifest names files by leaf name only; anything else is refused instead of followed.
        $Leaf = [string]$Entry.name
        $Status = 'ok'
        if ($Leaf -ne (Split-Path $Leaf -Leaf) -or $Leaf -in '.', '..') { $Status = 'refused: not a plain file name' }
        else {
            $Target = Join-Path $Folder $Leaf
            if (-not (Test-Path -LiteralPath $Target -PathType Leaf)) { $Status = 'missing' }
            elseif ((Get-ARIFileSha256 -Path $Target) -ne [string]$Entry.sha256) { $Status = 'hash mismatch' }
        }
        [PSCustomObject]@{ File = $Leaf; Status = $Status }
    }

    $Signature = 'none'; $Signer = $null
    $SignatureFile = $Path + '.p7s'
    if (Test-Path -LiteralPath $SignatureFile) {
        try {
            $Signer = Test-ARIDetachedSignature -Bytes $Bytes -Signature ([System.IO.File]::ReadAllBytes($SignatureFile))
            $Signature = 'valid'
            if ($TrustedThumbprint -and ($TrustedThumbprint -notcontains $Signer.Thumbprint)) { $Signature = 'valid, signer not trusted' }
        }
        catch { $Signature = 'invalid: ' + $_.Exception.Message }
    }
    elseif ($RequireSignature) { $Signature = 'missing' }

    $FilesOk = (@($Results | Where-Object { $_.Status -ne 'ok' }).Count -eq 0)
    $SignatureOk = ($Signature -eq 'valid') -or ($Signature -eq 'none' -and -not $RequireSignature)
    return [PSCustomObject]@{
        Manifest  = $Path
        Generated = $Manifest.generated
        Files     = @($Results)
        Signature = $Signature
        Signer    = $(if ($Signer) { $Signer.Subject + ' [' + $Signer.Thumbprint + ']' })
        Passed    = ($FilesOk -and $SignatureOk)
    }
}

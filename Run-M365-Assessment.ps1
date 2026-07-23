<#
    .SYNOPSIS
    Convenience launcher for the M365 tenant assessment. Runs
    M365-Tenant-Assesment/Perform-TenantAssessment.ps1 from the repository root.

    .DESCRIPTION
    A thin wrapper so you can start the assessment from the repo root without typing the
    full path. Authentication values (ClientId / TenantId / certificate) are read by the
    assessment script from M365-Tenant-Assesment/assessment-config.json; you can still
    override any of them here, and the optional -Include* switches are passed straight through.

    .PARAMETER ClientId
    Optional - overrides the ClientId from assessment-config.json.

    .PARAMETER TenantId
    Optional - overrides the TenantId from assessment-config.json.

    .PARAMETER CertificatePath
    Optional - overrides the .pfx path from assessment-config.json (macOS/Linux/Windows).

    .PARAMETER CertificateThumbprint
    Optional - use a Windows certificate-store thumbprint instead of a .pfx file.

    .PARAMETER IncludeGroupMembership
    .PARAMETER IncludeMailboxPermissions
    .PARAMETER IncludeDocumentLibraries
    .PARAMETER IncludeLists
    .PARAMETER IncludePlans
    Optional - passed through to the assessment to add the corresponding report tabs.

    .EXAMPLE
    # Uses everything from assessment-config.json; prompts for the .pfx password
    ./Run-M365-Assessment.ps1

    .EXAMPLE
    ./Run-M365-Assessment.ps1 -IncludeGroupMembership -IncludeMailboxPermissions
#>

[CmdletBinding()]
Param(
    [string]$ClientId,
    [string]$TenantId,
    [string]$CertificatePath,
    [string]$CertificateThumbprint,
    [switch]$IncludeGroupMembership,
    [switch]$IncludeMailboxPermissions,
    [switch]$IncludeDocumentLibraries,
    [switch]$IncludeLists,
    [switch]$IncludePlans
)

$ErrorActionPreference = 'Stop'

$assessment = Join-Path $PSScriptRoot 'M365-Tenant-Assesment/Perform-TenantAssessment.ps1'
if (-not (Test-Path -LiteralPath $assessment)) {
    Write-Host "Could not find the assessment script at:`n  $assessment" -ForegroundColor Red
    exit 1
}

# Forward only the parameters that were actually supplied; the assessment script fills the
# rest from assessment-config.json and prompts for the .pfx password if needed.
$forward = @{}
foreach ($name in 'ClientId', 'TenantId', 'CertificatePath', 'CertificateThumbprint',
                  'IncludeGroupMembership', 'IncludeMailboxPermissions',
                  'IncludeDocumentLibraries', 'IncludeLists', 'IncludePlans') {
    if ($PSBoundParameters.ContainsKey($name)) { $forward[$name] = $PSBoundParameters[$name] }
}

& $assessment @forward

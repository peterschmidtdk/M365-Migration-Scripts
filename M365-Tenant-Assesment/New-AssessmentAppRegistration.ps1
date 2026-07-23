<#
        .SYNOPSIS
        Cross-platform (macOS/Linux/Windows) equivalent of Prepare-TenantAssessment.ps1.
        Provisions the "Tenant Assessment Tool" Entra app registration with the required
        Microsoft Graph and Exchange Online permissions and directory roles, then generates
        and attaches a certificate using the OpenSSL-based New-AssessmentCertificate.ps1.

        .DESCRIPTION
        Prepare-TenantAssessment.ps1 relies on New-SelfSignedCertificate, which is Windows-only.
        This script performs the same provisioning using only cross-platform Microsoft Graph
        cmdlets, and offloads certificate creation to New-AssessmentCertificate.ps1 (OpenSSL).

        It will:
          1. Connect to Microsoft Graph (Application.ReadWrite.All + RoleManagement.ReadWrite.Directory).
          2. Create the app registration with the Graph + Exchange Online app permissions.
          3. Create the service principal and assign the Global Reader and Exchange Administrator roles.
          4. Generate a .pfx certificate via OpenSSL and upload its public key to the app.
          5. Open the admin-consent URL so you can grant consent.

        Requires the Microsoft.Graph PowerShell modules and OpenSSL on PATH.

        .PARAMETER AppName
        Display name for the app registration. Default: "Tenant Assessment Tool"

        .PARAMETER PfxPath
        Output path for the generated .pfx. Default: ./TenantAssessment.pfx

        .PARAMETER CertPassword
        SecureString password to protect the .pfx. Prompted if omitted.

        .PARAMETER SkipCertificate
        Switch. Provision the app only; do not generate/upload a certificate.

        .EXAMPLE
        ./New-AssessmentAppRegistration.ps1

        .EXAMPLE
        $pw = Read-Host "PFX password" -AsSecureString
        ./New-AssessmentAppRegistration.ps1 -CertPassword $pw
    #>

[CmdletBinding()]
Param(
    [parameter(Mandatory = $false)]
    [string]$AppName = "Tenant Assessment Tool",

    [parameter(Mandatory = $false)]
    [string]$PfxPath = "./TenantAssessment.pfx",

    [parameter(Mandatory = $false)]
    [System.Security.SecureString]$CertPassword,

    [parameter(Mandatory = $false)]
    [switch]$SkipCertificate
)

$ErrorActionPreference = 'Stop'

Write-Host "Provisioning Entra App Registration for Tenant Migration Assessment Tool (cross-platform)" -ForegroundColor Green

# --- Prerequisites ---------------------------------------------------------
$requiredModules = @(
    'Microsoft.Graph.Authentication',
    'Microsoft.Graph.Applications',
    'Microsoft.Graph.Identity.DirectoryManagement'
)
foreach ($m in $requiredModules) {
    try { Import-Module $m -ErrorAction Stop }
    catch {
        Write-Host "Module '$m' is required. Install with: Install-Module Microsoft.Graph -Scope CurrentUser" -ForegroundColor Red
        exit 1
    }
}

if (-not $SkipCertificate -and -not (Get-Command openssl -ErrorAction SilentlyContinue)) {
    Write-Host "OpenSSL was not found on PATH (needed for certificate creation). Install it, or re-run with -SkipCertificate." -ForegroundColor Red
    Write-Host "    macOS:  brew install openssl" -ForegroundColor Yellow
    exit 1
}

$certScript = Join-Path $PSScriptRoot 'New-AssessmentCertificate.ps1'
if (-not $SkipCertificate -and -not (Test-Path -LiteralPath $certScript)) {
    Write-Host "Could not find New-AssessmentCertificate.ps1 next to this script. Re-run with -SkipCertificate or restore that file." -ForegroundColor Red
    exit 1
}

# --- Connect to Graph ------------------------------------------------------
$Context = Get-MgContext
while (-not $Context) {
    try {
        Connect-MgGraph -NoWelcome -Scopes "Application.ReadWrite.All", "RoleManagement.ReadWrite.Directory"
        $Context = Get-MgContext
    }
    catch {
        Write-Host "Error connecting to Microsoft Graph:`n$($_.Exception.Message)`nTry again..." -ForegroundColor Red
        $Context = $null
    }
}

# --- Build required resource access ---------------------------------------
try {
    # Office 365 Exchange Online API + the Exchange.ManageAsApp app role
    $EXOapi = Get-MgServicePrincipal -Filter "AppId eq '00000002-0000-0ff1-ce00-000000000000'"
    if (-not $EXOapi) { throw "Could not find the Office 365 Exchange Online service principal in this tenant." }
    $EXOpermission = $EXOapi.AppRoles | Where-Object { $_.Value -eq 'Exchange.ManageAsApp' }
    if (-not $EXOpermission) { throw "Could not find the 'Exchange.ManageAsApp' app role." }

    $RequiredResourceAccess = @(
        @{
            # Microsoft Graph
            ResourceAppId  = "00000003-0000-0000-c000-000000000000"
            ResourceAccess = @(
                @{ Id = "332a536c-c7ef-4017-ab91-336970924f0d"; Type = "Role" },
                @{ Id = "246dd0d5-5bd0-4def-940b-0421030a5b68"; Type = "Role" },
                @{ Id = "01d4889c-1287-42c6-ac1f-5d1e02578ef6"; Type = "Role" },
                @{ Id = "5b567255-7703-4780-807c-7be8301ae99b"; Type = "Role" },
                @{ Id = "7ab1d382-f21e-4acd-a863-ba3e13f7da61"; Type = "Role" },
                @{ Id = "2280dda6-0bfd-44ee-a2f4-cb867cfc4c1e"; Type = "Role" },
                @{ Id = "230c1aed-a721-4c5d-9cb4-a90514e508ef"; Type = "Role" },
                @{ Id = "37730810-e9ba-4e46-b07e-8ca78d182097"; Type = "Role" },
                @{ Id = "59a6b24b-4225-4393-8165-ebaec5f55d7a"; Type = "Role" },
                @{ Id = "f10e1f91-74ed-437f-a6fd-d6ae88e26c1f"; Type = "Role" }
            )
        },
        @{
            # Office 365 Exchange Online
            ResourceAppId  = $EXOapi.AppId
            ResourceAccess = @(
                @{ Id = $EXOpermission.Id; Type = "Role" }
            )
        }
    )
}
catch {
    Write-Host "Error preparing required permissions:`n$($_.Exception.Message)`nExiting..." -ForegroundColor Red
    exit 1
}

# --- Create (or refuse to duplicate) the app registration ------------------
$appReg = Get-MgApplication -Filter "DisplayName eq '$AppName'" -ErrorAction SilentlyContinue
if ($appReg) {
    Write-Host "App '$AppName' already exists - delete it in Entra and re-run to recreate. Exiting." -ForegroundColor Yellow
    exit 1
}

try {
    $appReg = New-MgApplication -DisplayName $AppName `
                                -Web @{ RedirectUris = "http://localhost" } `
                                -RequiredResourceAccess $RequiredResourceAccess `
                                -ErrorAction Stop
    Write-Host "Waiting for app to provision..." -ForegroundColor Gray
    Start-Sleep -Seconds 20

    # Service principal for the app
    $SP = New-MgServicePrincipal -AppId $appReg.AppId

    # Assign directory roles to the service principal
    foreach ($directoryRole in @('Global Reader', 'Exchange Administrator')) {
        $RoleId = (Get-MgDirectoryRole -Filter "displayName eq '$directoryRole'" -ErrorAction SilentlyContinue).Id
        if (-not $RoleId) {
            # Role not yet activated in the tenant; activate it from its template
            $template = Get-MgDirectoryRoleTemplate | Where-Object { $_.DisplayName -eq $directoryRole }
            $RoleId   = (New-MgDirectoryRole -RoleTemplateId $template.Id).Id
        }
        New-MgDirectoryRoleMemberByRef -DirectoryRoleId $RoleId `
            -BodyParameter @{ "@odata.id" = "https://graph.microsoft.com/v1.0/directoryObjects/$($SP.Id)" }
        Write-Host "Assigned role '$directoryRole' to the service principal." -ForegroundColor Gray
    }
}
catch {
    Write-Host "Error creating app registration:`n$($_.Exception.Message)`nExiting..." -ForegroundColor Red
    exit 1
}

# --- Certificate -----------------------------------------------------------
if (-not $SkipCertificate) {
    if (-not $CertPassword) {
        $CertPassword = Read-Host "Enter a password to protect the .pfx" -AsSecureString
    }
    Write-Host "Generating and uploading certificate..." -ForegroundColor Green
    & $certScript -ClientId $appReg.AppId -PfxPath $PfxPath -CertPassword $CertPassword -UploadToApp
}

# --- Admin consent ---------------------------------------------------------
$ConsentUrl = "https://login.microsoftonline.com/$($Context.TenantId)/adminconsent?client_id=$($appReg.AppId)"
Write-Host ""
Write-Host "Grant admin consent by opening this URL and signing in as a Global Administrator:" -ForegroundColor Yellow
Write-Host "  $ConsentUrl" -ForegroundColor Cyan
try { Start-Process $ConsentUrl } catch { }  # opens the default browser where supported

Write-Host ""
Write-Host "Use the following details to run the assessment:" -ForegroundColor Green
Write-Host "  Tenant ID : $($Context.TenantId)" -ForegroundColor Cyan
Write-Host "  Client ID : $($appReg.AppId)"     -ForegroundColor Cyan
if (-not $SkipCertificate) {
    Write-Host "  Certificate: $([System.IO.Path]::GetFullPath($PfxPath, (Get-Location).Path))" -ForegroundColor Cyan
    Write-Host ""
    Write-Host "  `$pw = Read-Host 'PFX password' -AsSecureString" -ForegroundColor Gray
    Write-Host "  ./Perform-TenantAssessment.ps1 -ClientId $($appReg.AppId) -TenantId $($Context.TenantId) -CertificatePath '$PfxPath' -CertificatePassword `$pw" -ForegroundColor Gray
}

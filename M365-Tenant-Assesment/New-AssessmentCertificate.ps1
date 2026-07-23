<#
        .SYNOPSIS
        Cross-platform (macOS/Linux/Windows) companion to Prepare-TenantAssessment.ps1.
        Generates a self-signed certificate with OpenSSL, exports it as a .pfx for use
        with Perform-TenantAssessment.ps1 -CertificatePath, and (optionally) uploads the
        public certificate to an existing app registration.

        .DESCRIPTION
        Prepare-TenantAssessment.ps1 uses New-SelfSignedCertificate, which only exists on
        Windows. This helper produces the same artifact (a self-signed cert) using OpenSSL,
        so it works on macOS/Linux. It:
          1. Generates an RSA private key + self-signed certificate via `openssl`.
          2. Packages them into a password-protected .pfx file.
          3. Optionally uploads the public certificate to the app registration identified
             by -ClientId (requires Microsoft.Graph.Authentication + Applications and the
             Application.ReadWrite.All scope).

        NOTE: The upload SETS the app's certificate credential (matching the behaviour of
        Prepare-TenantAssessment.ps1). If the app already has other certificate credentials
        you want to keep, upload the .cer manually in the Entra portal instead of using
        -UploadToApp.

        .PARAMETER ClientId
        Application (client) ID of the app registration to attach the certificate to.
        Only required when -UploadToApp is specified.

        .PARAMETER PfxPath
        Output path for the generated .pfx file. Default: ./TenantAssessment.pfx

        .PARAMETER CertPassword
        SecureString password to protect the .pfx. If omitted you are prompted.

        .PARAMETER Subject
        Certificate subject common name. Default: TenantAssessment

        .PARAMETER ValidYears
        Certificate validity in years. Default: 2

        .PARAMETER UploadToApp
        Switch. If set, uploads the public certificate to the -ClientId app registration.

        .EXAMPLE
        # Generate a .pfx only (upload the .cer manually in the portal)
        ./New-AssessmentCertificate.ps1

        .EXAMPLE
        # Generate a .pfx and upload the public cert to the app registration
        ./New-AssessmentCertificate.ps1 -ClientId "b78b80ec-2f22-402f-9c7f-f0fa8724bc73" -UploadToApp
    #>

[CmdletBinding()]
Param(
    [parameter(Mandatory = $false)]
    [string]$ClientId,

    [parameter(Mandatory = $false)]
    [string]$PfxPath = "./TenantAssessment.pfx",

    [parameter(Mandatory = $false)]
    [System.Security.SecureString]$CertPassword,

    [parameter(Mandatory = $false)]
    [string]$Subject = "TenantAssessment",

    [parameter(Mandatory = $false)]
    [int]$ValidYears = 2,

    [parameter(Mandatory = $false)]
    [switch]$UploadToApp
)

$ErrorActionPreference = 'Stop'

# --- Prerequisite checks ---------------------------------------------------
if (-not (Get-Command openssl -ErrorAction SilentlyContinue)) {
    Write-Host "OpenSSL was not found on PATH. Install it first:" -ForegroundColor Red
    Write-Host "    macOS:  brew install openssl" -ForegroundColor Yellow
    Write-Host "    Linux:  sudo apt-get install openssl   (or your distro's equivalent)" -ForegroundColor Yellow
    exit 1
}

if ($UploadToApp -and -not $ClientId) {
    Write-Host "-UploadToApp requires -ClientId (the app registration's Application/Client ID)." -ForegroundColor Red
    exit 1
}

# --- Password --------------------------------------------------------------
if (-not $CertPassword) {
    $CertPassword = Read-Host "Enter a password to protect the .pfx" -AsSecureString
}
$PlainPfxPassword = [System.Net.NetworkCredential]::new('', $CertPassword).Password
if ([string]::IsNullOrWhiteSpace($PlainPfxPassword)) {
    Write-Host "A non-empty .pfx password is required." -ForegroundColor Red
    exit 1
}

# --- Work in a temp directory ----------------------------------------------
$workDir = Join-Path ([System.IO.Path]::GetTempPath()) ("assessmentcert-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $workDir | Out-Null
$keyPem  = Join-Path $workDir "key.pem"
$certPem = Join-Path $workDir "cert.pem"
$certDer = Join-Path $workDir "cert.cer"

# Resolve the .pfx to an absolute path so it lands where the user expects.
# This overload leaves absolute paths as-is and resolves relative paths against the cwd.
$pfxFullPath = [System.IO.Path]::GetFullPath($PfxPath, (Get-Location).Path)
$pfxParent   = Split-Path -Parent $pfxFullPath
if ($pfxParent -and -not (Test-Path -LiteralPath $pfxParent)) {
    throw "Output directory does not exist: $pfxParent"
}

try {
    $days = [int]($ValidYears * 365)

    Write-Host "Generating self-signed certificate via OpenSSL..." -ForegroundColor Green
    # Private key + self-signed public certificate
    & openssl req -x509 -newkey rsa:2048 -sha256 -days $days -nodes `
        -keyout $keyPem -out $certPem -subj "/CN=$Subject" 2>$null
    if ($LASTEXITCODE -ne 0) { throw "openssl req failed (exit $LASTEXITCODE)." }

    # Package private key + cert into a .pfx (password passed via env var, not argv)
    $env:ASSESS_PFX_PW = $PlainPfxPassword
    try {
        & openssl pkcs12 -export -out $pfxFullPath -inkey $keyPem -in $certPem `
            -passout env:ASSESS_PFX_PW 2>$null
        if ($LASTEXITCODE -ne 0) { throw "openssl pkcs12 export failed (exit $LASTEXITCODE)." }
    }
    finally {
        Remove-Item Env:\ASSESS_PFX_PW -ErrorAction SilentlyContinue
    }

    # DER-encode the public cert so .NET can load it for thumbprint / upload
    & openssl x509 -in $certPem -outform DER -out $certDer 2>$null
    if ($LASTEXITCODE -ne 0) { throw "openssl x509 DER export failed (exit $LASTEXITCODE)." }

    $publicCert = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($certDer)
    $thumbprint = $publicCert.Thumbprint

    Write-Host ""
    Write-Host "Certificate created." -ForegroundColor Green
    Write-Host "  PFX file   : $pfxFullPath" -ForegroundColor Cyan
    Write-Host "  Thumbprint : $thumbprint"  -ForegroundColor Cyan
    Write-Host "  Expires    : $($publicCert.NotAfter)" -ForegroundColor Cyan

    # --- Optional upload to the app registration ---------------------------
    if ($UploadToApp) {
        foreach ($m in 'Microsoft.Graph.Authentication', 'Microsoft.Graph.Applications') {
            try { Import-Module $m -ErrorAction Stop }
            catch {
                Write-Host "Module '$m' is required for -UploadToApp. Install with: Install-Module Microsoft.Graph -Scope CurrentUser" -ForegroundColor Red
                exit 1
            }
        }

        if (-not (Get-MgContext)) {
            Write-Host "Connecting to Microsoft Graph (Application.ReadWrite.All)..." -ForegroundColor Green
            Connect-MgGraph -NoWelcome -Scopes "Application.ReadWrite.All"
        }

        $app = Get-MgApplication -Filter "appId eq '$ClientId'" -ErrorAction SilentlyContinue
        if (-not $app) {
            throw "No app registration found with AppId '$ClientId'. Check the Client ID."
        }

        Write-Host "Uploading public certificate to app '$($app.DisplayName)'..." -ForegroundColor Green
        $key = @{
            Type  = "AsymmetricX509Cert"
            Usage = "Verify"
            Key   = $publicCert.RawData
        }
        Update-MgApplication -ApplicationId $app.Id -KeyCredentials @($key)
        Write-Host "Upload complete. Allow a minute or two for replication before authenticating." -ForegroundColor Green
    }
    else {
        Write-Host ""
        Write-Host "Upload the PUBLIC certificate to the app registration manually:" -ForegroundColor Yellow
        Write-Host "  Entra portal > App registrations > (your app) > Certificates & secrets > Certificates > Upload" -ForegroundColor Yellow
        Write-Host "  A .cer for upload can be produced with:" -ForegroundColor Yellow
        Write-Host "    openssl x509 -in cert.pem -out TenantAssessment.cer" -ForegroundColor Yellow
    }

    Write-Host ""
    Write-Host "Run the assessment with:" -ForegroundColor Green
    Write-Host "  `$pw = Read-Host 'PFX password' -AsSecureString" -ForegroundColor Gray
    Write-Host "  ./Perform-TenantAssessment.ps1 -ClientId <appId> -TenantId <tenantId> -CertificatePath '$pfxFullPath' -CertificatePassword `$pw" -ForegroundColor Gray
}
finally {
    # Scrub the plaintext password and temp key material
    $PlainPfxPassword = $null
    Remove-Variable PlainPfxPassword -ErrorAction SilentlyContinue
    Remove-Item -Recurse -Force $workDir -ErrorAction SilentlyContinue
}

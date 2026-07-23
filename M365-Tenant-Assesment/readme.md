# Microsoft 365 Tenant Migration Assessment

This script collects information from a Microsoft 365 tenant to assist with **tenant-to-tenant migration planning**.

It gathers configuration and workload data from:

- Exchange Online
- Microsoft Teams
- SharePoint Online
- OneDrive
- Microsoft 365 Groups
- Planner
- Document Libraries
- SharePoint Lists
- Domains

The output helps migration engineers understand the **current tenant footprint and dependencies before migration**.

Results are exported to **CSV / Excel-friendly format** for further analysis.

---

# Credit

This script is a modified version og the original work by **Sean McAvinue**, who has done an amazing job with the initial script.

Original resources:
- GitHub: https://github.com/smcavinue  
- Blog: https://seanmcavinue.net  
- Article: https://practical365.com/office-365-migration-plan-assessment/  
- Article: https://practical365.com/microsoft-365-tenant-to-tenant-migration-assessment-version-2/

This repository contains **a modified version with minor improvements and adjustments**.

---

# What the Script Assesses

The script gathers information about the following workloads:

## Identity & Users

- Users
- Group membership *(optional)*
- Mailbox permissions *(optional)*

## Exchange Online

- Mailboxes
- Shared mailboxes
- Mailbox permissions
- Mailbox configuration

## SharePoint & OneDrive

- Sites
- Document libraries *(optional)*
- Lists *(optional)*

## Microsoft 365 Groups

- Groups
- Membership

## Planner

- Planner plans *(optional)*

---

# Prerequisites

Before running the script you must install required PowerShell modules.

## Required PowerShell Modules

```powershell
Install-Module Microsoft.Graph -Scope CurrentUser
Install-Module ExchangeOnlineManagement -Scope CurrentUser
Install-Module ImportExcel -Scope CurrentUser
Install-Module Az.Accounts -Scope CurrentUser
```

On **macOS/Linux** you also need **OpenSSL** on your `PATH` (used to create the authentication
certificate, since `New-SelfSignedCertificate` is Windows-only):

```bash
# macOS
brew install openssl
```

---

# Setup & Running

The tool authenticates as an Entra app registration using a certificate. How you create that
app + certificate depends on your operating system.

## Windows

1. **Provision the app registration + certificate** (creates the app, permissions, roles, and a
   certificate in your user certificate store):

   ```powershell
   ./Prepare-TenantAssessment.ps1
   ```

   Grant admin consent when the consent page opens, and note the **Tenant ID**, **Client ID**, and
   **Certificate Thumbprint** it prints.

2. **Run the assessment** using the thumbprint:

   ```powershell
   ./Perform-TenantAssessment.ps1 -ClientId <ClientId> -TenantId <TenantId> -certificateThumbprint <Thumbprint>
   ```

## macOS / Linux

The Windows `cert:` store and `New-SelfSignedCertificate` do not exist here, so use the
cross-platform companion scripts instead.

1. **Provision the app registration + certificate** in one step (creates the app, permissions,
   roles, generates a `.pfx` via OpenSSL, and uploads the public certificate):

   ```powershell
   $pw = Read-Host "PFX password" -AsSecureString
   ./New-AssessmentAppRegistration.ps1 -CertPassword $pw
   ```

   Grant admin consent when the consent page opens, and note the printed **Tenant ID** and
   **Client ID**.

   > Already have the app registration and just need a certificate for it? Use
   > `./New-AssessmentCertificate.ps1 -ClientId <ClientId> -UploadToApp` instead.

2. **Run the assessment** using the `.pfx` file:

   ```powershell
   $pw = Read-Host "PFX password" -AsSecureString
   ./Perform-TenantAssessment.ps1 -ClientId <ClientId> -TenantId <TenantId> -CertificatePath "./TenantAssessment.pfx" -CertificatePassword $pw
   ```

---

# Optional switches

The following switches extend `Perform-TenantAssessment.ps1` (each adds a corresponding tab and
takes extra time on large tenants):

| Switch | Adds |
| --- | --- |
| `-IncludeGroupMembership` | Group membership tab |
| `-IncludeMailboxPermissions` | Mailbox permissions tab |
| `-IncludeDocumentLibraries` | SharePoint document libraries tab |
| `-IncludeLists` | SharePoint lists tab |
| `-IncludePlans` | Planner plans tab |

---

# Scripts in this folder

| Script | Platform | Purpose |
| --- | --- | --- |
| `Perform-TenantAssessment.ps1` | Windows + macOS/Linux | Runs the assessment and exports the Excel workbook |
| `Prepare-TenantAssessment.ps1` | Windows only | Provisions the app registration + certificate (cert store) |
| `New-AssessmentAppRegistration.ps1` | Windows + macOS/Linux | Cross-platform app registration + certificate provisioning |
| `New-AssessmentCertificate.ps1` | Windows + macOS/Linux | Generates a `.pfx` via OpenSSL and (optionally) uploads it to the app |

---

# Cross-platform notes

- On macOS/Linux the assessment authenticates from a `.pfx` file (`-CertificatePath`) rather than a
  certificate-store thumbprint.
- The **MX Records** tab uses `Resolve-DnsName` on Windows and falls back to `dig`/`nslookup` on
  macOS/Linux.
- Granting **admin consent** always requires a Global Administrator to sign in through the browser;
  no script can bypass this Microsoft requirement.

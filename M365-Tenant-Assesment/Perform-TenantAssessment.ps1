<#
        .AUTHOR
        Original Author: Sean McAvinue

        .MODIFIED BY
        Peter Schmidt

        .VERSION
        2.10

        .LAST UPDATED
        2026-07-23

       Please fully read and test any scripts before running in your production environment!

        .SYNOPSIS
        Reports on multiple factors of a Microsoft 365 tenant to assist with migration preparation.
        Exports results to Excel/CSV.

        .DESCRIPTION
        Gathers information using Microsoft Graph API and Exchange Online Management Shell
        and exports the collected data to CSV/Excel to support migration planning.

        Based on the original script by Sean McAvinue:
        https://github.com/smcavinue

        This version contains minor improvements and adjustments.

        .Notes
        For similar scripts check out the links below
        
            Blog: https://seanmcavinue.net
            GitHub: https://github.com/smcavinue
            Twitter: @Sean_McAvinue
            Linkedin: https://www.linkedin.com/in/sean-mcavinue-4a058874/
        
        For full instructions on how to use this script, please visit the blog posts below:
        https://practical365.com/office-365-migration-plan-assessment/
        https://practical365.com/microsoft-365-tenant-to-tenant-migration-assessment-version-2/

        .MODIFICATIONS
        .VERSION
        2.10 - 2026-07-23
        - Cross-platform MX lookup: Resolve-DnsName is Windows-only, so the MX Records section now
          falls back to `dig` then `nslookup` on macOS/Linux, keeping the MX Records tab populated.
        - Cross-platform auth: added -CertificatePath / -CertificatePassword parameter set so the
          script can authenticate from a .pfx certificate file on macOS/Linux (where the Windows
          "cert:" PSDrive does not exist). The original thumbprint / cert-store path is unchanged
          and remains the default on Windows.
        - Fixed Graph access-token handling for Az.Accounts 5.x: Get-AzAccessToken now
          returns .Token as a SecureString by default, and the old "[string]$tokenObject.Token"
          cast produced the literal "System.Security.SecureString", breaking every REST-based
          usage report (OneDrive/SharePoint/Mailbox/M365 Apps) with a 401. The plaintext token
          is now extracted correctly from the SecureString, with a fallback for older Az versions.
        - Fixed broken Mailbox Permissions block (-IncludeMailboxPermissions): mailbox
          permission entries were never added (invalid ".Add(...) = ..." assignment),
          $RecipientPermissions was never populated so recipient permissions were skipped
          entirely, and a missing closing brace caused $ProgressTracker++ to run once per
          mailbox. Both permission loops now add correctly and the progress counter
          increments once per phase.
        - Fixed SharePoint-to-Team correlation: replaced the misused collection operator
          "-contains" (against a string) with "-eq" so Site.TeamID is matched correctly.
        - Security: clear the plaintext Graph access token from memory and disconnect the
          Microsoft Graph and Exchange Online sessions at the end of the run.
        - Performance: converted the remaining "array += " accumulators ($MailboxStats,
          $ArchiveStats, $CAOutput, $MXRecordsObject) to Generic Lists, matching the
          rest of the 2.9 performance work.

        2.9 - 2026-03-12
        - Fixed mailbox size/item count missing for Shared, Room, and Equipment mailboxes:
          replaced fragile TotalItemSize string parsing (.Split etc.) with direct
          ByteQuantifiedSize.Value / 1GB arithmetic, which is both correct and null-safe.
        - Fixed archive mailbox size parsing the same way.
        - Fixed $ProgressTracker++ for IncludePlans being outside the if-block, causing
          an off-by-one in progress reporting when Plans was not selected.
        - Performance: replaced O(users × groups/SKUs/plans) nested licence-translation
          loops with hashtable lookups (significant speedup on large tenants).
        - Performance: cached Get-MgSite -All into $FilteredSites, shared between the
          IncludeDocumentLibraries and IncludeLists blocks — was called twice before.
        - Performance: replaced array += with Generic List in GroupMembership,
          MailboxPermissions, DocumentLibraries, Lists, and Planner loops.
        - Simplified: removed unnecessary $RulesOutput copy-loop; assign directly.
        - Simplified: removed inner foreach for MX records; use += on Resolve-DnsName.
        - If SharePoint usage report cannot be retrieved (e.g., 401 due to missing
          Reports.Read.All) or returns no rows, fall back to Get-MgSite -All and
          build a basic SharePoint Sites dataset so the "SharePoint Sites" tab is
          never empty.

        2.7 - 2025-12-04
        - Added runtime timer: script now records start/end time and prints a
          green summary showing total runtime (hh:mm:ss and minutes) at the end.

        2.6 - 2025-12-04
        - Added timestamp to output Excel file name (TenantAssessment-YYYYMMdd-HHmmss.xlsx)
          so each run creates a unique file and never overwrites previous results.

        2.5 - 2025-12-04
        - Switched Graph usage reports (OneDrive, SharePoint, Mailbox, M365 Apps)
          from Get-MgReport* cmdlets to direct REST calls using the Graph access token
          to avoid 'PercentComplete cannot be greater than 100' errors.

        2.4 - 2025-12-04
        - Worked around Get-MgReport* progress bug ("PercentComplete cannot be greater than 100")
          by temporarily setting $ProgressPreference='SilentlyContinue' around those cmdlets.

        2.3 - 2025-12-04
        - Fixed Connect-MgGraph -AccessToken type mismatch by ensuring the token
          is passed as SecureString (ConvertTo-SecureString when needed).

        2.2 - 2025-12-04
        - Optimized module checking: removed Get-Module -ListAvailable calls and now rely on
          Import-Module with try/catch per module (faster startup).
        - Kept Graph auth via Az.Accounts + Get-AzAccessToken + Connect-MgGraph -AccessToken
          to avoid MSAL ClientCertificateCredential / WithLogging() issues.

        2.1 - 2025-12-04
        - Switched Graph authentication from Connect-MgGraph -Certificate to token-based auth
          using Az.Accounts (Connect-AzAccount + Get-AzAccessToken) and Connect-MgGraph -AccessToken
          to avoid MSAL ClientCertificateCredential / WithLogging() issues.
        - Added Az.Accounts module check and imports.
        - Fixed minor bug in CAHeadings array (missing comma between includeLocations/excludeLocations).

        .PARAMETER ClientID
        Required - Application (Client) ID of the App Registration

        .PARAMETER TenantID
        Required - Directory (Tenant) ID of the Azure AD Tenant

        .PARAMETER certificateThumbprint
        Required (Windows) - Thumbprint of the certificate generated from the prepare-tenantassessment.ps1
        script. The certificate is looked up in cert:\CurrentUser\My. Use this on Windows.

        .PARAMETER CertificatePath
        Required (macOS/Linux) - Path to a .pfx certificate file used for authentication. Use this instead
        of -certificateThumbprint on platforms without the Windows certificate store.

        .PARAMETER CertificatePassword
        Optional - SecureString password protecting the .pfx file supplied via -CertificatePath.

        .PARAMETER IncludeGroupMembership
        Optional - Switch to include group membership in the report

        .PARAMETER IncludeMailboxPermissions
        Optional - Switch to include mailbox permissions in the report

        .PARAMETER IncludeDocumentLibraries
        Optional - Switch to include document libraries in the report

        .PARAMETER IncludeLists
        Optional - Switch to include lists in the report

        .PARAMETER IncludePlans
        Optional - Switch to include Planner plans in the report

        .EXAMPLE
        # Windows (certificate store, by thumbprint)
        Perform-TenantAssessment.ps1 -ClientId "12345678-1234-1234-1234-123456789012" -TenantId "12345678-1234-1234-1234-123456789012" -certificateThumbprint "1234567890123456789012345678901234567890" -IncludeGroupMembership -IncludeMailboxPermissions -IncludeDocumentLibraries -IncludeLists -IncludePlans

        .EXAMPLE
        # macOS/Linux (certificate file). Prompt for the .pfx password securely:
        $pw = Read-Host "PFX password" -AsSecureString
        Perform-TenantAssessment.ps1 -ClientId "12345678-1234-1234-1234-123456789012" -TenantId "12345678-1234-1234-1234-123456789012" -CertificatePath "./TenantAssessment.pfx" -CertificatePassword $pw

    #>

# NOTE: ClientId / TenantId / certificate parameters are optional here so that any values
# not passed on the command line can be filled from assessment-config.json (see below).
# Required values are validated after the config file is loaded.
[CmdletBinding()]
Param(
    [parameter(Mandatory = $false)]
    [string]$clientId,
    [parameter(Mandatory = $false)]
    [string]$tenantId,
    # Windows: certificate is looked up by thumbprint in cert:\CurrentUser\My
    [parameter(Mandatory = $false)]
    [string]$certificateThumbprint,
    # macOS/Linux (or Windows): authenticate from a .pfx certificate file instead of the cert store
    [parameter(Mandatory = $false)]
    [string]$CertificatePath,
    [parameter(Mandatory = $false)]
    [System.Security.SecureString]$CertificatePassword,
    [parameter(Mandatory = $false)]
    [switch]$IncludeGroupMembership = $false,
    [parameter(Mandatory = $false)]
    [switch]$IncludeMailboxPermissions = $false,
    [parameter(Mandatory = $false)]
    [switch]$IncludeDocumentLibraries = $false,
    [parameter(Mandatory = $false)]
    [switch]$IncludeLists = $false,
    [parameter(Mandatory = $false)]
    [switch]$IncludePlans = $false
)

# === Load defaults from assessment-config.json (next to this script) ===
# Any value not supplied on the command line falls back to the config file, so you can
# run the script with no arguments once the config is filled in. See assessment-config.example.json.
$ConfigPath = Join-Path $PSScriptRoot 'assessment-config.json'
if (Test-Path -LiteralPath $ConfigPath) {
    try {
        $config = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json
        if (-not $clientId              -and $config.ClientId)              { $clientId              = $config.ClientId }
        if (-not $tenantId              -and $config.TenantId)              { $tenantId              = $config.TenantId }
        if (-not $certificateThumbprint -and $config.CertificateThumbprint) { $certificateThumbprint = $config.CertificateThumbprint }
        if (-not $CertificatePath       -and $config.CertificatePath)       { $CertificatePath       = $config.CertificatePath }
    }
    catch {
        Write-Host "Warning: could not parse '$ConfigPath': $($_.Exception.Message)" -ForegroundColor Yellow
    }
}

# === Validate required values (after config load) ===
if (-not $clientId) { throw "ClientId is required. Pass -ClientId or set 'ClientId' in assessment-config.json." }
if (-not $tenantId) { throw "TenantId is required. Pass -TenantId or set 'TenantId' in assessment-config.json." }

# Resolve a relative CertificatePath against the current directory, then the script folder
if ($CertificatePath -and -not [System.IO.Path]::IsPathRooted($CertificatePath)) {
    if (Test-Path -LiteralPath $CertificatePath) {
        $CertificatePath = (Resolve-Path -LiteralPath $CertificatePath).Path
    }
    elseif (Test-Path -LiteralPath (Join-Path $PSScriptRoot $CertificatePath)) {
        $CertificatePath = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot $CertificatePath)).Path
    }
}

# Decide auth mode: certificate file takes precedence over cert-store thumbprint
$UseCertificateFile = [bool]$CertificatePath
if (-not $UseCertificateFile -and -not $certificateThumbprint) {
    throw "No certificate specified. Provide -CertificatePath (a .pfx file) or -certificateThumbprint (Windows cert store), on the command line or in assessment-config.json."
}
if ($CertificatePath -and $certificateThumbprint) {
    Write-Host "Both a certificate file and a thumbprint were supplied; using the certificate file." -ForegroundColor Yellow
}
# Prompt for the .pfx password if using a certificate file and none was provided
if ($UseCertificateFile -and (-not $CertificatePassword -or $CertificatePassword.Length -eq 0)) {
    $CertificatePassword = Read-Host "Enter the .pfx password" -AsSecureString
}

# === Runtime timer: record start time ===
$ScriptStartTime = Get-Date

function UpdateProgress {
    Write-Progress -Activity "Tenant Assessment in Progress" -Status "Processing Task $ProgressTracker of $($TotalProgressTasks): $ProgressStatus" -PercentComplete (($ProgressTracker / $TotalProgressTasks) * 100)
}

function Get-MxRecordsCompat {
    # Cross-platform MX lookup: use Resolve-DnsName on Windows, fall back to
    # `dig` then `nslookup` on macOS/Linux (Resolve-DnsName is Windows-only).
    param([string]$DomainName)

    if (Get-Command Resolve-DnsName -ErrorAction SilentlyContinue) {
        return Resolve-DnsName -Name $DomainName -Type MX -ErrorAction SilentlyContinue
    }

    $records = [System.Collections.Generic.List[Object]]::new()

    if (Get-Command dig -ErrorAction SilentlyContinue) {
        foreach ($line in (& dig +short $DomainName MX 2>$null)) {
            if ($line -match '^\s*(\d+)\s+(\S+?)\.?\s*$') {
                $records.Add([pscustomobject]@{
                    Name         = $DomainName
                    Type         = 'MX'
                    Preference   = [int]$Matches[1]
                    NameExchange = $Matches[2]
                })
            }
        }
        return $records
    }

    if (Get-Command nslookup -ErrorAction SilentlyContinue) {
        foreach ($line in (& nslookup -type=MX $DomainName 2>$null)) {
            if ($line -match 'mail exchanger\s*=\s*(\d+)\s+(\S+?)\.?\s*$') {
                $records.Add([pscustomobject]@{
                    Name         = $DomainName
                    Type         = 'MX'
                    Preference   = [int]$Matches[1]
                    NameExchange = $Matches[2]
                })
            }
        }
        return $records
    }

    return $null
}

$ProgressTracker    = 1
$TotalProgressTasks = 28
$ProgressStatus     = $null

if ($IncludeGroupMembership)    { $TotalProgressTasks++ }
if ($IncludeMailboxPermissions) { $TotalProgressTasks++ }
if ($IncludeDocumentLibraries)  { $TotalProgressTasks++ }
if ($IncludeLists)              { $TotalProgressTasks++ }
if ($IncludePlans)              { $TotalProgressTasks++ }

$ProgressStatus = "Checking & loading required modules..."
UpdateProgress
$ProgressTracker++

# Faster module handling: try Import-Module once per required module
$requiredModules = @(
    @{
        Name        = 'Microsoft.Graph.Authentication'
        InstallHint = 'Install-Module Microsoft.Graph -Scope CurrentUser'
    },
    @{
        Name        = 'ExchangeOnlineManagement'
        InstallHint = 'Install-Module ExchangeOnlineManagement -Scope CurrentUser'
    },
    @{
        Name        = 'ImportExcel'
        InstallHint = 'Install-Module ImportExcel -Scope CurrentUser'
    },
    @{
        Name        = 'Az.Accounts'
        InstallHint = 'Install-Module Az.Accounts -Scope CurrentUser'
    }
)

foreach ($mod in $requiredModules) {
    try {
        Import-Module -Name $mod.Name -ErrorAction Stop
    }
    catch {
        Write-Host "Module '$($mod.Name)' is not installed or failed to load." -ForegroundColor Red
        Write-Host "Please install it with:" -ForegroundColor Red
        Write-Host "    $($mod.InstallHint)" -ForegroundColor Yellow
        Pause
        exit 1
    }
}

$ProgressStatus = "Connecting to Microsoft Graph..."
UpdateProgress
$ProgressTracker++

# Connect to Graph using Az.Accounts + AccessToken (avoid ClientCertificateCredential path)
try {
    if ($UseCertificateFile) {
        # Cross-platform (macOS/Linux/Windows): load the certificate from a .pfx file.
        # The Windows-only "cert:" PSDrive does not exist on macOS/Linux.
        if (-not (Test-Path -LiteralPath $CertificatePath)) {
            throw "Certificate file not found: $CertificatePath"
        }
        if ($CertificatePassword) {
            $Certificate = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($CertificatePath, $CertificatePassword)
        }
        else {
            $Certificate = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($CertificatePath)
        }

        # Auth as service principal using the certificate file
        $azSplat = @{
            ServicePrincipal = $true
            Tenant           = $TenantId
            ApplicationId    = $ClientId
            CertificatePath  = $CertificatePath
            ErrorAction      = 'Stop'
        }
        if ($CertificatePassword) { $azSplat.CertificatePassword = $CertificatePassword }
        Connect-AzAccount @azSplat | Out-Null
    }
    else {
        # Guard: a valid thumbprint is 40 hex characters. If the value looks like a file
        # path (or an existing file), the user almost certainly meant -CertificatePath.
        if ($certificateThumbprint -notmatch '^[0-9A-Fa-f]{40}$') {
            $looksLikePath = ($certificateThumbprint -match '[\\/]') -or
                             ($certificateThumbprint -match '\.pfx$') -or
                             (Test-Path -LiteralPath $certificateThumbprint -ErrorAction SilentlyContinue)
            if ($looksLikePath) {
                throw "The value passed to -certificateThumbprint looks like a file path, not a 40-character thumbprint. On macOS/Linux use the certificate-file parameter instead, e.g.:`n    ./Perform-TenantAssessment.ps1 -ClientId <id> -TenantId <id> -CertificatePath '$certificateThumbprint' -CertificatePassword (Read-Host 'PFX password' -AsSecureString)"
            }
            throw "'-certificateThumbprint' does not look like a valid 40-character certificate thumbprint: '$certificateThumbprint'"
        }

        # Windows: look the certificate up by thumbprint in the current-user store
        if (-not (Test-Path -Path 'cert:\')) {
            throw "The Windows certificate store (cert:\) is not available on this platform. Use -CertificatePath with a .pfx file instead."
        }
        $CertStorePath = "cert:\CurrentUser\My\$CertificateThumbprint"
        $Certificate   = Get-Item $CertStorePath -ErrorAction Stop

        # Auth as service principal with cert
        Connect-AzAccount -ServicePrincipal `
                          -Tenant $TenantId `
                          -ApplicationId $ClientId `
                          -CertificateThumbprint $certificateThumbprint `
                          -ErrorAction Stop | Out-Null
    }

    # Get Graph token
    $tokenObject = Get-AzAccessToken -ResourceUrl "https://graph.microsoft.com/" -ErrorAction Stop

    # Az.Accounts 5.x returns .Token as a SecureString by default; older versions
    # return a plaintext string. Handle both so the plaintext token used for REST
    # calls is always the real token (a [string] cast on a SecureString yields the
    # literal "System.Security.SecureString", which would break every REST call).
    if ($tokenObject.Token -is [System.Security.SecureString]) {
        $secureToken           = $tokenObject.Token
        $GraphAccessTokenPlain = [System.Net.NetworkCredential]::new('', $secureToken).Password
    }
    else {
        $GraphAccessTokenPlain = [string]$tokenObject.Token
        $secureToken           = ConvertTo-SecureString -String $GraphAccessTokenPlain -AsPlainText -Force
    }

    # Feed token into Graph – bypasses ClientCertificateCredential/MSAL logging issue
    Connect-MgGraph -AccessToken $secureToken -NoWelcome -ErrorAction Stop
}
catch {
    Write-Host "Unable to connect to Microsoft Graph." -ForegroundColor Red

    if ($_.Exception.Message -like "*BaseAbstractApplicationBuilder`1.WithLogging*") {
        Write-Host @"
This looks like the known MSAL assembly clash between Microsoft.Graph and other MSAL-based modules.

Workarounds:
  - Run this script in a fresh PowerShell session (no pre-loaded EXO/Az/MSAL.PS), OR
  - Run in Windows PowerShell 5.1, OR
  - Adjust module versions (e.g. older EXO or Graph) if needed.

The script now uses token-based Graph auth via Az.Accounts, so if this still fails,
something else in the session may be injecting an incompatible MSAL assembly.
"@ -ForegroundColor Yellow
    }
    else {
        Write-Host "Raw error: $($_.Exception.Message)" -ForegroundColor Yellow
    }

    exit 1
}

$ProgressStatus = "Preparing environment..."
UpdateProgress
$ProgressTracker++

##Report File Name
$timestamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$Filename  = "TenantAssessment-$timestamp.xlsx"

##File Location
$FilePath = ".\TenantAssessment"
try {
    if (-not (Test-Path -Path $FilePath)) {
        New-Item -Path $FilePath -ItemType Directory | Out-Null
    }
}
catch {
    Write-Host "Could not create folder at $FilePath - check you have appropriate permissions" -ForegroundColor Red
    exit
}

##Check if cover page is present
$TemplatePath    = "TenantAssessment-Template.xlsx"
$TemplatePresent = Test-Path $TemplatePath

$ProgressStatus = "Getting users..."
UpdateProgress
$ProgressTracker++

##List All Tenant Users
$users = Get-MgUser -All -Property id, userprincipalname, mail, displayname, givenname, surname, licenseAssignmentStates, proxyaddresses, usagelocation, usertype, accountenabled, onPremisesSyncEnabled

$ProgressStatus = "Getting groups..."
UpdateProgress
$ProgressTracker++

##List all Tenant Groups
$Groups = Get-MgGroup -All

$ProgressStatus = "Getting Teams..."
UpdateProgress
$ProgressTracker++

##Get Teams details
$TeamGroups = $Groups | Where-Object { ($_.grouptypes -Contains "unified") -and ($_.additionalproperties.resourceProvisioningOptions -contains "Team") }

$i = 1

foreach ($teamgroup in $TeamGroups) {

    $ProgressStatus = "Processing Team $i of $($Teamgroups.count)..."
    UpdateProgress
    $i++

    [array]$Teamchannels          = Get-MgTeamChannel -TeamId $Teamgroup.Id
    [array]$standardchannels       = $Teamchannels | Where-Object { $_.membershipType -eq "standard" }
    [array]$privatechannels        = $Teamchannels | Where-Object { $_.membershipType -eq "private" }
    [array]$outgoingsharedchannels = $Teamchannels | Where-Object { ($_.membershipType -eq "shared") -and (($_.WebUrl)  -like "*$($teamgroup.id)*") }
    [array]$incomingsharedchannels = $Teamchannels | Where-Object { ($_.membershipType -eq "shared") -and ($_.WebURL -notlike "*$($teamgroup.id)*") }

    $teamgroup | Add-Member -MemberType NoteProperty -Name "StandardChannels"       -Value $standardchannels.id.count       -Force
    $teamgroup | Add-Member -MemberType NoteProperty -Name "PrivateChannels"        -Value $privatechannels.id.count        -Force
    $teamgroup | Add-Member -MemberType NoteProperty -Name "SharedChannels"         -Value $outgoingsharedchannels.id.count -Force
    $teamgroup | Add-Member -MemberType NoteProperty -Name "IncomingSharedChannels" -Value $incomingsharedchannels.id.count -Force

    $privatechannelSize = 0
    foreach ($Privatechannel in $privatechannels) {
        $PrivateChannelObject = $null
        try {
            $PrivatechannelObject = Get-MgTeamChannelFileFolder -TeamId $teamgroup.id -ChannelId $Privatechannel.id
            $Privatechannelsize  += $PrivateChannelObject.size
        }
        catch {
            $Privatechannelsize  += 0
        }
    }

    $sharedchannelSize = 0
    foreach ($sharedchannel in $outgoingsharedchannels) {
        $sharedChannelObject = $null
        try {
            $SharedChannelObject = Get-MgTeamChannelFileFolder -TeamId $teamgroup.id -ChannelId $sharedChannel.id
            $Sharedchannelsize  += $SharedChannelObject.size
        }
        catch {
            $Sharedchannelsize  += 0
        }
    }

    $teamgroup | Add-Member -MemberType NoteProperty -Name "PrivateChannelsSize" -Value $privatechannelSize -Force
    $teamgroup | Add-Member -MemberType NoteProperty -Name "SharedChannelsSize"  -Value $sharedchannelSize  -Force

    $TeamDetails = $null
    try {
        [array]$TeamDetails = Get-MgGroupDrive -GroupId $teamgroup.id -ErrorAction Stop
        $teamgroup | Add-Member -MemberType NoteProperty -Name "DocumentLibraries" -Value $TeamDetails.count                          -Force
        $teamgroup | Add-Member -MemberType NoteProperty -Name "DataSize"          -Value ($TeamDetails.quota.used | Measure-Object -Sum).Sum -Force
        ##NOTE: Change for Non-English Tenants
        $teamgroup | Add-Member -MemberType NoteProperty -Name "URL"               -Value $TeamDetails[0].webUrl.Replace("/Shared%20Documents", "") -Force
    }
    catch {
        # Optionally log error
    }
}

$ProgressStatus = "Getting licenses..."
UpdateProgress
$ProgressTracker++

##Get All License SKUs
[array]$SKUs = Get-MgSubscribedSku -All

$ProgressStatus = "Getting organization details..."
UpdateProgress
$ProgressTracker++

##Get Org Details
[array]$OrgDetails = Get-MgOrganization -All

$ProgressStatus = "Getting apps..."
UpdateProgress
$ProgressTracker++

##List All Azure AD Service Principals
[array]$AADApps = Get-MgServicePrincipal -All

foreach ($user in $users) {
    $user | Add-Member -MemberType NoteProperty -Name "License SKUs"              -Value ($user.licenseAssignmentStates.skuid           -join ";") -Force
    $user | Add-Member -MemberType NoteProperty -Name "Group License Assignments" -Value ($user.licenseAssignmentStates.assignedByGroup -join ";") -Force
    $user | Add-Member -MemberType NoteProperty -Name "Disabled Plan IDs"         -Value ($user.licenseAssignmentStates.disabledplans   -join ";") -Force
}

##Translate License SKUs and groups — build lookup hashtables first for performance
$GroupIdToName   = @{}
foreach ($g in $Groups) { $GroupIdToName[$g.id] = $g.displayName }

$SkuIdToPartNum  = @{}
foreach ($s in $SKUs)   { $SkuIdToPartNum[$s.skuid] = $s.skuPartNumber }

$PlanIdToName    = @{}
foreach ($plan in ($SKUs.servicePlans)) {
    if (-not $PlanIdToName.ContainsKey($plan.servicePlanId)) {
        $PlanIdToName[$plan.servicePlanId] = $plan.servicePlanName
    }
}

foreach ($user in $users) {
    # Replace group IDs
    $gla = $user.'Group License Assignments'
    foreach ($kv in $GroupIdToName.GetEnumerator()) {
        $gla = $gla.Replace($kv.Key, $kv.Value)
    }
    $user.'Group License Assignments' = $gla

    # Replace SKU IDs
    $lsku = $user.'License SKUs'
    foreach ($kv in $SkuIdToPartNum.GetEnumerator()) {
        $lsku = $lsku.Replace($kv.Key, $kv.Value)
    }
    $user.'License SKUs' = $lsku

    # Replace plan IDs
    $dpid = $user.'Disabled Plan IDs'
    foreach ($kv in $PlanIdToName.GetEnumerator()) {
        $dpid = $dpid.Replace($kv.Key, $kv.Value)
    }
    $user.'Disabled Plan IDs' = $dpid
}

$ProgressStatus = "Getting Conditional Access policies..."
UpdateProgress
$ProgressTracker++

##Get Conditional Access Policies
[array]$ConditionalAccessPolicies = Get-MgIdentityConditionalAccessPolicy -All

##Get Directory Roles
[array]$DirectoryRoleTemplates = Get-MgDirectoryRoleTemplate

##Get Trusted Locations
[array]$NamedLocations = Get-MgIdentityConditionalAccessNamedLocation

##Tidy GUIDs to names
$ConditionalAccessPoliciesJSON = $ConditionalAccessPolicies | ConvertTo-Json -Depth 5
if ($ConditionalAccessPoliciesJSON -ne $null) {
    ##TidyUsers
    foreach ($User in $Users) {
        $ConditionalAccessPoliciesJSON = $ConditionalAccessPoliciesJSON.Replace($user.id, ("$($user.displayname) - $($user.userPrincipalName)"))
    }

    ##Tidy Groups
    foreach ($Group in $Groups) {
        $ConditionalAccessPoliciesJSON = $ConditionalAccessPoliciesJSON.Replace($group.id, ("$($group.displayname) - $($group.id)"))
    }

    ##Tidy Roles
    foreach ($DirectoryRoleTemplate in $DirectoryRoleTemplates) {
        $ConditionalAccessPoliciesJSON = $ConditionalAccessPoliciesJSON.Replace($DirectoryRoleTemplate.Id, $DirectoryRoleTemplate.displayname)
    }

    ##Tidy Apps
    foreach ($AADApp in $AADApps) {
        $ConditionalAccessPoliciesJSON = $ConditionalAccessPoliciesJSON.Replace($AADApp.appid, $AADApp.displayname)
        $ConditionalAccessPoliciesJSON = $ConditionalAccessPoliciesJSON.Replace($AADApp.id,   $AADApp.displayname)
    }

    ##Tidy Locations
    foreach ($NamedLocation in $NamedLocations) {
        $ConditionalAccessPoliciesJSON = $ConditionalAccessPoliciesJSON.Replace($NamedLocation.id, $NamedLocation.displayname)
    }

    $ConditionalAccessPolicies = $ConditionalAccessPoliciesJSON | ConvertFrom-Json

    $CAOutput   = [System.Collections.Generic.List[PSObject]]::new()
    $CAHeadings = @(
        "displayName",
        "createdDateTime",
        "modifiedDateTime",
        "state",
        "Conditions.users.includeusers",
        "Conditions.users.excludeusers",
        "Conditions.users.includegroups",
        "Conditions.users.excludegroups",
        "Conditions.users.includeroles",
        "Conditions.users.excluderoles",
        "Conditions.clientApplications.includeServicePrincipals",
        "Conditions.clientApplications.excludeServicePrincipals",
        "Conditions.applications.includeApplications",
        "Conditions.applications.excludeApplications",
        "Conditions.applications.includeUserActions",
        "Conditions.applications.includeAuthenticationContextClassReferences",
        "Conditions.userRiskLevels",
        "Conditions.signInRiskLevels",
        "Conditions.platforms.includePlatforms",
        "Conditions.platforms.excludePlatforms",
        "Conditions.locations.includLocations",
        "Conditions.locations.excludeLocations",
        "Conditions.clientAppTypes",
        "Conditions.devices.deviceFilter.mode",
        "Conditions.devices.deviceFilter.rule",
        "GrantControls.operator",
        "grantcontrols.builtInControls",
        "grantcontrols.customAuthenticationFactors",
        "grantcontrols.termsOfUse",
        "SessionControls.disableResilienceDefaults",
        "SessionControls.applicationEnforcedRestrictions",
        "SessionControls.persistentBrowser",
        "SessionControls.cloudAppSecurity",
        "SessionControls.signInFrequency"
    )

    foreach ($Heading in $CAHeadings) {
        $Row = New-Object psobject -Property @{
            PolicyName = $Heading
        }
    
        foreach ($CAPolicy in $ConditionalAccessPolicies) {
            $Nestingcheck = ($Heading.Split('.').Count)

            if ($Nestingcheck -eq 1) {
                $Row | Add-Member -MemberType NoteProperty -Name $CAPolicy.displayname -Value $CAPolicy.$Heading -Force
            }
            elseif ($Nestingcheck -eq 2) {
                $SplitHeading = $Heading.Split('.')
                $Row | Add-Member -MemberType NoteProperty -Name $CAPolicy.displayname -Value ($CAPolicy.($SplitHeading[0]).($SplitHeading[1]) -join ';') -Force
            }
            elseif ($Nestingcheck -eq 3) {
                $SplitHeading = $Heading.Split('.')
                $Row | Add-Member -MemberType NoteProperty -Name $CAPolicy.displayname -Value ($CAPolicy.($SplitHeading[0]).($SplitHeading[1]).($SplitHeading[2]) -join ';') -Force
            }
            elseif ($Nestingcheck -eq 4) {
                $SplitHeading = $Heading.Split('.')
                $Row | Add-Member -MemberType NoteProperty -Name $CAPolicy.displayname -Value ($CAPolicy.($SplitHeading[0]).($SplitHeading[1]).($SplitHeading[2]).($SplitHeading[3]) -join ';') -Force       
            }
        }

        $CAOutput.Add($Row)
    }
}

$ProgressStatus = "Getting OneDrive report..."
UpdateProgress
$ProgressTracker++

# Get OneDrive report via direct Graph REST
try {
    $reportUri   = "https://graph.microsoft.com/v1.0/reports/getOneDriveUsageAccountDetail(period='D30')"
    $csvContent  = Invoke-RestMethod -Headers @{ Authorization = "Bearer $GraphAccessTokenPlain" } -Uri $reportUri -Method Get
    $OneDrive    = $csvContent | ConvertFrom-Csv
}
catch {
    Write-Host "Failed to get OneDrive usage report: $($_.Exception.Message)" -ForegroundColor Yellow
    $OneDrive = @()
}

$ProgressStatus = "Getting SharePoint report..."
UpdateProgress
$ProgressTracker++

# Get SharePoint report via direct Graph REST
try {
    $reportUri   = "https://graph.microsoft.com/v1.0/reports/getSharePointSiteUsageDetail(period='D30')"
    $csvContent  = Invoke-RestMethod -Headers @{ Authorization = "Bearer $GraphAccessTokenPlain" } -Uri $reportUri -Method Get
    $SharePoint  = $csvContent | ConvertFrom-Csv
}
catch {
    Write-Host "Failed to get SharePoint site usage report: $($_.Exception.Message)" -ForegroundColor Yellow
    $SharePoint = @()
}

# Fallback: if usage report is unavailable/empty, enumerate sites directly
if (-not $SharePoint -or $SharePoint.Count -eq 0) {
    Write-Host "SharePoint usage report not available or empty, falling back to Get-MgSite -All..." -ForegroundColor Yellow
    $spSites = Get-MgSite -All | Where-Object { $_.WebUrl -ne $null }

    $SharePoint = foreach ($s in $spSites) {
        [pscustomobject]@{
            'Site ID'             = $s.Id
            'Site URL'            = $s.WebUrl
            'Owner Display Name'  = $null
            'Is Deleted'          = $null
            'Last Activity Date'  = $null
            'File Count'          = $null
            'Active File Count'   = $null
            'Page View Count'     = $null
            'Storage Used (Byte)' = $null
            'Root Web Template'   = $null
            'Owner Principal Name'= $null
            'TeamID'              = $null
        }
    }
}

$SharePoint | Add-Member -MemberType NoteProperty -Name "TeamID" -Value "" -Force

foreach ($Site in $Sharepoint) {
    ##NOTE: Change for Non-English Tenants
    $DriveLookup = (Get-MgSiteDrive -siteId $Site.'Site Id' -ErrorAction SilentlyContinue | Where-Object { $_.name -eq "Documents" }).weburl
    if ($DriveLookup) {
        ##NOTE: Change for Non-English Tenants
        $Site.'Site URL' = $DriveLookup.Replace('/Shared%20Documents', '')
    }
    $Site.TeamID = ($TeamGroups | Where-Object { $_.url -eq $site.'Site URL' }).id
}

$ProgressStatus = "Getting Mailbox Usage report..."
UpdateProgress
$ProgressTracker++

# Get Mailbox report via direct Graph REST
try {
    $reportUri          = "https://graph.microsoft.com/v1.0/reports/getMailboxUsageDetail(period='D30')"
    $csvContent         = Invoke-RestMethod -Headers @{ Authorization = "Bearer $GraphAccessTokenPlain" } -Uri $reportUri -Method Get
    $MailboxStatsReport = $csvContent | ConvertFrom-Csv
}
catch {
    Write-Host "Failed to get Mailbox usage report: $($_.Exception.Message)" -ForegroundColor Yellow
    $MailboxStatsReport = @()
}

$ProgressStatus = "Getting M365 Apps usage report..."
UpdateProgress

# Get M365 Apps usage report via direct Graph REST
try {
    $reportUri     = "https://graph.microsoft.com/v1.0/reports/getOffice365ServicesUserCounts(period='D30')"
    $csvContent    = Invoke-RestMethod -Headers @{ Authorization = "Bearer $GraphAccessTokenPlain" } -Uri $reportUri -Method Get
    $M365AppsUsage = $csvContent | ConvertFrom-Csv
}
catch {
    Write-Host "Failed to get Office 365 services user counts report: $($_.Exception.Message)" -ForegroundColor Yellow
    $M365AppsUsage = @()
}

##Process Group Membership
if ($IncludeGroupMembership) {
    $ProgressStatus = "Enumerating Group Membership - This may take some time..."
    UpdateProgress
    $GroupMembersObject = [System.Collections.Generic.List[PSCustomObject]]::new()
    $i = 1
    foreach ($group in $groups) {
        $ProgressStatus = "Enumerating Group Membership - This may take some time... Processing Group $i of $($Groups.count)"
        UpdateProgress
        $i++
        $Members = Get-MgGroupMember -GroupId $group.id -All
        foreach ($member in $members) {

            $MemberEntry = [PSCustomObject]@{
                GroupID                 = $group.id
                GroupName               = $group.displayname
                MemberID                = $member.id
                MemberName              = $member.AdditionalProperties["displayName"]
                MemberUserPrincipalName = $member.AdditionalProperties["userPrincipalName"]
                MemberType              = "Member"
                MemberObjectType        = $member.AdditionalProperties["@odata.type"].Replace('#microsoft.graph.', '')
            }

            $GroupMembersObject.Add($MemberEntry)
        }

        $Owners = Get-MgGroupOwner -GroupId $group.id -All
        foreach ($member in $Owners) {

            $MemberEntry = [PSCustomObject]@{
                GroupID                 = $group.id
                GroupName               = $group.displayname
                MemberID                = $member.id
                MemberName              = $member.AdditionalProperties["displayName"]
                MemberUserPrincipalName = $member.AdditionalProperties["userPrincipalName"]
                MemberType              = "Owner"
                MemberObjectType        = $member.AdditionalProperties["@odata.type"].Replace('#microsoft.graph.', '')
            }

            $GroupMembersObject.Add($MemberEntry)
        }
    }

    $ProgressTracker++
}

if ($IncludeDocumentLibraries -or $IncludeLists) {
    $ProgressStatus = "Getting SharePoint sites for library/list enumeration..."
    UpdateProgress
    $FilteredSites = Get-MgSite -All | Where-Object {
        $_.weburl -notlike "*sites/appcatalog*"    -and
        $_.weburl -notlike "*sites/recordscenter*" -and
        $_.weburl -notlike "*sites/search*"        -and
        $_.weburl -notlike "*sites/CompliancePolicyCenter"
    }
}

if ($IncludeDocumentLibraries) {
    $ProgressStatus = "Enumerating Document Libraries - This may take some time..."
    UpdateProgress
    $LibraryOutput = [System.Collections.Generic.List[PSCustomObject]]::new()
    foreach ($site in $FilteredSites) {
        ##NOTE: Change for Non-English Tenants
        [array]$Drives = Get-MgSiteDrive -SiteId $site.id | Where-Object { $_.Name -eq "Documents" }
        foreach ($drive in $drives) {
            $LibraryOutput.Add([PSCustomObject]@{
                LibraryID    = $Drive.id
                LibraryName  = $Drive.Name
                LibraryURL   = $Drive.WebUrl
                LibraryUsage = $Drive.quota.used
                SiteID       = $Site.id
                SiteName     = $Site.DisplayName
                SiteURL      = $Site.WebURL
            })
        }
    }
    $ProgressTracker++
}

if ($IncludeLists) {
    $ProgressStatus = "Enumerating Lists - This may take some time..."
    UpdateProgress
    $ListOutput = [System.Collections.Generic.List[PSCustomObject]]::new()
    foreach ($site in $FilteredSites) {
        [array]$Lists = Get-MgSiteList -SiteId $site.id | Where-Object { $_.List.template -ne "documentLibrary" }
        foreach ($list in $lists) {
            $ListOutput.Add([PSCustomObject]@{
                ListID   = $list.id
                ListName = $List.DisplayName
                ListURL  = $List.webUrl
                SiteID   = $Site.id
                SiteName = $Site.DisplayName
                SiteURL  = $Site.WebURL
            })
        }
    }
    $ProgressTracker++
}

if ($IncludePlans) {
    $ProgressStatus = "Enumerating Planner Plans - This may take some time..."
    UpdateProgress
    $unifiedGroups = $Groups | Where-Object { $_.grouptypes -Contains "unified" }
    $PlanOutput    = [System.Collections.Generic.List[PSCustomObject]]::new()
    $PlanNumber    = 1
    foreach ($unifiedgroup in $unifiedGroups) {
        $ProgressStatus = "Enumerating Planner Plans for Group $PlanNumber of $($unifiedgroups.count) -  $($unifiedgroup.displayname)..."
        UpdateProgress
        $PlanNumber++
        [array]$Plans = Get-MgGroupPlannerPlan -GroupId $unifiedgroup.id
        foreach ($plan in $plans) {
            $PlanOutput.Add([PSCustomObject]@{
                PlanID    = $plan.id
                PlanName  = $plan.title
                GroupID   = $unifiedgroup.id
                GroupName = $unifiedgroup.displayName
            })
        }
    }
    $ProgressTracker++
}

##Tidy up Proxyaddresses
foreach ($user in $users) {
    $user | Add-member -MemberType NoteProperty -Name "Email Addresses" -Value ($user.proxyaddresses -join ';') -Force
}
foreach ($group in $groups) {
    $group | Add-member -MemberType NoteProperty -Name "Email Addresses" -Value ($group.proxyaddresses -join ';') -Force
}

###################EXCHANGE ONLINE############################

$ProgressStatus = "Connecting to Exchange Online..."
UpdateProgress
$ProgressTracker++

try {
    Connect-ExchangeOnline -Certificate $Certificate -AppID $clientid -Organization ($orgdetails.verifieddomains | Where-Object { $_.isinitial -eq "true" }).name -ShowBanner:$false
}
catch {
    Write-Host "Error connecting to Exchange Online...Exiting..." -ForegroundColor Red
    Write-Host $_.Exception.Message -ForegroundColor Red
    Pause
    Exit
}

$ProgressStatus = "Getting shared and room mailboxes..."
UpdateProgress
$ProgressTracker++

[array]$RoomMailboxes      = Get-EXOMailbox -RecipientTypeDetails RoomMailbox      -ResultSize unlimited
[array]$EquipmentMailboxes = Get-EXOMailbox -RecipientTypeDetails EquipmentMailbox -ResultSize unlimited
[array]$SharedMailboxes    = Get-EXOMailbox -RecipientTypeDetails SharedMailbox    -ResultSize Unlimited

$ProgressStatus = "Getting room mailbox statistics..."
UpdateProgress
$ProgressTracker++

$i = 1
foreach ($room in $RoomMailboxes) {
    $ProgressStatus = "Getting room mailbox statistics $i of $($RoomMailboxes.count)..."
    $i++
    UpdateProgress

    $RoomStats = Get-EXOMailboxStatistics $room.primarysmtpaddress
    $room | Add-Member -MemberType NoteProperty -Name MailboxSize -Value $RoomStats.TotalItemSize -Force
    $room | Add-Member -MemberType NoteProperty -Name ItemCount   -Value $RoomStats.ItemCount     -Force

    $room.EmailAddresses = $room.EmailAddresses -join ';'
}

$ProgressStatus = "Getting Equipment mailbox statistics..."
UpdateProgress
$ProgressTracker++

$i = 1
foreach ($equipment in $EquipmentMailboxes) {
    $ProgressStatus = "Getting Equipment mailbox statistics $i of $($EquipmentMailboxes.count)..."
    $i++
    UpdateProgress

    $EquipmentStats = Get-EXOMailboxStatistics $equipment.primarysmtpaddress
    $equipment | Add-Member -MemberType NoteProperty -Name MailboxSize -Value $EquipmentStats.TotalItemSize -Force
    $equipment | Add-Member -MemberType NoteProperty -Name ItemCount   -Value $EquipmentStats.ItemCount     -Force

    $equipment.EmailAddresses = $equipment.EmailAddresses -join ';'
}

$ProgressStatus = "Getting shared mailbox statistics..."
UpdateProgress
$ProgressTracker++

$i = 1
foreach ($SharedMailbox in $SharedMailboxes) {
    $ProgressStatus = "Getting shared mailbox statistics $i of $($SharedMailboxes.count)..."
    $i++
    UpdateProgress

    $SharedStats = Get-EXOMailboxStatistics $SharedMailbox.primarysmtpaddress
    $SharedMailbox | Add-Member -MemberType NoteProperty -Name MailboxSize -Value $SharedStats.TotalItemSize -Force
    $SharedMailbox | Add-Member -MemberType NoteProperty -Name ItemCount   -Value $SharedStats.ItemCount     -Force
    
    $SharedMailbox.EmailAddresses = $SharedMailbox.EmailAddresses -join ';'
}

$ProgressStatus = "Getting user mailbox statistics..."
UpdateProgress
$ProgressTracker++

##Collect Mailbox statistics
$MailboxStats = [System.Collections.Generic.List[PSCustomObject]]::new()
foreach ($user in ($users | Where-Object { ($null -ne $_.mail) -and ($_.userType -eq "Member") })) {
    $stats = $MailboxStatsReport | Where-Object { $_.'User Principal Name' -eq $user.userprincipalname }
    if ($stats) {
        $stats | Add-Member -MemberType NoteProperty -Name ObjectID           -Value $user.id   -Force
        $stats | Add-Member -MemberType NoteProperty -Name Primarysmtpaddress -Value $user.mail -Force
        $MailboxStats.Add($stats)
    }
}

$ProgressStatus = "Getting archive mailbox statistics..."
UpdateProgress
$ProgressTracker++

$i = 0

##Collect Archive Statistics
$ArchiveStats      = [System.Collections.Generic.List[PSCustomObject]]::new()
[array]$ArchiveMailboxes = Get-EXOMailbox -Archive -ResultSize unlimited
foreach ($archive in $ArchiveMailboxes) {
    $ProgressStatus = "Getting archive mailbox statistics $i of $($ArchiveMailboxes.count)..."
    $i++
    UpdateProgress
    $stats = Get-EXOMailboxStatistics $archive.PrimarySmtpAddress -Archive
    $stats | Add-Member -MemberType NoteProperty -Name ObjectID           -Value $archive.ExternalDirectoryObjectId -Force
    $stats | Add-Member -MemberType NoteProperty -Name Primarysmtpaddress -Value $archive.primarysmtpaddress       -Force
    $ArchiveStats.Add($stats)
}

$ProgressStatus = "Getting mail contacts..."
UpdateProgress
$ProgressTracker++

##Collect Mail Contacts
$MailContacts = Get-MailContact -ResultSize unlimited | Select-Object displayname, alias, externalemailaddress, emailaddresses, HiddenFromAddressListsEnabled
foreach ($mailcontact in $MailContacts) {
    $mailcontact.emailaddresses = $mailcontact.emailaddresses -join ';'
}

$ProgressStatus = "Getting transport rules..."
UpdateProgress
$ProgressTracker++

##Collect transport rules
[array]$RulesOutput = Get-TransportRule -ResultSize unlimited | Select-Object name, state, mode, priority, description, comments

#######Optional Items - EXO#######

##Process Mailbox Permissions
if ($IncludeMailboxPermissions) {
    $ProgressStatus = "Fetching Mailbox Permissions - This may take some time..."
    UpdateProgress
    $PermissionOutput   = [System.Collections.Generic.List[PSCustomObject]]::new()
    $MailboxList        = Get-EXOMailbox -ResultSize unlimited
    $PermissionProgress = 1
    foreach ($mailbox in $MailboxList) {
        $ProgressStatus = "Fetching Mailbox Permissions for mailbox $PermissionProgress of $($Mailboxlist.count) - This may take some time..."
        UpdateProgress

        [array]$Permissions = Get-EXOMailboxPermission -UserPrincipalName $mailbox.UserPrincipalName | Where-Object { $_.User -ne "NT AUTHORITY\SELF" }

        foreach ($permission in $Permissions) {
            $PermissionObject = [PSCustomObject]@{
                ExternalDirectoryObjectId = $mailbox.ExternalDirectoryObjectId
                UserPrincipalName         = $Mailbox.UserPrincipalName
                Displayname               = $mailbox.DisplayName
                PrimarySmtpAddress        = $mailbox.PrimarySmtpAddress
                AccessRight               = $permission.accessRights -join ';'
                GrantedTo                 = $Permission.user
            }

            $PermissionOutput.Add($PermissionObject)
        }

        [array]$RecipientPermissions = Get-EXORecipientPermission $mailbox.UserPrincipalName | Where-Object { $_.Trustee -ne "NT AUTHORITY\SELF" }

        foreach ($permission in $RecipientPermissions) {
            $PermissionObject = [PSCustomObject]@{
                ExternalDirectoryObjectId = $mailbox.ExternalDirectoryObjectId
                UserPrincipalName         = $Mailbox.UserPrincipalName
                Displayname               = $mailbox.DisplayName
                PrimarySmtpAddress        = $mailbox.PrimarySmtpAddress
                AccessRight               = $permission.accessRights -join ';'
                GrantedTo                 = $Permission.trustee
            }

            $PermissionOutput.Add($PermissionObject)
        }
    }
    $ProgressTracker++
}

#######Report Export#######

$ProgressStatus = "Getting mail connectors..."
UpdateProgress
$ProgressTracker++

##Collect Mailflow Connectors

$InboundConnectors = Get-InboundConnector | Select-Object enabled, name, connectortype, connectorsource, SenderIPAddresses, SenderDomains, RequireTLS, RestrictDomainsToIPAddresses, RestrictDomainsToCertificate, CloudServicesMailEnabled, TreatMessagesAsInternal, TlsSenderCertificateName, EFTestMode, Comment 
foreach ($inboundconnector in $InboundConnectors) {
    $inboundconnector.senderipaddresses = $inboundconnector.senderipaddresses -join ';'
    $inboundconnector.senderdomains     = $inboundconnector.senderdomains     -join ';'
}
$OutboundConnectors = Get-OutboundConnector -IncludeTestModeConnectors:$true | Select-Object enabled, name, connectortype, connectorsource, TLSSettings, RecipientDomains, UseMXRecord, SmartHosts, Comment
foreach ($OutboundConnector in $OutboundConnectors) {
    $OutboundConnector.RecipientDomains = $OutboundConnector.RecipientDomains -join ';'
    $OutboundConnector.SmartHosts       = $OutboundConnector.SmartHosts       -join ';'
}

$ProgressStatus = "Getting MX records..."
UpdateProgress
$ProgressTracker++

##MX Record Check
$MXRecordsObject = [System.Collections.Generic.List[Object]]::new()
foreach ($domain in $orgdetails.verifieddomains) {
    try {
        $mxResult = Get-MxRecordsCompat -DomainName $domain.name
        if ($mxResult) {
            $MXRecordsObject.AddRange([Object[]]$mxResult)
        }
    }
    catch {
        Write-Host "Error obtaining MX Record for $($domain.name)"
    }
}

$ProgressStatus = "Updating references..."
UpdateProgress
$ProgressTracker++

##Update users tab with Values
$users | Add-Member -MemberType NoteProperty -Name MailboxSizeGB     -Value "" -Force
$users | Add-Member -MemberType NoteProperty -Name MailboxItemCount  -Value "" -Force
$users | Add-Member -MemberType NoteProperty -Name OneDriveSizeGB    -Value "" -Force
$users | Add-Member -MemberType NoteProperty -Name OneDriveFileCount -Value "" -Force
$users | Add-Member -MemberType NoteProperty -Name ArchiveSizeGB     -Value "" -Force
$users | Add-Member -MemberType NoteProperty -Name Mailboxtype       -Value "" -Force
$users | Add-Member -MemberType NoteProperty -Name ArchiveItemCount  -Value "" -Force

foreach ($user in ($users | Where-Object { $_.usertype -ne "Guest" })) {
    ##Set Mailbox Type
    if     ($roommailboxes.ExternalDirectoryObjectId      -contains $user.id) { $user.Mailboxtype = "Room" }
    elseif ($EquipmentMailboxes.ExternalDirectoryObjectId -contains $user.id) { $user.Mailboxtype = "Equipment" }
    elseif ($sharedmailboxes.ExternalDirectoryObjectId    -contains $user.id) { $user.Mailboxtype = "Shared" }
    else                                                                      { $user.Mailboxtype = "User" }

    ##Set Mailbox Size and count (User mailbox stats — sourced from Graph usage report)
    $thisMbx = $MailboxStats | Where-Object { $_.objectID -eq $user.id }
    if ($thisMbx) {
        $user.MailboxSizeGB    = [math]::Round((([double]$thisMbx.'Storage Used (Byte)' / 1GB)), 2)
        $user.MailboxItemCount = $thisMbx.'item count'
    }

    ##Set Shared Mailbox size and count
    $thisShared = $SharedMailboxes | Where-Object { $_.ExternalDirectoryObjectId -eq $user.id }
    if ($thisShared -and $thisShared.MailboxSize -and $thisShared.MailboxSize.Value -gt 0) {
        $user.MailboxSizeGB    = [math]::Round(($thisShared.MailboxSize.Value / 1GB), 2)
        $user.MailboxItemCount = $thisShared.ItemCount
    }

    ##Set Equipment Mailbox size and count
    $thisEquip = $EquipmentMailboxes | Where-Object { $_.ExternalDirectoryObjectId -eq $user.id }
    if ($thisEquip -and $thisEquip.MailboxSize -and $thisEquip.MailboxSize.Value -gt 0) {
        $user.MailboxSizeGB    = [math]::Round(($thisEquip.MailboxSize.Value / 1GB), 2)
        $user.MailboxItemCount = $thisEquip.ItemCount
    }

    ##Set Room Mailbox size and count
    $thisRoom = $roommailboxes | Where-Object { $_.ExternalDirectoryObjectId -eq $user.id }
    if ($thisRoom -and $thisRoom.MailboxSize -and $thisRoom.MailboxSize.Value -gt 0) {
        $user.MailboxSizeGB    = [math]::Round(($thisRoom.MailboxSize.Value / 1GB), 2)
        $user.MailboxItemCount = $thisRoom.ItemCount
    }

    ##Set archive size and count
    $thisArchive = $ArchiveStats | Where-Object { $_.objectID -eq $user.id }
    if ($thisArchive -and $thisArchive.TotalItemSize -and $thisArchive.TotalItemSize.Value -gt 0) {
        $user.ArchiveSizeGB    = [math]::Round(($thisArchive.TotalItemSize.Value / 1GB), 2)
        $user.ArchiveItemCount = $thisArchive.ItemCount
    }

    ##Set OneDrive Size and count
    $thisOD = $OneDrive | Where-Object { $_.'Owner Principal Name' -eq $user.UserPrincipalName }
    if ($thisOD -and $thisOD.'Storage Used (Byte)') {
        $user.OneDriveSizeGB    = [math]::Round((($thisOD.'Storage Used (Byte)' / 1024 / 1024 / 1024)), 2)
        $user.OneDriveFileCount = $thisOD.'file count'
    }
}

$ProgressStatus = "Exporting report..."
UpdateProgress
$ProgressTracker++

try {
    if ($TemplatePresent) {
        ##Add cover sheet
        Copy-ExcelWorksheet -SourceObject TenantAssessment-Template.xlsx -SourceWorksheet "High-Level" -DestinationWorkbook "$FilePath\$Filename" -DestinationWorksheet "High-Level"
    }

    $users      | Add-Member -MemberType NoteProperty -Name "Migrate" -Value "TRUE" -Force
    $SharePoint | Add-Member -MemberType NoteProperty -Name "Migrate" -Value "TRUE" -Force
    $TeamGroups | Add-Member -MemberType NoteProperty -Name "Migrate" -Value "TRUE" -Force
    $Groups     | Add-Member -MemberType NoteProperty -Name "Migrate" -Value "TRUE" -Force

    ##Export Data File##
    ##Export User Accounts tab
    $users | Where-Object { ($_.usertype -ne "Guest") -and ($_.mailboxtype -eq "User") } |
        Select-Object Migrate, id, accountenabled, userPrincipalName, mail, targetobjectID, targetUPN, TargetMail, displayName, MailboxItemCount, MailboxSizeGB, OneDriveSizeGB, OneDriveFileCount, MailboxType, ArchiveSizeGB, ArchiveItemCount, givenName, surname, 'Email addresses', 'License SKUs', 'Group License Assignments', 'Disabled Plan IDs', usagelocation, usertype, onPremisesSyncEnabled  |
        Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "User Accounts" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow 

    ##Export Shared Mailboxes tab
    $users | Where-Object { ($_.usertype -ne "Guest") -and ($_.mailboxtype -eq "shared") } |
        Select-Object Migrate, id, accountenabled, userPrincipalName, mail, targetobjectID, targetUPN, TargetMail, displayName, MailboxItemCount, MailboxSizeGB, MailboxType, ArchiveSizeGB, ArchiveItemCount, givenName, surname, 'Email Addresses', 'License SKUs', 'Group License Assignments', 'Disabled Plan IDs', usagelocation, usertype, onPremisesSyncEnabled  |
        Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "Shared Mailboxes" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow 

    ##Export Resource Accounts tab
    $users | Where-Object { ($_.usertype -ne "Guest") -and (($_.mailboxtype -eq "Room") -or ($_.mailboxtype -eq "Equipment")) } |
        Select-Object Migrate, id, accountenabled, userPrincipalName, mail, targetobjectID, targetUPN, TargetMail, displayName, MailboxItemCount, MailboxSizeGB, MailboxType, ArchiveSizeGB, ArchiveItemCount, givenName, surname, 'Email Addresses', 'License SKUs', 'Group License Assignments', 'Disabled Plan IDs', usagelocation, usertype, onPremisesSyncEnabled  |
        Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "Resource Accounts" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow 

    ##Export SharePoint Tab
    $SharePoint | Where-Object { ($_.teamid -eq $null) -and ($_.'Root Web Template' -ne "Team Channel") } |
        Select-Object Migrate, 'Site ID', 'Site URL', 'Owner Display Name', 'Is Deleted', 'Last Activity Date', 'File Count', 'Active File Count', 'Page View Count', 'Storage Used (Byte)', 'Root Web Template', 'Owner Principal Name' |
        Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "SharePoint Sites" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow

    ##Export Teams Tab
    $TeamGroups |
        Select-Object Migrate, id, displayname, standardchannels, privatechannels, SharedChannels, Datasize, PrivateChannelsSize, SharedChannelsSize, IncomingSharedChannels, mail, URL, description, createdDateTime, mailEnabled, securityenabled, mailNickname, 'Email Addresses', visibility |
        Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "Teams"  -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow

    ##Export Unified Groups tab
    $Groups | Where-Object { ($_.grouptypes -Contains "unified") -and ($_.resourceProvisioningOptions -notcontains "Team") } |
        Select-Object Migrate, id, displayname, mail, description, createdDateTime, mailEnabled, securityenabled, mailNickname, 'Email Addresses', visibility, membershipRule |
        Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "Unified Groups"  -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow

    ##Export Standard Groups tab
    $Groups | Where-Object { $_.grouptypes -notContains "unified" } |
        Select-Object Migrate, id, displayname, mail, description, createdDateTime, mailEnabled, securityenabled, mailNickname, 'Email Addresses', visibility, membershipRule |
        Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "Standard Groups"  -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow

    ##Export Guest Accounts tab
    $users | Where-Object { $_.usertype -eq "Guest" } |
        Select-Object id, accountenabled, userPrincipalName, mail, displayName, givenName, surname, 'Email Addresses', 'License SKUs', 'Group License Assignments', 'Disabled Plan IDs', usertype |
        Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "Guest Accounts" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow 

    ##Export AAD Apps Tab
    $AADApps | Where-Object { $_.publishername -notlike "Microsoft*" } |
        Select-Object createddatetime, displayname, publisherName, signinaudience |
        Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "AAD Apps" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow

    ##Export Conditional Access Tab
    $CAOutput | Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "Conditional Access" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow

    ##Export M365 Apps Usage
    $M365AppsUsage | Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "M365 Apps Usage" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow

    ##Export Mail Contacts tab
    $MailContacts | Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "MailContacts" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow

    ##Export MX Records tab
    $MXRecordsObject | Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "MX Records"  -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow

    ##Export Verified Domains tab
    $orgdetails.verifieddomains | Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "Verified Domains"  -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow

    ##Export Transport Rules tab
    $RulesOutput | Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "Transport Rules" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow

    ##Export Receive Connectors Tab
    $InboundConnectors | Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "Receive Connectors" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow

    ##Export Send Connectors Tab
    $OutboundConnectors | Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "Send Connectors" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow

    ##Export OneDrive Tab
    $OneDrive | Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "OneDrive Sites" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow

    if ($IncludeMailboxPermissions) {
        ##Export Mailbox Permissions Tab
        $PermissionOutput | Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "Mailbox Permissions" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow
    }
    if ($IncludeGroupMembership) {
        ##Export Group Membership Tab
        $GroupMembersObject | Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "Group Membership" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow
    }
    if ($IncludeDocumentLibraries) {
        ##Export Document Libraries Tab
        $LibraryOutput | Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "Document Libraries" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow
    }
    if ($IncludeLists) {
        ##Export Lists Tab
        $ListOutput | Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "Lists" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow
    }
    if ($IncludePlans) {
        ##Export Planner Plans Tab
        $PlanOutput | Export-Excel -Path ("$FilePath\$Filename") -WorksheetName "Planner Plans" -AutoSize -AutoFilter -FreezeTopRow -BoldTopRow
    }
}
catch {
    Write-Host "Error exporting report, check permissions and make sure the file is not open! $_"
    Pause
}

$ProgressStatus = "Finalizing..."
UpdateProgress
$ProgressTracker++

# Clear the plaintext Graph token from memory and tear down sessions
$GraphAccessTokenPlain = $null
Remove-Variable -Name GraphAccessTokenPlain, secureToken, tokenObject -ErrorAction SilentlyContinue
try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch {}
try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue } catch {}

# === Runtime timer: record end time and print summary ===
$ScriptEndTime = Get-Date
$RunDuration   = $ScriptEndTime - $ScriptStartTime
$RunMinutes    = [math]::Round($RunDuration.TotalMinutes, 2)

Write-Host ""
Write-Host "Tenant Assessment completed." -ForegroundColor Green
Write-Host ("Runtime: {0:hh\:mm\:ss} (~{1} minutes)" -f $RunDuration, $RunMinutes) -ForegroundColor Green
Write-Host "Start: $ScriptStartTime" -ForegroundColor DarkGray
Write-Host "End  : $ScriptEndTime"   -ForegroundColor DarkGray
Write-Host "Output file: $FilePath\$Filename" -ForegroundColor Cyan

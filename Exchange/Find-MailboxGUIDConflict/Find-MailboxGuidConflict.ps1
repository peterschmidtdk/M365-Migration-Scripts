<#
    .SYNOPSIS
    Cross-tenant migration diagnostic: finds every recipient object stamped with a given
    ExchangeGuid, including soft-deleted and hold-retained inactive objects that are invisible
    to normal searches.

    .DESCRIPTION
    When migrating mailboxes between Microsoft 365 tenants, the Mailbox Replication Service (MRS)
    can fail with a "potential mailbox guid conflict" error when an ExchangeGuid is stamped on
    more than one recipient. The duplicate is frequently a soft-deleted MailUser or a hold-retained
    inactive mailbox that does not show up in the Exchange Admin Center or a basic Get-Mailbox.

    This script sweeps all recipient types in the currently connected tenant for a matching
    ExchangeGuid and reports every object it finds.

    Requires an active Exchange Online connection (Connect-ExchangeOnline) with the
    Exchange Administrator or Global Administrator role.

    .PARAMETER ConflictGuid
    Required - The ExchangeGuid from the migration error message.

    .PARAMETER ExportCsv
    Optional - Full path to export the results to a CSV file.

    .EXAMPLE
    .\Find-MailboxGuidConflict.ps1 -ConflictGuid 'c4beabc8-b4e6-44da-8196-e6c1dd431093'

    .EXAMPLE
    .\Find-MailboxGuidConflict.ps1 -ConflictGuid 'c4beabc8-b4e6-44da-8196-e6c1dd431093' -ExportCsv 'C:\Temp\GuidConflictResults.csv'

    .NOTES
    See the accompanying readme.md for the full cross-tenant workflow and remediation steps.
#>

[CmdletBinding()]
Param(
    [Parameter(Mandatory = $true)]
    [ValidateScript({
        $g = [guid]::Empty
        if ([guid]::TryParse($_, [ref]$g)) { $true }
        else { throw "'$_' is not a valid GUID. Copy the ExchangeGuid from the migration error message." }
    })]
    [string]$ConflictGuid,

    [Parameter(Mandatory = $false)]
    [string]$ExportCsv
)

$ErrorActionPreference = 'Stop'

# Normalise the GUID to canonical string form (lower-case, no braces) for reliable comparison
$TargetGuid = ([guid]$ConflictGuid).ToString()

# --- Verify Exchange Online connection -------------------------------------
try {
    $conn = Get-ConnectionInformation -ErrorAction Stop
}
catch {
    $conn = $null
}
if (-not $conn) {
    Write-Host "Not connected to Exchange Online. Connect first, e.g.:" -ForegroundColor Red
    Write-Host "    Connect-ExchangeOnline -UserPrincipalName admin@yourtenant.onmicrosoft.com" -ForegroundColor Yellow
    exit 1
}

# Best-effort tenant display name for the banner
$tenantName = try { (Get-OrganizationConfig -ErrorAction Stop).DisplayName } catch { $conn.TenantId }

# --- Banner ----------------------------------------------------------------
$rule = '-' * 60
Write-Host $rule
Write-Host "  Find-MailboxGuidConflict.ps1"
Write-Host "  Cross-Tenant Migration Diagnostic Tool"
Write-Host $rule
Write-Host "  Target GUID : $TargetGuid"
Write-Host "  Tenant      : $tenantName"
Write-Host $rule
Write-Host ""

$results = [System.Collections.Generic.List[PSCustomObject]]::new()

# Helper: run one check, print its status, and collect any matches.
#   $Query is a scriptblock returning the raw objects to inspect.
#   Throwing inside $Query (e.g. cmdlet not available) is reported as "Skipped".
function Invoke-GuidCheck {
    param(
        [string]      $Label,
        [string]      $ObjectType,
        [scriptblock] $Query
    )

    Write-Host ("  Checking {0}... " -f $Label) -NoNewline

    try {
        $objects = & $Query
    }
    catch {
        Write-Host "Skipped" -ForegroundColor DarkGray
        return
    }

    $matches = @($objects | Where-Object {
        $_.ExchangeGuid -and ($_.ExchangeGuid.ToString() -eq $TargetGuid)
    })

    if ($matches.Count -gt 0) {
        Write-Host "MATCH FOUND" -ForegroundColor Green
        foreach ($m in $matches) {
            $results.Add([PSCustomObject]@{
                ObjectType          = $ObjectType
                DisplayName         = $m.DisplayName
                PrimarySmtpAddress  = $m.PrimarySmtpAddress
                RecipientTypeDetails= $m.RecipientTypeDetails
                ExchangeGuid        = $m.ExchangeGuid
                Identity            = if ($m.DistinguishedName) { $m.DistinguishedName } else { $m.Identity }
            })
        }
    }
    else {
        Write-Host "No match" -ForegroundColor DarkGray
    }
}

# Server-side OPATH filter (fast) where the cmdlet supports ExchangeGuid filtering
$guidFilter = "ExchangeGuid -eq '$TargetGuid'"

# --- Checks (one per recipient type) ---------------------------------------
Invoke-GuidCheck -Label "Active Mailboxes" -ObjectType "Active Mailbox" -Query {
    Get-Mailbox -ResultSize Unlimited -Filter $guidFilter
}

Invoke-GuidCheck -Label "Soft-Deleted Mailboxes" -ObjectType "Soft-Deleted Mailbox" -Query {
    Get-Mailbox -SoftDeletedMailbox -ResultSize Unlimited -Filter $guidFilter
}

Invoke-GuidCheck -Label "Inactive Mailboxes" -ObjectType "Inactive Mailbox" -Query {
    Get-Mailbox -InactiveMailboxOnly -ResultSize Unlimited -Filter $guidFilter
}

Invoke-GuidCheck -Label "Active Mail Users" -ObjectType "Mail User" -Query {
    Get-MailUser -ResultSize Unlimited -Filter $guidFilter
}

Invoke-GuidCheck -Label "Soft-Deleted Mail Users" -ObjectType "Soft-Deleted Mail User" -Query {
    Get-MailUser -SoftDeletedMailUser -ResultSize Unlimited -Filter $guidFilter
}

Invoke-GuidCheck -Label "Mail Contacts" -ObjectType "Mail Contact" -Query {
    # Mail contacts do not support an ExchangeGuid OPATH filter; inspect client-side.
    Get-MailContact -ResultSize Unlimited
}

Invoke-GuidCheck -Label "Remote Mailboxes (Hybrid)" -ObjectType "Remote Mailbox" -Query {
    # Get-RemoteMailbox only exists in hybrid / on-prem management shells; skip if absent.
    if (-not (Get-Command Get-RemoteMailbox -ErrorAction SilentlyContinue)) { throw "not available" }
    Get-RemoteMailbox -ResultSize Unlimited
}

Invoke-GuidCheck -Label "Distribution Groups" -ObjectType "Distribution Group" -Query {
    Get-DistributionGroup -ResultSize Unlimited -Filter $guidFilter
}

Invoke-GuidCheck -Label "Microsoft 365 Groups" -ObjectType "Microsoft 365 Group" -Query {
    # Get-UnifiedGroup does not filter on ExchangeGuid; inspect client-side.
    Get-UnifiedGroup -ResultSize Unlimited
}

# --- Results summary -------------------------------------------------------
Write-Host ""
Write-Host $rule
Write-Host "  RESULTS SUMMARY"
Write-Host $rule
Write-Host ""

if ($results.Count -eq 0) {
    Write-Host "  No objects found with ExchangeGuid $TargetGuid in this tenant." -ForegroundColor Yellow
    Write-Host "  If the migration still fails, scan the OTHER tenant (source vs target)." -ForegroundColor Yellow
}
else {
    Write-Host ("  {0} object(s) found:" -f $results.Count) -ForegroundColor Green
    Write-Host ""
    $results |
        Format-Table ObjectType, DisplayName, PrimarySmtpAddress, RecipientTypeDetails -AutoSize |
        Out-String | Write-Host

    if ($ExportCsv) {
        try {
            $results | Export-Csv -Path $ExportCsv -NoTypeInformation -Encoding UTF8
            Write-Host "  Results exported to: $ExportCsv" -ForegroundColor Cyan
        }
        catch {
            Write-Host "  Failed to export CSV to '$ExportCsv': $($_.Exception.Message)" -ForegroundColor Red
        }
    }
}

Write-Host ""
Write-Host "  See readme.md for remediation steps (clear ExchangeGuid, remove soft-deleted" -ForegroundColor DarkGray
Write-Host "  objects, release holds on inactive mailboxes, etc.)." -ForegroundColor DarkGray

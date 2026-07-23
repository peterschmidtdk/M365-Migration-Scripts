<#
    .SYNOPSIS
    Sets (or removes) SMTP forwarding on one or more Exchange Online mailboxes.

    .DESCRIPTION
    Configures ForwardingSmtpAddress on a mailbox using Set-Mailbox. Works for a single
    mailbox (-Identity) or in bulk from a CSV (-CsvPath). Supports -WhatIf and -Confirm
    because it changes mail routing.

    Requires an active Exchange Online connection (Connect-ExchangeOnline) with permission
    to modify mailboxes (Exchange Administrator / Recipient Management).

    .PARAMETER Identity
    Mailbox to modify (UPN, alias, or primary SMTP address). Single-mailbox mode.

    .PARAMETER ForwardingSmtpAddress
    Destination SMTP address to forward to. Required unless -Remove is used.

    .PARAMETER DeliverToMailboxAndForward
    If set, mail is delivered to the mailbox AND forwarded. Otherwise it is only forwarded.

    .PARAMETER Remove
    Clears any existing forwarding on the target mailbox(es).

    .PARAMETER CsvPath
    Path to a CSV for bulk mode. Expected columns: Identity, ForwardingSmtpAddress
    (and optionally DeliverToMailboxAndForward = TRUE/FALSE).

    .EXAMPLE
    # Forward one mailbox, keeping a copy in the mailbox
    .\Set-SMTPForwarding.ps1 -Identity john.doe@contoso.com -ForwardingSmtpAddress archive@contoso.com -DeliverToMailboxAndForward

    .EXAMPLE
    # Preview a bulk change without applying it
    .\Set-SMTPForwarding.ps1 -CsvPath ./forwarding.csv -WhatIf

    .EXAMPLE
    # Remove forwarding from a mailbox
    .\Set-SMTPForwarding.ps1 -Identity john.doe@contoso.com -Remove
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High', DefaultParameterSetName = 'Single')]
Param(
    [Parameter(Mandatory = $true, ParameterSetName = 'Single')]
    [string]$Identity,

    [Parameter(Mandatory = $false, ParameterSetName = 'Single')]
    [string]$ForwardingSmtpAddress,

    [Parameter(Mandatory = $false, ParameterSetName = 'Single')]
    [switch]$DeliverToMailboxAndForward,

    [Parameter(Mandatory = $false, ParameterSetName = 'Single')]
    [switch]$Remove,

    [Parameter(Mandatory = $true, ParameterSetName = 'Bulk')]
    [string]$CsvPath
)

$ErrorActionPreference = 'Stop'

# --- Verify Exchange Online connection -------------------------------------
try { $null = Get-ConnectionInformation -ErrorAction Stop }
catch {
    Write-Host "Not connected to Exchange Online. Connect first, e.g.:" -ForegroundColor Red
    Write-Host "    Connect-ExchangeOnline -UserPrincipalName admin@yourtenant.onmicrosoft.com" -ForegroundColor Yellow
    exit 1
}

# --- Build the work list ---------------------------------------------------
$targets = [System.Collections.Generic.List[PSCustomObject]]::new()

if ($PSCmdlet.ParameterSetName -eq 'Bulk') {
    if (-not (Test-Path -LiteralPath $CsvPath)) { throw "CSV not found: $CsvPath" }
    foreach ($row in (Import-Csv -LiteralPath $CsvPath)) {
        if (-not $row.Identity) { Write-Host "Skipping row with no Identity." -ForegroundColor Yellow; continue }
        $targets.Add([PSCustomObject]@{
            Identity                   = $row.Identity
            ForwardingSmtpAddress      = $row.ForwardingSmtpAddress
            DeliverToMailboxAndForward = ($row.DeliverToMailboxAndForward -in @('TRUE', 'true', '1', 'yes', 'Yes'))
            Remove                     = [string]::IsNullOrWhiteSpace($row.ForwardingSmtpAddress)
        })
    }
}
else {
    if (-not $Remove -and -not $ForwardingSmtpAddress) {
        throw "Provide -ForwardingSmtpAddress, or use -Remove to clear forwarding."
    }
    $targets.Add([PSCustomObject]@{
        Identity                   = $Identity
        ForwardingSmtpAddress      = $ForwardingSmtpAddress
        DeliverToMailboxAndForward = [bool]$DeliverToMailboxAndForward
        Remove                     = [bool]$Remove
    })
}

# --- Apply -----------------------------------------------------------------
$success = 0
$failed  = 0
foreach ($t in $targets) {
    try {
        if ($t.Remove) {
            $action = "Remove SMTP forwarding"
            if ($PSCmdlet.ShouldProcess($t.Identity, $action)) {
                Set-Mailbox -Identity $t.Identity -ForwardingSmtpAddress $null -DeliverToMailboxAndForward $false -ErrorAction Stop
                Write-Host "  [OK] Cleared forwarding on $($t.Identity)" -ForegroundColor Green
                $success++
            }
        }
        else {
            $action = "Set SMTP forwarding to $($t.ForwardingSmtpAddress) (DeliverAndForward=$($t.DeliverToMailboxAndForward))"
            if ($PSCmdlet.ShouldProcess($t.Identity, $action)) {
                Set-Mailbox -Identity $t.Identity `
                            -ForwardingSmtpAddress $t.ForwardingSmtpAddress `
                            -DeliverToMailboxAndForward $t.DeliverToMailboxAndForward `
                            -ErrorAction Stop
                Write-Host "  [OK] $($t.Identity) -> $($t.ForwardingSmtpAddress)" -ForegroundColor Green
                $success++
            }
        }
    }
    catch {
        Write-Host "  [FAIL] $($t.Identity): $($_.Exception.Message)" -ForegroundColor Red
        $failed++
    }
}

Write-Host ""
Write-Host "Done. Success: $success  Failed: $failed  Total: $($targets.Count)" -ForegroundColor Cyan

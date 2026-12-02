#Requires -Version 5.1
<#
.SYNOPSIS
Menu-driven M365 troubleshooting suite (Outlook PST export + fixes, shared Office repair,
stubs for Word/Excel).

.PARAMETER DryRun
Report-only mode: every action logs what it would do without changing anything.

.EXAMPLE
.\M365Suite.ps1
.\M365Suite.ps1 -DryRun
#>
[CmdletBinding()]
param(
    [switch]$DryRun
)

$ErrorActionPreference = 'Stop'

Import-Module (Join-Path $PSScriptRoot 'modules\Common\Common.psm1') -Force
Import-Module (Join-Path $PSScriptRoot 'modules\Outlook\Outlook.psm1') -Force
Import-Module (Join-Path $PSScriptRoot 'modules\NewOutlook\NewOutlook.psm1') -Force
Import-Module (Join-Path $PSScriptRoot 'modules\Office\Office.psm1') -Force
Import-Module (Join-Path $PSScriptRoot 'modules\Word\Word.psm1') -Force
Import-Module (Join-Path $PSScriptRoot 'modules\Excel\Excel.psm1') -Force

$logPath = Initialize-SuiteLogging -DryRun:$DryRun

function Show-MainMenu {
    Write-Host ""
    Write-Host "=== M365 Tool Suite ===" -ForegroundColor Cyan
    if (Get-SuiteDryRun) { Write-Host "(DRY-RUN MODE -- no changes will be made)" -ForegroundColor Yellow }
    Write-Host " 1) Export mailbox to PST"
    Write-Host " 2) Export emails out of an existing PST (.msg / .eml)"
    Write-Host " 3) Outlook troubleshooting"
    Write-Host " 4) Office repair (Quick/Online Repair, SaRA) -- applies to Outlook/Word/Excel"
    Write-Host " 5) Word (not yet built)"
    Write-Host " 6) Excel (not yet built)"
    Write-Host " 0) Exit"
    Write-Host ""
    Write-Host "Log file: $logPath" -ForegroundColor DarkGray
}

function Show-OutlookMenu {
    while ($true) {
        Write-Host ""
        Write-Host "--- Outlook troubleshooting ---" -ForegroundColor Cyan
        Write-Host " 1) Fix sync issues (won't sync / new mail not showing -- classic+new aware)"
        Write-Host " 2) Kill all Outlook sessions (classic + new)"
        Write-Host " 3) Safe mode + list COM add-ins (classic only)"
        Write-Host " 4) Rebuild OST (close Outlook, rename OST) (classic only)"
        Write-Host " 5) Clear new Outlook cache (new Outlook only -- mail cache only, keeps your account signed in)"
        Write-Host " 6) Full reset new Outlook (new Outlook only -- also clears account/sign-in state, you'll re-add the account)"
        Write-Host " 7) Undo last new Outlook cache clear/reset (new Outlook only)"
        Write-Host " 8) Repair PST file (scanpst on a copy) (classic only)"
        Write-Host " 9) Reset navigation pane (classic only)"
        Write-Host "10) List cached sign-in credentials (Windows Credential Manager)"
        Write-Host "11) Clear a cached sign-in credential (fixes sign-in hangs/loops)"
        Write-Host " 0) Back"
        $choice = Read-Host "Choice"

        switch ($choice) {
            '1' { Repair-OutlookSync }
            '2' { Stop-AllOutlookSessions }
            '3' { Invoke-OutlookSafeMode | Out-Null }
            '4' {
                $ostPath = Read-Host "OST path (blank to auto-detect under %LOCALAPPDATA%\Microsoft\Outlook)"
                if ($ostPath) { Repair-OutlookOst -OstPath $ostPath } else { Repair-OutlookOst }
            }
            '5' { Clear-NewOutlookCache }
            '6' { Clear-NewOutlookCache -FullReset }
            '7' { Restore-NewOutlookCache }
            '8' {
                $pstPath = Read-Host "Full path to the PST file to repair"
                if ($pstPath) { Repair-PstFile -PstPath $pstPath }
            }
            '9' { Reset-OutlookNavPane }
            '10' { Show-OutlookOAuthCredentials }
            '11' {
                $email = Read-Host "Email address of the account whose cached credential should be cleared"
                if ($email) { Clear-OutlookOAuthCredential -EmailAddress $email }
            }
            '0' { return }
            default { Write-Host "Unrecognized choice." -ForegroundColor Yellow }
        }
    }
}

function Show-OfficeRepairMenu {
    while ($true) {
        Write-Host ""
        Write-Host "--- Office repair ---" -ForegroundColor Cyan
        Write-Host " 1) Quick Repair (fast, local)"
        Write-Host " 2) Online Repair (slower, reinstalls, needs network)"
        Write-Host " 3) Open Support and Recovery Assistant (SaRA)"
        Write-Host " 0) Back"
        $choice = Read-Host "Choice"

        switch ($choice) {
            '1' { Invoke-OfficeRepair }
            '2' { Invoke-OfficeRepair -Online }
            '3' { Open-SaraSupportTool }
            '0' { return }
            default { Write-Host "Unrecognized choice." -ForegroundColor Yellow }
        }
    }
}

while ($true) {
    Show-MainMenu
    $choice = Read-Host "Choice"

    switch ($choice) {
        '1' {
            $mailbox = Read-Host "Mailbox/store name (blank for the profile's default mailbox)"
            if ($mailbox) { Export-OutlookPST -MailboxName $mailbox } else { Export-OutlookPST }
        }
        '2' {
            $pstPath = Read-Host "Full path to the PST file to extract emails from"
            if ($pstPath) {
                $formatChoice = Read-Host "Format: msg / eml / both (default msg)"
                $format = switch ($formatChoice.ToLowerInvariant()) {
                    'eml'  { 'Eml' }
                    'both' { 'Both' }
                    default { 'Msg' }
                }
                Export-PstEmails -PstPath $pstPath -Format $format
            }
        }
        '3' { Show-OutlookMenu }
        '4' { Show-OfficeRepairMenu }
        '5' { Show-WordModuleStatus }
        '6' { Show-ExcelModuleStatus }
        '0' { Write-Log -Message "=== Session ended ===" -Level INFO; return }
        default { Write-Host "Unrecognized choice." -ForegroundColor Yellow }
    }
}

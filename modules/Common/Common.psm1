#Requires -Version 5.1

# Shared logging, backup, and confirmation helpers used by every module in the suite.
# Every other module assumes Initialize-SuiteLogging has been called once at startup.

$script:LogPath = $null
$script:DryRun = $false
$script:LogSinkHandler = $null
$script:ConfirmHandler = $null

function Register-SuiteLogSink {
    <#
    Lets a front end (the GUI) receive every log line as it's written, in addition
    to the console/file output. Handler signature: param($Line, $Level, $Message).
    #>
    param([scriptblock]$Handler)
    $script:LogSinkHandler = $Handler
}

function Register-SuiteConfirmHandler {
    <#
    Lets a front end replace the console's Read-Host "Type YES" prompt with its own
    UI (e.g. a message box). Handler signature: param($Description), returns [bool].
    #>
    param([scriptblock]$Handler)
    $script:ConfirmHandler = $Handler
}

function Initialize-SuiteLogging {
    param(
        [string]$LogDirectory = (Join-Path $PSScriptRoot '..\..\logs'),
        [switch]$DryRun
    )

    if (-not (Test-Path $LogDirectory)) {
        New-Item -ItemType Directory -Path $LogDirectory -Force | Out-Null
    }

    $script:LogPath = Join-Path (Resolve-Path $LogDirectory) "suite-$(Get-Date -Format 'yyyyMMdd').log"
    $script:DryRun = [bool]$DryRun

    Write-Log -Message "=== Session started (DryRun=$script:DryRun) ===" -Level INFO
    return $script:LogPath
}

function Get-SuiteDryRun {
    return $script:DryRun
}

function Write-Log {
    param(
        [Parameter(Mandatory)][string]$Message,
        [ValidateSet('INFO', 'WARN', 'ERROR', 'ACTION')][string]$Level = 'INFO'
    )

    $line = "[{0}] [{1}] {2}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message

    switch ($Level) {
        'ERROR' { Write-Host $line -ForegroundColor Red }
        'WARN'  { Write-Host $line -ForegroundColor Yellow }
        'ACTION'{ Write-Host $line -ForegroundColor Cyan }
        default { Write-Host $line }
    }

    if ($script:LogPath) {
        $logDir = Split-Path $script:LogPath -Parent
        if (-not (Test-Path $logDir)) {
            New-Item -ItemType Directory -Path $logDir -Force | Out-Null
        }
        Add-Content -Path $script:LogPath -Value $line
    }

    if ($script:LogSinkHandler) {
        try { & $script:LogSinkHandler $line $Level $Message } catch {}
    }
}

function Confirm-DestructiveAction {
    <#
    Gate for any action the spec marks destructive (rule wipe, profile deletion,
    index rebuild, overwriting a file, etc). Honors global dry-run: in dry-run,
    always reports what would happen and returns $false without prompting.
    #>
    param(
        [Parameter(Mandatory)][string]$Description,
        [switch]$Force
    )

    if ($script:DryRun) {
        Write-Log -Message "[DRY-RUN] Would perform: $Description" -Level ACTION
        return $false
    }

    if ($Force) {
        Write-Log -Message "Confirmed (forced): $Description" -Level ACTION
        return $true
    }

    if ($script:ConfirmHandler) {
        $confirmed = & $script:ConfirmHandler $Description
    } else {
        Write-Host ""
        Write-Host "DESTRUCTIVE ACTION: $Description" -ForegroundColor Yellow
        $response = Read-Host "Type YES to proceed"
        $confirmed = $response -eq 'YES'
    }

    if ($confirmed) {
        Write-Log -Message "User confirmed: $Description" -Level ACTION
    } else {
        Write-Log -Message "User declined: $Description" -Level WARN
    }

    return $confirmed
}

function Backup-FileBeforeModify {
    <#
    Renames/copies a file aside before it is touched. Never deletes the original.
    Returns the backup path, or $null if the source didn't exist.
    #>
    param(
        [Parameter(Mandatory)][string]$Path,
        [string]$BackupDirectory,
        [switch]$CopyOnly   # copy instead of rename, when the original must keep being used (e.g. PST repair)
    )

    if (-not (Test-Path $Path)) {
        Write-Log -Message "Backup skipped, source not found: $Path" -Level WARN
        return $null
    }

    $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $name = Split-Path $Path -Leaf
    $backupName = "$name.$stamp.bak"

    if ($BackupDirectory) {
        if (-not (Test-Path $BackupDirectory)) {
            New-Item -ItemType Directory -Path $BackupDirectory -Force | Out-Null
        }
        $backupPath = Join-Path $BackupDirectory $backupName
    } else {
        $backupPath = Join-Path (Split-Path $Path -Parent) $backupName
    }

    if ($script:DryRun) {
        Write-Log -Message "[DRY-RUN] Would back up '$Path' to '$backupPath'" -Level ACTION
        return $backupPath
    }

    if ($CopyOnly) {
        Copy-Item -Path $Path -Destination $backupPath -Force
        Write-Log -Message "Copied '$Path' to '$backupPath' (original left in place)" -Level ACTION
    } else {
        Copy-Item -Path $Path -Destination $backupPath -Force
        Write-Log -Message "Backed up '$Path' to '$backupPath'" -Level ACTION
    }

    return $backupPath
}

function Get-OutlookClientType {
    <#
    Detects whether classic (Win32) Outlook, new Outlook for Windows, or neither
    is installed. COM automation and PST handling only work against classic Outlook.
    #>
    $result = [ordered]@{
        Classic = $false
        ClassicPath = $null
        New = $false
    }

    $classicKeys = @(
        'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE',
        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE'
    )
    foreach ($key in $classicKeys) {
        if (Test-Path $key) {
            $path = (Get-Item $key).GetValue('')
            if ($path -and (Test-Path $path)) {
                $result.Classic = $true
                $result.ClassicPath = $path
                break
            }
        }
    }

    $newOutlook = Get-AppxPackage -Name 'Microsoft.OutlookForWindows' -ErrorAction SilentlyContinue
    if ($newOutlook) {
        $result.New = $true
    }

    return [pscustomobject]$result
}

Export-ModuleMember -Function Initialize-SuiteLogging, Get-SuiteDryRun, Write-Log, Confirm-DestructiveAction, Backup-FileBeforeModify, Get-OutlookClientType, Register-SuiteLogSink, Register-SuiteConfirmHandler

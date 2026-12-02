#Requires -Version 5.1

# New Outlook for Windows (Microsoft.OutlookForWindows) has a completely different
# architecture from classic Outlook -- no COM automation, no OST/PST, no /safe
# switch. It's a packaged (MSIX) app, so "fix it" boils down to: close it, reset
# its local app-data cache, relaunch. These fixes target that, and nothing here
# assumes classic Outlook is present.

function Get-NewOutlookPackage {
    Get-AppxPackage -Name 'Microsoft.OutlookForWindows' -ErrorAction SilentlyContinue
}

function Get-NewOutlookProcesses {
    <#
    Finds running new-Outlook processes by matching against the package's own
    install location, rather than hardcoding a process name -- more robust
    against Microsoft renaming the executable in a future update.
    #>
    $pkg = Get-NewOutlookPackage
    if (-not $pkg) { return @() }

    $installLoc = $pkg.InstallLocation
    return Get-Process -ErrorAction SilentlyContinue | Where-Object {
        try { $_.Path -and $_.Path.StartsWith($installLoc, [StringComparison]::OrdinalIgnoreCase) } catch { $false }
    }
}

function Stop-NewOutlookProcesses {
    [CmdletBinding()]
    param()

    $procs = Get-NewOutlookProcesses
    if ($procs) {
        Write-Log -Message "Stopping $($procs.Count) new Outlook process(es)..." -Level ACTION
        $procs | Stop-Process -Force
        Start-Sleep -Seconds 2
    } else {
        Write-Log -Message "No running new Outlook processes found." -Level INFO
    }
}

function Get-NewOutlookDataRoot {
    $pkg = Get-NewOutlookPackage
    if (-not $pkg) { return $null }
    return Join-Path $env:LOCALAPPDATA "Packages\$($pkg.PackageFamilyName)"
}

function Rename-NewOutlookDataFolder {
    param([string]$Path)
    $renamed = "$Path.old-$(Get-Date -Format 'yyyyMMdd-HHmmss')"
    try {
        Rename-Item -Path $Path -NewName (Split-Path $renamed -Leaf) -Force
        Write-Log -Message "Renamed '$Path' to '$renamed'." -Level ACTION
        return $true
    } catch {
        Write-Log -Message "Failed to rename '$Path': $($_.Exception.Message)" -Level ERROR
        return $false
    }
}

function Clear-NewOutlookCache {
    <#
    .SYNOPSIS
    Resets new Outlook by closing it and renaming aside its LocalCache folder,
    forcing a full mail resync on next launch. Never deletes -- renames, same
    as the classic OST rebuild.

    .PARAMETER FullReset
    Also renames aside LocalState. LocalState holds more than cache -- account
    configuration/sign-in state -- so this is closer to "remove and re-add the
    account" than a resync, and can leave the app on a blank/broken first-run
    screen until the account is re-added. Use LocalCache-only (the default)
    unless you specifically need a full reset.
    #>
    [CmdletBinding()]
    param(
        [switch]$FullReset
    )

    $pkg = Get-NewOutlookPackage
    if (-not $pkg) {
        Write-Log -Message "New Outlook (Microsoft.OutlookForWindows) is not installed on this machine." -Level ERROR
        return
    }

    $packageDataRoot = Get-NewOutlookDataRoot
    $folderNames = if ($FullReset) { @('LocalCache', 'LocalState') } else { @('LocalCache') }
    $targets = $folderNames |
        ForEach-Object { Join-Path $packageDataRoot $_ } |
        Where-Object { Test-Path $_ }

    if (-not $targets) {
        Write-Log -Message "No target folder(s) found under '$packageDataRoot' -- nothing to clear." -Level WARN
        return
    }

    $description = if ($FullReset) {
        "Close new Outlook and fully reset it (LocalCache + LocalState under '$packageDataRoot') -- this removes sign-in/account state, so you'll need to re-add the account and it may sit on a blank screen until you do"
    } else {
        "Close new Outlook and clear its mail cache (LocalCache under '$packageDataRoot') to force a resync"
    }
    if (-not (Confirm-DestructiveAction -Description $description)) {
        return
    }

    Stop-NewOutlookProcesses

    foreach ($target in $targets) {
        Rename-NewOutlookDataFolder -Path $target | Out-Null
    }

    if ($FullReset) {
        Write-Log -Message "New Outlook fully reset. Launch it again -- it will start the first-run / add-account flow. Undo: run Restore-NewOutlookCache if you need to roll this back." -Level ACTION
    } else {
        Write-Log -Message "New Outlook mail cache cleared. Launch it again to trigger a resync -- this can take a while on large mailboxes. Undo: run Restore-NewOutlookCache if anything looks worse." -Level ACTION
    }
}

function Restore-NewOutlookCache {
    <#
    .SYNOPSIS
    Undoes Clear-NewOutlookCache: closes new Outlook, removes whatever fresh
    LocalCache/LocalState it rebuilt, and renames the most recent ".old-<timestamp>"
    backup back into place for each.
    #>
    [CmdletBinding()]
    param()

    $pkg = Get-NewOutlookPackage
    if (-not $pkg) {
        Write-Log -Message "New Outlook (Microsoft.OutlookForWindows) is not installed on this machine." -Level ERROR
        return
    }

    $packageDataRoot = Get-NewOutlookDataRoot
    $restorable = foreach ($name in @('LocalCache', 'LocalState')) {
        $backup = Get-ChildItem -Path $packageDataRoot -Directory -Filter "$name.old-*" -ErrorAction SilentlyContinue |
            Sort-Object Name -Descending | Select-Object -First 1
        if ($backup) { [pscustomobject]@{ Name = $name; Backup = $backup } }
    }

    if (-not $restorable) {
        Write-Log -Message "No '.old-<timestamp>' backups found under '$packageDataRoot' -- nothing to restore." -Level WARN
        return
    }

    $names = ($restorable | ForEach-Object { $_.Name }) -join ', '
    if (-not (Confirm-DestructiveAction -Description "Close new Outlook, discard its current $names, and restore from the most recent backup(s)")) {
        return
    }

    Stop-NewOutlookProcesses

    foreach ($item in $restorable) {
        $current = Join-Path $packageDataRoot $item.Name
        if (Test-Path $current) {
            Remove-Item -Path $current -Recurse -Force
            Write-Log -Message "Removed current '$current'." -Level ACTION
        }
        Rename-Item -Path $item.Backup.FullName -NewName $item.Name
        Write-Log -Message "Restored '$($item.Backup.FullName)' to '$current'." -Level ACTION
    }

    Write-Log -Message "Restore complete. Launch new Outlook again." -Level ACTION
}

function Start-NewOutlook {
    <#
    Relaunches new Outlook via its AUMID (shell:AppsFolder). Falls back to
    asking the tech to relaunch manually if the AUMID can't be resolved.
    #>
    [CmdletBinding()]
    param()

    $pkg = Get-NewOutlookPackage
    if (-not $pkg) {
        Write-Log -Message "New Outlook is not installed on this machine." -Level ERROR
        return
    }

    try {
        $manifestPath = Join-Path $pkg.InstallLocation 'AppxManifest.xml'
        [xml]$manifest = Get-Content $manifestPath -Raw
        $appId = $manifest.Package.Applications.Application.Id
        if ($appId -is [array]) { $appId = $appId[0] }
        if (-not $appId) { throw "Could not find an Application Id in the package manifest." }

        $aumid = "$($pkg.PackageFamilyName)!$appId"
        Start-Process "shell:AppsFolder\$aumid"
        Write-Log -Message "Launched new Outlook ($aumid)." -Level ACTION
    } catch {
        Write-Log -Message "Could not auto-launch new Outlook ($($_.Exception.Message)). Launch it manually from the Start menu." -Level WARN
    }
}

Export-ModuleMember -Function Get-NewOutlookProcesses, Stop-NewOutlookProcesses, Clear-NewOutlookCache, Restore-NewOutlookCache, Start-NewOutlook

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

function Clear-NewOutlookCache {
    <#
    .SYNOPSIS
    Resets new Outlook by closing it and renaming aside its LocalCache/LocalState
    app-data folders, forcing a full rebuild/resync on next launch. Never
    deletes -- renames, same as the classic OST rebuild.
    #>
    [CmdletBinding()]
    param()

    $pkg = Get-NewOutlookPackage
    if (-not $pkg) {
        Write-Log -Message "New Outlook (Microsoft.OutlookForWindows) is not installed on this machine." -Level ERROR
        return
    }

    $packageDataRoot = Join-Path $env:LOCALAPPDATA "Packages\$($pkg.PackageFamilyName)"
    $targets = @('LocalCache', 'LocalState') |
        ForEach-Object { Join-Path $packageDataRoot $_ } |
        Where-Object { Test-Path $_ }

    if (-not $targets) {
        Write-Log -Message "No LocalCache/LocalState folders found under '$packageDataRoot' -- nothing to clear." -Level WARN
        return
    }

    if (-not (Confirm-DestructiveAction -Description "Close new Outlook and reset its cache ($($targets.Count) folder(s) under '$packageDataRoot') to force a full resync")) {
        return
    }

    Stop-NewOutlookProcesses

    foreach ($target in $targets) {
        $renamed = "$target.old-$(Get-Date -Format 'yyyyMMdd-HHmmss')"
        try {
            Rename-Item -Path $target -NewName (Split-Path $renamed -Leaf) -Force
            Write-Log -Message "Renamed '$target' to '$renamed'." -Level ACTION
        } catch {
            Write-Log -Message "Failed to rename '$target': $($_.Exception.Message)" -Level ERROR
        }
    }

    Write-Log -Message "New Outlook cache cleared. Launch it again to trigger a full rebuild/resync -- this can take a while on large mailboxes. Undo: rename the '.old-<timestamp>' folders back if anything looks worse." -Level ACTION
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

Export-ModuleMember -Function Get-NewOutlookProcesses, Stop-NewOutlookProcesses, Clear-NewOutlookCache, Start-NewOutlook

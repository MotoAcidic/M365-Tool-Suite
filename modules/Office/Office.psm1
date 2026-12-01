#Requires -Version 5.1

# Cross-app Office-level fixes (Quick/Online Repair, SaRA guided fallback).
# These apply regardless of which app is having the problem -- Outlook, Word, Excel.

function Get-OfficeC2RClientPath {
    $path = Join-Path ${env:CommonProgramFiles} 'Microsoft Shared\ClickToRun\OfficeC2RClient.exe'
    if (Test-Path $path) { return $path }

    $pathX86 = Join-Path ${env:CommonProgramFiles(x86)} 'Microsoft Shared\ClickToRun\OfficeC2RClient.exe'
    if (Test-Path $pathX86) { return $pathX86 }

    return $null
}

function Invoke-OfficeRepair {
    <#
    .SYNOPSIS
    Triggers Office's built-in repair via the Click-to-Run client.

    .PARAMETER Online
    Full online repair (reinstalls/redownloads, several minutes, needs network).
    Default is Quick Repair (local, fast, fixes most install corruption).
    #>
    [CmdletBinding()]
    param(
        [switch]$Online
    )

    $c2r = Get-OfficeC2RClientPath
    if (-not $c2r) {
        Write-Log -Message "OfficeC2RClient.exe not found. This machine may be on an MSI install of Office (not Click-to-Run); use Programs and Features > Microsoft Office > Change > Repair instead." -Level ERROR
        return
    }

    $repairType = if ($Online) { 'FullRepair' } else { 'QuickRepair' }
    $description = "Run Office $repairType via Click-to-Run (closes all Office apps)"

    if (-not (Confirm-DestructiveAction -Description $description)) {
        return
    }

    Write-Log -Message "Launching Office $repairType..." -Level ACTION
    Start-Process -FilePath $c2r -ArgumentList "scenario=Repair RepairType=$repairType DisplayLevel=True"
    Write-Log -Message "Repair UI launched; follow the on-screen prompts. This runs outside the suite's control once started." -Level INFO
}

function Open-SaraSupportTool {
    <#
    Opens Microsoft's Support and Recovery Assistant (SaRA) download page as a guided
    fallback for problems this suite doesn't automate (deep Office-level damage,
    activation issues, etc). SaRA itself is a separate Microsoft tool, not bundled here.
    #>
    [CmdletBinding()]
    param()

    $url = 'https://aka.ms/SaRA-officeSetupFromWeb'
    Write-Log -Message "Opening Support and Recovery Assistant (SaRA) download page: $url" -Level ACTION
    Start-Process $url
}

Export-ModuleMember -Function Invoke-OfficeRepair, Open-SaraSupportTool

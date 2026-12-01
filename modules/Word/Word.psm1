#Requires -Version 5.1

# Word-specific troubleshooting. Not yet built -- app-level repair already available
# via the shared Office module (Invoke-OfficeRepair, Open-SaraSupportTool).
#
# Candidates for this module: Normal.dotm corruption reset, stuck print-spooler-style
# hangs on open, Word-specific add-in isolation (similar pattern to
# Invoke-OutlookSafeMode in the Outlook module), AutoRecover file recovery.

function Show-WordModuleStatus {
    Write-Log -Message "Word module has no app-specific fixes yet. Use the Office menu for Quick/Online Repair." -Level INFO
}

Export-ModuleMember -Function Show-WordModuleStatus

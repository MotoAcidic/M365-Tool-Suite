#Requires -Version 5.1

# Excel-specific troubleshooting. Not yet built -- app-level repair already available
# via the shared Office module (Invoke-OfficeRepair, Open-SaraSupportTool).
#
# Candidates for this module: corrupt-workbook recovery (open-and-repair automation),
# stuck add-ins (XLL/COM) isolation, calculation/AutoRecover settings reset,
# clipboard/COM-add-in launch hangs.

function Show-ExcelModuleStatus {
    Write-Log -Message "Excel module has no app-specific fixes yet. Use the Office menu for Quick/Online Repair." -Level INFO
}

Export-ModuleMember -Function Show-ExcelModuleStatus

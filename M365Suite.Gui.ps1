#Requires -Version 5.1
<#
.SYNOPSIS
WPF front end for the M365 Tool Suite. Same modules/logic as M365Suite.ps1 (the
console menu) -- this just runs each action on a background runspace so the
window stays responsive, and routes logging/confirmation through the window
instead of the console.

.EXAMPLE
.\M365Suite.Gui.ps1
#>
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms

$ModulesRoot = Join-Path $PSScriptRoot 'modules'

[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="M365 Tool Suite" Height="680" Width="920" MinHeight="520" MinWidth="760"
        WindowStartupLocation="CenterScreen" FontFamily="Segoe UI" FontSize="13">
    <Window.Resources>
        <Style TargetType="Button">
            <Setter Property="Padding" Value="10,5"/>
            <Setter Property="Margin" Value="0,4,0,4"/>
            <Setter Property="HorizontalAlignment" Value="Left"/>
            <Setter Property="MinWidth" Value="150"/>
        </Style>
        <Style TargetType="TextBox">
            <Setter Property="Padding" Value="4,3,4,3"/>
            <Setter Property="Margin" Value="0,2,0,8"/>
        </Style>
        <Style TargetType="Label">
            <Setter Property="Padding" Value="0,4,0,0"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
        </Style>
        <Style TargetType="TextBlock" x:Key="Hint">
            <Setter Property="Foreground" Value="Gray"/>
            <Setter Property="TextWrapping" Value="Wrap"/>
            <Setter Property="Margin" Value="0,0,0,8"/>
        </Style>
    </Window.Resources>
    <DockPanel LastChildFill="True" Margin="10">
        <Border DockPanel.Dock="Top" Padding="8" Margin="0,0,0,8" Background="#FFF3F3F3" BorderBrush="#FFDDDDDD" BorderThickness="1">
            <DockPanel>
                <CheckBox x:Name="chkDryRun" Content="Dry-run (report only, no changes)" VerticalAlignment="Center" DockPanel.Dock="Left"/>
                <TextBlock x:Name="lblStatus" Text="Idle" HorizontalAlignment="Right" VerticalAlignment="Center" Foreground="Gray"/>
            </DockPanel>
        </Border>

        <Border DockPanel.Dock="Bottom" BorderBrush="#FFCCCCCC" BorderThickness="1" Margin="0,8,0,0">
            <DockPanel Height="220">
                <TextBlock DockPanel.Dock="Top" Text="Activity log" FontWeight="SemiBold" Margin="6,4,0,2"/>
                <TextBox x:Name="txtLog" IsReadOnly="True" FontFamily="Consolas" FontSize="11"
                         VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto"
                         TextWrapping="NoWrap" Background="#FF101010" Foreground="#FFE0E0E0" Padding="6"/>
            </DockPanel>
        </Border>

        <TabControl x:Name="tabMain">
            <TabItem Header="PST Export">
                <StackPanel Margin="12">
                    <TextBlock Style="{StaticResource Hint}" Text="Exports a mailbox to a new dated PST via classic Outlook COM automation. Requires classic (Win32) Outlook."/>
                    <Label Content="Mailbox / store name (blank = profile's default mailbox)"/>
                    <TextBox x:Name="txtPstMailbox"/>
                    <Label Content="Output directory (blank = .\exports)"/>
                    <DockPanel>
                        <Button x:Name="btnBrowsePstOutDir" Content="Browse..." DockPanel.Dock="Right" Width="90" MinWidth="90"/>
                        <TextBox x:Name="txtPstOutDir"/>
                    </DockPanel>
                    <Button x:Name="btnExportPst" Content="Export mailbox to PST"/>
                </StackPanel>
            </TabItem>

            <TabItem Header="Extract Emails">
                <StackPanel Margin="12">
                    <TextBlock Style="{StaticResource Hint}" Text="Pulls individual emails back out of an existing PST to .msg and/or .eml, mirroring its folder structure. Read-only against the source PST."/>
                    <Label Content="PST file to extract from"/>
                    <DockPanel>
                        <Button x:Name="btnBrowsePstFile" Content="Browse..." DockPanel.Dock="Right" Width="90" MinWidth="90"/>
                        <TextBox x:Name="txtExtractPstPath"/>
                    </DockPanel>
                    <Label Content="Output directory (blank = .\exports\emails)"/>
                    <DockPanel>
                        <Button x:Name="btnBrowseExtractOutDir" Content="Browse..." DockPanel.Dock="Right" Width="90" MinWidth="90"/>
                        <TextBox x:Name="txtExtractOutDir"/>
                    </DockPanel>
                    <Label Content="Format"/>
                    <ComboBox x:Name="cmbExtractFormat" Width="150" HorizontalAlignment="Left" Margin="0,2,0,8" SelectedIndex="0">
                        <ComboBoxItem Content="Msg"/>
                        <ComboBoxItem Content="Eml"/>
                        <ComboBoxItem Content="Both"/>
                    </ComboBox>
                    <Button x:Name="btnExtractEmails" Content="Extract emails"/>
                </StackPanel>
            </TabItem>

            <TabItem Header="Outlook Fixes">
                <ScrollViewer VerticalScrollBarVisibility="Auto">
                <StackPanel Margin="12">
                    <TextBlock Style="{StaticResource Hint}" Text="Safe mode, OST rebuild, PST repair, nav pane reset, and sync fixes aware of both classic and new Outlook. Each backs up/renames before touching anything, and destructive steps ask for confirmation."/>

                    <Label Content="Won't sync / new mail not showing up"/>
                    <TextBlock Style="{StaticResource Hint}" Text="Detects which Outlook client(s) are installed and resets the right one -- classic OST rebuild, new Outlook cache reset, or both."/>
                    <Button x:Name="btnFixSync" Content="Fix sync issues"/>

                    <Label Content="Stuck or hung Outlook"/>
                    <Button x:Name="btnKillAllSessions" Content="Kill all Outlook sessions (classic + new)"/>

                    <Label Content="Safe mode (classic only)"/>
                    <Button x:Name="btnSafeMode" Content="Launch Outlook /safe + list add-ins"/>

                    <Label Content="Rebuild OST (classic only -- close Outlook, rename OST so it resyncs)"/>
                    <DockPanel>
                        <Button x:Name="btnBrowseOst" Content="Browse..." DockPanel.Dock="Right" Width="90" MinWidth="90"/>
                        <TextBox x:Name="txtOstPath" ToolTip="Blank = auto-detect under %LOCALAPPDATA%\Microsoft\Outlook"/>
                    </DockPanel>
                    <Button x:Name="btnRebuildOst" Content="Rebuild OST"/>

                    <Label Content="Clear cache (new Outlook only -- mail cache only, keeps your account signed in)"/>
                    <Button x:Name="btnClearNewOutlookCache" Content="Clear new Outlook cache"/>

                    <Label Content="Full reset (new Outlook only -- also clears account/sign-in state; you'll re-add the account after)"/>
                    <Button x:Name="btnFullResetNewOutlook" Content="Full reset new Outlook"/>

                    <Label Content="Undo (new Outlook only -- restores the most recent cache clear/reset)"/>
                    <Button x:Name="btnRestoreNewOutlookCache" Content="Undo last cache clear/reset"/>

                    <Label Content="Repair PST (classic only -- scanpst.exe runs against a copy, never the original)"/>
                    <DockPanel>
                        <Button x:Name="btnBrowseRepairPst" Content="Browse..." DockPanel.Dock="Right" Width="90" MinWidth="90"/>
                        <TextBox x:Name="txtRepairPstPath"/>
                    </DockPanel>
                    <Button x:Name="btnRepairPst" Content="Repair PST"/>

                    <Label Content="Navigation pane (classic only)"/>
                    <Button x:Name="btnResetNavPane" Content="Reset navigation pane"/>

                    <Label Content="Sign-in hangs or loops (e.g. Gmail freezing after Google 'Allow')"/>
                    <TextBlock Style="{StaticResource Hint}" Text="Clears the cached sign-in token in Windows Credential Manager for one account, forcing a clean sign-in attempt next time."/>
                    <DockPanel>
                        <Button x:Name="btnListCredentials" Content="List cached credentials" DockPanel.Dock="Right" Width="150" MinWidth="150"/>
                        <TextBox x:Name="txtCredentialEmail" ToolTip="Email address of the account to clear"/>
                    </DockPanel>
                    <Button x:Name="btnClearCredential" Content="Clear cached credential"/>
                </StackPanel>
                </ScrollViewer>
            </TabItem>

            <TabItem Header="Office Repair">
                <StackPanel Margin="12">
                    <TextBlock Style="{StaticResource Hint}" Text="Applies to Outlook, Word, and Excel alike -- these are Click-to-Run/Office-level repairs, not app-specific."/>
                    <Button x:Name="btnQuickRepair" Content="Quick Repair (fast, local)"/>
                    <Button x:Name="btnOnlineRepair" Content="Online Repair (slower, reinstalls)"/>
                    <Button x:Name="btnSara" Content="Open Support and Recovery Assistant"/>
                </StackPanel>
            </TabItem>

            <TabItem Header="Word">
                <StackPanel Margin="12">
                    <TextBlock Style="{StaticResource Hint}" Text="No Word-specific fixes yet -- use the Office Repair tab for Quick/Online Repair in the meantime."/>
                </StackPanel>
            </TabItem>

            <TabItem Header="Excel">
                <StackPanel Margin="12">
                    <TextBlock Style="{StaticResource Hint}" Text="No Excel-specific fixes yet -- use the Office Repair tab for Quick/Online Repair in the meantime."/>
                </StackPanel>
            </TabItem>
        </TabControl>
    </DockPanel>
</Window>
'@

$reader = New-Object System.Xml.XmlNodeReader $xaml
$window = [Windows.Markup.XamlReader]::Load($reader)

foreach ($name in @(
    'chkDryRun', 'lblStatus', 'txtLog', 'tabMain',
    'txtPstMailbox', 'txtPstOutDir', 'btnBrowsePstOutDir', 'btnExportPst',
    'txtExtractPstPath', 'btnBrowsePstFile', 'txtExtractOutDir', 'btnBrowseExtractOutDir', 'cmbExtractFormat', 'btnExtractEmails',
    'btnFixSync', 'btnKillAllSessions',
    'btnSafeMode', 'txtOstPath', 'btnBrowseOst', 'btnRebuildOst', 'btnClearNewOutlookCache',
    'btnFullResetNewOutlook', 'btnRestoreNewOutlookCache',
    'txtRepairPstPath', 'btnBrowseRepairPst', 'btnRepairPst', 'btnResetNavPane',
    'txtCredentialEmail', 'btnListCredentials', 'btnClearCredential',
    'btnQuickRepair', 'btnOnlineRepair', 'btnSara'
)) {
    Set-Variable -Name $name -Value $window.FindName($name)
}

$script:BusyBox = @($false)  # single-element array so GetNewClosure'd handlers can still write the real flag back

# --- Log sink / confirm handler: these close over $window and $txtLog, and get
# registered inside EVERY background runspace an action runs in (Write-Log /
# Confirm-DestructiveAction call them the same way whether console or GUI).
$script:LogSinkClosure = {
    param($Line, $Level, $Message)
    $window.Dispatcher.Invoke([action] {
        $txtLog.AppendText("$Line`r`n")
        if ($txtLog.Text.Length -gt 300000) {
            $txtLog.Text = $txtLog.Text.Substring($txtLog.Text.Length - 200000)
        }
        $txtLog.ScrollToEnd()
    })
}.GetNewClosure()

$script:ConfirmSinkClosure = {
    param($Description)
    $box = @($false)
    $window.Dispatcher.Invoke([action] {
        $result = [System.Windows.MessageBox]::Show($Description, 'Confirm destructive action', 'YesNo', 'Warning')
        $box[0] = ($result -eq [System.Windows.MessageBoxResult]::Yes)
    })
    return $box[0]
}.GetNewClosure()

function Invoke-GuiAction {
    <#
    Runs $Command (a module function name) on a background STA runspace (Outlook
    COM needs STA) so the window keeps responding, then re-enables the UI when it
    finishes. $Command is invoked by NAME, not as a scriptblock -- a scriptblock
    built in this runspace doesn't reliably resolve functions imported into a
    *different* runspace when invoked there, whereas by-name invocation (`& $name
    @params`) resolves fresh against whatever that runspace just imported.
    #>
    param(
        [Parameter(Mandatory)][string]$Command,
        [hashtable]$Parameters = @{},
        [string]$BusyText = 'Working...'
    )

    if ($script:BusyBox[0]) {
        [System.Windows.MessageBox]::Show('Another action is already running -- wait for it to finish first.', 'Busy', 'OK', 'Information') | Out-Null
        return
    }

    $script:BusyBox[0] = $true
    $tabMain.IsEnabled = $false
    $chkDryRun.IsEnabled = $false
    $lblStatus.Text = $BusyText

    $dryRun = [bool]$chkDryRun.IsChecked

    $rs = [runspacefactory]::CreateRunspace()
    $rs.ApartmentState = [System.Threading.ApartmentState]::STA
    $rs.ThreadOptions = [System.Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
    $rs.Open()

    $ps = [powershell]::Create()
    $ps.Runspace = $rs

    [void]$ps.AddScript({
        param($ModulesRoot, $DryRun, $LogSink, $ConfirmSink, $Command, $Parameters)

        Import-Module (Join-Path $ModulesRoot 'Common\Common.psm1') -Force
        Import-Module (Join-Path $ModulesRoot 'Outlook\Outlook.psm1') -Force
        Import-Module (Join-Path $ModulesRoot 'NewOutlook\NewOutlook.psm1') -Force
        Import-Module (Join-Path $ModulesRoot 'Office\Office.psm1') -Force
        Import-Module (Join-Path $ModulesRoot 'Word\Word.psm1') -Force
        Import-Module (Join-Path $ModulesRoot 'Excel\Excel.psm1') -Force

        Initialize-SuiteLogging -DryRun:$DryRun | Out-Null
        Register-SuiteLogSink -Handler $LogSink
        Register-SuiteConfirmHandler -Handler $ConfirmSink

        & $Command @Parameters
    }).AddArgument($ModulesRoot).AddArgument($dryRun).AddArgument($script:LogSinkClosure).AddArgument($script:ConfirmSinkClosure).AddArgument($Command).AddArgument($Parameters) | Out-Null

    $asyncResult = $ps.BeginInvoke()

    # .GetNewClosure() detaches this scriptblock from the normal script-scope chain
    # (it's invoked later via the WPF event system, not a nested call) -- so every
    # value it needs must already be a true LOCAL variable right here, not read
    # through $script:/$tabMain-style inheritance, or it resolves to $null when it fires.
    $localTabMain = $tabMain
    $localChkDryRun = $chkDryRun
    $localLblStatus = $lblStatus
    $localLogSink = $script:LogSinkClosure
    $localBusyBox = $script:BusyBox

    $timer = New-Object System.Windows.Threading.DispatcherTimer
    $timer.Interval = [TimeSpan]::FromMilliseconds(250)
    $timer.Add_Tick({
        if (-not $asyncResult.IsCompleted) { return }
        $timer.Stop()
        try {
            $ps.EndInvoke($asyncResult)
            foreach ($e in $ps.Streams.Error) {
                & $localLogSink "[ERROR] $($e.ToString())" 'ERROR' $e.ToString()
            }
        } catch {
            & $localLogSink "[ERROR] Action failed: $($_.Exception.Message)" 'ERROR' $_.Exception.Message
        } finally {
            $ps.Dispose()
            $rs.Close()
            $rs.Dispose()
            $localTabMain.IsEnabled = $true
            $localChkDryRun.IsEnabled = $true
            $localLblStatus.Text = 'Idle'
            $localBusyBox[0] = $false
        }
    }.GetNewClosure())
    $timer.Start()
}

function Select-SuiteFolder {
    param([string]$Description = 'Select a folder')
    $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
    $dialog.Description = $Description
    if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        return $dialog.SelectedPath
    }
    return $null
}

function Select-SuiteFile {
    param([string]$Filter = 'All files (*.*)|*.*')
    $dialog = New-Object Microsoft.Win32.OpenFileDialog
    $dialog.Filter = $Filter
    if ($dialog.ShowDialog()) {
        return $dialog.FileName
    }
    return $null
}

# --- Browse buttons ---
$btnBrowsePstOutDir.Add_Click({ $p = Select-SuiteFolder 'Select the PST export output directory'; if ($p) { $txtPstOutDir.Text = $p } })
$btnBrowsePstFile.Add_Click({ $p = Select-SuiteFile 'Outlook Data Files (*.pst)|*.pst|All files (*.*)|*.*'; if ($p) { $txtExtractPstPath.Text = $p } })
$btnBrowseExtractOutDir.Add_Click({ $p = Select-SuiteFolder 'Select the email extraction output directory'; if ($p) { $txtExtractOutDir.Text = $p } })
$btnBrowseOst.Add_Click({ $p = Select-SuiteFile 'Outlook Offline Data Files (*.ost)|*.ost|All files (*.*)|*.*'; if ($p) { $txtOstPath.Text = $p } })
$btnBrowseRepairPst.Add_Click({ $p = Select-SuiteFile 'Outlook Data Files (*.pst)|*.pst|All files (*.*)|*.*'; if ($p) { $txtRepairPstPath.Text = $p } })

# --- PST Export ---
$btnExportPst.Add_Click({
    $params = @{}
    if ($txtPstMailbox.Text) { $params.MailboxName = $txtPstMailbox.Text }
    if ($txtPstOutDir.Text) { $params.OutputDirectory = $txtPstOutDir.Text }
    Invoke-GuiAction -Command 'Export-OutlookPST' -Parameters $params -BusyText 'Exporting mailbox to PST...'
})

# --- Extract Emails ---
$btnExtractEmails.Add_Click({
    if (-not $txtExtractPstPath.Text) {
        [System.Windows.MessageBox]::Show('Enter or browse to a PST file first.', 'PST required', 'OK', 'Warning') | Out-Null
        return
    }
    $params = @{
        PstPath = $txtExtractPstPath.Text
        Format = $cmbExtractFormat.SelectedItem.Content.ToString()
    }
    if ($txtExtractOutDir.Text) { $params.OutputDirectory = $txtExtractOutDir.Text }
    Invoke-GuiAction -Command 'Export-PstEmails' -Parameters $params -BusyText 'Extracting emails from PST...'
})

# --- Outlook Fixes ---
$btnFixSync.Add_Click({
    Invoke-GuiAction -Command 'Repair-OutlookSync' -BusyText 'Fixing sync issues...'
})

$btnKillAllSessions.Add_Click({
    Invoke-GuiAction -Command 'Stop-AllOutlookSessions' -BusyText 'Stopping all Outlook sessions...'
})

$btnSafeMode.Add_Click({
    Invoke-GuiAction -Command 'Invoke-OutlookSafeMode' -BusyText 'Launching safe mode...'
})

$btnRebuildOst.Add_Click({
    $params = @{}
    if ($txtOstPath.Text) { $params.OstPath = $txtOstPath.Text }
    Invoke-GuiAction -Command 'Repair-OutlookOst' -Parameters $params -BusyText 'Rebuilding OST...'
})

$btnClearNewOutlookCache.Add_Click({
    Invoke-GuiAction -Command 'Clear-NewOutlookCache' -BusyText 'Clearing new Outlook cache...'
})

$btnFullResetNewOutlook.Add_Click({
    Invoke-GuiAction -Command 'Clear-NewOutlookCache' -Parameters @{ FullReset = $true } -BusyText 'Fully resetting new Outlook...'
})

$btnRestoreNewOutlookCache.Add_Click({
    Invoke-GuiAction -Command 'Restore-NewOutlookCache' -BusyText 'Restoring new Outlook cache backup...'
})

$btnRepairPst.Add_Click({
    if (-not $txtRepairPstPath.Text) {
        [System.Windows.MessageBox]::Show('Enter or browse to a PST file first.', 'PST required', 'OK', 'Warning') | Out-Null
        return
    }
    Invoke-GuiAction -Command 'Repair-PstFile' -Parameters @{ PstPath = $txtRepairPstPath.Text } -BusyText 'Running scanpst on a copy...'
})

$btnResetNavPane.Add_Click({
    Invoke-GuiAction -Command 'Reset-OutlookNavPane' -BusyText 'Resetting navigation pane...'
})

$btnListCredentials.Add_Click({
    $params = @{}
    if ($txtCredentialEmail.Text) { $params.EmailAddress = $txtCredentialEmail.Text }
    Invoke-GuiAction -Command 'Show-OutlookOAuthCredentials' -Parameters $params -BusyText 'Listing cached credentials...'
})

$btnClearCredential.Add_Click({
    if (-not $txtCredentialEmail.Text) {
        [System.Windows.MessageBox]::Show('Enter the email address of the account to clear first.', 'Email required', 'OK', 'Warning') | Out-Null
        return
    }
    Invoke-GuiAction -Command 'Clear-OutlookOAuthCredential' -Parameters @{ EmailAddress = $txtCredentialEmail.Text } -BusyText 'Clearing cached credential...'
})

# --- Office Repair ---
$btnQuickRepair.Add_Click({
    Invoke-GuiAction -Command 'Invoke-OfficeRepair' -BusyText 'Running Quick Repair...'
})
$btnOnlineRepair.Add_Click({
    Invoke-GuiAction -Command 'Invoke-OfficeRepair' -Parameters @{ Online = $true } -BusyText 'Running Online Repair...'
})
$btnSara.Add_Click({
    Invoke-GuiAction -Command 'Open-SaraSupportTool' -BusyText 'Opening SaRA...'
})

[void]$window.ShowDialog()

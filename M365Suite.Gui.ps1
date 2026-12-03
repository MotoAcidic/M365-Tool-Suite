#Requires -Version 5.1
<#
.SYNOPSIS
WPF front end for the M365 Tool Suite. Same modules/logic as M365Suite.ps1 (the
console menu) -- three screens: a home screen of category cards, a category's
task list, and a task's step wizard (numbered steps, Back/Next). Shared
activity log and dry-run toggle stay visible throughout. Runs each action on a
background STA runspace so the window stays responsive.

.EXAMPLE
.\M365Suite.Gui.ps1
#>
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms

$ModulesRoot = Join-Path $PSScriptRoot 'modules'

# ============================================================================
# Scenario data -- single source of truth for both the sidebar and the step
# wizard. Add a new fix by adding an entry here; nothing else needs to change.
#
# Field types: Text | FilePicker | FolderPicker | Combo
# A step with Command = $null is purely informational (no Run button).
# Step.Parameters holds fixed parameter values (e.g. -FullReset); field values
# are merged on top of those when the step runs.
# ============================================================================
$script:Scenarios = @(
    [ordered]@{
        Category = 'Outlook'
        Title = 'Export mailbox to PST'
        SharedFields = @()
        Steps = @(
            @{
                Title = 'Choose mailbox and destination'
                Description = 'Exports a mailbox to a new dated PST via classic Outlook COM automation. Requires classic (Win32) Outlook.'
                Fields = @(
                    @{ Name = 'MailboxName'; Label = "Mailbox/store name (blank = profile's default mailbox)"; Type = 'Text' }
                    @{ Name = 'OutputDirectory'; Label = 'Output directory (blank = .\exports)'; Type = 'FolderPicker' }
                )
                Command = 'Export-OutlookPST'
                RunLabel = 'Export mailbox to PST'
            }
        )
    }
    [ordered]@{
        Category = 'Outlook'
        Title = 'Extract emails from a PST'
        SharedFields = @()
        Steps = @(
            @{
                Title = 'Choose the PST and export format'
                Description = 'Pulls individual emails back out of an existing PST to .msg and/or .eml, mirroring its folder structure. Read-only against the source PST.'
                Fields = @(
                    @{ Name = 'PstPath'; Label = 'PST file to extract from'; Type = 'FilePicker'; Filter = 'Outlook Data Files (*.pst)|*.pst|All files (*.*)|*.*' }
                    @{ Name = 'OutputDirectory'; Label = 'Output directory (blank = .\exports\emails)'; Type = 'FolderPicker' }
                    @{ Name = 'Format'; Label = 'Format'; Type = 'Combo'; Items = @('Msg', 'Eml', 'Both'); Default = 'Msg' }
                )
                Command = 'Export-PstEmails'
                RunLabel = 'Extract emails'
            }
        )
    }
    [ordered]@{
        Category = 'Outlook'
        Title = "Won't sync / new mail missing"
        SharedFields = @()
        Steps = @(
            @{ Title = 'Close all Outlook sessions'; Description = 'Closes every running Outlook process (classic and new) before resetting anything.'; Fields = @(); Command = 'Stop-AllOutlookSessions'; RunLabel = 'Kill all sessions' }
            @{ Title = 'Reset the right client'; Description = 'Detects which Outlook client(s) are installed and resets the right one: classic OST rebuild, new Outlook cache reset, or both.'; Fields = @(); Command = 'Repair-OutlookSync'; RunLabel = 'Fix sync issues' }
            @{ Title = 'Relaunch and verify'; Description = 'Relaunches new Outlook (classic: reopen it yourself). Check whether mail is syncing now -- this can take a while to catch up on large mailboxes.'; Fields = @(); Command = 'Start-NewOutlook'; RunLabel = 'Launch new Outlook' }
        )
    }
    [ordered]@{
        Category = 'Outlook'
        Title = 'Sign-in hangs or loops'
        SharedFields = @(
            @{ Name = 'EmailAddress'; Label = 'Filter by email address (blank = show everything Outlook/OAuth-related)'; Type = 'Text' }
        )
        Steps = @(
            @{
                Title = 'Review and clear cached credentials'
                Description = {
                    param($Shared)
                    $text = "Lists Windows Credential Manager entries related to sign-in tokens. Select one and remove it to force a clean sign-in prompt next time -- this is the fix for the well-documented 'sign-in hangs after completing the provider's login' issue."
                    if (Test-IsGmailAddress $Shared['EmailAddress']) {
                        $text += " Note: some Gmail/Google Workspace accounts have been seen to never complete sign-in in new Outlook at all, even after this fix. If clearing the credential doesn't resolve it, classic Outlook (if installed) is a working fallback for that account."
                    }
                    return $text
                }
                Type = 'CredentialManager'
                Fields = @()
                Command = $null
            }
            @{
                Title = 'Try signing in again'
                Description = {
                    param($Shared)
                    $text = "Relaunch Outlook and sign in again. If it still hangs, revoke the app's access from the provider's own security settings (e.g. Google Account > Security > Third-party access) to force a fully fresh consent, then retry."
                    if (Test-IsGmailAddress $Shared['EmailAddress']) {
                        $text += " Still hanging after all of that? This has been seen as a persistent, account-specific limitation of new Outlook's Gmail integration -- not something clearing credentials or re-consenting fixes. Add this account in classic Outlook instead; it does not have this issue."
                    }
                    return $text
                }
                Fields = @()
                Command = $null
            }
        )
    }
    [ordered]@{
        Category = 'Outlook'
        Title = 'Kill all Outlook sessions'
        SharedFields = @()
        Steps = @(
            @{ Title = 'Stop every Outlook process'; Description = 'Kills classic (OUTLOOK.EXE) and new Outlook processes, whichever are running. No cache reset -- just unsticks a hung session.'; Fields = @(); Command = 'Stop-AllOutlookSessions'; RunLabel = 'Kill all sessions' }
        )
    }
    [ordered]@{
        Category = 'Outlook'
        Title = 'Safe mode + add-ins (classic)'
        SharedFields = @()
        Steps = @(
            @{ Title = 'Launch in safe mode'; Description = 'Launches classic Outlook with add-ins disabled, and lists registered COM add-ins so you can see what might be causing a crash-on-launch.'; Fields = @(); Command = 'Invoke-OutlookSafeMode'; RunLabel = 'Launch safe mode' }
        )
    }
    [ordered]@{
        Category = 'Outlook'
        Title = 'Rebuild OST (classic)'
        SharedFields = @()
        Steps = @(
            @{
                Title = 'Rebuild the OST'
                Description = 'Closes Outlook, renames (never deletes) the OST so it rebuilds fresh from the server. Can take a while on large mailboxes.'
                Fields = @( @{ Name = 'OstPath'; Label = 'OST path (blank = auto-detect under %LOCALAPPDATA%\Microsoft\Outlook)'; Type = 'FilePicker'; Filter = 'Outlook Offline Data Files (*.ost)|*.ost|All files (*.*)|*.*' } )
                Command = 'Repair-OutlookOst'
                RunLabel = 'Rebuild OST'
            }
        )
    }
    [ordered]@{
        Category = 'Outlook'
        Title = 'Clear new Outlook cache'
        SharedFields = @()
        Steps = @(
            @{ Title = 'Clear the mail cache'; Description = "Closes new Outlook and resets only its mail cache (LocalCache) -- keeps your account signed in. Fixes most stale/won't-sync issues."; Fields = @(); Command = 'Clear-NewOutlookCache'; RunLabel = 'Clear cache' }
        )
    }
    [ordered]@{
        Category = 'Outlook'
        Title = 'Full reset new Outlook'
        SharedFields = @()
        Steps = @(
            @{ Title = 'Full reset'; Description = "Also clears LocalState (account/sign-in configuration) -- you'll need to re-add the account afterward, and it may sit on a blank screen until you do. Use this only when a plain cache clear didn't help."; Fields = @(); Command = 'Clear-NewOutlookCache'; RunLabel = 'Full reset'; Parameters = @{ FullReset = $true } }
        )
    }
    [ordered]@{
        Category = 'Outlook'
        Title = 'Undo cache clear/reset'
        SharedFields = @()
        Steps = @(
            @{ Title = 'Restore the backup'; Description = 'Finds the most recent ".old-<timestamp>" backup for LocalCache/LocalState, discards whatever new Outlook rebuilt in its place, and restores the backup.'; Fields = @(); Command = 'Restore-NewOutlookCache'; RunLabel = 'Undo last cache clear/reset' }
        )
    }
    [ordered]@{
        Category = 'Outlook'
        Title = 'Repair PST file (classic)'
        SharedFields = @()
        Steps = @(
            @{
                Title = 'Run the Inbox Repair Tool'
                Description = 'Runs scanpst.exe against a COPY of the PST -- never the original.'
                Fields = @( @{ Name = 'PstPath'; Label = 'PST file to repair'; Type = 'FilePicker'; Filter = 'Outlook Data Files (*.pst)|*.pst|All files (*.*)|*.*' } )
                Command = 'Repair-PstFile'
                RunLabel = 'Repair PST'
            }
        )
    }
    [ordered]@{
        Category = 'Outlook'
        Title = 'Reset navigation pane (classic)'
        SharedFields = @()
        Steps = @(
            @{ Title = 'Reset the nav pane'; Description = 'Launches classic Outlook with /resetnavpane to fix a corrupt navigation pane.'; Fields = @(); Command = 'Reset-OutlookNavPane'; RunLabel = 'Reset navigation pane' }
        )
    }
    [ordered]@{
        Category = 'Office'
        Title = 'Quick Repair'
        SharedFields = @()
        Steps = @( @{ Title = 'Run Quick Repair'; Description = 'Fast, local repair via Click-to-Run. Closes all Office apps.'; Fields = @(); Command = 'Invoke-OfficeRepair'; RunLabel = 'Run Quick Repair' } )
    }
    [ordered]@{
        Category = 'Office'
        Title = 'Online Repair'
        SharedFields = @()
        Steps = @( @{ Title = 'Run Online Repair'; Description = 'Slower, reinstalls Office components -- needs network. Closes all Office apps.'; Fields = @(); Command = 'Invoke-OfficeRepair'; RunLabel = 'Run Online Repair'; Parameters = @{ Online = $true } } )
    }
    [ordered]@{
        Category = 'Office'
        Title = 'Support and Recovery Assistant'
        SharedFields = @()
        Steps = @( @{ Title = 'Open SaRA'; Description = "Opens the Microsoft Support and Recovery Assistant download page as a guided fallback for problems this suite doesn't automate."; Fields = @(); Command = 'Open-SaraSupportTool'; RunLabel = 'Open SaRA' } )
    }
    [ordered]@{
        Category = 'Word'
        Title = 'Word fixes'
        SharedFields = @()
        Steps = @( @{ Title = 'Not yet built'; Description = 'No Word-specific fixes yet -- use Office > Quick/Online Repair in the meantime.'; Fields = @(); Command = 'Show-WordModuleStatus'; RunLabel = 'Check status' } )
    }
    [ordered]@{
        Category = 'Excel'
        Title = 'Excel fixes'
        SharedFields = @()
        Steps = @( @{ Title = 'Not yet built'; Description = 'No Excel-specific fixes yet -- use Office > Quick/Online Repair in the meantime.'; Fields = @(); Command = 'Show-ExcelModuleStatus'; RunLabel = 'Check status' } )
    }
)

# ============================================================================
# Window shell
# ============================================================================
[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="M365 Tool Suite" Height="760" Width="1150" MinHeight="600" MinWidth="950"
        WindowStartupLocation="CenterScreen" FontFamily="Segoe UI" FontSize="13" Background="#FFF8FAFC">
    <Window.Resources>
        <!-- Dark palette -->
        <SolidColorBrush x:Key="PageBg" Color="#FF070B14"/>
        <SolidColorBrush x:Key="PanelBg" Color="#FF1C2740"/>
        <SolidColorBrush x:Key="PanelBgHover" Color="#FF27365A"/>
        <SolidColorBrush x:Key="BorderSubtle" Color="#FF3B4C72"/>
        <SolidColorBrush x:Key="PanelEdgeHighlight" Color="#FF4A5D87"/>
        <SolidColorBrush x:Key="TextPrimary" Color="#FFF1F5F9"/>
        <SolidColorBrush x:Key="TextMuted" Color="#FF8DA0BC"/>
        <SolidColorBrush x:Key="AccentBlue" Color="#FF3B82F6"/>
        <SolidColorBrush x:Key="AccentGreen" Color="#FF10B981"/>
        <SolidColorBrush x:Key="AccentRed" Color="#FFEF4444"/>

        <!-- Gradient fills: button backgrounds and the header accent get a
             diagonal gradient instead of a flat color for a richer look. -->
        <LinearGradientBrush x:Key="BlueGradient" StartPoint="0,0" EndPoint="1,1">
            <GradientStop Color="#FF60A5FA" Offset="0"/>
            <GradientStop Color="#FF2563EB" Offset="1"/>
        </LinearGradientBrush>
        <LinearGradientBrush x:Key="GreenGradient" StartPoint="0,0" EndPoint="1,1">
            <GradientStop Color="#FF34D399" Offset="0"/>
            <GradientStop Color="#FF059669" Offset="1"/>
        </LinearGradientBrush>
        <LinearGradientBrush x:Key="RedGradient" StartPoint="0,0" EndPoint="1,1">
            <GradientStop Color="#FFF87171" Offset="0"/>
            <GradientStop Color="#FFDC2626" Offset="1"/>
        </LinearGradientBrush>

        <!-- Card depth: a soft resting shadow that intensifies on hover,
             giving cards a subtle "lift" without needing any animation.
             (Animating a shared StaticResource brush/effect would bleed
             across every element using it; swapping the whole Effect
             reference via a Trigger Setter has no such risk.) -->
        <DropShadowEffect x:Key="ShadowRest" Color="#FF000000" BlurRadius="14" ShadowDepth="3" Opacity="0.35" Direction="270"/>
        <DropShadowEffect x:Key="ShadowHover" Color="#FF3B82F6" BlurRadius="26" ShadowDepth="4" Opacity="0.45" Direction="270"/>
        <DropShadowEffect x:Key="ShadowPanel" Color="#FF000000" BlurRadius="20" ShadowDepth="4" Opacity="0.4" Direction="270"/>

        <Style TargetType="Button">
            <Setter Property="Padding" Value="10,6"/>
            <Setter Property="Margin" Value="0,4,0,4"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Background" Value="{StaticResource BorderSubtle}"/>
            <Setter Property="Foreground" Value="{StaticResource TextPrimary}"/>
            <Setter Property="BorderThickness" Value="0"/>
        </Style>
        <Style TargetType="TextBox">
            <Setter Property="Padding" Value="8,7"/>
            <Setter Property="Background" Value="{StaticResource PageBg}"/>
            <Setter Property="Foreground" Value="{StaticResource TextPrimary}"/>
            <Setter Property="CaretBrush" Value="{StaticResource TextPrimary}"/>
            <Setter Property="BorderBrush" Value="{StaticResource BorderSubtle}"/>
            <Setter Property="BorderThickness" Value="1"/>
        </Style>
        <Style TargetType="ComboBox">
            <Setter Property="Padding" Value="8,7"/>
            <Setter Property="Background" Value="{StaticResource PageBg}"/>
            <Setter Property="Foreground" Value="{StaticResource TextPrimary}"/>
            <Setter Property="BorderBrush" Value="{StaticResource BorderSubtle}"/>
            <Setter Property="BorderThickness" Value="1"/>
        </Style>
        <Style TargetType="CheckBox">
            <Setter Property="Foreground" Value="{StaticResource TextPrimary}"/>
        </Style>
        <Style TargetType="Label">
            <Setter Property="Foreground" Value="{StaticResource TextPrimary}"/>
        </Style>
        <Style x:Key="LinkButton" TargetType="Button">
            <Setter Property="Background" Value="Transparent"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="Foreground" Value="{StaticResource AccentBlue}"/>
            <Setter Property="Padding" Value="0"/>
            <Setter Property="Margin" Value="0"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <TextBlock Text="{TemplateBinding Content}" TextDecorations="Underline" Foreground="{TemplateBinding Foreground}"/>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
        <Style x:Key="CategoryCard" TargetType="Border">
            <Setter Property="Background" Value="{StaticResource PanelBg}"/>
            <Setter Property="BorderBrush" Value="{StaticResource BorderSubtle}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="CornerRadius" Value="12"/>
            <Setter Property="Width" Value="270"/>
            <Setter Property="Height" Value="168"/>
            <Setter Property="Margin" Value="0,0,18,18"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Effect" Value="{StaticResource ShadowRest}"/>
            <Style.Triggers>
                <Trigger Property="IsMouseOver" Value="True">
                    <Setter Property="BorderBrush" Value="{StaticResource AccentBlue}"/>
                    <Setter Property="Background" Value="{StaticResource PanelBgHover}"/>
                    <Setter Property="Effect" Value="{StaticResource ShadowHover}"/>
                </Trigger>
            </Style.Triggers>
        </Style>
        <Style x:Key="TaskCard" TargetType="Border">
            <Setter Property="Background" Value="{StaticResource PanelBg}"/>
            <Setter Property="BorderBrush" Value="{StaticResource BorderSubtle}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="CornerRadius" Value="12"/>
            <Setter Property="Width" Value="300"/>
            <Setter Property="Height" Value="168"/>
            <Setter Property="Margin" Value="0,0,18,18"/>
            <Setter Property="Padding" Value="20"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Effect" Value="{StaticResource ShadowRest}"/>
            <Style.Triggers>
                <Trigger Property="IsMouseOver" Value="True">
                    <Setter Property="BorderBrush" Value="{StaticResource AccentBlue}"/>
                    <Setter Property="Background" Value="{StaticResource PanelBgHover}"/>
                    <Setter Property="Effect" Value="{StaticResource ShadowHover}"/>
                </Trigger>
            </Style.Triggers>
        </Style>
        <Style x:Key="TaskRow" TargetType="Border">
            <Setter Property="Background" Value="{StaticResource PanelBg}"/>
            <Setter Property="BorderBrush" Value="{StaticResource BorderSubtle}"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="CornerRadius" Value="10"/>
            <Setter Property="Padding" Value="18,14"/>
            <Setter Property="Margin" Value="0,0,0,12"/>
            <Setter Property="Cursor" Value="Hand"/>
            <Setter Property="Effect" Value="{StaticResource ShadowRest}"/>
            <Style.Triggers>
                <Trigger Property="IsMouseOver" Value="True">
                    <Setter Property="BorderBrush" Value="{StaticResource AccentBlue}"/>
                    <Setter Property="Background" Value="{StaticResource PanelBgHover}"/>
                    <Setter Property="Effect" Value="{StaticResource ShadowHover}"/>
                </Trigger>
            </Style.Triggers>
        </Style>
        <Style TargetType="DataGridColumnHeader">
            <Setter Property="Background" Value="{StaticResource BorderSubtle}"/>
            <Setter Property="Foreground" Value="{StaticResource TextPrimary}"/>
            <Setter Property="Padding" Value="10,8"/>
            <Setter Property="BorderBrush" Value="{StaticResource BorderSubtle}"/>
            <Setter Property="BorderThickness" Value="0,0,1,1"/>
        </Style>
        <Style TargetType="DataGridCell">
            <Setter Property="Foreground" Value="{StaticResource TextPrimary}"/>
            <Setter Property="BorderThickness" Value="0"/>
            <Setter Property="Padding" Value="10,6"/>
            <Style.Triggers>
                <Trigger Property="IsSelected" Value="True">
                    <Setter Property="Background" Value="{StaticResource AccentBlue}"/>
                </Trigger>
            </Style.Triggers>
        </Style>
        <Style TargetType="DataGridRow">
            <Setter Property="Background" Value="{StaticResource PanelBg}"/>
        </Style>
        <Style TargetType="DataGrid">
            <Setter Property="AutoGenerateColumns" Value="False"/>
            <Setter Property="CanUserAddRows" Value="False"/>
            <Setter Property="CanUserDeleteRows" Value="False"/>
            <Setter Property="IsReadOnly" Value="True"/>
            <Setter Property="SelectionMode" Value="Single"/>
            <Setter Property="SelectionUnit" Value="FullRow"/>
            <Setter Property="GridLinesVisibility" Value="Horizontal"/>
            <Setter Property="HorizontalGridLinesBrush" Value="{StaticResource BorderSubtle}"/>
            <Setter Property="RowHeaderWidth" Value="0"/>
            <Setter Property="Background" Value="{StaticResource PanelBg}"/>
            <Setter Property="RowBackground" Value="{StaticResource PanelBg}"/>
            <Setter Property="AlternatingRowBackground" Value="{StaticResource PanelBgHover}"/>
            <Setter Property="BorderBrush" Value="{StaticResource BorderSubtle}"/>
            <Setter Property="BorderThickness" Value="1"/>
        </Style>
    </Window.Resources>
    <DockPanel LastChildFill="True">
        <Border DockPanel.Dock="Top" Background="{StaticResource PanelBg}" BorderBrush="{StaticResource BorderSubtle}" BorderThickness="0,0,0,1" Padding="20,14">
            <DockPanel>
                <StackPanel Orientation="Horizontal" DockPanel.Dock="Left">
                    <Border Width="5" Height="24" Background="{StaticResource BlueGradient}" CornerRadius="3" Margin="0,0,12,0"/>
                    <TextBlock Text="M365 Tool Suite" FontSize="18" FontWeight="Bold" Foreground="{StaticResource TextPrimary}" VerticalAlignment="Center"/>
                </StackPanel>
                <StackPanel Orientation="Horizontal" HorizontalAlignment="Right">
                    <TextBlock x:Name="lblStatus" Text="Idle" VerticalAlignment="Center" Foreground="{StaticResource TextMuted}" Margin="0,0,16,0"/>
                    <CheckBox x:Name="chkDryRun" Content="Dry-run (report only)" VerticalAlignment="Center"/>
                </StackPanel>
            </DockPanel>
        </Border>

        <Border DockPanel.Dock="Bottom" Background="{StaticResource PageBg}" BorderBrush="{StaticResource BorderSubtle}" BorderThickness="0,1,0,0" Height="200">
            <DockPanel Margin="20,10,20,10">
                <StackPanel DockPanel.Dock="Top" Orientation="Horizontal" Margin="2,0,0,8">
                    <Ellipse Width="10" Height="10" Fill="#FFEF4444" Margin="0,0,6,0"/>
                    <Ellipse Width="10" Height="10" Fill="#FFF59E0B" Margin="0,0,6,0"/>
                    <Ellipse Width="10" Height="10" Fill="#FF10B981" Margin="0,0,12,0"/>
                    <TextBlock Text="Console" FontWeight="SemiBold" Foreground="{StaticResource TextMuted}" VerticalAlignment="Center"/>
                </StackPanel>
                <TextBox x:Name="txtLog" IsReadOnly="True" FontFamily="Consolas" FontSize="11" BorderThickness="0"
                         VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto"
                         TextWrapping="NoWrap" Background="{StaticResource PageBg}" Foreground="{StaticResource TextPrimary}" Padding="4"/>
            </DockPanel>
        </Border>

        <Border DockPanel.Dock="Left" Width="84" Background="{StaticResource PanelBg}" BorderBrush="{StaticResource BorderSubtle}" BorderThickness="0,0,1,0">
            <StackPanel x:Name="railHost" Margin="0,14,0,0"/>
        </Border>

        <Grid>
        <Border x:Name="mainArea" Background="{StaticResource PageBg}" Padding="28">

            <!-- ============== HOME SCREEN ============== -->
            <Grid>
            <StackPanel x:Name="homeScreen" Visibility="Visible">
                <TextBlock Text="What do you need help with?" FontSize="24" FontWeight="Bold" Foreground="{StaticResource TextPrimary}" Margin="0,0,0,4"/>
                <TextBlock Text="Pick a category to see its fixes." Foreground="{StaticResource TextMuted}" Margin="0,0,0,24"/>
                <WrapPanel x:Name="categoryCardHost"/>
            </StackPanel>

            <!-- ============== CATEGORY SCREEN ============== -->
            <DockPanel x:Name="categoryScreen" Visibility="Collapsed">
                <StackPanel DockPanel.Dock="Top" Margin="0,0,0,22">
                    <Button x:Name="btnBackToHome" Content="&#8592; Home" Style="{StaticResource LinkButton}" HorizontalAlignment="Left" Margin="0,0,0,14"/>
                    <StackPanel Orientation="Horizontal" Margin="0,0,0,18">
                        <ContentControl x:Name="categoryTitleBadgeHost" Margin="0,0,14,0"/>
                        <StackPanel VerticalAlignment="Center">
                            <TextBlock x:Name="lblCategoryTitle" FontSize="26" FontWeight="Bold" Foreground="{StaticResource TextPrimary}"/>
                            <TextBlock x:Name="lblCategoryCount" Foreground="{StaticResource TextMuted}" FontSize="12" Margin="0,2,0,0"/>
                        </StackPanel>
                    </StackPanel>
                    <Border Height="1" Background="{StaticResource BorderSubtle}"/>
                </StackPanel>
                <ScrollViewer VerticalScrollBarVisibility="Auto">
                    <WrapPanel x:Name="taskRowHost"/>
                </ScrollViewer>
            </DockPanel>

            <!-- ============== WIZARD SCREEN ============== -->
            <Border x:Name="wizardScreen" Background="{StaticResource PanelBg}" BorderBrush="{StaticResource BorderSubtle}" BorderThickness="1" CornerRadius="12" Padding="28" Visibility="Collapsed" Effect="{StaticResource ShadowPanel}">
                <DockPanel>
                    <StackPanel DockPanel.Dock="Top" Margin="0,0,0,16">
                        <Button x:Name="btnBackToCategory" Style="{StaticResource LinkButton}" HorizontalAlignment="Left" Margin="0,0,0,10"/>
                        <TextBlock x:Name="lblScenarioTitle" FontSize="20" FontWeight="Bold" Foreground="{StaticResource TextPrimary}"/>
                        <StackPanel x:Name="stepPillsHost" Orientation="Horizontal" Margin="0,10,0,0"/>
                        <TextBlock x:Name="lblStepProgress" Foreground="{StaticResource TextMuted}" Margin="0,8,0,0"/>
                    </StackPanel>

                    <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" HorizontalAlignment="Right" Margin="0,16,0,0">
                        <Button x:Name="btnBack" Content="Back" Width="90" Margin="0,0,8,0"/>
                        <Button x:Name="btnNext" Content="Next" Width="90" Background="{StaticResource BlueGradient}" Foreground="White"/>
                    </StackPanel>

                    <ScrollViewer VerticalScrollBarVisibility="Auto">
                        <StackPanel>
                            <TextBlock x:Name="txtStepDescription" TextWrapping="Wrap" Foreground="#FFCBD5E1" Margin="0,0,0,16"/>
                            <StackPanel x:Name="sharedFieldsHost" Margin="0,0,0,4"/>
                            <StackPanel x:Name="stepFieldsHost" Margin="0,0,0,8"/>
                            <Button x:Name="btnRunStep" Content="Run this step" HorizontalAlignment="Left" Padding="20,11" FontSize="14" FontWeight="SemiBold" Background="{StaticResource GreenGradient}" Foreground="White"/>

                            <StackPanel x:Name="credentialManagerHost" Visibility="Collapsed">
                                <DataGrid x:Name="dgCredentials" Height="260" Margin="0,0,0,12">
                                    <DataGrid.Columns>
                                        <DataGridTextColumn Header="Target" Binding="{Binding Target}" Width="2*"/>
                                        <DataGridTextColumn Header="Type" Binding="{Binding Type}" Width="*"/>
                                        <DataGridTextColumn Header="User" Binding="{Binding User}" Width="2*"/>
                                    </DataGrid.Columns>
                                </DataGrid>
                                <StackPanel Orientation="Horizontal">
                                    <Button x:Name="btnRefreshCredentials" Content="Refresh" Padding="14,8"/>
                                    <Button x:Name="btnDeleteCredential" Content="Remove selected credential" Padding="14,8" Margin="8,4,0,4" Background="{StaticResource RedGradient}" Foreground="White"/>
                                </StackPanel>
                            </StackPanel>
                        </StackPanel>
                    </ScrollViewer>
                </DockPanel>
            </Border>
            </Grid>
        </Border>

        <!-- Centered loading overlay (not a corner status text): covers the
             content area only, leaving the rail/header/console visible. -->
        <Border x:Name="loadingOverlay" Background="#CC070B14" Visibility="Collapsed">
            <Border Background="{StaticResource PanelBg}" BorderBrush="{StaticResource BorderSubtle}" BorderThickness="1"
                    CornerRadius="12" Padding="36,32" HorizontalAlignment="Center" VerticalAlignment="Center" Effect="{StaticResource ShadowPanel}">
                <StackPanel HorizontalAlignment="Center">
                    <StackPanel x:Name="loadingDotsHost" Orientation="Horizontal" HorizontalAlignment="Center" Margin="0,0,0,18"/>
                    <TextBlock x:Name="lblLoadingText" Foreground="{StaticResource TextPrimary}" FontSize="14" FontWeight="SemiBold" HorizontalAlignment="Center"/>
                </StackPanel>
            </Border>
        </Border>
        </Grid>
    </DockPanel>
</Window>
'@

$reader = New-Object System.Xml.XmlNodeReader $xaml
$window = [Windows.Markup.XamlReader]::Load($reader)

foreach ($name in @(
    'chkDryRun', 'lblStatus', 'txtLog', 'mainArea', 'railHost',
    'loadingOverlay', 'loadingDotsHost', 'lblLoadingText',
    'homeScreen', 'categoryCardHost',
    'categoryScreen', 'btnBackToHome', 'categoryTitleBadgeHost', 'lblCategoryTitle', 'lblCategoryCount', 'taskRowHost',
    'wizardScreen', 'btnBackToCategory', 'lblScenarioTitle', 'stepPillsHost', 'lblStepProgress',
    'btnBack', 'btnNext', 'txtStepDescription', 'sharedFieldsHost', 'stepFieldsHost', 'btnRunStep',
    'credentialManagerHost', 'dgCredentials', 'btnRefreshCredentials', 'btnDeleteCredential'
)) {
    Set-Variable -Name $name -Value $window.FindName($name)
}

$script:CategoryInfo = [ordered]@{
    Outlook = 'Mailbox export, sync issues, sign-in problems, OST/PST repair, and more.'
    Office  = 'Quick/Online Repair, Support and Recovery Assistant.'
    Word    = 'Word-specific fixes.'
    Excel   = 'Excel-specific fixes.'
}
# Office-brand-ish accent per category -- used for the home screen's icon
# badges and the category-color stripe on each task row.
$script:CategoryColor = @{
    Outlook = '#FF0078D4'
    Office  = '#FFD83B01'
    Word    = '#FF2B579A'
    Excel   = '#FF217346'
}
# Explicit short codes rather than "first letter" -- Outlook and Office both
# start with O, which would otherwise put an identical letter on two
# differently-colored badges.
$script:CategoryBadgeText = @{
    Outlook = 'Ou'
    Office  = 'Of'
    Word    = 'W'
    Excel   = 'Xl'
}
$script:CurrentCategory = $null

function New-MailIcon {
    <#
    Simple envelope: a rounded rectangle outline + a V-shaped flap polyline.
    Built from basic shape primitives with explicit coordinates (not an icon
    font glyph) -- guaranteed to render exactly as drawn, no codepoint/font
    availability to get wrong.
    #>
    $canvas = New-Object System.Windows.Controls.Canvas
    $canvas.Width = 20
    $canvas.Height = 17

    $rect = New-Object System.Windows.Shapes.Rectangle
    $rect.Width = 20; $rect.Height = 13
    $rect.RadiusX = 2; $rect.RadiusY = 2
    $rect.Stroke = [System.Windows.Media.Brushes]::White
    $rect.StrokeThickness = 1.6
    [System.Windows.Controls.Canvas]::SetTop($rect, 4)
    [void]$canvas.Children.Add($rect)

    $flap = New-Object System.Windows.Shapes.Polyline
    $flap.Stroke = [System.Windows.Media.Brushes]::White
    $flap.StrokeThickness = 1.6
    $flap.StrokeLineJoin = 'Round'
    $pts = New-Object System.Windows.Media.PointCollection
    [void]$pts.Add([System.Windows.Point]::new(1, 5))
    [void]$pts.Add([System.Windows.Point]::new(10, 14))
    [void]$pts.Add([System.Windows.Point]::new(19, 5))
    $flap.Points = $pts
    [void]$canvas.Children.Add($flap)

    return $canvas
}

function New-GridIcon {
    <# 2x2 grid of filled rounded squares -- "apps/suite" motif for Office. #>
    $canvas = New-Object System.Windows.Controls.Canvas
    $canvas.Width = 18
    $canvas.Height = 18

    foreach ($pos in @(@(0, 0), @(10, 0), @(0, 10), @(10, 10))) {
        $sq = New-Object System.Windows.Shapes.Rectangle
        $sq.Width = 8; $sq.Height = 8
        $sq.RadiusX = 2; $sq.RadiusY = 2
        $sq.Fill = [System.Windows.Media.Brushes]::White
        [System.Windows.Controls.Canvas]::SetLeft($sq, $pos[0])
        [System.Windows.Controls.Canvas]::SetTop($sq, $pos[1])
        [void]$canvas.Children.Add($sq)
    }

    return $canvas
}

function New-DocumentIcon {
    <#
    A page outline with either 3 horizontal lines (Word, text-document motif)
    or a 3x3 grid of lines (Excel, spreadsheet motif).
    #>
    param([switch]$GridLines)

    $canvas = New-Object System.Windows.Controls.Canvas
    $canvas.Width = 18
    $canvas.Height = 20

    $page = New-Object System.Windows.Shapes.Rectangle
    $page.Width = 16; $page.Height = 20
    $page.RadiusX = 2; $page.RadiusY = 2
    $page.Stroke = [System.Windows.Media.Brushes]::White
    $page.StrokeThickness = 1.6
    [System.Windows.Controls.Canvas]::SetLeft($page, 1)
    [void]$canvas.Children.Add($page)

    if ($GridLines) {
        foreach ($x in @(7, 11)) {
            $v = New-Object System.Windows.Shapes.Line
            $v.X1 = $x; $v.X2 = $x; $v.Y1 = 3; $v.Y2 = 17
            $v.Stroke = [System.Windows.Media.Brushes]::White
            $v.StrokeThickness = 1
            [void]$canvas.Children.Add($v)
        }
        foreach ($y in @(8, 13)) {
            $h = New-Object System.Windows.Shapes.Line
            $h.X1 = 3; $h.X2 = 15; $h.Y1 = $y; $h.Y2 = $y
            $h.Stroke = [System.Windows.Media.Brushes]::White
            $h.StrokeThickness = 1
            [void]$canvas.Children.Add($h)
        }
    } else {
        foreach ($y in @(7, 11, 15)) {
            $h = New-Object System.Windows.Shapes.Line
            $h.X1 = 4; $h.X2 = 14; $h.Y1 = $y; $h.Y2 = $y
            $h.Stroke = [System.Windows.Media.Brushes]::White
            $h.StrokeThickness = 1.4
            [void]$canvas.Children.Add($h)
        }
    }

    return $canvas
}

function New-CategoryIcon {
    param([string]$Category)
    switch ($Category) {
        'Outlook' { return New-MailIcon }
        'Office'  { return New-GridIcon }
        'Word'    { return New-DocumentIcon }
        'Excel'   { return New-DocumentIcon -GridLines }
        default   { return New-GridIcon }
    }
}

function New-HomeIcon {
    <# Simple house outline -- roof polyline + body rectangle, same
       basic-primitive approach as the other icons. #>
    $canvas = New-Object System.Windows.Controls.Canvas
    $canvas.Width = 20
    $canvas.Height = 18

    $roof = New-Object System.Windows.Shapes.Polyline
    $roof.Stroke = [System.Windows.Media.Brushes]::White
    $roof.StrokeThickness = 1.6
    $roof.StrokeLineJoin = 'Round'
    $roofPts = New-Object System.Windows.Media.PointCollection
    [void]$roofPts.Add([System.Windows.Point]::new(1, 8))
    [void]$roofPts.Add([System.Windows.Point]::new(10, 1))
    [void]$roofPts.Add([System.Windows.Point]::new(19, 8))
    $roof.Points = $roofPts
    [void]$canvas.Children.Add($roof)

    $body = New-Object System.Windows.Shapes.Rectangle
    $body.Width = 14
    $body.Height = 9
    $body.Stroke = [System.Windows.Media.Brushes]::White
    $body.StrokeThickness = 1.6
    [System.Windows.Controls.Canvas]::SetLeft($body, 3)
    [System.Windows.Controls.Canvas]::SetTop($body, 8)
    [void]$canvas.Children.Add($body)

    return $canvas
}

function New-CategoryBadge {
    <#
    A rounded-square badge with a gradient fill in the category's accent
    color and a simple vector icon (shape primitives, not a font glyph --
    this headless dev session can't visually verify a glyph actually renders;
    a wrong codepoint is a garbled box, worse than no icon at all).
    #>
    param([string]$Category, [int]$Size = 48)

    $badge = New-Object System.Windows.Controls.Border
    $badge.Width = $Size
    $badge.Height = $Size
    $badge.CornerRadius = [System.Windows.CornerRadius]::new($Size * 0.26)

    $baseColor = if ($script:CategoryColor.ContainsKey($Category)) { $script:CategoryColor[$Category] } else { '#FF64748B' }
    $baseColorObj = [System.Windows.Media.ColorConverter]::ConvertFromString($baseColor)
    $lightColorObj = [System.Windows.Media.Color]::FromArgb(255,
        [Math]::Min(255, $baseColorObj.R + 40), [Math]::Min(255, $baseColorObj.G + 40), [Math]::Min(255, $baseColorObj.B + 40))

    $gradient = New-Object System.Windows.Media.LinearGradientBrush
    $gradient.StartPoint = [System.Windows.Point]::new(0, 0)
    $gradient.EndPoint = [System.Windows.Point]::new(1, 1)
    [void]$gradient.GradientStops.Add([System.Windows.Media.GradientStop]::new($lightColorObj, 0))
    [void]$gradient.GradientStops.Add([System.Windows.Media.GradientStop]::new($baseColorObj, 1))
    $badge.Background = $gradient

    $icon = New-CategoryIcon -Category $Category
    $icon.HorizontalAlignment = 'Center'
    $icon.VerticalAlignment = 'Center'
    $badge.Child = $icon

    return $badge
}

$script:BusyBox = @($false)  # single-element array so GetNewClosure'd handlers can still write the real flag back
$script:FieldControls = @{}
$script:CurrentScenario = $null
$script:CurrentStepIndex = 0

# ============================================================================
# Log sink / confirm handler -- identical mechanism to before: close over
# $window and registered inside every background runspace an action runs in.
# ============================================================================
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

$script:LoadingDotTimer = $null

function Show-LoadingOverlay {
    <#
    Centered loading indicator (card + 3 pulsing dots + busy text) instead of
    just a corner status label. Dot animation is driven by toggling Opacity on
    a timer, not a Storyboard -- simple, and each Ellipse here is its own
    freshly-created object, so there's no shared-brush bleed risk.
    #>
    param([string]$Text)

    $lblLoadingText.Text = $Text
    $loadingDotsHost.Children.Clear()
    $dots = @()
    for ($i = 0; $i -lt 3; $i++) {
        $dot = New-Object System.Windows.Shapes.Ellipse
        $dot.Width = 10
        $dot.Height = 10
        $dot.Margin = [System.Windows.Thickness]::new(4, 0, 4, 0)
        $dot.Fill = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.Color]::FromRgb(0x3B, 0x82, 0xF6))
        $dot.Opacity = 0.3
        [void]$loadingDotsHost.Children.Add($dot)
        $dots += $dot
    }
    $loadingOverlay.Visibility = 'Visible'

    Stop-LoadingDotAnimation

    # GetNewClosure() here means the tick body needs locals, not $script:/bare
    # function-name references -- same rule as everywhere else in this file.
    $indexBox = @(0)
    $localDots = $dots
    $timer = New-Object System.Windows.Threading.DispatcherTimer
    $timer.Interval = [TimeSpan]::FromMilliseconds(350)
    $timer.Add_Tick({
        foreach ($d in $localDots) { $d.Opacity = 0.3 }
        $localDots[$indexBox[0] % $localDots.Count].Opacity = 1.0
        $indexBox[0]++
    }.GetNewClosure())
    $timer.Start()
    $script:LoadingDotTimer = $timer
}

function Stop-LoadingDotAnimation {
    if ($script:LoadingDotTimer) {
        $script:LoadingDotTimer.Stop()
        $script:LoadingDotTimer = $null
    }
}

function Hide-LoadingOverlay {
    Stop-LoadingDotAnimation
    $loadingOverlay.Visibility = 'Collapsed'
}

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
        [string]$BusyText = 'Working...',
        [scriptblock]$OnComplete
    )

    if ($script:BusyBox[0]) {
        [System.Windows.MessageBox]::Show('Another action is already running -- wait for it to finish first.', 'Busy', 'OK', 'Information') | Out-Null
        return
    }

    $script:BusyBox[0] = $true
    $mainArea.IsEnabled = $false
    $chkDryRun.IsEnabled = $false
    $lblStatus.Text = $BusyText
    Show-LoadingOverlay -Text $BusyText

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
    # through $script:/$mainArea-style inheritance, or it resolves to $null when it fires.
    $localMainArea = $mainArea
    $localChkDryRun = $chkDryRun
    $localLblStatus = $lblStatus
    $localLogSink = $script:LogSinkClosure
    $localBusyBox = $script:BusyBox
    $localOnComplete = $OnComplete
    $localHideOverlay = ${function:Hide-LoadingOverlay}

    $timer = New-Object System.Windows.Threading.DispatcherTimer
    $timer.Interval = [TimeSpan]::FromMilliseconds(250)
    $timer.Add_Tick({
        if (-not $asyncResult.IsCompleted) { return }
        $timer.Stop()
        $results = $null
        try {
            $results = $ps.EndInvoke($asyncResult)
            foreach ($e in $ps.Streams.Error) {
                & $localLogSink "[ERROR] $($e.ToString())" 'ERROR' $e.ToString()
            }
        } catch {
            & $localLogSink "[ERROR] Action failed: $($_.Exception.Message)" 'ERROR' $_.Exception.Message
        } finally {
            $ps.Dispose()
            $rs.Close()
            $rs.Dispose()
            $localMainArea.IsEnabled = $true
            $localChkDryRun.IsEnabled = $true
            $localLblStatus.Text = 'Idle'
            $localBusyBox[0] = $false
            & $localHideOverlay
        }

        # Runs AFTER the busy flag is cleared above, so an OnComplete that itself
        # calls Invoke-GuiAction (e.g. refreshing a grid after a delete) doesn't
        # immediately trip the "already running" guard. DispatcherTimer ticks
        # already run on the UI thread, so this can touch WPF controls directly.
        if ($localOnComplete) {
            try { & $localOnComplete $results } catch { & $localLogSink "[ERROR] OnComplete failed: $($_.Exception.Message)" 'ERROR' $_.Exception.Message }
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

# ============================================================================
# Step wizard engine
# ============================================================================
function New-FieldPanel {
    <#
    Builds the label+input control for one field definition, registers the
    value-holding control in $script:FieldControls[Name], and returns the panel
    to add to whichever host (shared or per-step) is rendering it.
    #>
    param($FieldDef)

    $panel = New-Object System.Windows.Controls.StackPanel
    $panel.Margin = '0,0,0,12'

    $label = New-Object System.Windows.Controls.TextBlock
    $label.Text = $FieldDef.Label
    $label.FontWeight = 'SemiBold'
    $label.Foreground = [System.Windows.Media.Brushes]::WhiteSmoke
    $label.Margin = '0,0,0,4'
    [void]$panel.Children.Add($label)

    switch ($FieldDef.Type) {
        'Combo' {
            $combo = New-Object System.Windows.Controls.ComboBox
            $combo.HorizontalAlignment = 'Left'
            $combo.MinWidth = 160
            foreach ($item in $FieldDef.Items) {
                $cbi = New-Object System.Windows.Controls.ComboBoxItem
                $cbi.Content = $item
                [void]$combo.Items.Add($cbi)
            }
            $selected = $null
            if ($FieldDef.Default) {
                foreach ($it in $combo.Items) { if ($it.Content -eq $FieldDef.Default) { $selected = $it } }
            }
            if ($selected) { $combo.SelectedItem = $selected } elseif ($combo.Items.Count -gt 0) { $combo.SelectedIndex = 0 }
            [void]$panel.Children.Add($combo)
            $script:FieldControls[$FieldDef.Name] = $combo
        }
        { $_ -in @('FilePicker', 'FolderPicker') } {
            $dock = New-Object System.Windows.Controls.DockPanel
            $textBox = New-Object System.Windows.Controls.TextBox
            $textBox.Margin = '0,0,8,0'
            $browseBtn = New-Object System.Windows.Controls.Button
            $browseBtn.Content = 'Browse...'
            $browseBtn.Width = 90
            [System.Windows.Controls.DockPanel]::SetDock($browseBtn, [System.Windows.Controls.Dock]::Right)

            $capturedField = $FieldDef
            $capturedTextBox = $textBox
            # GetNewClosure() detaches this scriptblock's scope entirely -- not just
            # variables but FUNCTION resolution too, so a bare Select-SuiteFolder/
            # Select-SuiteFile call would fail when the button is actually clicked.
            # Capture the functions themselves as scriptblock references first.
            $capturedSelectFolder = ${function:Select-SuiteFolder}
            $capturedSelectFile = ${function:Select-SuiteFile}
            $browseBtn.Add_Click({
                if ($capturedField.Type -eq 'FolderPicker') {
                    $p = & $capturedSelectFolder $capturedField.Label
                } else {
                    $filter = if ($capturedField.Filter) { $capturedField.Filter } else { 'All files (*.*)|*.*' }
                    $p = & $capturedSelectFile $filter
                }
                if ($p) { $capturedTextBox.Text = $p }
            }.GetNewClosure())

            [void]$dock.Children.Add($browseBtn)
            [void]$dock.Children.Add($textBox)
            [void]$panel.Children.Add($dock)
            $script:FieldControls[$FieldDef.Name] = $textBox
        }
        default {
            $textBox = New-Object System.Windows.Controls.TextBox
            [void]$panel.Children.Add($textBox)
            $script:FieldControls[$FieldDef.Name] = $textBox
        }
    }

    return $panel
}

function Get-FieldValue {
    param([string]$Name)
    $control = $script:FieldControls[$Name]
    if (-not $control) { return $null }
    if ($control -is [System.Windows.Controls.ComboBox]) {
        if ($control.SelectedItem) { return $control.SelectedItem.Content.ToString() }
        return $null
    }
    return $control.Text
}

function Resolve-StepDescription {
    <#
    A step's Description is usually a plain string, but can be a scriptblock
    taking a {FieldName=value} hashtable of the scenario's current
    SharedFields -- lets a step's guidance react to what the tech already
    typed in (e.g. tailoring the message once it recognizes a Gmail address).
    This is a plain top-level scriptblock (no GetNewClosure), so normal scope
    rules apply -- no cross-runspace/closure gotcha here. Used both by the
    wizard step renderer and the category screen's task-row preview text, so
    the two can't drift out of sync on how Description is resolved.
    #>
    param($Step, [hashtable]$SharedValues = @{})

    if ($Step.Description -is [scriptblock]) {
        return & $Step.Description $SharedValues
    }
    return $Step.Description
}

function Test-IsGmailAddress {
    <#
    Gmail/Google Workspace accounts have been observed to hit a persistent,
    account-specific new-Outlook sign-in limitation that clearing the cached
    credential doesn't fix -- used to tailor the "Sign-in hangs or loops"
    wizard's guidance once it recognizes one.
    #>
    param([string]$Email)
    return [bool]($Email -and $Email -match '@(gmail|googlemail)\.com$')
}

function Update-StepProgressPills {
    <#
    Renders a proper connected stepper -- numbered circles (checkmark once
    passed) joined by a line, matching the Back/Next step-at-a-time flow.
    #>
    $stepPillsHost.Children.Clear()
    $count = $script:CurrentScenario.Steps.Count

    for ($i = 0; $i -lt $count; $i++) {
        if ($i -gt 0) {
            $line = New-Object System.Windows.Shapes.Rectangle
            $line.Width = 36
            $line.Height = 2
            $line.VerticalAlignment = 'Center'
            $line.Fill = if ($i -le $script:CurrentStepIndex) { [System.Windows.Media.Brushes]::MediumSeaGreen } else { [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.Color]::FromRgb(0x29, 0x35, 0x48)) }
            [void]$stepPillsHost.Children.Add($line)
        }

        $border = New-Object System.Windows.Controls.Border
        $border.Width = 24
        $border.Height = 24
        $border.CornerRadius = [System.Windows.CornerRadius]::new(12)

        $text = New-Object System.Windows.Controls.TextBlock
        $text.HorizontalAlignment = 'Center'
        $text.VerticalAlignment = 'Center'
        $text.FontSize = 11
        $text.FontWeight = 'Bold'

        if ($i -lt $script:CurrentStepIndex) {
            $border.Background = [System.Windows.Media.Brushes]::MediumSeaGreen
            $text.Text = [string][char]0x2713
            $text.Foreground = [System.Windows.Media.Brushes]::White
        } elseif ($i -eq $script:CurrentStepIndex) {
            $border.Background = [System.Windows.Media.Brushes]::DodgerBlue
            $text.Text = "$($i + 1)"
            $text.Foreground = [System.Windows.Media.Brushes]::White
        } else {
            $border.Background = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.Color]::FromRgb(0x15, 0x1F, 0x32))
            $border.BorderBrush = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.Color]::FromRgb(0x29, 0x35, 0x48))
            $border.BorderThickness = [System.Windows.Thickness]::new(1)
            $text.Text = "$($i + 1)"
            $text.Foreground = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.Color]::FromRgb(0x8D, 0xA0, 0xBC))
        }

        $border.Child = $text
        [void]$stepPillsHost.Children.Add($border)
    }
}

function Show-RenderedStep {
    $scenario = $script:CurrentScenario
    $step = $scenario.Steps[$script:CurrentStepIndex]

    $lblScenarioTitle.Text = $scenario.Title
    $lblStepProgress.Text = "Step $($script:CurrentStepIndex + 1) of $($scenario.Steps.Count): $($step.Title)"

    $sharedValues = @{}
    foreach ($f in $scenario.SharedFields) { $sharedValues[$f.Name] = Get-FieldValue $f.Name }
    $txtStepDescription.Text = Resolve-StepDescription -Step $step -SharedValues $sharedValues

    $stepFieldsHost.Children.Clear()
    foreach ($f in $step.Fields) { [void]$stepFieldsHost.Children.Add((New-FieldPanel $f)) }

    $isCredentialManager = $step.Type -eq 'CredentialManager'

    if ($step.Command -and -not $isCredentialManager) {
        $btnRunStep.Visibility = 'Visible'
        $btnRunStep.Content = $step.RunLabel
    } else {
        $btnRunStep.Visibility = 'Collapsed'
    }

    if ($isCredentialManager) {
        $credentialManagerHost.Visibility = 'Visible'
        Invoke-CredentialRefresh
    } else {
        $credentialManagerHost.Visibility = 'Collapsed'
    }

    $btnBack.IsEnabled = $script:CurrentStepIndex -gt 0
    $btnNext.IsEnabled = $script:CurrentStepIndex -lt ($scenario.Steps.Count - 1)

    Update-StepProgressPills
}

function Invoke-CredentialRefresh {
    $emailVal = Get-FieldValue 'EmailAddress'
    $params = @{}
    if ($emailVal) { $params.EmailAddress = $emailVal }
    Invoke-GuiAction -Command 'Get-OutlookOAuthCredentials' -Parameters $params -BusyText 'Loading cached credentials...' -OnComplete {
        param($results)
        $dgCredentials.ItemsSource = $results
    }
}

function Show-OnlyScreen {
    <#
    The three screens (home/category/wizard) live stacked in the same Grid
    cell -- showing one means collapsing the other two.
    #>
    param([string]$Name)
    $homeScreen.Visibility = if ($Name -eq 'Home') { 'Visible' } else { 'Collapsed' }
    $categoryScreen.Visibility = if ($Name -eq 'Category') { 'Visible' } else { 'Collapsed' }
    $wizardScreen.Visibility = if ($Name -eq 'Wizard') { 'Visible' } else { 'Collapsed' }
}

function Show-HomeScreen {
    Show-OnlyScreen 'Home'
    Update-RailSelection -ActiveKey 'Home'
}

function Show-CategoryScreen {
    param([string]$Category)

    $script:CurrentCategory = $Category
    Update-RailSelection -ActiveKey $Category
    $lblCategoryTitle.Text = $Category
    $btnBackToCategory.Content = "$([char]0x2190) $Category"
    $categoryTitleBadgeHost.Content = New-CategoryBadge -Category $Category -Size 40

    $taskRowHost.Children.Clear()
    # @() forces array semantics -- Where-Object returns a bare (unwrapped)
    # single object when exactly one match exists, and .Count on that would
    # then resolve to the hashtable's own key count (4) instead of "1".
    $tasksInCategory = @($script:Scenarios | Where-Object { $_.Category -eq $Category })
    $lblCategoryCount.Text = "$($tasksInCategory.Count) fix$(if ($tasksInCategory.Count -ne 1) { 'es' })"
    foreach ($scenario in $tasksInCategory) {
        $card = New-Object System.Windows.Controls.Border
        $card.Style = $window.FindResource('TaskCard')
        $card.ClipToBounds = $true

        $cardDock = New-Object System.Windows.Controls.DockPanel

        # Header row: badge top-left, chevron top-right. One color accent per
        # card (the badge) -- no separate stripe competing with it.
        $headerRow = New-Object System.Windows.Controls.DockPanel
        [System.Windows.Controls.DockPanel]::SetDock($headerRow, [System.Windows.Controls.Dock]::Top)

        $cardBadge = New-CategoryBadge -Category $Category -Size 40
        [System.Windows.Controls.DockPanel]::SetDock($cardBadge, [System.Windows.Controls.Dock]::Left)
        [void]$headerRow.Children.Add($cardBadge)

        # Chevron affordance -- a basic but important "this opens something"
        # signal, built from a 3-point polyline (no icon font, so it's
        # guaranteed to render regardless of codepoint support).
        $chevron = New-Object System.Windows.Shapes.Polyline
        $chevron.Stroke = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.Color]::FromRgb(0x5B, 0x6B, 0x8C))
        $chevron.StrokeThickness = 2
        $chevron.StrokeLineJoin = 'Round'
        $chevron.StrokeStartLineCap = 'Round'
        $chevron.StrokeEndLineCap = 'Round'
        $chevronPts = New-Object System.Windows.Media.PointCollection
        [void]$chevronPts.Add([System.Windows.Point]::new(0, 0))
        [void]$chevronPts.Add([System.Windows.Point]::new(6, 6))
        [void]$chevronPts.Add([System.Windows.Point]::new(0, 12))
        $chevron.Points = $chevronPts
        $chevron.HorizontalAlignment = 'Right'
        $chevron.VerticalAlignment = 'Top'
        $chevron.Margin = [System.Windows.Thickness]::new(0, 10, 2, 0)
        [void]$headerRow.Children.Add($chevron)

        [void]$cardDock.Children.Add($headerRow)

        $textPanel = New-Object System.Windows.Controls.StackPanel
        $textPanel.Margin = [System.Windows.Thickness]::new(0, 14, 0, 0)

        $titleBlock = New-Object System.Windows.Controls.TextBlock
        $titleBlock.Text = $scenario.Title
        $titleBlock.FontWeight = 'SemiBold'
        $titleBlock.FontSize = 15
        $titleBlock.Foreground = [System.Windows.Media.Brushes]::WhiteSmoke
        $titleBlock.TextWrapping = 'Wrap'
        [void]$textPanel.Children.Add($titleBlock)

        $emptySharedValues = @{}
        foreach ($f in $scenario.SharedFields) { $emptySharedValues[$f.Name] = $null }

        $descBlock = New-Object System.Windows.Controls.TextBlock
        $descBlock.Text = Resolve-StepDescription -Step $scenario.Steps[0] -SharedValues $emptySharedValues
        $descBlock.Foreground = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.Color]::FromRgb(0x8D, 0xA0, 0xBC))
        $descBlock.FontSize = 12
        $descBlock.TextWrapping = 'Wrap'
        $descBlock.Margin = [System.Windows.Thickness]::new(0, 6, 0, 0)
        [void]$textPanel.Children.Add($descBlock)

        [void]$cardDock.Children.Add($textPanel)
        $card.Child = $cardDock

        $capturedScenario = $scenario
        $capturedShowWizardScreen = ${function:Show-WizardScreen}
        $card.Add_MouseLeftButtonUp({ & $capturedShowWizardScreen $capturedScenario }.GetNewClosure())

        [void]$taskRowHost.Children.Add($card)
    }

    Show-OnlyScreen 'Category'
}

function Show-WizardScreen {
    param($Scenario)

    $script:CurrentScenario = $Scenario
    $script:CurrentCategory = $Scenario.Category
    $script:CurrentStepIndex = 0
    $script:FieldControls = @{}

    $sharedFieldsHost.Children.Clear()
    foreach ($f in $Scenario.SharedFields) { [void]$sharedFieldsHost.Children.Add((New-FieldPanel $f)) }

    Show-RenderedStep
    Show-OnlyScreen 'Wizard'
    Update-RailSelection -ActiveKey $Scenario.Category
}

$btnBack.Add_Click({
    if ($script:CurrentStepIndex -gt 0) {
        $script:CurrentStepIndex--
        Show-RenderedStep
    }
})

$btnNext.Add_Click({
    if ($script:CurrentStepIndex -lt ($script:CurrentScenario.Steps.Count - 1)) {
        $script:CurrentStepIndex++
        Show-RenderedStep
    }
})

$btnRunStep.Add_Click({
    $scenario = $script:CurrentScenario
    $step = $scenario.Steps[$script:CurrentStepIndex]
    if (-not $step.Command) { return }

    $params = @{}
    if ($step.Parameters) { foreach ($k in $step.Parameters.Keys) { $params[$k] = $step.Parameters[$k] } }
    foreach ($f in $scenario.SharedFields) {
        $v = Get-FieldValue $f.Name
        if ($v) { $params[$f.Name] = $v }
    }
    foreach ($f in $step.Fields) {
        $v = Get-FieldValue $f.Name
        if ($v) { $params[$f.Name] = $v }
    }

    Invoke-GuiAction -Command $step.Command -Parameters $params -BusyText "Running: $($step.RunLabel)..."
})

$btnRefreshCredentials.Add_Click({
    Invoke-CredentialRefresh
})

$btnDeleteCredential.Add_Click({
    $selected = $dgCredentials.SelectedItem
    if (-not $selected) {
        [System.Windows.MessageBox]::Show('Select a credential first.', 'Nothing selected', 'OK', 'Warning') | Out-Null
        return
    }
    Invoke-GuiAction -Command 'Remove-WindowsCredential' -Parameters @{ Target = $selected.Target } -BusyText 'Removing credential...' -OnComplete {
        param($results)
        Invoke-CredentialRefresh
    }
})

# ============================================================================
# Left icon rail -- quick jump to Home or straight into a category, Power-BI-
# style compact rail rather than the earlier full tree view.
# ============================================================================
function New-RailItem {
    param([string]$Key, [string]$Label, [System.Windows.UIElement]$Icon)

    $item = New-Object System.Windows.Controls.Border
    $item.Tag = $Key
    $item.Height = 64
    $item.Margin = [System.Windows.Thickness]::new(8, 2, 8, 2)
    $item.CornerRadius = [System.Windows.CornerRadius]::new(8)
    $item.Background = [System.Windows.Media.Brushes]::Transparent
    $item.BorderThickness = [System.Windows.Thickness]::new(0)
    $item.Cursor = [System.Windows.Input.Cursors]::Hand

    $stack = New-Object System.Windows.Controls.StackPanel
    $stack.HorizontalAlignment = 'Center'
    $stack.VerticalAlignment = 'Center'

    $iconHost = New-Object System.Windows.Controls.ContentControl
    $iconHost.Content = $Icon
    $iconHost.HorizontalAlignment = 'Center'
    [void]$stack.Children.Add($iconHost)

    $labelBlock = New-Object System.Windows.Controls.TextBlock
    $labelBlock.Text = $Label
    $labelBlock.FontSize = 10
    $labelBlock.Foreground = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.Color]::FromRgb(0x8D, 0xA0, 0xBC))
    $labelBlock.HorizontalAlignment = 'Center'
    $labelBlock.Margin = [System.Windows.Thickness]::new(0, 6, 0, 0)
    [void]$stack.Children.Add($labelBlock)

    $item.Child = $stack
    return $item
}

function Update-RailSelection {
    <#
    Highlights whichever rail item matches the current screen -- Home, or
    the category behind whatever's showing (category list or wizard).
    #>
    param([string]$ActiveKey)

    foreach ($item in $railHost.Children) {
        if ($item.Tag -eq $ActiveKey) {
            $item.Background = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.Color]::FromRgb(0x1C, 0x27, 0x40))
            $item.BorderThickness = [System.Windows.Thickness]::new(3, 0, 0, 0)
            $item.BorderBrush = [System.Windows.Media.Brushes]::DodgerBlue
        } else {
            $item.Background = [System.Windows.Media.Brushes]::Transparent
            $item.BorderThickness = [System.Windows.Thickness]::new(0)
        }
    }
}

$homeIconHost = New-HomeIcon
$homeRailItem = New-RailItem -Key 'Home' -Label 'Home' -Icon $homeIconHost
$capturedShowHomeScreen = ${function:Show-HomeScreen}
$homeRailItem.Add_MouseLeftButtonUp({ & $capturedShowHomeScreen }.GetNewClosure())
[void]$railHost.Children.Add($homeRailItem)

$railDivider = New-Object System.Windows.Controls.Border
$railDivider.Height = 1
$railDivider.Margin = [System.Windows.Thickness]::new(16, 10, 16, 10)
$railDivider.Background = $window.FindResource('BorderSubtle')
[void]$railHost.Children.Add($railDivider)

foreach ($categoryName in @('Outlook', 'Office', 'Word', 'Excel')) {
    $railBadge = New-CategoryBadge -Category $categoryName -Size 32
    $railItem = New-RailItem -Key $categoryName -Label $categoryName -Icon $railBadge
    $capturedCategoryForRail = $categoryName
    $capturedShowCategoryScreenForRail = ${function:Show-CategoryScreen}
    $railItem.Add_MouseLeftButtonUp({ & $capturedShowCategoryScreenForRail $capturedCategoryForRail }.GetNewClosure())
    [void]$railHost.Children.Add($railItem)
}

# ============================================================================
# Home screen: category cards
# ============================================================================
$categoryOrder = @('Outlook', 'Office', 'Word', 'Excel')
foreach ($categoryName in $categoryOrder) {
    # Same @() array-wrapping fix as Show-CategoryScreen -- see its comment.
    $tasksInCategory = @($script:Scenarios | Where-Object { $_.Category -eq $categoryName })
    if (-not $tasksInCategory) { continue }

    $card = New-Object System.Windows.Controls.Border
    $card.Style = $window.FindResource('CategoryCard')

    $cardPanel = New-Object System.Windows.Controls.StackPanel
    $cardPanel.Margin = '20'

    $badge = New-CategoryBadge -Category $categoryName
    $badge.Margin = '0,0,0,12'
    $badge.HorizontalAlignment = 'Left'
    [void]$cardPanel.Children.Add($badge)

    $nameBlock = New-Object System.Windows.Controls.TextBlock
    $nameBlock.Text = $categoryName
    $nameBlock.FontSize = 18
    $nameBlock.FontWeight = 'Bold'
    $nameBlock.Foreground = [System.Windows.Media.Brushes]::WhiteSmoke
    [void]$cardPanel.Children.Add($nameBlock)

    $descBlock = New-Object System.Windows.Controls.TextBlock
    $descBlock.Text = $script:CategoryInfo[$categoryName]
    $descBlock.Foreground = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.Color]::FromRgb(0x8D, 0xA0, 0xBC))
    $descBlock.TextWrapping = 'Wrap'
    $descBlock.Margin = '0,6,0,8'
    [void]$cardPanel.Children.Add($descBlock)

    $countBlock = New-Object System.Windows.Controls.TextBlock
    $countBlock.Text = "$($tasksInCategory.Count) fix$(if ($tasksInCategory.Count -ne 1) { 'es' })"
    $countBlock.Foreground = [System.Windows.Media.BrushConverter]::new().ConvertFromString($script:CategoryColor[$categoryName])
    $countBlock.FontWeight = 'SemiBold'
    $countBlock.FontSize = 12
    [void]$cardPanel.Children.Add($countBlock)

    $card.Child = $cardPanel

    $capturedCategory = $categoryName
    $capturedShowCategoryScreen = ${function:Show-CategoryScreen}
    $card.Add_MouseLeftButtonUp({ & $capturedShowCategoryScreen $capturedCategory }.GetNewClosure())

    [void]$categoryCardHost.Children.Add($card)
}

# ============================================================================
# Breadcrumb navigation
# ============================================================================
$btnBackToHome.Add_Click({ Show-HomeScreen })
$btnBackToCategory.Add_Click({ Show-CategoryScreen $script:CurrentCategory })

Show-HomeScreen

[void]$window.ShowDialog()

#Requires -Version 5.1

# Outlook PST export + the MVP troubleshooting fixes from the starter spec.
# Classic (Win32) Outlook only — COM automation and PST handling don't exist in new Outlook.

function Test-PstCreationPolicy {
    <#
    Checks the DisablePST / PSTDisableGrow policy values admins use to block PST
    creation/growth. Returns an object describing what's blocked so callers can
    fail with a clear message instead of a confusing COM error.
    #>
    $result = [ordered]@{
        DisablePST = $false
        PSTDisableGrow = $false
    }

    $officeVersions = @('16.0', '15.0')
    $hives = @('HKCU:', 'HKLM:')

    foreach ($hive in $hives) {
        foreach ($ver in $officeVersions) {
            $outlookKey = "$hive\Software\Policies\Microsoft\Office\$ver\Outlook"
            if (Test-Path $outlookKey) {
                $disable = Get-ItemProperty -Path $outlookKey -Name 'DisablePST' -ErrorAction SilentlyContinue
                if ($disable -and $disable.DisablePST -ne 0) {
                    $result.DisablePST = $true
                }
            }
            $pstKey = "$outlookKey\PST"
            if (Test-Path $pstKey) {
                $grow = Get-ItemProperty -Path $pstKey -Name 'PSTDisableGrow' -ErrorAction SilentlyContinue
                if ($grow -and $grow.PSTDisableGrow -ne 0) {
                    $result.PSTDisableGrow = $true
                }
            }
        }
    }

    return [pscustomobject]$result
}

function Copy-OutlookFolderRecursive {
    param($SourceFolder, $DestinationParent)

    $newFolder = $SourceFolder.CopyTo($DestinationParent)
    return $newFolder
}

function Get-OutlookFolderItemCount {
    param($Folder)

    $count = $Folder.Items.Count
    foreach ($sub in $Folder.Folders) {
        $count += Get-OutlookFolderItemCount -Folder $sub
    }
    return $count
}

function Export-OutlookPST {
    <#
    .SYNOPSIS
    Exports a mailbox (or a shared mailbox already in the profile) to a new dated PST
    using classic Outlook COM automation.

    .PARAMETER MailboxName
    Display name of the store/mailbox as it appears in Outlook's folder list.
    Defaults to the profile's primary mailbox.

    .PARAMETER OutputDirectory
    Where the PST is written. Defaults to .\exports under the repo root.
    #>
    param(
        [string]$MailboxName,
        [string]$OutputDirectory = (Join-Path $PSScriptRoot '..\..\exports'),
        [switch]$Force
    )

    $clientType = Get-OutlookClientType
    if (-not $clientType.Classic) {
        Write-Log -Message "Classic Outlook not detected on this machine. PST export via COM requires classic Outlook; new Outlook needs a server-side export (Purview/compliance) instead." -Level ERROR
        return
    }

    $policy = Test-PstCreationPolicy
    if ($policy.DisablePST) {
        Write-Log -Message "PST creation is blocked by policy (DisablePST). Ask an admin to relax this policy, or use the server-side export path instead." -Level ERROR
        return
    }
    if ($policy.PSTDisableGrow) {
        Write-Log -Message "PST growth is restricted by policy (PSTDisableGrow). Export may fail partway through on large mailboxes." -Level WARN
    }

    if (-not (Test-Path $OutputDirectory)) {
        New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
    }
    $OutputDirectory = (Resolve-Path $OutputDirectory).Path

    $safeName = if ($MailboxName) { $MailboxName -replace '[^\w\-]', '_' } else { 'mailbox' }
    $fileName = "{0}-{1}.pst" -f $safeName, (Get-Date -Format 'yyyyMMdd')
    $pstPath = Join-Path $OutputDirectory $fileName

    if (Test-Path $pstPath) {
        Write-Log -Message "Target PST already exists, refusing to overwrite: $pstPath" -Level ERROR
        return
    }

    $mailboxLabel = if ($MailboxName) { $MailboxName } else { '<default>' }

    if (Get-SuiteDryRun) {
        Write-Log -Message "[DRY-RUN] Would export '$mailboxLabel' to '$pstPath'" -Level ACTION
        return
    }

    $startTime = Get-Date
    Write-Log -Message "Starting PST export: mailbox='$mailboxLabel' target='$pstPath'" -Level ACTION

    try {
        $outlook = New-Object -ComObject Outlook.Application
        $namespace = $outlook.GetNamespace('MAPI')

        $sourceRoot = $null
        if ($MailboxName) {
            foreach ($store in $namespace.Folders) {
                if ($store.Name -eq $MailboxName) { $sourceRoot = $store; break }
            }
            if (-not $sourceRoot) {
                Write-Log -Message "Mailbox/store '$MailboxName' not found in this profile's folder list." -Level ERROR
                return
            }
        } else {
            $sourceRoot = $namespace.Session.DefaultStore.GetRootFolder()
        }

        $sourceItemCount = Get-OutlookFolderItemCount -Folder $sourceRoot
        Write-Log -Message "Source folder tree contains $sourceItemCount items." -Level INFO

        # olStoreUnicode = 2 -- modern Unicode PST (50GB ceiling); olStoreANSI = 1 is the legacy 2GB format
        $namespace.AddStoreEx($pstPath, 2)
        $newStore = $namespace.Stores | Where-Object { $_.FilePath -eq $pstPath }
        if (-not $newStore) {
            Write-Log -Message "Failed to attach new PST to the profile after creation." -Level ERROR
            return
        }
        $destRoot = $newStore.GetRootFolder()

        foreach ($folder in $sourceRoot.Folders) {
            Write-Log -Message "Copying folder '$($folder.Name)'..." -Level INFO
            Copy-OutlookFolderRecursive -SourceFolder $folder -DestinationParent $destRoot | Out-Null
        }

        $destItemCount = Get-OutlookFolderItemCount -Folder $destRoot
        $fileInfo = Get-Item $pstPath

        $sizeGB = [math]::Round($fileInfo.Length / 1GB, 2)
        if ($sizeGB -gt 45) {
            Write-Log -Message "PST is $sizeGB GB, approaching the 50 GB Unicode PST ceiling. Consider splitting by year/folder." -Level WARN
        }

        # Detach the store from the live profile now that the copy is done; the file
        # itself stays on disk untouched. This (file size + item count) is the
        # verification path from the spec -- simpler and less fragile than Outlook's
        # own "reopen read-only" option, which needs a second profile entry anyway.
        $namespace.RemoveStore($destRoot)

        $duration = (Get-Date) - $startTime
        if ($destItemCount -eq $sourceItemCount) {
            Write-Log -Message "Export verified: $destItemCount/$sourceItemCount items copied, $sizeGB GB, took $([math]::Round($duration.TotalMinutes,1)) min. File: $pstPath" -Level ACTION
        } else {
            Write-Log -Message "Item count mismatch after export: source=$sourceItemCount dest=$destItemCount. Review before relying on this PST." -Level WARN
        }
    } catch {
        Write-Log -Message "PST export failed: $($_.Exception.Message)" -Level ERROR
    } finally {
        if ($outlook) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) | Out-Null }
    }
}

function Invoke-OutlookSafeMode {
    <#
    Launches Outlook in safe mode to isolate add-ins, and lists currently
    registered COM add-ins with their load behavior so the tech can see what's running.
    #>
    [CmdletBinding()]
    param()

    $clientType = Get-OutlookClientType
    if (-not $clientType.Classic) {
        Write-Log -Message "Classic Outlook not detected; safe mode (/safe) is a classic-Outlook switch." -Level ERROR
        return
    }

    $addinKeys = @(
        'HKCU:\Software\Microsoft\Office\Outlook\Addins',
        'HKLM:\SOFTWARE\Microsoft\Office\Outlook\Addins',
        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\Outlook\Addins'
    )
    $addins = foreach ($key in $addinKeys) {
        if (Test-Path $key) {
            Get-ChildItem $key | ForEach-Object {
                $props = Get-ItemProperty $_.PSPath
                [pscustomobject]@{
                    Name = $_.PSChildName
                    LoadBehavior = $props.LoadBehavior
                    RegistryPath = $_.PSPath
                }
            }
        }
    }

    if ($addins) {
        Write-Log -Message "Registered COM add-ins:" -Level INFO
        $addins | ForEach-Object { Write-Log -Message "  $($_.Name) (LoadBehavior=$($_.LoadBehavior))" -Level INFO }
    } else {
        Write-Log -Message "No registered COM add-ins found." -Level INFO
    }

    if (Get-SuiteDryRun) {
        Write-Log -Message "[DRY-RUN] Would launch: outlook.exe /safe" -Level ACTION
        return $addins
    }

    Write-Log -Message "Launching Outlook in safe mode (add-ins disabled for this session)." -Level ACTION
    Start-Process -FilePath $clientType.ClassicPath -ArgumentList '/safe'

    return $addins
}

function Repair-OutlookOst {
    <#
    Closes Outlook, renames (never deletes) the OST so Outlook rebuilds it fresh
    from the server on next launch. Requires Cached Exchange Mode / an Exchange/M365 account.
    #>
    [CmdletBinding()]
    param(
        [string]$OstPath
    )

    if (-not $OstPath) {
        $searchRoot = Join-Path $env:LOCALAPPDATA 'Microsoft\Outlook'
        $found = Get-ChildItem -Path $searchRoot -Filter '*.ost' -ErrorAction SilentlyContinue
        if ($found.Count -eq 0) {
            Write-Log -Message "No .ost files found under $searchRoot. Pass -OstPath explicitly." -Level ERROR
            return
        }
        if ($found.Count -gt 1) {
            Write-Log -Message "Multiple .ost files found; specify -OstPath to pick one:" -Level WARN
            $found | ForEach-Object { Write-Log -Message "  $($_.FullName)" -Level INFO }
            return
        }
        $OstPath = $found[0].FullName
    }

    if (-not (Test-Path $OstPath)) {
        Write-Log -Message "OST not found: $OstPath" -Level ERROR
        return
    }

    $outlookProcess = Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue
    if ($outlookProcess) {
        if (-not (Confirm-DestructiveAction -Description "Close running Outlook process to rename '$OstPath'")) {
            return
        }
        $outlookProcess | Stop-Process -Force
        Start-Sleep -Seconds 2
    }

    if (-not (Confirm-DestructiveAction -Description "Rename OST '$OstPath' to force a full rebuild on next Outlook launch")) {
        return
    }

    $renamed = "$OstPath.old-$(Get-Date -Format 'yyyyMMdd-HHmmss')"
    Rename-Item -Path $OstPath -NewName (Split-Path $renamed -Leaf)
    Write-Log -Message "Renamed OST to '$renamed'. Launch Outlook to trigger a fresh rebuild; this can take a while on large mailboxes." -Level ACTION
    Write-Log -Message "Undo: rename it back if the rebuild looks worse, Outlook won't touch the renamed file." -Level INFO
}

function Find-ScanPstPath {
    $candidates = Get-ChildItem -Path "$env:ProgramFiles\Microsoft Office", "${env:ProgramFiles(x86)}\Microsoft Office" `
        -Filter 'SCANPST.EXE' -Recurse -ErrorAction SilentlyContinue
    return $candidates | Select-Object -First 1 -ExpandProperty FullName
}

function Repair-PstFile {
    <#
    Runs the Inbox Repair Tool (scanpst.exe) against a COPY of the PST, never the original.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$PstPath,
        [string]$BackupDirectory
    )

    if (-not (Test-Path $PstPath)) {
        Write-Log -Message "PST not found: $PstPath" -Level ERROR
        return
    }

    $scanpst = Find-ScanPstPath
    if (-not $scanpst) {
        Write-Log -Message "Could not locate SCANPST.EXE under the Office install directories." -Level ERROR
        return
    }

    $copyPath = Backup-FileBeforeModify -Path $PstPath -BackupDirectory $BackupDirectory -CopyOnly
    if (-not $copyPath) { return }

    if (Get-SuiteDryRun) {
        Write-Log -Message "[DRY-RUN] Would run '$scanpst' against copy '$copyPath'" -Level ACTION
        return
    }

    Write-Log -Message "Running Inbox Repair Tool against copy: $copyPath" -Level ACTION
    Write-Log -Message "scanpst.exe is interactive; a window will open. Review its summary before closing it." -Level INFO
    Start-Process -FilePath $scanpst -ArgumentList "`"$copyPath`"" -Wait

    Write-Log -Message "scanpst run complete on '$copyPath'. Original '$PstPath' was not modified. If the repaired copy looks good, swap it in manually." -Level ACTION
}

function Reset-OutlookNavPane {
    [CmdletBinding()]
    param()

    $clientType = Get-OutlookClientType
    if (-not $clientType.Classic) {
        Write-Log -Message "Classic Outlook not detected; /resetnavpane is a classic-Outlook switch." -Level ERROR
        return
    }

    if (Get-SuiteDryRun) {
        Write-Log -Message "[DRY-RUN] Would launch: outlook.exe /resetnavpane" -Level ACTION
        return
    }

    Write-Log -Message "Launching Outlook with navigation pane reset." -Level ACTION
    Start-Process -FilePath $clientType.ClassicPath -ArgumentList '/resetnavpane'
}

function ConvertTo-SafeFileName {
    param([string]$Name, [int]$MaxLength = 80)

    $invalid = [System.Text.RegularExpressions.Regex]::Escape(([System.IO.Path]::GetInvalidFileNameChars() -join ''))
    $clean = [System.Text.RegularExpressions.Regex]::Replace($Name, "[$invalid]", '_').Trim()
    if ([string]::IsNullOrWhiteSpace($clean)) { $clean = 'untitled' }
    if ($clean.Length -gt $MaxLength) { $clean = $clean.Substring(0, $MaxLength) }
    return $clean
}

function Get-MimeContentTypeForExtension {
    param([string]$Extension)

    switch ($Extension.ToLowerInvariant()) {
        '.pdf'  { 'application/pdf' }
        '.png'  { 'image/png' }
        '.jpg'  { 'image/jpeg' }
        '.jpeg' { 'image/jpeg' }
        '.gif'  { 'image/gif' }
        '.txt'  { 'text/plain' }
        '.htm'  { 'text/html' }
        '.html' { 'text/html' }
        '.doc'  { 'application/msword' }
        '.docx' { 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }
        '.xls'  { 'application/vnd.ms-excel' }
        '.xlsx' { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }
        '.zip'  { 'application/zip' }
        default { 'application/octet-stream' }
    }
}

function ConvertTo-Base64Wrapped {
    param([byte[]]$Bytes)

    $b64 = [Convert]::ToBase64String($Bytes)
    return [System.Text.RegularExpressions.Regex]::Replace($b64, '(.{76})', "`$1`r`n")
}

function Export-MailItemAsEml {
    <#
    Reconstructs an RFC822 .eml from a MailItem's COM properties (From/To/Cc/Subject/
    Date/body/attachments). This is NOT a byte-exact capture of the original wire
    message -- original transport headers (Received chain, DKIM, etc.) aren't exposed
    by the Outlook object model as one blob, so they're rebuilt from scratch instead.
    Good enough for human review/migration; use -Format Msg if you need the original
    preserved exactly.

    Returns the count of attachments that failed to embed (logged by the caller).
    #>
    param($MailItem, [string]$DestinationPath, [string]$TempAttachmentDir)

    $PR_INTERNET_MESSAGE_ID = 'http://schemas.microsoft.com/mapi/proptag/0x1035001E'
    $messageId = $null
    try { $messageId = $MailItem.PropertyAccessor.GetProperty($PR_INTERNET_MESSAGE_ID) } catch {}
    if ([string]::IsNullOrWhiteSpace($messageId)) {
        $messageId = "<{0}@exported.local>" -f ([guid]::NewGuid().ToString())
    } elseif (-not $messageId.StartsWith('<')) {
        $messageId = "<$messageId>"
    }

    $dateUtc = try { $MailItem.SentOn.ToUniversalTime() } catch { (Get-Date).ToUniversalTime() }
    $dateStr = $dateUtc.ToString('ddd, dd MMM yyyy HH:mm:ss +0000')

    $from = $MailItem.SenderEmailAddress
    if ($MailItem.SenderName -and $MailItem.SenderName -ne $from) {
        $from = "`"$($MailItem.SenderName)`" <$from>"
    }

    $headerLines = [System.Collections.Generic.List[string]]::new()
    $headerLines.Add("From: $from")
    if ($MailItem.To) { $headerLines.Add("To: $($MailItem.To)") }
    if ($MailItem.CC) { $headerLines.Add("Cc: $($MailItem.CC)") }
    $headerLines.Add("Subject: $($MailItem.Subject)")
    $headerLines.Add("Date: $dateStr")
    $headerLines.Add("Message-ID: $messageId")
    $headerLines.Add('MIME-Version: 1.0')
    $headerLines.Add('X-Exported-By: M365-Tool-Suite')

    $hasHtml = -not [string]::IsNullOrEmpty($MailItem.HTMLBody)
    $bodyContentType = if ($hasHtml) { 'text/html; charset=utf-8' } else { 'text/plain; charset=utf-8' }
    $bodyText = if ($hasHtml) { $MailItem.HTMLBody } else { $MailItem.Body }
    $bodyB64 = ConvertTo-Base64Wrapped -Bytes ([System.Text.Encoding]::UTF8.GetBytes($bodyText))

    $attachmentParts = [System.Collections.Generic.List[string]]::new()
    $attachmentErrors = 0
    foreach ($att in $MailItem.Attachments) {
        try {
            $tempPath = Join-Path $TempAttachmentDir ([guid]::NewGuid().ToString() + '_' + $att.FileName)
            $att.SaveAsFile($tempPath)
            $bytes = [System.IO.File]::ReadAllBytes($tempPath)
            Remove-Item $tempPath -Force -ErrorAction SilentlyContinue

            $contentType = Get-MimeContentTypeForExtension -Extension ([System.IO.Path]::GetExtension($att.FileName))
            $attB64 = ConvertTo-Base64Wrapped -Bytes $bytes

            $part = @(
                "Content-Type: $contentType; name=`"$($att.FileName)`""
                'Content-Transfer-Encoding: base64'
                "Content-Disposition: attachment; filename=`"$($att.FileName)`""
                ''
                $attB64
            ) -join "`r`n"
            $attachmentParts.Add($part)
        } catch {
            $attachmentErrors++
        }
    }

    $sb = New-Object System.Text.StringBuilder
    if ($attachmentParts.Count -eq 0) {
        $headerLines.Add("Content-Type: $bodyContentType")
        $headerLines.Add('Content-Transfer-Encoding: base64')
        [void]$sb.Append(($headerLines -join "`r`n"))
        [void]$sb.Append("`r`n`r`n")
        [void]$sb.Append($bodyB64)
    } else {
        $boundary = "----=_NextPart_$([guid]::NewGuid().ToString('N'))"
        $headerLines.Add("Content-Type: multipart/mixed; boundary=`"$boundary`"")
        [void]$sb.Append(($headerLines -join "`r`n"))
        [void]$sb.Append("`r`n`r`n")
        [void]$sb.Append("--$boundary`r`n")
        [void]$sb.Append("Content-Type: $bodyContentType`r`n")
        [void]$sb.Append("Content-Transfer-Encoding: base64`r`n`r`n")
        [void]$sb.Append($bodyB64)
        [void]$sb.Append("`r`n")
        foreach ($part in $attachmentParts) {
            [void]$sb.Append("--$boundary`r`n")
            [void]$sb.Append($part)
            [void]$sb.Append("`r`n")
        }
        [void]$sb.Append("--$boundary--")
    }

    [System.IO.File]::WriteAllText($DestinationPath, $sb.ToString(), (New-Object System.Text.UTF8Encoding($false)))
    return $attachmentErrors
}

function Export-MailFolderRecursive {
    param($Folder, [string]$DestDir, [string]$Format, [string]$TempAttachmentDir)

    $exported = 0
    $skipped = 0
    $errors = 0

    # DefaultItemType: olMailItem = 0. Skips Calendar/Contacts/Tasks/Notes folders entirely.
    if ($Folder.DefaultItemType -eq 0) {
        if (-not (Test-Path $DestDir)) { New-Item -ItemType Directory -Path $DestDir -Force | Out-Null }

        $seenNames = @{}
        foreach ($item in @($Folder.Items)) {
            try {
                if ($item.Class -ne 43) {
                    # olMail = 43; skips meeting requests/read receipts etc. mixed into mail folders
                    $skipped++
                    continue
                }

                $stamp = try { $item.ReceivedTime.ToString('yyyyMMdd-HHmmss') } catch { 'unknown-date' }
                $baseName = "{0}_{1}" -f $stamp, (ConvertTo-SafeFileName -Name $item.Subject)

                $uniqueName = $baseName
                $n = 1
                while ($seenNames.ContainsKey($uniqueName)) {
                    $n++
                    $uniqueName = "$baseName`_$n"
                }
                $seenNames[$uniqueName] = $true

                if ($Format -in @('Msg', 'Both')) {
                    $item.SaveAs((Join-Path $DestDir "$uniqueName.msg"), 3)  # olMSG
                }
                if ($Format -in @('Eml', 'Both')) {
                    $attErrors = Export-MailItemAsEml -MailItem $item -DestinationPath (Join-Path $DestDir "$uniqueName.eml") -TempAttachmentDir $TempAttachmentDir
                    if ($attErrors -gt 0) {
                        Write-Log -Message "  $attErrors attachment(s) could not be embedded in '$uniqueName.eml'" -Level WARN
                    }
                }

                $exported++
            } catch {
                $errors++
                Write-Log -Message "Failed to export one item in '$($Folder.Name)': $($_.Exception.Message)" -Level WARN
            }
        }
    }

    foreach ($sub in $Folder.Folders) {
        $subDest = Join-Path $DestDir (ConvertTo-SafeFileName -Name $sub.Name -MaxLength 100)
        $subResult = Export-MailFolderRecursive -Folder $sub -DestDir $subDest -Format $Format -TempAttachmentDir $TempAttachmentDir
        $exported += $subResult.Exported
        $skipped += $subResult.Skipped
        $errors += $subResult.Errors
    }

    return [pscustomobject]@{ Exported = $exported; Skipped = $skipped; Errors = $errors }
}

function Export-PstEmails {
    <#
    .SYNOPSIS
    Extracts individual emails out of an existing PST to .msg and/or .eml files,
    mirroring the PST's folder structure. Read-only against the source PST.

    .PARAMETER Format
    Msg: native Outlook format via COM SaveAs -- most faithful, re-imports cleanly.
    Eml: reconstructed RFC822 MIME -- portable, readable by other mail clients, but
    original transport headers aren't preserved (see Export-MailItemAsEml).
    Both: writes both formats for every message.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$PstPath,
        [string]$OutputDirectory = (Join-Path $PSScriptRoot '..\..\exports\emails'),
        [ValidateSet('Msg', 'Eml', 'Both')][string]$Format = 'Msg'
    )

    $clientType = Get-OutlookClientType
    if (-not $clientType.Classic) {
        Write-Log -Message "Classic Outlook not detected; PST email export uses COM automation, which requires classic Outlook." -Level ERROR
        return
    }

    if (-not (Test-Path $PstPath)) {
        Write-Log -Message "PST not found: $PstPath" -Level ERROR
        return
    }
    $PstPath = (Resolve-Path $PstPath).Path

    if (-not (Test-Path $OutputDirectory)) {
        New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
    }
    $OutputDirectory = (Resolve-Path $OutputDirectory).Path

    if (Get-SuiteDryRun) {
        Write-Log -Message "[DRY-RUN] Would extract emails from '$PstPath' to '$OutputDirectory' as $Format" -Level ACTION
        return
    }

    $tempAttachmentDir = Join-Path ([System.IO.Path]::GetTempPath()) "M365Suite-$([guid]::NewGuid().ToString('N'))"
    New-Item -ItemType Directory -Path $tempAttachmentDir -Force | Out-Null

    $outlook = $null
    $alreadyAttached = $false

    try {
        $outlook = New-Object -ComObject Outlook.Application
        $namespace = $outlook.GetNamespace('MAPI')

        $existingStore = $namespace.Stores | Where-Object { $_.FilePath -eq $PstPath }
        if ($existingStore) {
            $alreadyAttached = $true
            $store = $existingStore
            Write-Log -Message "PST already attached to this profile; using the existing store (will leave it attached)." -Level INFO
        } else {
            $namespace.AddStoreEx($PstPath, 2)  # olStoreUnicode
            $store = $namespace.Stores | Where-Object { $_.FilePath -eq $PstPath }
            if (-not $store) {
                Write-Log -Message "Failed to attach PST '$PstPath' to the profile." -Level ERROR
                return
            }
        }

        $rootFolder = $store.GetRootFolder()
        Write-Log -Message "Starting email export from '$PstPath' to '$OutputDirectory' (format=$Format)." -Level ACTION

        $totals = [pscustomobject]@{ Exported = 0; Skipped = 0; Errors = 0 }
        foreach ($folder in $rootFolder.Folders) {
            $folderDest = Join-Path $OutputDirectory (ConvertTo-SafeFileName -Name $folder.Name -MaxLength 100)
            $result = Export-MailFolderRecursive -Folder $folder -DestDir $folderDest -Format $Format -TempAttachmentDir $tempAttachmentDir
            $totals.Exported += $result.Exported
            $totals.Skipped += $result.Skipped
            $totals.Errors += $result.Errors
        }

        Write-Log -Message "Email export complete: $($totals.Exported) exported, $($totals.Skipped) non-mail items skipped, $($totals.Errors) errors. Output: $OutputDirectory" -Level ACTION

        if (-not $alreadyAttached) {
            $namespace.RemoveStore($rootFolder)
        }
    } catch {
        Write-Log -Message "PST email export failed: $($_.Exception.Message)" -Level ERROR
    } finally {
        Remove-Item $tempAttachmentDir -Recurse -Force -ErrorAction SilentlyContinue
        if ($outlook) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($outlook) | Out-Null }
    }
}

function Stop-AllOutlookSessions {
    <#
    Kills every running Outlook process -- classic (OUTLOOK.EXE) and new
    (Microsoft.OutlookForWindows) -- regardless of which one(s) are installed.
    Standalone fix for hung/stuck Outlook sessions; also the first step of
    Repair-OutlookSync.
    #>
    [CmdletBinding()]
    param()

    $classicProcs = Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue
    if ($classicProcs) {
        Write-Log -Message "Stopping $($classicProcs.Count) classic Outlook process(es)..." -Level ACTION
        $classicProcs | Stop-Process -Force
    } else {
        Write-Log -Message "No classic Outlook process was running." -Level INFO
    }

    # Exported by the NewOutlook module -- both modules are always imported together.
    Stop-NewOutlookProcesses
}

function Repair-OutlookSync {
    <#
    .SYNOPSIS
    One button for "Outlook won't sync / new mail isn't showing up": resets
    whichever Outlook client(s) are actually installed -- classic OST rebuild,
    new Outlook cache reset -- so the next launch does a full resync. Thin
    orchestrator over Repair-OutlookOst / Clear-NewOutlookCache; each still
    asks its own confirmation before touching anything.
    #>
    [CmdletBinding()]
    param()

    $clientType = Get-OutlookClientType
    if (-not $clientType.Classic -and -not $clientType.New) {
        Write-Log -Message "No Outlook client (classic or new) detected on this machine." -Level ERROR
        return
    }

    if ($clientType.Classic) {
        Write-Log -Message "Classic Outlook detected -- rebuilding its OST." -Level INFO
        Repair-OutlookOst
    }

    if ($clientType.New) {
        Write-Log -Message "New Outlook detected -- clearing its cache." -Level INFO
        Clear-NewOutlookCache
    }
}

function Get-OutlookOAuthCredentials {
    <#
    .SYNOPSIS
    Lists Windows Credential Manager entries related to Outlook mail sign-ins
    -- classic Outlook's cached tokens use a "MicrosoftOffice16_Data:OAUTH2:<email>"
    target name; new Outlook's use an "Olk/..." prefix. A stale one here is a
    common cause of sign-in hangs/loops (the well-documented "new Outlook
    freezes after Google Allow" issue with Gmail is the most-reported case).
    This is Windows-level, not something either client manages itself.

    .PARAMETER EmailAddress
    Filter to entries whose target name or user contains this address -- the
    most reliable way to find the right one(s) regardless of exact naming
    convention. Without it, returns every Outlook/OAuth-looking entry so you
    can eyeball the full list if an exact email match doesn't turn up anything.

    .OUTPUTS
    [pscustomobject] with Target/Type/User, parsed from cmdkey's block format
    -- structured so a caller (the GUI's credential manager view) can display
    and act on individual entries, not just print them.
    #>
    [CmdletBinding()]
    param(
        [string]$EmailAddress
    )

    $output = cmdkey /list 2>$null
    $records = [System.Collections.Generic.List[object]]::new()
    $current = $null

    foreach ($line in $output) {
        if ($line -match '^\s*Target:\s*(.+)$') {
            if ($current) { $records.Add([pscustomobject]$current) }
            $current = [ordered]@{ Target = $Matches[1].Trim(); Type = $null; User = $null }
        } elseif ($current -and $line -match '^\s*Type:\s*(.+)$') {
            $current.Type = $Matches[1].Trim()
        } elseif ($current -and $line -match '^\s*User:\s*(.+)$') {
            $current.User = $Matches[1].Trim()
        }
    }
    if ($current) { $records.Add([pscustomobject]$current) }

    if ($EmailAddress) {
        return $records | Where-Object { $_.Target -like "*$EmailAddress*" -or $_.User -like "*$EmailAddress*" }
    }

    return $records | Where-Object {
        $_.Target -match 'OAUTH2' -or $_.Target -match 'Outlook' -or $_.Target -match '\bOlk\b' -or
        $_.Target -match 'gmail' -or $_.Target -match 'google' -or
        $_.User -match 'gmail' -or $_.User -match 'google'
    }
}

function Remove-WindowsCredential {
    <#
    .SYNOPSIS
    Removes one Windows Credential Manager entry by its exact target name.
    Lower-level than Clear-OutlookOAuthCredential -- used by the GUI's
    credential manager view, where the tech picks an exact entry from a list
    rather than matching by email (which can match more than one entry).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Target
    )

    if (-not (Confirm-DestructiveAction -Description "Remove cached credential '$Target' -- you'll need to sign in again")) {
        return
    }
    cmdkey /delete:"$Target" | Out-Null
    Write-Log -Message "Removed cached credential '$Target'." -Level ACTION
}

function Clear-OutlookOAuthCredential {
    <#
    .SYNOPSIS
    Removes cached OAuth credential(s) for one mail account from Windows
    Credential Manager, forcing a clean sign-in prompt next time. Fixes the
    "sign-in hangs/spins after completing the provider's login" class of issue.

    .DESCRIPTION
    Matches by email address, not by a fixed naming convention -- classic and
    new Outlook cache tokens under different target-name prefixes, and the
    exact scheme isn't guaranteed stable across Office/Outlook updates. If
    this finds nothing, the stale token may not be in Credential Manager at
    all (new Outlook keeps most of its own state in LocalState instead) --
    try Clear-NewOutlookCache -FullReset, or open Credential Manager directly
    and look for anything Gmail/Google-related by eye.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$EmailAddress
    )

    $matchingCredentials = Get-OutlookOAuthCredentials -EmailAddress $EmailAddress

    if (-not $matchingCredentials) {
        Write-Log -Message "No cached credential found for '$EmailAddress' under Outlook/OAuth-looking target names. Run Get-OutlookOAuthCredentials (no filter) to review everything cached, or try Clear-NewOutlookCache -FullReset instead." -Level WARN
        return
    }

    foreach ($item in $matchingCredentials) {
        Remove-WindowsCredential -Target $item.Target
    }
}

function Show-OutlookOAuthCredentials {
    <#
    Write-Log wrapper around Get-OutlookOAuthCredentials so console callers see
    the list through the same log pane/file everything else uses, instead of
    having to capture and print a return value themselves.
    #>
    [CmdletBinding()]
    param(
        [string]$EmailAddress
    )

    $results = Get-OutlookOAuthCredentials -EmailAddress $EmailAddress
    if ($results) {
        Write-Log -Message "Cached sign-in credentials found:" -Level INFO
        foreach ($r in $results) { Write-Log -Message "  [$($r.Type)] $($r.Target)$(if ($r.User) { " (User: $($r.User))" })" -Level INFO }
    } else {
        Write-Log -Message "No matching cached sign-in credentials found." -Level INFO
    }
}

Export-ModuleMember -Function Export-OutlookPST, Export-PstEmails, Invoke-OutlookSafeMode, Repair-OutlookOst, Repair-PstFile, Reset-OutlookNavPane, Test-PstCreationPolicy, Stop-AllOutlookSessions, Repair-OutlookSync, Get-OutlookOAuthCredentials, Remove-WindowsCredential, Clear-OutlookOAuthCredential, Show-OutlookOAuthCredentials

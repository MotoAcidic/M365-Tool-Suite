# M365 Tool Suite

Menu-driven PowerShell suite for troubleshooting Microsoft 365 desktop apps
(Outlook, Word, Excel) without having to re-look-up the same fixes every time.

Tech-run tool, built against Microsoft 365 / Exchange Online, mixed classic/new
Outlook client environments.

## Usage

```powershell
.\M365Suite.Gui.ps1        # WPF app -- tabs for each module, live log pane, dry-run checkbox

.\M365Suite.ps1            # console menu (useful with no desktop, e.g. remote/SSH)
.\M365Suite.ps1 -DryRun    # console, report-only: logs what each action would do, changes nothing
```

Logs land in `.\logs\suite-YYYYMMDD.log`. PST exports land in `.\exports\` by
default. Both directories are git-ignored.

The GUI runs every action on a background STA runspace so the window stays
responsive, and re-imports the same modules there -- it's a front end over the
exact same `Export-OutlookPST`/`Repair-OutlookOst`/etc. functions the console
menu calls, not a separate implementation. Confirmation prompts become message
boxes and `Write-Log` output streams into the on-screen log pane instead of (or
alongside) the console/log file, via `Register-SuiteLogSink`/
`Register-SuiteConfirmHandler` in `modules/Common`.

## Layout

- `M365Suite.Gui.ps1` -- WPF front end; wires the same module functions to buttons
  instead of a text menu.
- `modules/Common` -- logging, confirm-before-destructive gate, backup-before-modify,
  Outlook client detection (classic vs new), and the log/confirm sink hooks the GUI
  registers into. Everything else depends on this.
- `modules/Outlook` -- PST export (classic Outlook COM automation), extracting
  individual emails back out of an existing PST (`.msg`/`.eml`, mirrors folder
  structure), the MVP fixes (safe mode + add-in listing, OST rename/rebuild,
  scanpst-on-a-copy, nav pane reset), and the classic/new-aware sync fixes
  (`Repair-OutlookSync`, `Stop-AllOutlookSessions`) -- classic-specific pieces only.
- `modules/NewOutlook` -- new Outlook for Windows (Microsoft.OutlookForWindows,
  the packaged/MSIX app) has no COM automation, no OST/PST, no `/safe` switch --
  its fixes are process-kill + app-data cache reset instead: `Stop-NewOutlookProcesses`,
  `Clear-NewOutlookCache` (`-FullReset` for the more aggressive variant),
  `Restore-NewOutlookCache` (undo), `Start-NewOutlook`.
- `modules/Office` -- cross-app fixes that aren't Outlook/Word/Excel-specific:
  Quick/Online Repair via Click-to-Run, SaRA guided fallback.
- `modules/Word`, `modules/Excel` -- stubs; no app-specific fixes yet.
- `docs/spec` -- original starter spec this suite was scaffolded from.

## Safety rules (apply to every module)

- Nothing destructive runs without explicit confirmation (`Confirm-DestructiveAction`),
  and `-DryRun` short-circuits every gate to a report-only log line.
- Files get backed up/renamed before modification -- never deleted as a first step.
- Every action logs timestamp + result to the suite's log file.

## Extracting emails from a PST

`Export-PstEmails -PstPath <path> -Format Msg|Eml|Both` (menu option 2) attaches
an existing PST read-only-in-spirit (nothing in the source file is modified),
walks every mail folder, and writes each message out individually, mirroring the
PST's folder structure under `.\exports\emails\`.

- **Msg** -- native Outlook format via COM `SaveAs`. Most faithful; re-imports
  cleanly into any Outlook profile. Use this if you need the original preserved.
- **Eml** -- reconstructed RFC822 MIME (From/To/Cc/Subject/Date/body/attachments),
  readable by other mail clients. This is rebuilt from the item's COM properties,
  **not** a byte-exact capture of the original wire message -- transport headers
  (Received chain, DKIM, etc.) aren't exposed as one blob by the Outlook object
  model, so they're synthesized rather than preserved. Fine for review/migration;
  not for forensic/legal chain-of-custody needs.
- A PST already attached to the live profile is left attached; one this suite
  attaches itself gets detached again afterward.

## Fixing sync issues (won't sync / new mail not showing up)

`Repair-OutlookSync` (console: Outlook troubleshooting > option 1; GUI: "Fix sync
issues") is the one-button version of the classic tech playbook -- detects which
Outlook client(s) are actually installed and resets the right one:

- **Classic**: closes Outlook, renames its OST so it rebuilds from the server
  (`Repair-OutlookOst`).
- **New Outlook**: closes it and renames aside only its `LocalCache` app-data
  folder under `%LOCALAPPDATA%\Packages\<package family name>\`, so it resyncs
  mail on next launch (`Clear-NewOutlookCache`).
- Both run if both clients are installed. Each still asks its own confirmation
  before touching anything -- `Repair-OutlookSync` is a thin orchestrator over
  the two, not a separate implementation.

`Stop-AllOutlookSessions` (console: option 2; GUI: "Kill all Outlook sessions")
is the standalone version -- just kills whatever's running (classic + new),
no cache reset, useful for a plain hung/stuck session.

**`LocalCache` vs `LocalState`:** `LocalCache` is genuinely just the mail sync
cache. `LocalState` holds the account/sign-in configuration -- clearing it is
closer to "remove and re-add the account" than a resync, and can leave new
Outlook stuck on a blank white screen until the account is re-added. Because of
that, `Clear-NewOutlookCache` (and `Repair-OutlookSync`) only touch `LocalCache`
by default. Pass `-FullReset` to also clear `LocalState` when you specifically
need the harder reset -- the confirmation prompt spells out the consequence
before it runs. Either way, nothing is deleted outright: folders are renamed to
`<name>.old-<timestamp>`, and `Restore-NewOutlookCache` (console: option 7; GUI:
"Undo last cache clear/reset") puts the most recent backup back if the result
looks worse than the problem.

## Sign-in hangs or loops (e.g. Gmail freezing after Google "Allow")

A widely-reported issue: an account's sign-in window completes on the
provider's side but Outlook never picks up the result and just spins. The fix
is clearing the stale cached token in Windows Credential Manager so the next
attempt starts clean.

- `Get-OutlookOAuthCredentials [-EmailAddress <addr>]` -- lists cached
  sign-in-related Credential Manager entries. Filtered by email address when
  given (the reliable way to find the right one); otherwise a broad
  Outlook/OAuth/`Olk`/gmail/google match so you can eyeball everything if an
  exact match doesn't turn up anything.
- `Clear-OutlookOAuthCredential -EmailAddress <addr>` -- removes matching
  entries (confirmed per-entry), forcing a clean sign-in prompt.
- `Show-OutlookOAuthCredentials` -- `Write-Log` wrapper around the list, so
  console/GUI output goes through the same log pane/file as everything else.
- Console: Outlook troubleshooting > options 10/11. GUI: Outlook Fixes tab.

Classic Outlook's cached tokens use a `MicrosoftOffice16_Data:OAUTH2:<email>`
target name; new Outlook's use an `Olk/...` prefix (confirmed by inspecting a
real `cmdkey /list` on a dev machine with new Outlook installed). Neither
naming convention is guaranteed stable across updates, which is why matching
is by email address first rather than a hardcoded prefix. If nothing is found,
the stale state may not be in Credential Manager at all -- try
`Clear-NewOutlookCache -FullReset` instead, or revoke the app's access from
the account provider's own security settings (e.g. Google Account > Security
> Third-party access) to force a fully fresh consent.

New Outlook's processes are found by matching running processes against the
package's own install location rather than a hardcoded executable name, so this
keeps working if Microsoft renames the executable in a future update.

## Known gaps / next steps

- PST export only works against classic (Win32) Outlook. New Outlook for Windows
  has no COM/PST access at all -- not for export, not for the sync fixes above
  beyond a cache reset. A server-side export path (Purview eDiscovery/compliance
  export, or Graph API for `.eml`-fidelity pulls) is planned but not yet built --
  needs an Azure AD app registration (Graph) or eDiscovery Manager role (Purview),
  both tenant-side setup the suite can't do for you.
- `Export-OutlookPST` currently copies top-level folders under the mailbox root
  (Inbox, Sent Items, etc. and their subfolders) in one pass; no size-based
  split-by-year yet for mailboxes near the 50 GB PST ceiling.
- `Export-PstEmails` always walks the whole PST; no single-folder or date-range
  filter yet.
- Word and Excel modules are placeholders -- see comments in each `.psm1` for
  candidate fixes.
- Rules export/import, profile-corruption workflow, search-index rebuild,
  autodiscover/connectivity checks, credential-manager cleanup, and shared-mailbox
  permission checks from the spec aren't built yet.

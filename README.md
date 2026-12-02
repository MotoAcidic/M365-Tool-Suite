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
  structure), and the MVP fixes: safe mode + add-in listing, OST rename/rebuild,
  scanpst-on-a-copy, nav pane reset.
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

## Known gaps / next steps

- PST export only works against classic (Win32) Outlook. New Outlook for Windows
  has no COM/PST access -- that path needs server-side export (Purview eDiscovery/
  compliance export for Exchange Online) instead. Not yet built.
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

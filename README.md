# M365 Tool Suite

Menu-driven PowerShell suite for troubleshooting Microsoft 365 desktop apps
(Outlook, Word, Excel) without having to re-look-up the same fixes every time.

Tech-run tool, built against Microsoft 365 / Exchange Online, mixed classic/new
Outlook client environments.

## Usage

```powershell
.\M365Suite.Gui.ps1        # WPF app -- sidebar of tasks, each a step-by-step wizard, live log pane

.\M365Suite.ps1            # console menu (useful with no desktop, e.g. remote/SSH)
.\M365Suite.ps1 -DryRun    # console, report-only: logs what each action would do, changes nothing
```

Logs land in `.\logs\suite-YYYYMMDD.log`. PST exports land in `.\exports\` by
default. Both directories are git-ignored.

### GUI design

A Power-BI-inspired dashboard chrome (icon rail + canvas + console), kept in
the suite's own dark theme:

- **Left nav rail (280px, scrollable)** -- every task in the suite is listed
  here, not just categories. Structure: Home row, then one expandable section
  per category (icon badge, name, task count, chevron). Clicking a category
  header toggles that section's tasks in/out of the rail; clicking a task row
  goes straight to its wizard. Whichever row is "active" (Home or the current
  task) is highlighted, kept in sync by `Build-RailNav`, which fully rebuilds
  the rail from `$script:ActiveNavKey`/`$script:ExpandedCategories` on every
  navigation event rather than patching individual rows. This replaced an
  earlier icon-only rail + separate category-grid screen -- the whole point of
  this version is that every fix is one click away without an intermediate
  "pick a category" screen.
- **Two content screens**, shown to the right of the rail:
  1. **Home** -- a card per category (short blurb, fix count). Clicking a card
     doesn't navigate anywhere; it just expands that category in the rail so
     its tasks are visible, since the rail is the only place tasks render now.
  2. **Wizard** -- the task itself: a numbered sequence of steps with Back/Next
     navigation, each step showing a plain-language description, whatever
     inputs it needs, and a "Run this step" button. Multi-step scenarios exist
     for things that are genuinely a sequence (e.g. "Won't sync" = kill
     sessions -> reset the right client -> relaunch and verify); one-shot
     actions (PST export, Quick Repair) are just a single-step wizard, for
     visual consistency.
- **Centered loading overlay** -- `Invoke-GuiAction` shows a dimmed backdrop
  over the content area with a pulsing 3-dot indicator and the busy text
  while an action runs, instead of only a corner status label. The dot
  animation is a `DispatcherTimer` toggling `Opacity` on three fresh
  `Ellipse` objects (no Storyboard, no shared-brush risk).
- **Console** -- the activity log, now with a terminal-style header (three
  colored dots + "Console" label) instead of a plain "Activity log" caption.
  Still the same `Write-Log` output stream underneath.

This is entirely data-driven: `$script:Scenarios` near the top of
`M365Suite.Gui.ps1` is one array of `{ Category, Title, SharedFields, Steps }`
entries, each step a `{ Title, Description, Fields, Command, RunLabel }`
(`Parameters` optional, for a fixed value like `-FullReset`). Adding a new fix
means adding an entry there -- the home cards, category lists, and wizard all
render from it automatically, nothing else to touch. `SharedFields` are
declared once per scenario and stay filled in across all of that scenario's
steps (e.g. the email address used to filter the credential list in Sign-in
hangs or loops). `Description` is normally a plain string, but can be a
scriptblock taking a `{FieldName=value}` hashtable of the scenario's current
`SharedFields` -- lets a step's guidance react to what the tech already typed
in (Sign-in hangs or loops uses this to tailor its message once it recognizes
a Gmail-looking address).

**A closure gotcha worth knowing if you touch this file:** a few click handlers
(category cards, task rows, category header toggles, the field Browse
buttons) are built inside loops/functions and need `.GetNewClosure()` to
capture the right per-iteration value (which category, which field). That
closure fully detaches the scriptblock from the normal scope chain -- not
just variables, but *function resolution and `$script:` variable resolution
too* -- so a bare call to a sibling function like `Show-WizardScreen` or
`Build-RailNav`, or a bare read/write of a `$script:` hashtable like
`$script:ExpandedCategories`, from inside one of these handlers fails at
click time ("term not recognized" / "cannot index into a null array"), even
though the function/variable is right there in the same file. This bit the
category-header toggle handler in `Build-RailNav` specifically, since that
closure is built inside a function (closures built directly at the script's
top level, like the Home card handlers, are less exposed to this but are
still captured the same way for consistency). The fix is to capture both the
function and the `$script:` variable as locals before building the closure
(`$captured = ${function:Build-RailNav}`; `$capturedMap = $script:ExpandedCategories`
-- hashtables are reference types, so mutating the captured local still
mutates the real one) and invoke/reference those locals instead of the bare
names. Every closure in this file follows that pattern now; keep doing so for
new ones.

Every action still runs on a background STA runspace so the window stays
responsive, re-importing the same modules there -- this is a front end over the
exact same `Export-OutlookPST`/`Repair-OutlookOst`/etc. functions the console
menu calls, not a separate implementation. `Invoke-GuiAction` invokes by
**command name + parameter hashtable**, not a passed scriptblock -- a
scriptblock built in one runspace doesn't reliably resolve functions imported
into a different one when invoked there. Confirmation prompts become message
boxes and `Write-Log` output streams into the on-screen log pane instead of (or
alongside) the console/log file, via `Register-SuiteLogSink`/
`Register-SuiteConfirmHandler` in `modules/Common`.

## Layout

- `M365Suite.Gui.ps1` -- WPF front end; data-driven step wizard over the same
  module functions the console menu calls (see "GUI design" above).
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

- `Get-OutlookOAuthCredentials [-EmailAddress <addr>]` -- returns structured
  `{Target, Type, User}` objects (parsed from `cmdkey /list`'s block format),
  not bare strings, so a caller can actually show and act on individual
  entries. Filtered by email address when given (the reliable way to find the
  right one); otherwise a broad Outlook/OAuth/`Olk`/gmail/google match so you
  can eyeball everything if an exact match doesn't turn up anything.
- `Remove-WindowsCredential -Target <exact target name>` -- removes one entry
  by its exact target (confirmed). What the GUI's management view calls per row.
- `Clear-OutlookOAuthCredential -EmailAddress <addr>` -- console convenience:
  removes every entry matching that email (each still confirmed individually).
- `Show-OutlookOAuthCredentials` -- `Write-Log` wrapper around the list, for
  the console menu.
- **GUI**: Outlook Fixes > Sign-in hangs or loops is a live management view --
  a table of cached credentials (optionally filtered by email), select a row
  and remove it, auto-refreshing after. Not just a log dump.
- **Console**: Outlook troubleshooting > options 10/11 (list / clear by email).

Classic Outlook's cached tokens use a `MicrosoftOffice16_Data:OAUTH2:<email>`
target name; new Outlook's use an `Olk/...` prefix (confirmed by inspecting a
real `cmdkey /list` on a dev machine with new Outlook installed). Neither
naming convention is guaranteed stable across updates, which is why matching
is by email address first rather than a hardcoded prefix. If nothing is found,
the stale state may not be in Credential Manager at all -- try
`Clear-NewOutlookCache -FullReset` instead, or revoke the app's access from
the account provider's own security settings (e.g. Google Account > Security
> Third-party access) to force a fully fresh consent.

**Known limitation, confirmed firsthand:** some Gmail/Google Workspace
accounts never complete sign-in in new Outlook at all -- not after clearing
the credential, not after a full reset, not after revoking and re-consenting
from Google's side. Classic Outlook (if installed) worked immediately for the
same account where new Outlook never did. This isn't something this suite can
fix (it's new Outlook's Gmail integration itself), so the wizard's steps
detect a Gmail-looking address in the email field and say so directly, instead
of sending the tech through the full credential-clearing routine with no
indication it might not help. If you hit this, add the account in classic
Outlook instead.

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

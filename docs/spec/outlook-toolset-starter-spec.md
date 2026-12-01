# Outlook PST export + troubleshooting suite — starter spec

Prepared 2026-12-01 for Travis's Dec 1 build session. Original scaffold was
Outlook-only; scope was broadened at build time to an M365 app suite
(Outlook/Word/Excel) — see `README.md` for the resulting layout.

## First decision: where will this run?

- **Classic Outlook (Win32) vs new Outlook for Windows** — COM automation and full
  PST handling exist only in classic Outlook. If target machines run new Outlook,
  the export path changes completely (server-side export instead of client
  automation).
- **Mailbox platform** — Microsoft 365 / Exchange Online, on-prem Exchange, or
  mixed. Server-side options differ.
- **Audience** — tech-run admin tool vs end-user self-help. This decides how much
  guard-railing and plain-language output you need.

> Settled for this build: mixed/unknown Outlook client (classic support built
> first), Microsoft 365 / Exchange Online, tech-run only.

## Module 1: PST export

Candidate approaches, pick per environment:

1. **Classic Outlook COM automation** — drive the running profile to copy folders
   into a new PST. Works per-user, needs Outlook installed and profile configured;
   slow on large mailboxes but no server permissions needed. *(Built — see
   `modules/Outlook/Outlook.psm1:Export-OutlookPST`.)*
2. **Exchange on-prem: `New-MailboxExportRequest`** — server-side, fast, needs
   Mailbox Import Export role and a UNC share target.
3. **Microsoft 365: Purview eDiscovery / compliance export** — server-side PST
   export for Exchange Online; needs compliance permissions and is audit-logged,
   which matters on client tenants.
4. **Manual fallback** — Outlook's own import/export wizard; document it as the
   no-tool path.

Design notes:

- Export to a dated filename (`user-YYYYMMDD.pst`) and log source mailbox, folder
  scope, start/end, item counts, and errors.
- Check PST size limits (50 GB Unicode PST ceiling; warn well before that) and
  split by year/folder if needed.
- Never export over an existing PST; fail if the target exists.
- Verify the result: reopen the PST read-only (or check file size + item count)
  before reporting success.
- Handle the "PST creation disabled by policy" case (`DisablePST` /
  `PSTDisableGrow` registry values) with a clear error message instead of a
  silent failure.

## Module 2: Troubleshooting suite

Group fixes by symptom, each as: detect → back up → fix → verify.

- **Outlook won't open / crashes on launch** — safe mode (`outlook.exe /safe`) to
  isolate add-ins; disable suspect COM add-ins; check for corrupt navigation pane
  (`/resetnavpane`).
- **Profile corruption** — create a new profile rather than deleting the old one;
  export rules and signatures first; keep the old profile until the new one is
  verified.
- **OST problems (won't sync, huge OST, errors)** — close Outlook, rename (don't
  delete) the OST, let it rebuild; check Cached Exchange Mode slider and
  shared-mailbox caching settings.
- **PST/OST file errors** — run scanpst.exe (Inbox Repair Tool) on a copy, not the
  original.
- **Search broken** — check Windows Search indexing status for Outlook; rebuild
  index as last resort; verify the mailbox is actually indexed before rebuilding.
- **Autodiscover / connectivity** — Test E-mail AutoConfiguration, check Connection
  Status dialog, verify DNS (autodiscover CNAME/SRV), test with
  `Test-OutlookConnectivity` where available.
- **Credential prompts loop** — clear stale entries in Windows Credential Manager;
  check for modern-auth vs basic-auth mismatch.
- **Rules misbehaving** — export rules first; `/cleanrules` is destructive
  (deletes server and client rules), so gate it behind an explicit confirmation.
- **Shared mailbox / automapping issues** — verify permissions and automapping in
  Exchange; check `msExchDelegateListLink` behavior on-prem.
- **Office-level damage** — Quick Repair, then Online Repair; Microsoft Support
  and Recovery Assistant (SaRA) scenarios as a guided fallback. *(Built — see
  `modules/Office/Office.psm1`.)*

Safety rules for every module:

- Back up or rename before modifying anything; never delete an OST/PST as a first
  step.
- Log every action with timestamp and result to a local log file the tech can
  attach to a ticket.
- Each fix reports what it changed and how to undo it.
- Destructive actions (rule wipe, profile deletion, index rebuild) require
  explicit confirmation.

## Suggested MVP for the first build session

1. Menu-driven PowerShell script with logging wrapper. *(Built —
   `M365Suite.ps1`.)*
2. PST export via classic Outlook COM (most portable starting point) with dated
   output and verification. *(Built.)*
3. Three fixes: safe-mode add-in isolation, OST rename/rebuild,
   scanpst-on-a-copy. *(Built.)*
4. A `--dry-run` / report-only mode that detects issues without changing
   anything. *(Built — `-DryRun` switch.)*

## Open questions settled while building

- Classic or new Outlook on the target machines? → **Mixed/unknown**; classic
  support built first, client detection (`Get-OutlookClientType`) gates
  classic-only features with a clear error instead of failing silently.
- M365, on-prem Exchange, or both? → **Microsoft 365 / Exchange Online.**
  On-prem (`New-MailboxExportRequest`) not yet built.
- Tech-run only, or safe for end users? → **Tech-run only.**
- Where do logs and exported PSTs land by default? → `.\logs\` and `.\exports\`,
  both git-ignored.

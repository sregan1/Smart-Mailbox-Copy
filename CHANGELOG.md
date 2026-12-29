# Changelog

All notable changes to Smart Mailbox Copy are documented here.

---

## 1.4.0 — 2026-12-29

### Added

- **Tasks, notes and journal folders** (merge mode), the **in-place archive** and **Inbox rules** (created switched off): options in the app, and `--include-other`, `--include-archive`, `--include-rules` on the command line.
- **Group mailboxes:** **Group mailboxes…** on Choose mailboxes, or `copy-group` on the command line, copies one Microsoft 365 group mailbox into another.
- **Permissions and settings** on the Results screen: shows what would be granted, then grants it, through Exchange Online PowerShell (also `tools/Copy-MailboxPermissions.ps1`).  Covers mailbox and folder permissions, the old address as an X500 reply alias, room and equipment booking rules, and safe and blocked senders, and reports forwarding.
- **Catch-up runs.**  A re-run reports items changed, moved or deleted in the source since the earlier copy (new **Changes** sheet in the Excel report).  A moved item is not copied a second time.
- **Update copies of changed messages** (option, `--update-changed`): overwrites only copies this tool made, and only if the target copy has not been changed since.
- **Recoverable Items** (option, `--include-recoverable`): deleted and purged mail that Exchange can still recover is copied into a "Recovered items" folder.
- The log and report say how many hidden folders were left out.
- **Categories and mailbox settings** (option, `--include-settings`): category colors, time zone, language, working hours, date and time formats, Focused Inbox choices, and automatic reply texts, which stay switched off.  The values replaced are listed in the report.
- **Certificate sign-in** from the Windows certificate store (app registrations; `sourceCertThumbprint` / `targetCertThumbprint` in the config).
- **Readiness check** on Review: unreachable targets, targets already holding mail, missing archives, shared and room mailboxes, and a missing `MailboxSettings` permission when rules or settings are chosen.
- `tools/Limit-AppToMailboxes.ps1` limits an app registration to a group of mailboxes.
- Setting to delete old log files (`--keep-logs-days`); `--verify-all`.
- The new screens are translated into all 29 other display languages (machine-assisted, not reviewed by native speakers).
- For developers: offline tests (`tests/`) and live suite scenario S8.

### Changed

- A re-run compares only new messages; ones already found identical and unchanged are not compared again.
- A lost connection is waited out for up to 30 minutes, a refused token is renewed once, and a mailbox that failed for a passing reason is tried once more at the end.  Windows is kept awake during a copy.
- Large folders are listed in bigger pages, and ticking or matching thousands of mailboxes no longer stalls the window.
- The source registration now needs only `MailboxItem.Export.All` rather than `MailboxItem.ImportExport.All`.
- **Options asks three questions:** what to copy, where the mail goes, and which safety checks to run.  Less common choices are folded away, and the folded title says how many are turned on.  Calendar copying is now off until you tick it.  A choice whose permission is missing says so.
- **Review** shows the plan as a short table, readiness problems in their own card, and a warning before mailbox settings or earlier copies in the target are replaced.
- **Source and Target** list each permission once, with what was granted beside it, and separate the ones always needed from the optional ones.
- **Results:** when a mailbox needs a look, **Retry** is the main button and the step is marked amber or red.
- The app has the Smart Solutions logo: its program and taskbar icon, the title bar and Settings.
- When **Next** is off, the reason is shown in a warning banner beside it.
- The Welcome screen is gone: the wizard opens on the source tenant, which now holds **Open a saved migration…** and the reminder to protect the app registrations.  The user guide covers the rest.
- Less text on screen: repeated introductions are gone, the permission lists start folded (and open if a required one is missing), a clean run's next steps are folded away, and the two Exchange windows open with one sentence and a **What gets copied** section.
- **Stop** asks first.  The taskbar button shows progress and flashes when the copy finishes.
- Gray text is darker in the light theme, and red text lighter in the dark theme, so both are easier to read.

### Fixed

- **Start over** is now cleared once a run begins, so **Run again** and **Retry** resume instead of copying contacts and events a second time.
- The **never write to** list now also matches the target's mail address and aliases, not only the address you typed.
- The field-by-field comparison now covers the whole message body, not just its first few hundred characters.
- A folder that cannot be listed, created or copied no longer ends the whole mailbox or loses the other folders' results.  Three such folders in a row end that mailbox, keeping what was copied.
- A second copy of the same source and target on the same computer is refused while the first is running.
- Merging into a target without an Archive (or other system) folder copies it as an ordinary folder.
- Saved migration files keep the calendar leave-out list and the never-write-to list, and the "only mail since" date no longer moves a day.
- The connection check lists each import/export permission separately, so read-only permission no longer shows as enough.
- Creating a calendar, contact folder or rule is no longer repeated after a lost answer.
- A copy into a new folder that copied nothing can be run again with the same folder name.  A same-named folder the tool did not create is still refused.
- Pressing Enter on Review no longer starts the copy, and on Results no longer clears the results.
- Check boxes ticked with a screen reader or voice control now take effect at once, as they do with the mouse and keyboard.
- The time estimate on Review was several times too long for large mailboxes.
- A refused app sign-in is logged as one message, without pages of technical response details.

### Known limits

- Public folders are not supported.

---

## 1.3.0 — 2026-12-23

### Fixed

- **An import is no longer repeated after a dropped connection, timeout or server error** (only after a throttle answer), because the first attempt may already have added the message. The item is reported as failed with a note; a re-run skips it if it arrived.
- A message with unusual data no longer fails the whole comparison; it is counted as "could not be compared".
- A failure or Stop during counting or comparison no longer discards the copy results: they are still in the report.
- Additional calendars nested in the source are created under the default Calendar and found again; `--pim-only` keeps additional calendars and contact folders.
- Contacts, events and tasks skipped because a container folder was not empty are no longer recorded as done, so a later clean run copies them.
- A folder that already exists after a retried create is reused instead of failing.
- A warning appears when the duplicate check cannot match message ids.
- The "only mail since" date now starts at local midnight, not UTC midnight. The report lists the leave-out-by-name and start-over settings.

### Added

- **Copy several mailboxes at the same time.** In the app: Options, Advanced, *Mailboxes at the same time* (1 to 4, default 1). On the command line: `copy-batch --parallel <n>`. Each mailbox keeps its own connection, request budget, resume record and results. The Copy step's folder detail follows one running mailbox (click a row to pick another), log lines now start with the mailbox number such as `[#3]`, and the time estimate allows for the speed-up. The setting is saved in migration files. Start with 2: Microsoft also limits what one app may do in a tenant.

- **Run a saved plan from the command line:** `copy-batch --migration plan.smcmigration --app-only` uses the mailboxes, matches and options saved from the app (options typed on the command line override the file), so a migration can be scheduled or scripted.
- **Results by folder:** on the Results step, selecting a mailbox shows how each of its folders went.
- **Throttling indicator:** while Microsoft slows the copy down, the Copy step says how many requests per mailbox are allowed at once.
- Docs: how to add X500 proxy addresses so replies to migrated mail work across tenants.
- **The new screens and messages are translated** into all 29 other display languages (machine-assisted and not reviewed by native speakers).

### Changed

- The app's progress now comes from events the engine sends (the phase number and how many messages are compared) instead of reading the log text, and the totals shown while copying can no longer step backwards.
- Faster: import uploads are about 8% smaller, and message listings use pages of 1000.
- Faster: the next batch is exported from the source while the current one is still being imported (four imports at a time, no waiting for the slowest item of a batch). Memory stays bounded: export batches are capped at 25 MB, and export responses are read without an extra copy.
- Faster: the source and the target mailbox each get their own request budget, so throttling on one no longer slows the other. A request body is read once, not copied again for every retry.
- Faster comparison: copied messages are read back in groups of 10 through Graph's `$batch` call (one call per mailbox per group, one group at a time) instead of one request per message. Each read is still checked against the same safety rules as a single request, the source is still only read, and no new permission is needed. If `$batch` is not available the comparison falls back to single reads by itself, and reads that Microsoft throttles are asked for again after the wait it names.
- When a copy is stopped part way through a folder, the items already imported in that folder now appear in the counts and report (status "Stopped").
- The log separates throttling from network retries.
- **The Match mailboxes step only appears when it has something to decide.** If every selected mailbox finds its target by the domain swap, the wizard skips it; otherwise it lists only the rows that need a decision, with a *Show all rows* option.
- **The programs have new file names:** the wizard is now `SmartMailboxCopy.exe` (it was `SmartMailboxCopyApp.exe`) and the command-line tool is `SmartMailboxCopyCli.exe` (it was `SmartMailboxCopy.exe`). Update any script or shortcut that starts either one.

---

## 1.2.0 — 2026-11-30

### Added

- **The new screens and messages are translated** into all 29 other display languages (machine-assisted and not reviewed by native speakers, like the rest). The Yes, No and OK buttons of the new message boxes are translated too.

- **Excel results report** — written at the end of every copy (wizard, `copy-tree` and `copy-batch`) to `%LOCALAPPDATA%\SmartMailboxCopy\reports\migration-report-*.xlsx`, and opened from the Results screen. Sheets: Summary (result, totals, comparison, the settings used), Mailboxes, Folders (per folder: source items, copied, already there, failed, items in target), Needs a look (failed items by opaque id, folders whose counts differ, mailboxes that failed or were not run) and Left out. It holds addresses and folder names but never mail content.
- **`--exclude-folder-names`** on the command line (`copy-tree`, `copy-batch`) — leave out top-level folders by exact name, with everything under them.
- **Retry only mailboxes that need a look** on the Results screen: the clean ones are not read or compared again.
- **Save and open a migration** — the registrations, mailbox matches and every option in a `.smcmigration` file (no secrets). Open it from the Welcome screen.
- **Test connection** in the App registrations dialog, a **Copy permission list** button on the Source and Target steps, **Tick highlighted rows** (and Space) on the Choose mailboxes step, and the last registrations used are chosen again at the next start.
- Folder names (not just positions) in the live folder detail. Logs still never contain them.

### Changed

- **Faster at scale** — imports run four at a time per mailbox and the field-by-field comparison four messages at a time; the request guards look ids up in a hash set instead of scanning them; hidden addresses are replaced in one pass; log and journal files stay open instead of being reopened for every line; target folder lists are read once per parent.
- **Adapts to throttling** — when Microsoft answers 429 or 503, every request pauses until its `Retry-After` has passed, the number of requests in flight is halved (once per burst, never below 1), and it climbs back one step after 30 clean responses, up to 4. The log says when it slows down and speeds up.
- Export batches are also capped at about 50 MB, so a run of large attachments cannot exhaust memory.
- Message boxes follow the theme (dark mode) and their buttons are translated.
- Starting a copy while the estimate is still running now cancels the estimate instead of waiting for it; the estimate is kept when nothing has changed.
- The log follows new lines only while it is scrolled to the bottom.
- Registrations and Settings are unavailable while a copy runs.
- The App registrations dialog is taller, so **Test connection** is visible without scrolling. The user guide and README describe all of the above; the screenshots were re-rendered.

### Fixed

- The field-by-field comparison no longer reports contacts, events and tasks that sit in a mail folder (Deleted Items often holds some) as missing copies: they are counted and reconciled, and said so in the log. Found by the first live merge test.
- After a lost resume journal, a re-run into a container folder no longer copies a second time the contacts, events and tasks that sit in a mail folder (such as Deleted Items). The duplicate check works by internet message id, which those items do not have, so they are now left out when the container folder already holds items from an earlier run. (When merging into the real folders they cannot be told apart from the person's own items.) Found by the new test suite.
- A dropped connection, DNS failure, timeout or HTTP 500/502 no longer ends the whole mailbox: the request is retried with a wait, and a `Retry-After` given as a date is honored.
- A target typed as its mail address (when that differs from its sign-in name) failed at run time with "signed in as a different account"; it is now converted to the sign-in name first.
- Stop now works during verification, reconcile and folder discovery, not only while importing. Closing the window during a copy stops it, saves the results, report and log, and then closes.
- The Stop button stayed disabled after "Run again".
- The Debug request trace no longer floods the live log and pushes real lines out.
- An import URL that expires early is replaced and the item retried once instead of being marked failed.
- Unsent mail in the Outbox is never copied (it could be sent by Outlook if it landed in a live Outbox).
- Error messages no longer tell wizard users to pass command-line flags; the 403 check no longer fires on a number inside an ID; the same-mailbox check no longer depends on how the two tenants are written; addresses with unusual characters no longer break request URLs.
- Ticking a mailbox takes one click instead of two.

---

## 1.1.0 — 2026-11-25

### Added

- **A look that matches Smart Copy** — blue app bar, a step bar across the top (finished steps are clickable) instead of the gray step list, card layouts, themed buttons, check boxes, drop-downs and grids, and status chips for Ready, Copying, Done, Needs a look and Failed.
- **Settings dialog** — choose the display language and theme from the blue bar.
- **Light and dark themes** — in Settings, or the same as Windows.
- **30 display languages**, including right-to-left layout for Arabic and Hebrew — in Settings, or the same as Windows. Translations are machine-assisted and not yet reviewed by native speakers; logs, CSV files and the engine's per-mailbox messages stay in English.

### Changed

- **Full-width layout** — the cards and text boxes on every step now use the whole window width instead of stopping at a fixed width.

### Fixed

- **Options step** — the two mail-destination choices ("into one new folder" and "merged into the real folders") were not in one radio group, so once Merge was selected the other choice could not be selected again.

---

## 1.0.0 — 2026-11-23

First release. Please [report issues](https://github.com/sregan1/Smart-Mailbox-Copy/issues): attach the errors log from `%LOCALAPPDATA%\SmartMailboxCopy\logs` (it contains no mail content), and leave out any addresses or secrets.

### Added

- **Windows wizard** — nine steps with an explanation on every screen: Welcome, Source tenant, Target tenant, Choose mailboxes, Match mailboxes, Options, Review, Copy and Results.
- **One mailbox, a chosen few, or a whole tenant** — the tool lists the source tenant's mailboxes, with filters for users, shared/room/equipment (unlicensed), guests, enabled accounts, domain and text, and matches each to a target mailbox (domain swap, editable, CSV import and export).
- **Application (app-only) access** — no one signs in as each mailbox owner. Saved app registrations keep their client secrets encrypted for the Windows user. Connecting checks which application permissions the app was actually granted (✓ or ✗ for each), and `list-mailboxes --app-only` prints them.
- **Whole folder tree, two ways** — nested folders copied either into one new folder in each target mailbox, or merged into the real Inbox, Sent Items, Drafts and other folders. The source is only read; the target is only added to; nothing is ever deleted.
- **Duplicate-safe re-runs and verification** — mail whose internet message id is already in the target folder is skipped, a resume journal remembers finished items, and every copied message can be compared with its source field by field.
- **Optional limits** — leave out folders, copy only mail created on or after a date, or skip messages over a size.
- **Calendar events and contacts** — in merge mode, or on their own with "calendar events and contacts only": the default Calendar and Contacts, plus additional calendars and contact folders (recreated in the target by name; an existing one of the same name is reused). The additional ones need the `Calendars.ReadWrite` and `Contacts.ReadWrite` application permissions on the target. Specific additional calendars or contact folders can be left out by name (for example a subscribed holiday calendar), and the Birthdays calendar, which Outlook builds from contacts, is never copied. Tasks, notes and journal folders are not copied (Graph cannot create them).
- **Size and time estimate, progress and results** — an estimate before the copy, an overall progress bar with time remaining, and a Results screen with totals, a mailbox-by-mailbox table and next steps. Exports: a results CSV, a per-item list (copied, skipped, failed, by item id) and the full log. Notes can be selected and copied.
- **User guide and demo mode** — a user guide (`USER-GUIDE.md`) with screenshots, and a built-in demo mode (`--demo`) that runs the wizard on fictional data with no network calls, used to render the screenshots (`tools/TakeScreenshots.ps1`).
- **Command line** — `copy`, `copy-tree`, `list-mailboxes` and `copy-batch`.
- **Safety guards** — every request is checked before it is sent, a never-write-to list is enforced, and logs and reports never contain mail content, addresses or secrets.

### Known limitations

- **Not supported** — in-place archive, group and public-folder mailboxes (not in Microsoft's general release of the API yet), and Exchange settings such as mail rules and mailbox permissions. The user guide has a checklist for moving those separately.

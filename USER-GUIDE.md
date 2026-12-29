# Smart Mailbox Copy — User Guide

*Copy Exchange Online mail between mailboxes and tenants*

**Version 1.4.0  ·  December 2026**

---

## Table of Contents

1. [Overview](#1-overview)
2. [Security](#2-security)
3. [System Requirements](#3-system-requirements)
4. [Setup — Entra App Registration](#4-setup--entra-app-registration)
5. [Step-by-Step Guide](#5-step-by-step-guide)
6. [Copy Modes — Detailed Reference](#6-copy-modes--detailed-reference)
7. [Results, Logs and Files](#7-results-logs-and-files)
8. [Running Again and Resuming](#8-running-again-and-resuming)
9. [Command Line](#9-command-line)
10. [Troubleshooting](#10-troubleshooting)
11. [Test Results](#11-test-results)
12. [Other Things to Migrate](#12-other-things-to-migrate)

---

## 1. Overview

Smart Mailbox Copy is a Windows desktop application that copies mail between Microsoft 365 (Exchange Online) mailboxes, in the same tenant or across tenants. You can move one mailbox, a chosen few, or everyone. It uses Microsoft Graph's mailbox import/export API, so copied messages keep their dates, read state, flags, categories, attachments and the genuine draft state. Afterward it can compare every copied message with its original, field by field.

A guided wizard takes you through eight steps, with a short explanation on every screen:

| # | Step | What you do |
|---|------|-------------|
| 1 | Source tenant | Connect to the tenant you are copying **from** |
| 2 | Target tenant | Connect to the tenant you are copying **to** |
| 3 | Choose mailboxes | Pick the mailboxes to copy, with filters |
| 4 | Match mailboxes | Say which target mailbox each source mailbox goes into |
| 5 | Options | Choose what to copy, where the mail lands, and the safety checks and limits |
| 6 | Review | Check the plan, the size and the time estimate |
| 7 | Copy | Watch it run; stop and resume whenever you like |
| 8 | Results | See what was copied and checked, and what to do next |

### Key Capabilities

- **One mailbox, a chosen few, or a whole tenant** — with filters for users, shared/room/equipment (unlicensed) mailboxes, guests, enabled accounts, domain and text
- **Two ways to land the mail** — **into one new folder** in each target mailbox (safest), or **merged into the real folders** (Inbox into Inbox, and so on)
- **Calendar events and contacts** — the default Calendar and Contacts, plus additional calendars and contact folders, in the merge option or on their own
- **More than mail and calendars** (optional, new) — tasks, notes and journal, the in-place archive, Inbox rules, mailbox permissions and Microsoft 365 group mailboxes
- **Optional limits** — leave out folders, copy only mail from a date onward, skip very large messages
- **Duplicate-safe re-runs** — mail already in the target is skipped, so a run can be repeated safely
- **Field-by-field verification** — every copied message can be compared with its source afterward
- **Size and time estimate** before you start, and a progress bar with time remaining while it runs
- **Adapts to throttling** — when Microsoft slows the copy down, the tool pauses, copies fewer items at once, and speeds up again when the throttling stops
- **Several mailboxes at the same time** (optional, 1 to 4) — to finish a large migration sooner; each mailbox keeps its own request budget, resume record and results
- **Results screen** with totals, a mailbox-by-mailbox table, and exports: an **Excel report**, a results CSV, a per-item list and the full log
- **Retry only the mailboxes that need a look**, and **save a migration** to a file to carry on later with the same mailboxes, matches and options
- **Read-only source** — the source is only ever read. The tool never deletes anything, anywhere

---

## 2. Security

### No Sign-In as Each Person

The tool signs in with an **app registration** in each tenant, using a client secret. That is how it can reach other people's mailboxes without their passwords.

### Powerful by Design — Your Own App Registration

An app registration with these permissions can reach **every mailbox in its tenant** unless an Exchange administrator restricts it. Create registrations just for this migration, keep their secrets private, and **delete them when you are finished**.

> **Important:** Application permissions are tenant-wide. Treat the client secret like a password for every mailbox in the tenant.

### Secrets Stay on Your PC

Each client secret is encrypted for your Windows user (DPAPI) and stored in `%APPDATA%\SmartMailboxCopy\registrations.json`. It cannot be read on another PC or by another Windows user. Secrets never appear in the logs or reports.

### The Source Is Read-Only

Every request is checked by a guard before it is sent. On the source side only reads (and the export call, which only reads) are allowed.

### The Target Only Receives

The tool can create folders (and, where you choose them, calendars, contact folders and switched-off Inbox rules), create an import session, and read back what it created. It has no delete.

Two optional windows are different: **Permissions and settings…** and **Group mailboxes…** sign you in to Exchange Online PowerShell as an Exchange administrator. The permissions window grants permissions in the target, only after you select **Grant these**; the group window only looks up the two groups.

### Logs Contain No Mail Content

Logs and the per-mailbox reports hide addresses and secrets and never show subjects, sender names, folder names or attachment names. The per-item list holds opaque item ids and folder positions only.

Two places do show more, on purpose, because they are for you. The live **Folder detail** on the Copy step shows folder names on screen (they are never written to a log). The **Excel report** lists mailbox addresses and folder names so it can be handed to someone. It still never contains mail content: no subjects, senders, recipients or attachment names. Keep it as private as the mailboxes themselves.

### No External Servers or Telemetry

Mail travels from the source tenant to your computer and on to the target tenant. Nothing goes to any other service.

---

## 3. System Requirements

| Requirement | Detail |
|---|---|
| **OS** | Windows 10 or 11 (64-bit) |
| **Installation** | None needed with the release download: the wizard is a single self-contained `.exe` |
| **Administrator** | A **global administrator** (or someone who can grant admin consent) in each tenant, to set up the app registrations once |
| **Network** | Internet access to Microsoft 365 from the computer that runs the copy. Keep the computer awake and connected for the whole run |
| **Target mailboxes** | They must already exist, with licenses, before you copy into them |
| **Optional** | For **Permissions and settings…** and **Group mailboxes…** only: the ExchangeOnlineManagement PowerShell module (`Install-Module ExchangeOnlineManagement -Scope CurrentUser`) and an Exchange administrator in each tenant |

---

## 4. Setup — Entra App Registration

You need **one app registration in each tenant** (source and target). If both are the same tenant, one registration can serve both.

### Step 1 — Create the App Registration

1. Open the **Microsoft Entra admin center** → **App registrations** → **New registration**.
2. Give it a name such as *Smart Mailbox Copy (source)*. Choose **Accounts in this organizational directory only**. Select **Register**.
3. On the **Overview** page, copy the **Directory (tenant) ID** and the **Application (client) ID**. You will need both.

### Step 2 — Add API Permissions

Open **API permissions** → **Add a permission** → **Microsoft Graph** → **Application permissions**, add the permissions below, then select **Grant admin consent**.

| Registration | Application permissions |
|---|---|
| **Source** (read and export only) | `Mail.Read`, `MailboxItem.Export.All` (export), `MailboxItem.Read.All`, `MailboxFolder.Read.All`, `User.Read.All` |
| **Target** (import only) | `Mail.ReadWrite`, `MailboxItem.ImportExport.All`, `MailboxItem.Read.All`, `MailboxFolder.Read.All`, `User.Read.All` |

> **Optional — only for additional calendars and contact folders:** to copy a person's additional calendars and contact folders, also add `Calendars.ReadWrite` and `Contacts.ReadWrite` as **Application** permissions on the **target** registration.

> **Optional — tasks, notes, journal, archive and rules:** add `MailboxFolder.ReadWrite.All` on the **target** (tasks, notes, journal, archive), and for Inbox rules `MailboxSettings.Read` on the **source** and `MailboxSettings.ReadWrite` on the **target**.

Make sure each shows **Granted for your organization** with a green check. If you choose *Delegated* instead of *Application* by mistake, the copy will be refused.

> **Important — admin consent is per-tenant:** Consenting in one Microsoft 365 tenant has no effect on any other tenant. Repeat the setup, including a fresh admin consent, in each tenant.

A **certificate** can replace the client secret: upload its public key under **Certificates & secrets**, install it with its private key in your Windows certificate store (Personal), and choose it when you save the registration.  To limit an app to a group of mailboxes, an Exchange administrator can run `tools/Limit-AppToMailboxes.ps1`; permissions limited that way show as missing on the connection check although the copy works.

### Step 3 — Create a Client Secret

Open **Certificates & secrets** → **New client secret**. Copy the secret's **Value** immediately; Microsoft shows it only once. (Do not copy the *Secret ID*; that is a different string and will be rejected.)

### Step 4 — Save the Registration in the App

Select **App registrations** in the blue bar at the top of the wizard, choose **Add**, and fill in a name, the tenant ID, the client ID and the client secret. Select **Test connection** to check the details: it signs in and lists the application permissions the app was granted, and it changes nothing. Then **Save**.

![The App registrations dialog with two saved registrations](docs/screenshots/13-app-registrations.png)

*App registrations dialog — saved registrations, with each client secret encrypted for your Windows user*

> **Note:** The same dialog is available from the **Manage…** button on the Source and Target steps. The app remembers which registrations you used last and picks them again at the next start. The App registrations and Settings buttons are unavailable while a copy is running.

### Language and Theme

Select **Settings** in the blue bar at the top to choose the display language (30 languages; the default follows your Windows display language) and the theme (light, dark, or the same as Windows). A theme applies at once; a new language applies the next time you start the app. The translations were produced with machine assistance and have not been reviewed by native speakers, so please report wording that reads wrongly. Log files, the results CSV files and the messages the copy engine writes for each mailbox stay in English.

![The Settings dialog](docs/screenshots/14-settings.png)

---

## 5. Step-by-Step Guide

Smart Mailbox Copy guides you through an eight-step wizard. The step bar across the top shows your position, and you can return to any finished step at any time before a copy starts: select it in the bar.

> **Note:** The screenshots use fictional data (Contoso as the source tenant, Fabrikam as the target). To try the screens without a tenant, start the app with `SmartMailboxCopy.exe --demo`. Demo mode makes no network calls and saves nothing.

### Step 1 — Source Tenant

The wizard starts here.  A note at the top reminds you that these app registrations can reach every mailbox in their tenant, and **Open a saved migration…** beside it carries on with one you saved earlier (see [Saving a Migration](#saving-a-migration)).

Choose the app registration for the tenant you are copying **from**, then select **Connect and list mailboxes**. The tool signs in with the registration (no browser window) and reads the list of mailboxes.

![The Source tenant step, connected](docs/screenshots/02-source-tenant.png)

*Step 1 — Source tenant, connected, with the permission check*

On the Source and Target steps the permissions list starts folded; select **Permissions this app registration needs** to open it.  It opens by itself if a required one is missing.  Once everything required is granted, its title reads **All required permissions granted**.  The **ⓘ** beside the button says what connecting does.

The panel lists the exact permissions the registration needs; **Copy permission list** puts their names on the clipboard, one per line, ready to paste into a ticket or a script. The ones that are always needed come first, then the ones needed only for some choices. After connecting, the same list shows which **application permissions the app has actually been granted**: ✓ granted, ✗ missing, or a dash for a missing one that only some choices need. A permission you added a moment ago can take 10 minutes or more to work everywhere; wait and connect again. If you limited the app to chosen mailboxes with Exchange, those permissions do not show here, and the copy can still work. If the connection fails, the message says why; see [Troubleshooting](#10-troubleshooting).

Click **Next** once it connects.

### Step 2 — Target Tenant

The same, for the tenant you are copying **to**. The mailboxes you want to copy into must already exist in the target tenant.

![The Target tenant step](docs/screenshots/03-target-tenant.png)

*Step 2 — Target tenant*

![The Target tenant step with a missing permission](docs/screenshots/19-target-missing-permission.png)

*Step 2 — A permission that is always needed is missing (✗); the ones only some choices need show a dash*

Click **Next** to proceed.

### Step 3 — Choose Mailboxes

Every mailbox in the source tenant is listed. Use the filters to narrow the list, then tick the ones to copy.

![The Choose mailboxes step](docs/screenshots/04-choose-mailboxes.png)

*Step 3 — Choose mailboxes, filtered by kind, domain or text*

| Filter | What it does |
|---|---|
| **Users** | Licensed user accounts (shown by default) |
| **Shared, room, equipment (no license)** | Accounts with no license. Microsoft does not say which kind of resource each is, so they are grouped |
| **Guests** | Guest accounts from other organizations |
| **Enabled accounts only** | Hides disabled accounts |
| **Domain** | Only addresses in one domain |
| **Search** | Names or addresses containing your text |

- Your ticks are kept while you change the filters; the count at the bottom shows how many are selected and how many are hidden by the filters.
- **Tick all shown** and **Untick all shown** act on the filtered list only.
- A single click on a check box ticks it. To tick many at once, highlight rows (Ctrl or Shift with the mouse) and select **Tick highlighted rows**, or press **Space**; if they are all ticked already it unticks them.

**Group mailboxes…** copies a Microsoft 365 group mailbox, separately from the list above. See [section 12](#12-other-things-to-migrate).

Click **Next** once your selection is complete.

### Step 4 — Match Mailboxes

Each source mailbox needs a target mailbox. The tool matches them by swapping the domain (`alex.rivera@contoso.com` becomes `alex.rivera@fabrikam.com`) and checks each against the target's real mailbox list.

**If every mailbox finds its target this way, this step is skipped** and the wizard goes straight from Choose mailboxes to Options. Otherwise it lists only the rows that need a decision; tick **Show all rows** to see the matched ones too. A finished step in the step bar can always be reopened.

![The Match mailboxes step](docs/screenshots/05-match-mailboxes.png)

*Step 4 — Match mailboxes, with a row that needs fixing*

- Rows that say **Ready** will be copied. Other rows (for example **Not found in the target tenant**) are left out until you fix them.
- To fix a row, type the correct target address in the **Target mailbox** column.
- Change the **Target domain** and select **Match all rows to this domain** to redo the whole list.
- **Import map** and **Export map** read and write a simple `source,target` CSV file, useful when the names differ in many places.
- Two rows cannot copy into the same target mailbox.

Click **Next** when at least one row is ready.

### Step 5 — Options

This step asks three questions: what to copy, where the mail goes, and which safety checks to run.

![The Options step](docs/screenshots/06-options.png)

*Step 5 — Options*

**What should be copied?**

- **Mail** *(on)* — every folder and message. Untick it, with calendar events and contacts ticked, to copy only those: a good first test of calendar copying, or a way to copy calendars separately
- **Calendar events and contacts** — the default Calendar and Contacts and any additional ones. See [Calendar Events and Contacts](#calendar-events-and-contacts)
- **Tasks, notes and journal**
- **Inbox rules** — every rule is created switched off

Open **More things to copy (optional)** for the in-place archive, deleted mail that can still be recovered, and categories and mailbox settings. When it is closed, its title says how many of them are turned on. See [Tasks, Notes, Journal, Archive and Rules](#tasks-notes-journal-archive-and-rules) and [Categories, Mailbox Settings and Exchange Settings](#categories-mailbox-settings-and-exchange-settings).

![Options with More things to copy opened](docs/screenshots/17-options-more.png)

*Step 5 — More things to copy, opened, with a note about permissions that are not granted*

If a choice needs a permission that the app registration was not granted, a note under it names the permission and the tenant. You can still tick it, because permissions limited to chosen mailboxes with Exchange do not show.

![Options with only calendar events and contacts ticked](docs/screenshots/08-options-calendar-only.png)

*Step 5 — Options with mail unticked, to copy only calendar events and contacts*

**Where should the mail go?**

- **Into one new folder in each target mailbox** *(recommended)* — everything goes into a single new folder you name, with the folder structure preserved underneath. Easy to review or delete in Outlook. Calendar events, contacts and tasks cannot go into this folder: if they are ticked, **Next** stays off until you choose the real folders or untick them
- **Into the real folders of each target mailbox** (merging) — mail lands where the person expects it. This adds items permanently; the tool cannot remove them

**Limit what is copied (optional).** Collapsed by default, because by default everything is copied. Expand it to leave out folders, copy only mail from a date onward, or skip large messages.

![Options with merge selected and the limits expanded](docs/screenshots/07-options-merge-and-limits.png)

*Step 5 — Options with merge selected and the limits expanded*

**Safety checks:**

- **Skip mail that is already in the target** *(on)* — a re-run cannot create duplicates
- **Compare every copied message with its source afterward** *(on)* — adds time, and is what lets the Results screen say "verified identical"
- **Allow target folders that already contain items** — merging refuses to start when a target folder such as the Inbox already holds items, unless this is ticked

**Advanced:** *Update copies of messages that changed* and *Compare every message again* are for later runs (see [Catching Up Later](#catching-up-later)). *Start over* ignores what earlier runs already copied. *Mailboxes at the same time* (1 to 4, default 1) copies several mailboxes side by side; see the Copy step below. *Calendars and contact folders to leave out* lists additional calendars or contact folders (by name) that should not be copied, such as a subscribed holiday calendar. *Mailboxes that must never be written to* is a list of addresses the tool will refuse as a target.

Click **Next** to proceed.

### Step 6 — Review

A plain-language summary of the plan, any warnings, a **readiness check**, and a **size and time estimate**. Nothing has been copied yet.

![The Review step](docs/screenshots/09-review.png)

*Step 6 — Review, with the size and time estimate and warnings*

- The **readiness check** looks at the source and target mailboxes (read only) and lists what could get in the way: targets that cannot be reached or already hold mail, missing archives, shared and room mailboxes, and missing permissions. Mailboxes are named by their number in the list, such as `#2`. The card turns amber when something was found.
- To make the estimate, the tool reads the size of each selected mailbox (read only). You do not have to wait for it: **Start copying** cancels an estimate that is still running. Going back and forward again without changing anything keeps the estimate it already made.
- The time is a range, based on speeds measured in tests with ordinary messages. Very large attachments take longer, and throttling by Microsoft can slow a run down.
- Warnings tell you, for example, how many mailboxes will be left out because no target was found, that merging adds items permanently, or that settings or earlier copies in the target will be replaced.
- If you chose to merge, tick the acknowledgment box.
- After a **Retry only mailboxes that need a look** (see Step 8), the plan says how many mailboxes are being retried; the others are left as they are.
- **Save this migration…**, at the bottom of the window, writes everything on the plan to a file (see [Saving a Migration](#saving-a-migration)).
- Pressing Enter does not start the copy; select the button.

![Review with a readiness problem](docs/screenshots/18-review-readiness.png)

*Step 6 — Review, with the readiness check listing things to look at*

Click **Start copying** and confirm.

### Step 7 — Copy

An overall progress bar, the time remaining, and a row for each mailbox. Open **Folder detail for the running mailbox** to see each folder's progress, and **Log** for the live log.

![The Copy step](docs/screenshots/10-copy-progress.png)

*Step 7 — Copy in progress*

- If Microsoft slows the copy down, an amber line under the progress bar says how many requests per mailbox are allowed at once; it disappears when the copy is back to full speed.
- Mailboxes are copied one after another by default. Within a mailbox, several items are copied at once (up to four). Under **Advanced** on the Options step you can copy up to four mailboxes at the same time, which can finish a big migration sooner. Each mailbox keeps its own request budget, journal and results, but Microsoft also limits what one app may do in one tenant, so start with 2 and watch the log for throttling messages. The folder detail then shows one mailbox at a time: it follows a running mailbox, and clicking a row in the list shows that mailbox instead. Log lines start with the mailbox's number, such as `[#3]`.
- **Throttling:** if Microsoft answers that it is busy, every request pauses for the time it asks, the copy slows down to fewer items at once, and it speeds back up after a stretch without throttling. The log says when it slows down and speeds up. You do not need to do anything.
- The taskbar button shows the progress, and flashes when the copy finishes while you are in another window.
- **Stop** asks first, and works in every phase, including the comparison afterward. Finished items are remembered, so you can run again later and it continues where it left off.
- **Folder detail** shows each folder by name (on screen only). The **Log** follows new lines only while it is scrolled to the bottom, so you can scroll up and read without it jumping.

> **Note:** If you close the window while a copy is running you are asked to confirm. The copy then stops, the results, the Excel report and the log are saved, and the window closes.

### Step 8 — Results

When the copy finishes, the Results screen opens.

![The Results step with one mailbox needing a look](docs/screenshots/11-results-needs-a-look.png)

*Step 8 — Results, with one mailbox that needs a look*

- The banner is green (**Copy complete**), amber (**Finished, with items that need a look**) or red (**The copy stopped**).
- The tiles show mailboxes copied, messages copied, already in the target, failed items, messages verified identical, and the time taken.
- **Mailbox by mailbox** lists each mailbox's result with counts. The **Notes** column explains anything that needs a look; select its text to copy it, or select a row and press Ctrl+C. Select a row to open **Folders of the selected mailbox**, which shows how each of its folders went (items in the source, copied, already there, failed, and the count in the target).
- **What to do next** gives steps that fit what happened.  It is folded after a clean copy and open when something needs a look.
- **Open Excel report** opens the report written at the end of the copy (see [section 7](#7-results-logs-and-files)); use Save As in Excel to keep a copy wherever you like. **Open results (CSV)**, **Open item list (CSV)** and **Open log** open the other files described there. **Copy this summary** puts a plain-text summary on the clipboard.
- **Permissions and settings…** shows the Full Access, Send As, Send on Behalf, Calendar and Inbox permissions that would be granted in the target, and grants them only when you select **Grant these**.
- **Retry only mailboxes that need a look** (shown when any mailbox did not finish cleanly) returns to Review with just those mailboxes. The clean ones are not read, copied or compared again.
- **Run again (resume)** returns to Review with every mailbox; finished items are skipped. **New migration** returns to Choose mailboxes.

![The Results step when everything is clean](docs/screenshots/12-results-complete.png)

*Step 8 — Results when everything copied and verified cleanly*

---

## 6. Copy Modes — Detailed Reference

### Choosing a Mode

| | New folder | Merged |
|---|---|---|
| Where mail goes | One new folder you name, in each target mailbox | The real Inbox, Sent Items, Drafts, Deleted Items, Junk Email and Archive; other folders are recreated beside them |
| Calendar, contacts and tasks | Not copied | Optional (off by default) |
| Existing mail in the target | Untouched (it is a new folder) | Untouched; copied mail is added alongside |
| Undo | Delete the folder in Outlook | Not possible with this tool. Remove items yourself in Outlook |
| Refuses a non-empty target? | No | Yes, unless **Allow target folders that already contain items** is ticked |

Empty system folders (such as Conversation History) are left out. A real folder that has no match in the target is copied as an ordinary folder. **The Outbox is never copied** (in either mode): unsent mail landing in a live Outbox could be sent by Outlook.

### Filters

Filters never change or delete anything in the source; left-out mail is simply not copied. They apply to every selected mailbox and never to calendar events and contacts.

- **Leave out these folders** — Inbox, Sent Items, Drafts, Deleted Items, Junk Email, Archive, and "folders people created" (their own top-level folders). A folder that is left out takes its subfolders with it
- **Only mail created on or after** a date — this is the day each message was created in the mailbox, which is normally the day it arrived. Check a sample after the first copy. If a message's date cannot be read it is kept, never silently dropped
- **Skip messages larger than** a size in MB

A later run with wider filters only adds what the earlier run left out, because mail already in the target is skipped.

### Calendar Events and Contacts

Events (including recurring meetings) go into each target mailbox's **default Calendar**, and contacts into its **default Contacts**, only when mail goes into the real folders, or when **Mail** is unticked.

A person's **additional calendars and contact folders** are copied too. Each is recreated in the target as a real calendar or contact folder with the same name (a same-named one that already exists is reused, so a re-run does not duplicate it). This needs the `Calendars.ReadWrite` and `Contacts.ReadWrite` application permissions on the target app; without them those folders fail with a message saying so, and the rest of the mailbox still copies.

Calendars you merely subscribe to (such as a holiday calendar) cannot be told apart from normal ones, so they are copied like any other unless you list them under **Advanced → Calendars and contact folders to leave out** (one name per line, exactly as Outlook shows it; on the command line, `--exclude-calendars "Name 1;Name 2"`). The **Birthdays** calendar is never copied, because Outlook builds it from contacts. The default Calendar and Contacts are never affected by the list.

### Tasks, Notes, Journal, Archive and Rules

- **Tasks, notes and journal** (merge mode only; `--include-other`): each goes into a target folder of the same name and type, created if missing.
- **In-place archive mailbox** (`--include-archive`): both mailboxes need an archive. Items are counted, not compared, and the only duplicate protection is the resume record. Do not tick *Start over* for an archive that was already copied. Auto-expanded (auxiliary) archives are not followed: what they hold is reported as failed or missing.
- **Inbox rules** (`--include-rules`): every rule is created **switched off**. Check any that forward or redirect mail, then turn on the ones you want. A rule is left out, and listed in the report, if its folder is not in the target or Outlook marks it read only. A rule whose name already exists in the target is left alone. Rules that exist only in one person's Outlook are not visible to Microsoft 365 and are not copied.

> **Note:** After your first run, open the Calendar and Contacts of a few target mailboxes and check them, recurring meetings especially. Events keep their original dates, so look at the date they were scheduled for, not today. To confirm a recurring series arrived as one series, open it and look for "this occurrence" or "the series".

> **Important:** Events and contacts are not checked for duplicates. Do not run the same calendar copy twice with *Start over* ticked.

### Duplicate Check and Verification

- **Duplicate check** — before copying a folder, the tool reads the message ids already in the target folder and skips any source message with the same internet message id
- **Verification** — after copying, each message is compared with its source on every field the API exposes (dates, read state, flags, categories, importance, attachments, recipients and more). The one known harmless difference is the "unmodified" flag bit, which clears on import. A mailbox is marked **Needs a look** if any message differs or cannot be paired

---

### Categories, Mailbox Settings and Exchange Settings

**Deleted mail that can still be recovered** (`--include-recoverable`) copies what is in the mailbox's Recoverable Items (deleted or purged, and kept by Exchange) into an ordinary folder named **Recovered items** in the target.  It goes where people can see it, so check that is what you want, particularly for mailboxes under a legal hold.

**Categories and mailbox settings** (`--include-settings`) adds the source's categories and Focused Inbox choices, and sets the time zone, language, working hours, date and time formats and automatic reply texts.  Automatic replies are never switched on; if they are on in the target, their text is left alone.  The values replaced are listed in the report.  Needs the `MailboxSettings` permissions.

**Permissions and settings…** on Results handles what only Exchange PowerShell can: mailbox permissions, the old address as an X500 reply alias, room and equipment booking rules, safe and blocked senders.  Forwarding is reported, never set.  Before cutting over, check that no retention policy in the target will archive or delete old mail soon after it arrives.

---

## 7. Results, Logs and Files

Everything is written under `%LOCALAPPDATA%\SmartMailboxCopy`:

| File | What it holds |
|---|---|
| `logs\run-<time>.log` | The full log, including a line for every request |
| `logs\run-<time>.errors.log` | Warnings and errors only, with details |
| `logs\items-<time>.csv` | One row per item: time, mailbox number, folder position, item id, result (`copied`, `skipped`, `failed`) and detail |
| `reports\migration-report-<time>.xlsx` | The **Excel report** (see below) |
| `reports\batch-<time>.csv` | One row per mailbox with its result. Mailbox numbers match the item list |
| `reports\copy-<time>.md` | A readable summary of the run |
| `journals\` | The resume journal (see [section 8](#8-running-again-and-resuming)) |

The **Past runs and reports** button (blue bar at the top) opens the reports folder. The logs and the item list never contain subjects, sender names, folder names or attachment names, only opaque ids and folder positions such as `3.2`. The item list opens in Excel.

### The Excel Report

Every copy ends by writing an Excel workbook, even one that stopped early or hit an error, so there is always something to hand over. Open it from the Results screen (**Open Excel report**) or from the reports folder. The command line writes it too and prints its path. Its sheets:

| Sheet | What it shows |
|---|---|
| **Summary** | The overall result, when it started and how long it took, totals (mailboxes, items copied, already there, failed, data size), the comparison with the source (compared, identical, different, not compared), and the settings the run used |
| **Mailboxes** | One row per mailbox: result (colored), folders, items, copied, already there, failed, folders whose counts differ, comparison counts, size and notes |
| **Folders** | One row per folder per mailbox: position, name, kind, items in the source, copied, already there, failed, items in the target and status |
| **Needs a look** | Failed items (by opaque item id, never content), folders whose item counts differ, folders that could not be compared, mailboxes that failed or were not run, and why |
| **Left out** | Folders that were skipped, with the reason (the Outbox, tasks and notes, folders you chose to leave out) |

The report lists mailbox addresses and folder names, so keep it as private as the mailboxes. It never contains mail content. Contacts and calendar items are counted and reconciled but not compared field by field.

---

## 8. Running Again and Resuming

- **Resume journal** — remembers every item that was copied for each source and target pair. If a run is stopped or interrupted, **Run again (resume)** carries on without copying anything twice
- **Duplicate check** — a second safeguard: even if the journal is lost, mail already in the target is skipped
- **Catching up** — to pick up mail that arrived in the source after a run, run again with the same settings. Only new mail is copied
- **Retry only mailboxes that need a look** — on the Results screen; runs again for just the mailboxes that did not finish cleanly
- **Start over** (Advanced) — ignores the journal. Use it only after you have emptied the target yourself; otherwise the journal would make the tool skip items you deleted. When merging, the earlier copy's mail is now in those folders, so the "Allow target folders that already contain items" box must also be ticked

### Saving a Migration

Choosing mailboxes and matching them can take a while for a large tenant. On the Review step, **Save this migration…** writes a `.smcmigration` file holding the two registrations (by tenant and client ID), every mailbox match and every option. It holds mailbox addresses but no secrets. To carry on later, select **Open a saved migration…** on the Source tenant step: the options are set at once, then connect to the source and target and the mailboxes and matches you saved are filled in. Mailboxes that are no longer in the source tenant are left out, and you are told how many.

> **Note:** Because the tool cannot delete, resetting a test target is a manual job in Outlook: delete the folders and items the copy added, and tick **Start over** before the next run.

---

### Catching Up Later

Run the same mailboxes again (same mode and folder) to bring the target up to date before you cut over:

- New items are copied.  Items already copied are not copied again, including ones **moved** to another source folder.
- A message that only changed between **read and unread** is not noticed: Exchange does not mark it as changed.
- Items **changed** or **deleted** in the source are listed on the **Changes** sheet of the Excel report.  Nothing is ever deleted from the target.
- Tick **Update copies of messages that changed in the source** (Options, Advanced) to overwrite the copies of changed items.  Only copies this tool made can be updated, and Exchange refuses if the target copy was changed too; that is reported, not forced.
- Messages found identical earlier are not compared again.  Tick **Compare every message again**, also under Advanced, to re-check everything.

Items copied by version 1.3.0 or earlier are tracked for changes from their next run on.

---

## 9. Command Line

`SmartMailboxCopyCli.exe` (included in the release zip) offers the same engine for scripting. Run it with no arguments for the full list. The main commands:

| Command | Purpose |
|---|---|
| `list-mailboxes --side source\|target --app-only` | List a tenant's mailboxes and print the application permissions the app was granted; with `--map-to-domain <domain> --out map.csv` it also writes a `source,target` map |
| `copy-batch --map map.csv (--target-container <name> \| --merge-wellknown) --app-only` | Copy every mailbox in the map, one after another (add `--parallel 2` to copy several at once, 1 to 4) |
| `copy-batch --migration plan.smcmigration --app-only` | Run a plan saved from the app: its mailboxes, matches and options (credentials still come from the config file; options typed on the command line override the file) |
| `copy-tree …` | Copy one mailbox's whole folder tree (interactive sign-in or `--app-only`) |
| `copy …` | Copy one top-level folder into a new folder |
| `copy-group --source-group <guid> --target-group <guid> --app-only` | Copy one group mailbox into another |

`copy-tree` and `copy-batch` write the Excel report when they finish and print `excel:` with its path. Useful options: `--include-pim`, `--include-other`, `--include-archive`, `--include-rules`, `--pim-only`, `--no-extra-pim`, `--exclude-calendars`, `--exclude-folder-names` (leave out top-level folders by exact name, separated by semicolons), `--allow-nonempty`, `--allow-existing` (import into a destination folder that already exists), `--no-dedupe`, `--no-verify`, `--fresh`, `--scan` (read-only survey), `--exclude-folders`, `--since`, `--max-item-mb`, `--config <path>` (use a config file other than the one found by searching upward from the current folder) and `--verbose` (also show the request-by-request trace on screen; it is always written to the log file).

The command line reads its settings from `smartmailboxcopy.config.json` (copy `smartmailboxcopy.config.sample.json` and fill it in; the file is ignored by git because it holds secrets).

---

## 10. Troubleshooting

### "The client secret is not valid" (AADSTS7000215)

You saved the secret's **ID** instead of its **Value**, or it belongs to a different app. Create a new secret and save its Value under **Manage**.

### "The client secret has expired"

Create a new secret and update it under **Manage**.

### "That application (client) ID was not found in this tenant"

The tenant ID and client ID do not belong together. Check both on the registration's Overview page.

### "The app is missing the User.Read.All application permission, or admin consent has not been granted"

Add `User.Read.All` as an **Application** permission and select **Grant admin consent**.

### A ✗ next to a permission on the Source or Target step

That application permission was not granted, or admin consent is missing. Add it under API permissions as an **Application** permission, select **Grant admin consent**, wait 10 minutes or more, and connect again.

### "Access is denied" when the copy starts (HTTP 403)

A needed **Application** permission is missing or not consented. The target needs `Mail.ReadWrite` and the import/export and read permissions in [section 4](#4-setup--entra-app-registration); additional calendars and contact folders also need `Calendars.ReadWrite` and `Contacts.ReadWrite`. New permissions can take 10 minutes or more to work everywhere.

### "Not found in the target tenant" in the Match step

The target mailbox does not exist or has no mailbox address yet. Create or license it, then reconnect on the Target step to reload the list, or type the right address.

### "These target folders already hold mail"

Merging into a non-empty folder is refused by default. Tick **Allow target folders that already contain items** if that is what you want. This also applies after **Start over**, because the earlier copy's mail is now in those folders.

### A re-run copies nothing

The journal or the duplicate check found everything already copied. That is the intended behavior. If you emptied the target on purpose, tick **Start over**.

### "HTTP 429 / waiting, then retrying" in the log

Microsoft is throttling. The tool pauses all requests for the time Microsoft asks, copies fewer items at once ("throttled: … slows to N at a time"), retries, and speeds up again when the throttling stops ("speeding up to N at a time"). Large copies may simply take longer. Dropped connections and server errors (HTTP 500, 502) are retried the same way, without slowing down.

### "The Excel report could not be written"

The copy itself is not affected. The most common cause is an earlier copy of the report still open in Excel under the same name, or no write access to `%LOCALAPPDATA%\SmartMailboxCopy\reports`. The results CSV and the log are still there.

### "… of the saved mailboxes are not in the source tenant list"

A saved migration named mailboxes that the source tenant no longer lists (deleted, renamed, or the wrong source registration). They are left out; check that you connected the same source tenant the migration was saved from.

### A mailbox shows "Needs a look"

Open **Notes** on the Results screen and the item list for the failed item ids. Fix the cause and run again; finished items are not copied twice.

### The wizard asks to confirm before closing

A copy is running. Closing stops it (the results, report and log are saved first), and it can be resumed.

### A "Failed" mailbox says the target "is signed in as a different account"

The address you typed in the Match step is not that mailbox's sign-in name. The wizard converts a mail address to the sign-in name automatically; if you still see this, check the address against the target tenant's list.

### Getting Help

If something fails and the message is not clear, open the errors log (`run-<time>.errors.log`). It has the details without any mail content, so it is safe to share when asking for help. Please [report issues](https://github.com/sregan1/Smart-Mailbox-Copy/issues) there.

---

## 11. Test Results

**Run live against real tenants, with synthetic mail:**

- Copying one folder, and a whole folder tree, within a tenant and across tenants: every message identical on every compared field.
- Merging into the real folders (interactive sign-in): identical on every compared field, existing mail untouched.
- The wizard, which the author has run repeatedly against test tenants.
- A shared mailbox as the source: its 35 messages (13 folders) were copied into a user mailbox in another tenant, identical on every compared field.
- A batch of two mailboxes, a test user and a shared mailbox, copied one after another into a user mailbox and a shared mailbox in another tenant: 549 messages, all identical on every compared field, no failures.
- App-only access, with no signed-in user (application permissions only; every delegated permission removed from the apps): listing mailboxes in both tenants, and a one-mailbox copy of 495 messages in 4.7 minutes, identical on every compared field, with no throttling.
- Calendar events and contacts, counts only: 107 items copied into the default Calendar and Contacts and into additional calendars and contact folders (one nested), with no failures, matching counts, and a clean resume.
- Two mailboxes copied at the same time (`--parallel 2`), a test user and a shared mailbox, each into its own target mailbox: 326 messages, all identical on every compared field, no failures and no throttling.
- A group mailbox copied into a group in another tenant from the command line: one simple message, which then showed in Outlook.

**Not supported:** public folders, and the Exchange settings listed in [section 12](#12-other-things-to-migrate). Shared, room and equipment mailboxes: mail from a shared mailbox, as the source and as the target, is proven; booking policies and other resource settings are not copied.

> **Note:** Do a small trial first (one mailbox, into a new folder) and check the result in Outlook before you copy at scale.

---

## 12. Other Things to Migrate

Smart Mailbox Copy copies mailbox *items*. Some things people expect in a migration are Exchange *settings* or other kinds of mailbox, which the import/export API does not cover. Plan to move them separately. The commands below are starting points; check them against Microsoft's current documentation and try them on a test mailbox first.

| What | Why it is not copied | How to move it |
|---|---|---|
| **Auto-expanded archives** | The extra archive mailboxes are not followed by this tool | The primary archive is copied with **In-place archive mailbox**; move the rest with another tool |
| **Mailbox and folder permissions** (Full Access, Send As, Send on behalf, Calendar, Inbox) | Exchange setting, not an item | Select **Permissions and settings…** on the Results screen, then **Check permissions**, read the list, and select **Grant these**. You need the module (`Install-Module ExchangeOnlineManagement -Scope CurrentUser`) and an Exchange administrator in each tenant. People who have access but are not among the copied mailboxes are skipped and listed |
| **Room and equipment settings** (booking policy, capacity, delegates) | Exchange setting | `Get-CalendarProcessing -Identity <room> \| Format-List` in the source, then `Set-CalendarProcessing` and `Set-Place` in the target |
| **Microsoft 365 Groups and Teams** | Copied separately from user mailboxes | **Group mailboxes…** on the Choose mailboxes screen copies one: create the target group, enter both addresses, then **Find groups** (Exchange administrator sign-in, needs the ExchangeOnlineManagement module) and **Copy group**.  On the command line use `copy-group` (create the target group first; get each ID with `Get-UnifiedGroup <name> \| fl ExchangeGuid`; add `--allow-nonempty`, as a new group already holds a welcome message).  Otherwise use a tool for groups and Teams. The group's SharePoint site content can be copied with a SharePoint copy tool |
| **Public folders** | No public folder support available in Microsoft Graph at present | Use Microsoft's public folder migration, or a dedicated tool |
| **Replies to migrated mail** (cross-tenant) | Old messages keep the sender's source-tenant address. Exchange matches a reply to a person by their legacy Exchange address, so replying to a migrated internal message can bounce | Add the source mailbox's legacy address as an X500 proxy address on the target mailbox: read `LegacyExchangeDN` from the source (`Get-Mailbox <user> \| Format-List LegacyExchangeDN`) and add `X500:<that value>` with `Set-Mailbox <target> -EmailAddresses @{add="X500:<value>"}` (on-premises or hybrid targets: `Set-RemoteMailbox`) |

![The Permissions and settings window](docs/screenshots/15-permissions-and-settings.png)

*Permissions and settings: check first, then grant*

![The Group mailboxes window](docs/screenshots/16-group-mailboxes.png)

*Group mailboxes: find both groups, then copy*

Keep a short record of which of these you have moved for each mailbox, and tell people to check their rules and delegates the first day after the cutover.

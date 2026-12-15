# Club Event Manager (Google Apps Script)

Google Apps Script project **bound to a Google Sheet** that automates event admin for a university club
(Adelaide, timezone `Australia/Adelaide`). Replaces manually copying Drive folders and templates.

## Files
- `Code.gs` – the whole script (single file, ~120 KB). **Source of truth.** The user pastes it over Code.gs in the Apps Script editor.
- `appsscript.json` – manifest (V8, Advanced Docs service `Docs` v1 enabled). Timezone is the user's (Adelaide); other clubs change it (README step 5, setup warns on script/sheet mismatch).
- `LICENSE` – MIT. Shared with other clubs: keep club-specific values as examples/defaults (README "What's pre-filled").
- `test/gas-stubs.js` – in-memory fakes of SpreadsheetApp, UrlFetchApp, Utilities, PropertiesService, etc. Loads Code.gs into a `vm` context.
- `test/*.test.js` – Node tests (`node:test`). Run `npm test` (syntax check + tests, TZ=Australia/Adelaide). No npm dependencies.

**Hard constraint: there is NO server/hosting.** Everything runs inside Apps Script (REST via UrlFetchApp,
time-driven triggers, a web app for "Mark done" links). Never propose anything needing an always-on process.

## What it does
- Events tab: one row per event (name, date, optional end date, start/end time, venue, officers' Discord IDs, optional semester, status).
  Menu **Events**: Create / Update / Delete selected event, Re-sync task calendar, Send reminders now,
  Install daily reminders (8am), Refresh task status now, Create/refresh Tasks post, Create/refresh public events list, First-time setup.
- Semesters: Config `Semester Start Months` (default `1,7`, `none` = no Sem folders/tags) via `semesterStarts_`/`semesterFor_(date, override, cfg)`.
- **Multi-day**: optional "End Date" (blank/TBD = single-day). Start Time = first day, End Time = last day. Always go through
  `endDate_`/`isMultiDay_`, `dateText_` ({{DATE}}), `whenText_` (forum post, public list), `eventTimes_` (calendar, Discord event)
  and `taskDue_` (offsets > 0 count from the last day, others from the first). Folder, post title, semester and the Discord event
  window use the first day. Multi-day needs both times for a timed calendar entry / public Discord event, else all-day / skipped.
  Single-day output must stay identical (fingerprints). A bad End Date stops Create/Update (`endDateProblem_`).
- **Create**: warns on date clashes (calendars + Known External Events tab + other rows), makes Drive folder
  `<root>/<year>/Sem <n>/yyyy-mm-dd <Event Name>`, copies up to 4 templates (Event Details doc, Slides, Feedback Form,
  Catering Order sheet – each only if its template ID is set; bad ID = skipped with ⚠; `TEMPLATE_FILES`/`copyTemplates_`), replaces `{{PLACEHOLDERS}}`, builds a timeline from **Timeline Template**
  into **Tasks** and a "Timeline" tab inside the Event Details doc, creates calendar entries (event + one all-day entry
  per task, coloured by type, title like "[POST] <event>"), and creates a Discord **forum post** (semester + year tags from Config).
- **Update**: re-applies changed date/time/venue/name/officers: swaps text in docs (hidden "Applied …" snapshot columns),
  (and the event name, via hidden "Applied Name", falling back to the folder name), renames/moves folder, adds files whose template was set since (`Files` step), recalculates task due dates, resyncs calendars, edits the Discord first message and posts a change note,
  renames the forum post ("yyyy-mm-dd Name") with the bot (`renameDiscordPost_`, PATCH /channels/{thread}, unarchives on 50083;
  needs Manage Threads in the committee server) - no bot or failure = ⚠ "rename by hand", never fails the update.
  Update Progress also stores the pre-update name/date (`oldName`/`oldDate`) so a resumed run still sees them.
  Dry-run popup first. **Never deletes files.** Resumable: hidden "Update Progress" column stores finished steps + fingerprint.
- **Delete event**: the only place anything is trashed.
- **Daily 8am trigger** (`sendDueReminders`): per-event reminders in each event's thread (due within N days + overdue,
  pings task users/roles + officers, "Mark done" link); refreshes the shared **Tasks** forum post (embed, next 20 tasks);
  refreshes the **public events list** (embed in a public text channel via a second webhook, next 14 days, max 10,
  Status=Created only, no internal links).
- **Public Discord events** (bot token, REST only, bot offline): `syncDiscordEvents_` (8am job + menu "Sync Discord events now")
  creates a Scheduled Event (`entity_type` 3, location = venue, description = optional "Public Description" column) on the
  public server (Config "Discord Events Server ID") for Created rows within "Discord Events Days Ahead" (14) that have a start
  time; PATCHes when the hidden "Applied Discord Event" fingerprint differs; deletes on Cancelled / Delete event. Create/Update
  sync their row immediately. "Discord Event ID" column. Token in Script Properties `DISCORD_BOT_TOKEN` (menu "Set Discord bot token").
- **Live task status** (`refreshTaskStatus_` / `refreshEventStatus_`): the forum post's first message shows
  `**Timeline** (n/m done)` with ✅ done (struck) / ⚠️ overdue / ⬜ open + Mark done links; the Events "Open Tasks" column
  (right after `Auto ->`, red if overdue, green when all done) shows the same count. Refreshed at 8am, on Mark done, on Update,
  and by menu "Refresh task status now". Scope: Created events until all tasks done and last due 7+ days ago. Edits only when
  the hidden "Applied Post" MD5 fingerprint differs; archived thread (Discord 50083) = ↷ skipped, retried next run.
- **Done tasks off the calendar** (Config `Remove Done Tasks From Calendar`, default `off`): `syncDoneTasks_` (Mark done, 8am,
  "Refresh task status now") and `syncTaskCalendar_` (Update, Re-sync) delete done tasks' entries and write `removed` in the task's
  Calendar Event ID; unticked tasks get a new entry. Never touches the event's own entry.
- **Mark done web app** (`doGet`/`markTaskDone`): execute as owner, access "Anyone"; URL must end `/exec`. Works on the user's deployment.
- **Log tab** (`log_`/`flushLog_`), **How to use** tab (`HELP_LINES`, rebuilt when `HELP_VERSION` changes),
  header notes (`HEADER_NOTES`).

Tabs (created/maintained by `setupSheets`): Events, Timeline Template, Tasks, Config (Setting/Value/Notes; also
script-managed values like Tasks Thread ID, Public Events Message ID), Known External Events, Log, How to use, Dropdown Options
(banner row 1, headings row 3: Sponsors/Locations/Collaborators feed Sponsor/Venue/Collaborators dropdowns; seeded with
"Example …" placeholders only when created). Events also has committee-only columns the script ignores (Tentative Bookings,
Type, Sponsor, Collaborators, Notes / Comments) and green divider columns "<- Manual" / "Auto ->" filled down every row.

## Conventions – keep following these
- Read/write cells **by header name** (`headerMap_`, `ensureColumns_`, `ensureEventColumns_`), never by position.
  Use `lastDataRow_` (checkbox columns inflate `getLastRow`).
- Discord IDs are 18 digits: columns/cells must be **Plain text** (`'@'`). Parse with `idsFrom_`.
- Only **Root Folder ID** is required; everything else is optional (blank = that part is skipped). Config notes start with
  `Required.`, `Optional.`/`Optional (default N).` or `Filled in by the script` (tested).
- New settings go in the right group of `CONFIG_GROUPS` (REQUIRED red / OPTIONAL / DISCORD BOT REQUIRED; `CONFIG_KEYS` is
  derived). `layoutConfig_` (setup, and after `addConfigTagRows_`) rebuilds the Config tab in group order with a coloured
  title row per group and a blank row between, keeping every value and unknown rows; `getConfig_` ignores title rows.
  Script-written config values use `setConfigValue_`.
- All Discord HTTP goes through `discordFetch_` (429 retry_after, optional 5xx retry for safe requests, pacing).
  Rate-limitable Google calls use `retry_` (create-like calls retry only on explicit rate-limit messages).
- Time budget: `startClock_()` at entry points; `guard_()` / `tooLate_()` stop before the 6-minute limit.
  `LockService` for menu actions. Entry points `flushLog_()` in `finally`.
- Multi-step actions report per-step results (✓ / ⚠ / ↷ already done / ⏭ skipped).
- **Destructive actions need a dry-run popup and must never delete user files** outside Delete event.
- Whenever behaviour/columns/config/menu change: update `HEADER_NOTES`, `CONFIG_KEYS` notes, `HELP_LINES`
  ([text, style] pairs) and **bump `HELP_VERSION`**.
- Webhook posts use `allowed_mentions: { parse: [] }` plus explicit users/roles. Discord links as `[text](<url>)`.
- Secrets (e.g. a future bot token) go in **Script Properties**, never in the sheet.

## Gotchas learned
- Discord webhooks can't make real buttons, rename posts, change tags or pin (the bot token renames posts on Update).
- Forum webhook posts need `thread_name` and return the thread id in `channel_id`; the first message of a forum post
  has the same id as the thread (edit via `/messages/{threadId}?thread_id={threadId}`).
- Bound scripts copy with the sheet, but triggers, web-app deployment, authorization and Script Properties do not.
- Testing: no Apps Script runtime locally. Values created inside the vm are cross-realm – compare arrays with
  `Array.from(...)`, and the real `Date` is passed into the context so `instanceof Date` works.
- Tested for real by the user as features were built; new clubs should still do their first run against a test channel/calendar/folder.

## Working style
Concise answers. Say what changed and how to apply it (paste over Code.gs, save, reload the sheet, run First-time setup
if columns/config changed; redeploy the web app – Manage deployments > edit > New version – only if web-app code changed).
No unrequested features. Ask before big design changes; otherwise implement and test (`npm test`, add tests for new logic).

## Planned next features (discuss before building)
1. ~~Discord Scheduled Events via a bot token~~ – built (see "Public Discord events" above).
2. **Hourly "interested" → role sync**: hourly trigger; for each script-created scheduled event, page through interested
   users, create/assign mentionable role "Event: <name>", remove when interest withdrawn, rename on event rename, delete
   when the event completes/cancels/vanishes. State (event id, role id, user IDs given the role) in a hidden tab so it never
   lists guild members (privileged intent). Bot needs Manage Roles, role above managed roles. Handle 404 for departed members,
   250-role cap, recurring events (probably unsupported), ≤1 h lag. Resumable under the time budget.
3. Not yet agreed: bot token for retagging/pinning forum posts; Run Sheet doc template; "Show publicly" column;
   venue/time-slot clash check; archive-finished-events action; ownership on a shared club account / Shared Drive;
   splitting Code.gs into several files or using clasp.

## Known risks
- Everything runs as the account that installed it (triggers, files, calendar); ownership should move to a shared club account.

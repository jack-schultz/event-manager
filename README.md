# Club Event Manager

A Google Apps Script bound to a Google Sheet (the **Event Manager Sheet**) that automates event admin for the club: Drive folders and
templates, a task timeline, calendar entries, Discord forum posts, daily reminders, a public events list and
Discord scheduled events. Everything runs inside Google Apps Script – there is no server to host.

## Why this is useful

- **No ongoing costs.** It runs entirely on a free Google account and Discord webhooks – no server, hosting,
  subscriptions or paid tools, and nothing to keep running.
- **One row, everything set up.** Fill in an event's name, date, time and venue, click **Create**, and you get the Drive
  folder, filled-in templates, a task timeline, calendar entries and a Discord post, instead of an hour of copying
  folders and pasting details.
- **Multi-day events too.** Fill in the optional **End Date** for a hackathon or camp: still one row, one folder, one calendar
  entry and one Discord post. Start Time is on the first day, End Time on the last.
- **Changes flow everywhere.** Move the date or venue and **Update** fixes the docs, folder name, task due dates,
  calendars and Discord post for you.
- **Nothing falls through the cracks.** Daily reminders ping the right people in each event's thread, with one-click
  "Mark done" links and a live progress count.
- **Easy to adapt, no coding needed.** It's data driven: the task timeline, templates, dropdowns, Discord tags and
  settings all live in tabs of the sheet, so your committee can change how it works by editing cells – not code.
- **Open and transparent.** One script you paste in yourself, MIT licensed, with everything stored in your own Drive,
  Calendar and Discord.

## How to install

You need a Google account that will own the Event Manager Sheet, Drive files, calendars and triggers (ideally a shared club
account – everything runs as whoever installs it), and admin rights on the club's Discord server(s).

### 1. Create the Events folder and the Event Manager Sheet, then paste in the script

1. In Google Drive, create a top-level folder called **Events**.
2. Inside the Events folder, create a blank Google Sheet named **Event Manager Sheet**. The script creates the
   year folders next to it, so the Events folder ends up looking like this:

   ```
   Events/
   ├── Event Manager Sheet
   ├── 2026/
   │   ├── Sem 1/
   │   │   └── 2026-03-12 Welcome BBQ/
   │   └── Sem 2/
   └── 2027/
   ```
3. In the Event Manager Sheet: **Extensions > Apps Script**. This opens a script project bound to the sheet.
4. Delete everything in `Code.gs` and paste in the full contents of [`Code.gs`](Code.gs) from this repo.
5. Turn on the manifest: **Project Settings (gear icon) > tick "Show 'appsscript.json' manifest file in editor"**.
   Open `appsscript.json` in the editor and replace it with [`appsscript.json`](appsscript.json) from this repo
   (this enables the Google Docs advanced service and sets the time zone).
   **Change `"timeZone"` to your club's time zone** before saving – the file in this repo uses `Australia/Adelaide`.
   Use an [IANA name](https://en.wikipedia.org/wiki/List_of_tz_database_time_zones) such as `Europe/London` or
   `America/New_York`. Set the same time zone for the sheet in **File > Settings**; First-time setup warns you if the two differ.
   *Alternative:* **Services (+) > Google Docs API > Add**, and set the time zone in Project Settings.
6. Save (Ctrl/Cmd + S).

### 2. Run First-time setup

1. Reload the Event Manager Sheet. An **Events** menu appears (it can take a few seconds).
2. **Events > First-time setup**. Google will ask you to authorise the script – choose your account, then
   **Advanced > Go to (project name) (unsafe) > Allow** (the warning appears because the script is yours and unverified).
3. Run **First-time setup** again if the first click only did the authorisation.

This creates the tabs: Events, Timeline Template, Tasks, Config, Known External Events, Log, How to use and
Dropdown Options. The Log tab starts hidden (**View > Hidden sheets > Log**). The **How to use** tab explains day-to-day use; every column header has a note explaining it.

### 3. Prepare Google Drive and templates

1. Copy the **ID** of the Events folder from step 1 – the string after `/folders/` in its URL. Event folders are
   created inside it as `<year>/Sem <n>/yyyy-mm-dd <Event Name>`. Semesters follow **Semester Start Months** on Config
   (default `1,7` = Jan–Jun is Sem 1, Jul–Dec is Sem 2; e.g. `2,7`, or trimesters `2,6,10`). Set it to `none` for no Sem
   folders: events then go straight into `<year>/`.
2. Optionally make up to four templates (anywhere in Drive). Each is optional – no template ID on Config means that file
   isn't made for events (you can add one later; **Update selected event** then adds it to existing events):
   - **Event Details** – Google Doc
   - **Slides** – Google Slides
   - **Feedback Form** – Google Form
   - **Catering Order** – Google Sheet

   They can contain placeholders `{{EVENT_NAME}}`, `{{DATE}}`, `{{START_TIME}}`, `{{END_TIME}}`, `{{VENUE}}`
   (the Doc can also contain `{{TIMELINE}}`).
3. Copy each template's **ID** – the long string in its URL between `/d/` and `/edit`.

### 4. Prepare Discord

Turn on **Developer Mode** (User Settings > Advanced) so you can right-click > Copy ID on servers, channels and users.
Set Discord up after creating some events? Run **Update selected event** on each one: it makes the missing forum post,
fills in the Discord Thread link and adds the public Discord event.

1. **Internal forum channel** (committee only): Channel settings > Integrations > Webhooks > New Webhook > Copy Webhook URL.
2. **Forum tags**: in the forum channel create tags for each semester (Semester 1, Semester 2, … – none if Semester Start
   Months is `none`) and each year (2026, 2027, …).
   Get each tag's ID (e.g. from the browser dev tools, or right-click the tag with Developer Mode on if your client offers it).
3. **Public events list** (optional): in a public *text* channel, create a second webhook and copy its URL.
4. **Discord scheduled events** (optional):
   1. [Discord Developer Portal](https://discord.com/developers/applications) > New Application > **Bot** > Reset Token, copy the token.
   2. OAuth2 > URL Generator: scope `bot`, permissions **Create Events** and **Manage Events**. Open the URL and add
      the bot to the public server. The bot never needs to be online.
   3. Copy the public server's ID.
5. **Officers list**: on the **Dropdown Options** tab, fill the **Officers** column with one committee member per row as
   `Name (Discord user ID)`, e.g. `Alex Smith (123456789012345678)` (right-click the person > Copy User ID). Only the number
   is used. Then turn on picking several officers per event, once: on **Events** select the **Event Officers Discord IDs**
   column > **Data > Data validation** > click the rule > tick **Allow multiple selections** > **Done**. Apps Script can't
   tick this itself; First-time setup leaves the rule alone afterwards. Pasting bare IDs (comma-separated) still works.

### 5. Fill in the Config tab

Paste the values into the **Value** column of the **Config** tab. It is grouped into **REQUIRED** (red – only
**Root Folder ID**), **OPTIONAL**, and **DISCORD BOT REQUIRED** (Discord events on the public server; needs the bot
token from step 4). Each row's note says what a blank value means:

| Setting | Value |
|---|---|
| Root Folder ID | **required** – ID of the Events folder (the one holding the Event Manager Sheet) |
| Event Details / Slides / Feedback Form / Catering Order Template ID | optional – the template IDs |
| Discord Webhook URL | optional – internal forum webhook |
| Discord Server ID | optional – internal server ID (used to build thread links) |
| Semester Start Months | optional (default `1,7`) – months semesters start, or `none` |
| Tag: Semester 1 / Tag: Semester 2 / Tag: &lt;year&gt; | optional – forum tag IDs |
| Club Calendar ID, Task Calendar ID | optional – Calendar settings > Integrate calendar > Calendar ID |
| Remove Done Tasks From Calendar | optional (default `off`) – `on` removes a task's calendar entry once it is done; the event's own entry stays |
| Clash Calendar IDs | optional, comma-separated; you must be subscribed to them |
| Public Events Webhook URL | optional – public text channel webhook |
| Discord Events Server ID | optional – public server ID |
| Discord Events Days Ahead | optional (default 14) – how far ahead public Discord events are created |
| Public Events Days Ahead / Public Events Max / Reminder Lead Days | optional – pre-filled defaults (14 / 10 / 7) |
| Web App URL | optional – see step 7 |

Leave rows marked "Filled in by the script" blank. If you set up scheduled events, run
**Events > Set Discord bot token** and paste the bot token (it is stored in Script Properties, not in the Event Manager Sheet).
The same bot can rename forum posts when **Update selected event** changes an event's name or date: add it to the committee
server too, with **Manage Threads** on the forum channel. Without it, Update tells you the new title to set by hand.

### 6. Turn on reminders and posts

1. **Events > Install daily reminders (8am)** – creates the daily trigger (reminders, Tasks post,
   public list, Discord events sync).
2. **Events > Create / refresh Tasks post in Discord**.
3. **Events > Create / refresh public events list** (if configured).

### 7. Deploy the "Mark done" web app (optional)

This adds a "Mark done" link to each Discord reminder.

This is useful as it sends a message in the thread when something is marked as done.

1. In the Apps Script editor: **Deploy > New deployment > Select type: Web app**.
2. **Execute as: Me**, **Who has access: Anyone**. Deploy and authorise.
3. Copy the Web app URL (it must end in `/exec`) into **Web App URL** in Config.

If the link shows "page not found" on a Google Workspace (e.g. uni) account, check that your domain allows
"Anyone" access for web apps, or deploy from a personal Gmail account.

### 8. Test it

For your first run, point the Config at a **test** Drive folder, calendar and Discord channel. Add a row on the Events tab (name, date, start/end time,
venue, officers from the dropdown), select it and run **Events > Create selected event**. Check the **Log** tab (View > Hidden sheets) if
anything goes wrong.

## What's pre-filled (change to suit your club)

First-time setup fills in examples and defaults so the sheet works straight away. Replace them with your own:

| Where | What is pre-filled | When |
|---|---|---|
| Events > **Type** dropdown | General Meeting, Workshop, Sponsored Event, Social, Panel, Hackathon, Quiz, Club Promotion, Industry Night | Every setup run – the list is `EVENT_TYPES` in `Code.gs`, so edit it there (edits made in the sheet's data validation are reset) |
| **Timeline Template** | 7 example tasks: Confirm date and venue (−56 days), Advertising design done (−10), Catering order submitted (−7), Social media post live (−7), Slides complete (−4), Run sheet finalised (−2), Send feedback form (+1), with owners like Event Manager, Design Team, Social Team | Only when the tab is empty |
| **Dropdown Options** | "Example Sponsor/Venue/Collaborator 1…", "Example Name (paste their Discord user ID here)" under Officers, plus Sponsors TBD, No Sponsors, Venue TBD, Collaborators TBD, No Collaborators | Only when the tab is first created. Replace the Example entries; keep the TBD/No ones |
| Empty **Events** rows | Venue = Venue TBD, Sponsor = Sponsors TBD | Every setup run (empty rows only) |
| **Config** defaults | Public Events Days Ahead 14, Public Events Max 10, Reminder Lead Days 7, Discord Events Days Ahead 14, Semester Start Months 1,7, blank Tag rows for 2026–2028 | When the row is first added; your values are never overwritten |

The **How to use** tab and the column header notes are rebuilt by First-time setup – make your own notes elsewhere.

## Privacy and permissions

- The script runs as the Google account that installed it. It can read and write that account's Drive, Calendar,
  Docs, Sheets, Slides and Forms, and send requests to external URLs (only Discord is used). Files, calendar entries and
  triggers belong to that person, so ideally install it from a **shared club account**, not a personal one.
- Nothing is sent anywhere except Google and Discord.
- The sheet stores event details, Discord user/role IDs and the names people type into the Mark done page.
- Anyone who can open the sheet can see the Discord webhook URLs on Config, and anyone with a webhook URL can post to that
  channel. **Share the sheet with the committee only.** The bot token is kept in Script Properties, not in the sheet.
- The Mark done page is reachable by anyone who has a link. Each link contains a random task ID, so links can't be guessed,
  but a forwarded link works for whoever receives it.

## Updating the script

1. Paste the new `Code.gs` over the old one in the Apps Script editor and save.
2. Reload the Event Manager Sheet and run **Events > First-time setup** (safe to rerun; it adds new columns/config rows and
   never overwrites your values).
3. Only if the web-app code changed: **Deploy > Manage deployments > edit (pencil) > Version: New version > Deploy**
   (keeps the same URL).

## Copying the Event Manager Sheet

Making a copy of the Event Manager Sheet copies the script, but **not** the triggers, web-app deployment, authorisation or
Script Properties (bot token). In a copy, redo steps 2, 5 (bot token), 6 and 7.

## Development

`Code.gs` is the source of truth. Local tests run in Node with in-memory stubs of the Apps Script services
(no dependencies needed):

```bash
npm test
```

## Licence

MIT – see [LICENSE](LICENSE). Other clubs are welcome to use and adapt it.

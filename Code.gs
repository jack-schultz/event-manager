/**
 * Club Event Manager automation (Google Apps Script, bound to a Google Sheet)
 *
 * What it does when you run "Events > Create selected event":
 *   1. Warns you if the date clashes with any calendar / known external event / other event in the sheet
 *   2. Creates  <root>/<year>/Sem <n>/yyyy-mm-dd <Event Name>
 *   3. Copies whichever templates are set on Config (Event Details doc, Slides, Feedback form, Catering Order sheet)
 *      and replaces {{placeholders}} inside them. Only Root Folder ID is required.
 *   4. Builds the timeline from the "Timeline Template" tab (dates calculated from the event date),
 *      writes it to the "Tasks" tab and into a "Timeline" tab of the Event Details doc (if there is one)
 *   5. Adds the event to your club calendar
 *   6. Creates a post in your Discord forum channel with links to everything
 *
 * "Events > Update selected event" re-applies whatever you changed on the event's row (date, times, venue, name, officers).
 * A daily trigger posts "due soon / overdue" reminders into each event's Discord post.
 *
 * Run "Events > First-time setup" once to create the tabs, then fill in the Config tab.
 */

// ---------------------------------------------------------------- constants

const TAB = {
  EVENTS: 'Events',
  TEMPLATE: 'Timeline Template',
  TASKS: 'Tasks',
  CONFIG: 'Config',
  EXTERNAL: 'Known External Events',
  DROPDOWNS: 'Dropdown Options',
  HELP: 'How to use',
  LOG: 'Log',
};

const EVENT_HEADERS = [
  'Event Name', 'Date', 'End Date', 'Start Time', 'End Time', 'Tentative Bookings', 'Venue', 'Event Officers Discord IDs',
  'Type', 'Sponsor', 'Collaborators', 'Notes / Comments',
  'Semester (optional)', 'Public Description', '<- Manual', 'Status', 'Auto ->',
  'Open Tasks', 'Folder', 'Event Details', 'Slides', 'Catering Order', 'Feedback Form', 'Discord Thread',
  'Event ID', 'Thread ID', 'Calendar Event ID', 'Discord Event ID',
  'Applied Date', 'Applied Start', 'Applied End', 'Applied Venue', 'Applied Officers', 'Update Progress', 'Applied Discord Event',
  'Applied Post', 'Applied Name',
];
// Blank = not created yet. The script sets "Created"; the rest are chosen by hand. Done, Cancelled and Archived stop reminders.
const STATUS_VALUES = ['Created', 'Done', 'Cancelled', 'Archived'];
// Divider columns: filled down with their own name and coloured, so you can see which columns are yours and which the script fills in.
const DIVIDER_HEADERS = ['<- Manual', 'Auto ->'];
const DIVIDER_COLOUR = '#6aa84f';
const EVENT_TYPES = ['General Meeting', 'Workshop', 'Sponsored Event', 'Social', 'Panel', 'Hackathon', 'Quiz', 'Club Promotion', 'Industry Night'];
// Dropdown Options tab: a banner in row 1, headings in row 3, options from row 4 down.
const DROPDOWN_HEADER_ROW = 3;
const DROPDOWN_BANNER = "Add new entries below (DON'T REMOVE PREVIOUS VALID ENTRIES)";
const DROPDOWN_NOTE = 'Note: the "TBD" and "No ..." options are deliberately specific, so an event created with one of them can be found (searched for) and updated properly when it changes.';
// [heading on Dropdown Options, Events column it feeds, strict?, starting options (written when the tab is first created,
//  or when a list is empty / still holds only OLD_OFFICERS_EXAMPLE),
//  keep? (set the dropdown only if the column has none, so a hand-ticked "Allow multiple selections" survives setup)]
const DROPDOWN_LISTS = [
  ['Sponsors', 'Sponsor', true, ['Sponsors TBD', 'No Sponsors', 'Example Sponsor 1', 'Example Sponsor 2', 'Example Sponsor 3']],
  ['Locations', 'Venue', true, ['Venue TBD', 'Example Venue 1', 'Example Venue 2', 'Example Venue 3', 'Example Venue 4']],
  ['Collaborators', 'Collaborators', false, ['Collaborators TBD', 'No Collaborators', 'Example Collaborator 1', 'Example Collaborator 2', 'Example Collaborator 3']],
  ['Officers', 'Event Officers Discord IDs', false, ['John Smith (111111111111111111)', 'Jane Doe (222222222222222222)', 'Alex Lee (333333333333333333)'], true],
];
// The single Officers placeholder older versions wrote; setup swaps it for the examples above.
const OLD_OFFICERS_EXAMPLE = 'Example Name (paste their Discord user ID here)';
// Notes on the Dropdown Options headings: what each list feeds and what is required in it. Rewritten by every First-time setup.
const DROPDOWN_HEADING_NOTES = {
  'Sponsors': 'Feeds the Sponsor dropdown on Events. Only values from this list are accepted. One sponsor per row.\n\nRequired: keep "Sponsors TBD" (empty Events rows start with it) and "No Sponsors".\nReplace the "Example Sponsor" rows with your real sponsors.\n\nOptional column - the script does not use Sponsor.',
  'Locations': 'Feeds the Venue dropdown on Events. Only values from this list are accepted. One venue per row, written exactly as it should appear in docs, calendar entries and Discord ({{VENUE}} and the calendar location).\n\nRequired: keep "Venue TBD" (empty Events rows start with it).\nReplace the "Example Venue" rows with your real venues.',
  'Collaborators': 'Feeds the Collaborators dropdown on Events. You can also type your own text there. One club / organisation per row.\n\nRequired: keep "Collaborators TBD" and "No Collaborators".\nReplace the "Example Collaborator" rows.\n\nOptional column - the script does not use Collaborators.',
  'Officers': 'Feeds the Event Officers Discord IDs dropdown on Events. You can also paste bare IDs there. One officer per row.\n\nRequired format: Name (Discord user ID), e.g. John Smith (123456789012345678). The 15-25 digit ID in brackets is required - it is what gets @mentioned; the name is only for you.\nGet an ID in Discord: Settings > Advanced > Developer Mode on, then right-click the person > Copy User ID.\n\nThe John Smith / Jane Doe / Alex Lee rows are examples with fake IDs - replace them.',
};
const OFFICERS_HELP = 'Pick one or more officers from the Officers list on Dropdown Options (Name (Discord ID)), or paste Discord user IDs. To pick several: Data > Data validation > this rule > tick Allow multiple selections (once).';
// Pre-filled into empty Events rows (rows with no event yet) by First-time setup.
const EVENT_ROW_DEFAULTS = { 'Venue': 'Venue TBD', 'Sponsor': 'Sponsors TBD' };
const HEADER_NOTES = {
 "Events": {
  "Event Name": "Used in the folder name, calendar entries, Discord post and as {{EVENT_NAME}} in your templates. To rename an event later, edit this and run Events > Update selected event.",
  "Date": "Type a real date (e.g. 12/03/2027); for an event over several days this is the first day. You choose it - the script only warns about clashes. To change it after the event is created, edit it and run Events > Update selected event.",
  "End Date": "Optional, for events longer than one day: the last day, as a real date. Blank = a single-day event (also when it finishes after midnight). Start Time is then on the first day and End Time on the last, and {{DATE}} becomes e.g. \"Friday 5 – Sunday 7 March 2027\". Changed later? Run Update selected event.",
  "Start Time": "Time of day, e.g. 6:00 PM. Not known yet? Leave blank or type TBD: all-day calendar entry, \"Start time TBD\" in the documents, no public Discord event. Used as {{START_TIME}}. Filled in or changed later? Run Update selected event and the documents get the real time.",
  "End Time": "Time of day, e.g. 8:00 PM. Not known yet? Leave blank or type TBD: the calendar entry ends 2 hours after the start (a multi-day event is all-day until you fill it in, with no public Discord event), \"End time TBD\" in the documents. Used as {{END_TIME}}. Filled in or changed later? Run Update selected event.",
  "Tentative Bookings": "Optional, for your own notes (e.g. rooms or dates held but not confirmed). Not used by the script.",
  "Venue": "Pick from the dropdown - add new venues to the Locations list on the Dropdown Options tab. Used as {{VENUE}} and as the calendar location. Changed later? Run Update selected event.",
  "Event Officers Discord IDs": "The officers organising this event (can be blank; the first 10 are used). Pick them from the dropdown - add people to the Officers list on the Dropdown Options tab as Name (Discord ID), e.g. Alex Smith (123456789012345678). You can also paste bare Discord user IDs, separated by commas. Only the IDs are used; the names are just for you. To pick several officers in one cell, turn on multiple selections once: select this column > Data > Data validation > click the rule > tick Allow multiple selections > Done (First-time setup leaves that rule alone). They are @mentioned in every Discord notification for the event. Keep this column as Plain text. After changing it, run Update selected event to announce who was added or removed. (Discord: turn on Developer Mode, right-click a person > Copy User ID.)",
  "Type": "Optional. What kind of event it is (dropdown). Not used by the script. The list is pre-filled with example types from the script (EVENT_TYPES in Code.gs); First-time setup resets the dropdown to that list, so change it there.",
  "Sponsor": "Optional. Pick from the dropdown - add new sponsors to the Sponsors list on the Dropdown Options tab. Not used by the script.",
  "Collaborators": "Optional. Other clubs running the event with you. Pick from the dropdown (the Collaborators list on the Dropdown Options tab) or type your own. Not used by the script.",
  "Notes / Comments": "Optional free text for the committee. Not used by the script.",
  "Semester (optional)": "Leave blank to use Config > Semester Start Months (default 1,7: Jan-Jun = semester 1, Jul-Dec = semester 2). Type a semester number to override. Ignored when Semester Start Months is none. Decides the Sem folder and the Discord semester tag. Changed later? Run Update selected event to move the folder.",
  "Status": "Leave blank until the event is created - the script then sets Created. Choose Done, Cancelled or Archived to stop its Discord reminders (no files are deleted). Cancelled also deletes its event on the public Discord server (at the next 8am run, or use Events > Sync Discord events now).",
  "<- Manual": "Divider. The columns to the left are yours to fill in.",
  "Auto ->": "Divider. The columns to the right are filled in by the script - leave them alone.",
  "Public Description": "Optional. Shown as the description of the event on the PUBLIC Discord server (up to 1000 characters). Write it for the public - never put internal links here. Changes are sent at the next 8am run, or use Events > Sync Discord events now / Update selected event.",
  "Open Tasks": "Filled in by the script: how many of the event's tasks are still to do, e.g. \"4 open, 1 overdue\" (light red when anything is overdue, light green when all done). Refreshed at 8am, on Mark done, on Update event and by Events > Refresh task status now.",
  "Folder": "Filled in by the script: link to the event's Drive folder.",
  "Event Details": "Filled in by the script: link to the Event Details doc (its Timeline tab lists every task). Blank if Config has no Event Details Template ID.",
  "Slides": "Filled in by the script: link to the event's Slides. Blank if Config has no Slides Template ID.",
  "Catering Order": "Filled in by the script: link to the Catering Order sheet (made whenever Config has a Catering Order Template ID - if the event needs no catering, just don't use it). Blank if there is no template.",
  "Feedback Form": "Filled in by the script: link to the post-event feedback form. Blank if Config has no Feedback Form Template ID.",
  "Discord Thread": "Filled in by the script: link to the event's Discord forum post (created with the semester and year tags from Config).",
  "Event ID": "Filled in by the script (the Drive folder's ID). Don't edit - everything else is matched to the event with it.",
  "Thread ID": "Filled in by the script (the Discord post's ID). Don't edit.",
  "Calendar Event ID": "Filled in by the script (the event's calendar entry). Don't edit.",
  "Discord Event ID": "Filled in by the script: the event on the public Discord server (made once the event is within Config > Discord Events Days Ahead). Don't edit. Clear it only if you deleted that Discord event by hand and want a new one made.",
  "Applied Date": "Hidden. Remembers the exact text written into the documents so Update can swap it reliably. Don't edit.",
  "Applied Start": "Hidden. Remembers the exact text written into the documents so Update can swap it reliably. Don't edit.",
  "Applied End": "Hidden. Remembers the exact text written into the documents so Update can swap it reliably. Don't edit.",
  "Applied Venue": "Hidden. Remembers the exact text written into the documents so Update can swap it reliably. Don't edit.",
  "Applied Officers": "Hidden. Remembers the officers last announced in Discord, so Update can say who was added or removed. Don't edit.",
  "Update Progress": "Hidden. If an Update only half-finished, this remembers which steps already worked so running Update again doesn't repeat them. Cleared when an Update finishes cleanly. Don't edit.",
  "Applied Discord Event": "Hidden. Remembers what was last sent to the public Discord event, so it is only edited when something changed. Don't edit.",
  "Applied Post": "Hidden. Fingerprint of the forum post's first message as last sent, so the timeline is only re-edited when something changed. Don't edit.",
  "Applied Name": "Hidden. Remembers the event name written into the documents so Update can swap it reliably. Don't edit."
 },
 "Tasks": {
  "Event ID": "Which event the task belongs to. Don't edit.",
  "Event Name": "Filled in by the script; updated if the event is renamed and you run Update.",
  "Task": "Copied from the Timeline Template when the event was created. Safe to reword for this event.",
  "Owner": "Who is responsible. Shown in reminders and the calendar entry.",
  "Due Date": "Event date + Offset Days. Update recalculates it, so change the event date rather than this cell.",
  "Offset Days": "Days from the event date (negative = before, positive = after; for a multi-day event, after its last day). Used when you run Update.",
  "Done": "Tick when the task is finished - reminders skip it. People can also tick it with the Mark done link in Discord. With Config > Remove Done Tasks From Calendar on, its calendar entry is removed too.",
  "Task ID": "Random ID used by the Mark done link. Don't edit.",
  "Calendar Title": "Title of this task's calendar entry. {{EVENT_NAME}} is replaced by the event's name.",
  "Colour": "Colour of this task's calendar entry (pick from the list in the Timeline Template).",
  "Calendar Event ID": "The task's calendar entry (\"removed\" = taken off the calendar because the task is done). Don't edit.",
  "Done By": "Name entered on the Mark done page.",
  "Done At": "When the task was marked done with the Mark done link.",
  "Done By Email": "Google account of the person who used the Mark done link (only available for accounts in your Google Workspace domain).",
  "Discord Users": "Discord user IDs @mentioned next to this task in reminders, comma-separated, can be blank. Keep as Plain text.",
  "Discord Roles": "Discord role IDs @mentioned next to this task in reminders, comma-separated, can be blank. Keep as Plain text."
 },
 "Timeline Template": {
  "Task": "The task name. Every new event gets one task per row here. First-time setup fills in 7 example tasks when this tab is empty - replace them with your club's own. Renaming a task here doesn't rename it on events that already exist.",
  "Offset Days": "Days relative to the event date. Negative = before (-7 = a week before), positive = after (1 = the day after). For a multi-day event 0 and negative count from the first day, positive from the last.",
  "Owner": "Who is responsible - free text, shown in reminders, the timeline and the calendar entry.",
  "Calendar Title": "Title of the task's calendar entry, e.g. [POST] {{EVENT_NAME}}. {{EVENT_NAME}} (or <event name>) becomes the event's name.",
  "Colour": "Colour of the task's calendar entry - pick from the list. Give each type of task its own colour.",
  "Discord Users": "Discord user IDs to @mention in reminders for this task, separated by commas (can be blank). Keep as Plain text. (Developer Mode on, right-click a person > Copy User ID.)",
  "Discord Roles": "Discord role IDs to @mention in reminders for this task, separated by commas (can be blank). Keep as Plain text. (Server Settings > Roles > right-click > Copy Role ID.)"
 },
 "Log": {
  "Time": "When it happened (newest at the bottom; the oldest rows are removed automatically once there are about 3,000).",
  "Who": "The Google account that ran it, or \"automatic\" for the daily job and web links.",
  "Result": "ok, FAILED, skipped or retry. A retry means Discord or Google asked the script to slow down and it tried again by itself.",
  "Detail": "Error message or extra information."
 },
 "Known External Events": {
  "Date": "Date of an event run by another club or the university. Counts in the clash check.",
  "Event": "What the event is.",
  "Club": "Who runs it (optional)."
 }
};
const APPLIED_HEADERS = ['Applied Date', 'Applied Start', 'Applied End', 'Applied Venue', 'Applied Officers', 'Update Progress', 'Applied Discord Event', 'Applied Post', 'Applied Name'];
const LOG_HEADERS = ['Time', 'Who', 'Action', 'Event', 'Step', 'Result', 'Detail'];
const TASK_HEADERS = ['Event ID', 'Event Name', 'Task', 'Owner', 'Due Date', 'Offset Days', 'Done', 'Task ID', 'Calendar Title', 'Colour', 'Calendar Event ID', 'Done By', 'Done At', 'Done By Email', 'Discord Users', 'Discord Roles'];
const TEMPLATE_HEADERS = ['Task', 'Offset Days', 'Owner', 'Calendar Title', 'Colour', 'Discord Users', 'Discord Roles'];
const EXTERNAL_HEADERS = ['Date', 'Event', 'Club'];

/**
 * Config tab layout: one block per group (title row, then its settings), a blank row between groups.
 * Setup rebuilds the tab in this order every time, keeping every value (see layoutConfig_).
 */
const CONFIG_GROUPS = [
  { title: 'REQUIRED', background: '#cc0000', rowBackground: '#f4cccc',
    note: 'Nothing can be created until these are filled in.', keys: [
    ['Root Folder ID', '', 'Required. ID of your top-level "events" folder (the long string at the end of its Drive URL). Every event gets a folder inside it.'],
  ] },
  { title: 'OPTIONAL', background: '#666666', rowBackground: null,
    note: 'Leave any of these blank to skip that part. Each note says what a blank value means.', keys: [
    ['Event Details Template ID', '', 'Optional. Google Doc. May contain {{EVENT_NAME}} {{DATE}} {{START_TIME}} {{END_TIME}} {{VENUE}} and {{TIMELINE}}. Blank = no Event Details doc (and no Timeline tab).'],
    ['Slides Template ID', '', 'Optional. Google Slides. Same placeholders (except {{TIMELINE}}). Blank = no Slides.'],
    ['Feedback Form Template ID', '', 'Optional. Google Form. Placeholders work in title and description. Blank = no feedback form.'],
    ['Catering Order Template ID', '', 'Optional. Google Sheet copied into every event folder (ignore it if an event needs no catering). Blank = no Catering Order sheet.'],
    ['Discord Webhook URL', '', 'Optional. Webhook of your forum channel (Channel settings > Integrations > Webhooks). Blank = no Discord posts, reminders or Tasks post.'],
    ['Discord Server ID', '', 'Optional. Right-click your server > Copy Server ID (needs Developer Mode). Used to build thread links. Blank = no Discord Thread links.'],
    ['Club Calendar ID', '', 'Optional. Calendar your events get added to (Calendar settings > Integrate calendar > Calendar ID). Blank = no calendar entry for the event.'],
    ['Task Calendar ID', '', 'Optional. Calendar that gets one all-day entry per task (recommended: a separate calendar, e.g. "Club Tasks"). Blank = use the Club Calendar (both blank = no task entries).'],
    ['Remove Done Tasks From Calendar', 'off', 'Optional (default off). Type on or off. on = a task\'s calendar entry is removed once the task is done (also for tasks already done, including past events) and put back if you untick it. The event\'s own calendar entry always stays. off or blank = entries of done tasks stay.'],
    ['Clash Calendar IDs', '', 'Optional. Comma-separated IDs of calendars to check for clashes (your club + other clubs + uni). You must be subscribed to them. Blank = only the Known External Events tab and other rows are checked.'],
    ['Post Ping Role IDs', '', 'Optional. Discord role IDs to @mention in each new event\'s forum post, separated by commas (Server Settings > Roles > right-click > Copy Role ID). They are pinged once, when the post is made; later edits to the post do not ping again. Blank = no roles pinged.'],
    ['Web App URL', '', 'Optional. URL of the deployed web app (Deploy > New deployment > Web app). Adds a "Mark done" link to each Discord reminder and to each task in the timeline of each event forum post. Blank = no Mark done links.'],
    ['Semester Start Months', '1,7', 'Optional (default 1,7). Months your semesters start, comma-separated (1 = January). 1,7 = Jan-Jun is semester 1 and Jul-Dec is semester 2; 2,7 or trimesters 2,6,10 also work. Months before the first start count as the last semester. Type none for no Sem folders and no semester tags (event folders go straight into the year folder). Decides the Sem folder and the Discord semester tag; the Semester column on Events overrides it per event.'],
    ['Tag: Semester 1', '', 'Optional. Discord forum tag ID for events in semester 1. Create the tag in the forum channel first, then paste its ID here. Tags are applied when an event\'s post is created and cannot be changed afterwards by the script.'],
    ['Tag: Semester 2', '', 'Optional. Discord forum tag ID applied to posts for events in semester 2.'],
    ['Tag: 2026', '', 'Optional. Discord forum tag ID for events in 2026. Add a row named "Tag: <year>" for each new year (the script adds a blank one for you when it needs it).'],
    ['Tag: 2027', '', 'Optional. Discord forum tag ID for events in 2027.'],
    ['Tag: 2028', '', 'Optional. Discord forum tag ID for events in 2028.'],
    ['Tasks Thread ID', '', 'Filled in by the script: the ID of the "Tasks" forum post (Events > Create / refresh Tasks post in Discord). Its message lists the next 20 tasks and is edited every morning around 8am. Clear this cell to have a new post made.'],
    ['Public Events Webhook URL', '', 'Optional. Webhook of the PUBLIC channel that should list upcoming events (a normal text channel; Channel settings > Integrations > Webhooks). Used by Events > Create / refresh public events list. Blank = no public list.'],
    ['Public Events Message ID', '', 'Filled in by the script: the ID of the public events message, which is edited every morning around 8am. Clear this cell to have a new message posted.'],
    ['Public Events Days Ahead', '14', 'Optional (default 14). How many days ahead the public list looks (14 = the next two weeks).'],
    ['Public Events Max', '10', 'Optional (default 10). The most events the public list shows (up to 25).'],
    ['Reminder Lead Days', '7', 'Optional (default 7). Daily reminders list tasks due within this many days (and anything overdue).'],
  ] },
  { title: 'DISCORD BOT REQUIRED', background: '#5865f2', rowBackground: null,
    note: 'Optional, and these only work with a Discord bot. Create one (Discord Developer Portal > New Application > Bot > Reset Token), add it to your public server with Create Events and Manage Events, then save its token with Events > Set Discord bot token. Optionally add it to the committee server too, with Manage Threads on the forum channel, so Update can rename forum posts. The token is kept in the script\'s private storage, never in this sheet.', keys: [
    ['Discord Events Server ID', '', 'Optional. ID of the PUBLIC Discord server where upcoming events are created as Discord events (right-click the server > Copy Server ID). Needs a Discord bot in that server with Create Events and Manage Events; its token is saved with Events > Set Discord bot token (kept in the script\'s private storage, not in this sheet). Blank = feature off.'],
    ['Discord Events Days Ahead', '14', 'Optional (default 14). Events are created on the public Discord server once they are this many days away (14 = two weeks). Events without a Start Time (blank or TBD) are skipped, and multi-day events without an End Time.'],
  ] },
];
const CONFIG_KEYS = [].concat(...CONFIG_GROUPS.map(g => g.keys));
const CONFIG_TITLES = CONFIG_GROUPS.map(g => g.title);

// ---------------------------------------------------------------- menu

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Events')
    .addItem('Create selected event', 'createSelectedEvent')
    .addItem('Update selected event', 'updateSelectedEvent')
    .addItem('Delete selected event', 'deleteSelectedEvent')
    .addItem('Re-sync task calendar for selected event', 'resyncTaskCalendar')
    .addSeparator()
    .addItem('Send reminders now', 'sendDueReminders')
    .addItem('Refresh task status now', 'refreshTaskStatusNow')
    .addItem('Install daily reminders (8am)', 'installDailyReminders')
    .addItem('Create / refresh Tasks post in Discord', 'createOrRefreshTasksPost')
    .addItem('Create / refresh public events list', 'createOrRefreshPublicEvents')
    .addItem('Sync Discord events now', 'syncDiscordEventsNow')
    .addItem('Set Discord bot token', 'setDiscordBotToken')
    .addSeparator()
    .addItem('First-time setup', 'setupSheets')
    .addToUi();
}

// ---------------------------------------------------------------- setup

function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const events = getOrCreateTab_(ss, TAB.EVENTS, EVENT_HEADERS);
  dropColumns_(events, ['Catering Needed', 'Applied Catering']);   // retired: catering is now always on
  renameEventColumns_(events);
  const before = headerMap_(events);
  ensureEventColumns_(events);
  // columns this run had to add go next to their neighbours instead of the far right (columns you moved yourself are left alone)
  EVENT_HEADERS.forEach((h, i) => { if (!before[h] && i > 0) placeColumnAfter_(events, h, EVENT_HEADERS[i - 1]); });
  const map = headerMap_(events);
  setDropdown_(events.getRange(2, map['Status'], 500, 1),
    SpreadsheetApp.newDataValidation().requireValueInList(STATUS_VALUES, true).setAllowInvalid(false)
      .setHelpText('Leave blank until the event is created. Created = set by the script. Done, Cancelled or Archived stop reminders.').build());
  ['Date', 'End Date'].forEach(h => events.getRange(2, map[h], 500, 1).setNumberFormat('ddd d mmm yyyy'));
  events.getRange(2, map['Start Time'], 500, 1).setNumberFormat('h:mm am/pm');
  events.getRange(2, map['End Time'], 500, 1).setNumberFormat('h:mm am/pm');
  placeOfficersColumn_(events);
  {
    ['Event Officers Discord IDs', 'Discord Event ID', 'Notes / Comments'].forEach(h => {      // IDs are 18 digits; Sheets would round numbers
      events.getRange(2, headerMap_(events)[h], Math.max(events.getMaxRows() - 1, 1), 1).setNumberFormat('@');
    });
  }
  const dropdowns = setupDropdownOptions_(ss);
  setupEventDropdowns_(events, dropdowns);
  setupEventDividers_(events);
  fillEventRowDefaults_(events);
  APPLIED_HEADERS.forEach(h => {
    const c = headerMap_(events)[h];
    events.getRange(2, c, Math.max(events.getMaxRows() - 1, 1), 1).setNumberFormat('@');
    events.hideColumns(c);
  });
  events.setFrozenRows(1);

  const template = getOrCreateTab_(ss, TAB.TEMPLATE, TEMPLATE_HEADERS);
  if (template.getLastRow() < 2) {
    // Task, Offset Days, Owner, Calendar Title, Colour
    template.getRange(2, 1, 7, 5).setValues([
      ['Confirm date and venue', -56, 'Event Manager', '[CONFIRM] {{EVENT_NAME}}', 'GRAY'],
      ['Advertising design done', -10, 'Design Team', '[DESIGN] {{EVENT_NAME}}', 'BLUE'],
      ['Catering order submitted', -7, 'Event Officer', '[CATERING] {{EVENT_NAME}}', 'ORANGE'],
      ['Social media post live', -7, 'Social Team', '[POST] {{EVENT_NAME}}', 'GREEN'],
      ['Run sheet finalised', -2, 'Event Officer', '[RUN SHEET] {{EVENT_NAME}}', 'MAUVE'],
      ['Slides complete', -4, 'Event Officer', '[SLIDES] {{EVENT_NAME}}', 'PALE_BLUE'],
      ['Send feedback form', 1, 'Event Officer', '[FEEDBACK] {{EVENT_NAME}}', 'YELLOW'],
    ]);
  }
  dropColumns_(template, ['Only If Catering']);                  // retired
  const tmap0 = ensureColumns_(template, TEMPLATE_HEADERS);
  fillTemplateCalendarDefaults_(template);
  // Discord IDs are 18-digit numbers; Sheets would round them, so these columns must be plain text
  ['Discord Users', 'Discord Roles'].forEach(h => template.getRange(2, tmap0[h], 500, 1).setNumberFormat('@'));
  setDropdown_(template.getRange(2, tmap0['Colour'], 200, 1),
    SpreadsheetApp.newDataValidation().requireValueInList(COLOUR_NAMES, true).setAllowInvalid(false).build());
  template.setFrozenRows(1);

  const tasks = getOrCreateTab_(ss, TAB.TASKS, TASK_HEADERS);
  ensureColumns_(tasks, TASK_HEADERS);
  ensureTaskIds_(tasks);
  const tasksMap = headerMap_(tasks);
  ['Discord Users', 'Discord Roles'].forEach(h => tasks.getRange(2, tasksMap[h], 1000, 1).setNumberFormat('@'));
  tasks.getRange(2, tasksMap['Done'], 1000, 1).insertCheckboxes();
  tasks.getRange(2, tasksMap['Due Date'], 1000, 1).setNumberFormat('ddd d mmm yyyy');
  tasks.setFrozenRows(1);

  getOrCreateTab_(ss, TAB.EXTERNAL, EXTERNAL_HEADERS).setFrozenRows(1);
  {
    const log = getOrCreateLogTab_(ss);
    log.setFrozenRows(1);
    log.setColumnWidth(1, 150); log.setColumnWidth(2, 200); log.setColumnWidth(7, 500);
  }

  let config = ss.getSheetByName(TAB.CONFIG);
  if (!config) {
    config = ss.insertSheet(TAB.CONFIG);
    config.setColumnWidth(1, 220);
    config.setColumnWidth(2, 380);
    config.setColumnWidth(3, 600);
    config.setFrozenRows(1);
  }
  // groups the settings, adds any introduced by newer versions and refreshes the notes (values are never changed)
  layoutConfig_(config);

  createHelpTab_(ss);
  applyHeaderNotes_(ss);

  const del = ss.getSheetByName('Sheet1');
  if (del && ss.getSheets().length > 1 && del.getLastRow() === 0) ss.deleteSheet(del);

  notify_(
    'Tabs created.\n\nNext: fill in the Config tab, then add an event row on the Events tab, ' +
    'click anywhere in that row and use Events > Create selected event.\n\n' + timeZoneMessage_(ss)
  );
}

const HELP_VERSION = '2026-12-15d';
const HELP_LINES = [
 [
  "Club Event Manager - how to use this sheet",
  "h1"
 ],
 [
  "Add an event on the Events tab, click its row, and use the Events menu at the top. The script creates the Drive folder, documents, timeline, calendar entries and Discord post, then keeps reminding the right people until everything is done. Hover over any column heading for a note about it.",
  "p"
 ],
 [
  "",
  "gap"
 ],
 [
  "One-time setup",
  "h2"
 ],
 [
  "1. Events > First-time setup. Creates the tabs, dropdowns, notes and formatting. It is safe to run again - it only adds what is missing, and rebuilds this page when the instructions change.",
  "p"
 ],
 [
  "2. Config tab: settings are grouped. REQUIRED (red) is only the root Drive folder ID. OPTIONAL is everything you can leave blank - fill in what you use (template IDs, Discord webhook URL and server ID, calendar IDs, Discord forum tag IDs). DISCORD BOT REQUIRED is for Discord events on the public server: it needs a Discord bot, whose token you save with Events > Set Discord bot token. Each row's note says where to find the value and what happens if it is blank. First-time setup puts the rows back in their groups and never changes your values.",
  "p"
 ],
 [
  "3. Events > Install daily reminders (8am). Turns on the daily Discord reminders.",
  "p"
 ],
 [
  "4. Optional, for \"Mark done\" links: in the Apps Script editor choose Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone). Paste the web app URL (it ends in /exec) into Config > Web App URL.",
  "p"
 ],
 [
  "5. After you change the script code, redeploy the web app: Deploy > Manage deployments > edit (pencil) > New version. Otherwise the Mark done links keep running the old code.",
  "p"
 ],
 [
  "",
  "gap"
 ],
 [
  "Creating an event",
  "h2"
 ],
 [
  "1. On the Events tab add a row: Event Name, Date, Start Time, End Time, Venue and Event Officers Discord IDs (pick officers from the dropdown). If a Catering Order template is set, a Catering Order sheet is made for every event - if the event needs no catering, just don't use it. Leave Status blank. Semester is optional. Tentative Bookings, Type, Sponsor, Collaborators and Notes / Comments are for the committee - the script doesn't use them.",
  "p"
 ],
 [
  "For an event over several days, also fill in End Date (the last day). Start Time is then when it starts on the first day and End Time when it finishes on the last: it stays one row, one folder, one Discord post and one calendar entry. Leave End Date blank for a single-day event. For a weekly series or separate dates, use one row per date.",
  "p"
 ],
 [
  "2. You choose the date. The script never picks one - it only warns about clashes.",
  "p"
 ],
 [
  "3. Click anywhere in the row, then Events > Create selected event.",
  "p"
 ],
 [
  "4. If the date clashes with a calendar you listed in Config, a known external event or another event in this sheet, a popup lists the clashes and asks whether to carry on.",
  "p"
 ],
 [
  "5. When it finishes Status says Created and the link columns are filled in.",
  "p"
 ],
 [
  "",
  "gap"
 ],
 [
  "What gets created",
  "h2"
 ],
 [
  "- Drive folder: events / year / Sem n / yyyy-mm-dd Event Name. Semesters follow Config > Semester Start Months (default 1,7: Jan-Jun is semester 1, Jul-Dec semester 2) unless you set the Semester column; with Semester Start Months = none there are no Sem folders and the event folder goes straight into the year folder. If a year already has an old-style \"semester n\" folder it is reused as it is (not renamed).",
  "p"
 ],
 [
  "- Event Details (Google Doc), Slides, Post Event Feedback Form and Catering Order sheet copied from your templates - only those whose template ID is set on Config (no template = no file, and no link in Discord). If a template can't be opened it is skipped with a warning and everything else still goes ahead. Placeholders inside them are filled in (see Placeholders below). Templates are never changed. A template added to Config later is copied in the next time you run Update selected event.",
  "p"
 ],
 [
  "- A Timeline tab inside the Event Details doc listing every task and its due date.",
  "p"
 ],
 [
  "- One row per timeline task on the Tasks tab, with a Done checkbox.",
  "p"
 ],
 [
  "- A calendar entry for the event (Club Calendar ID) and one all-day calendar entry per task (Task Calendar ID, or the club calendar if that is blank). Task entries are titled and coloured from the Timeline Template, e.g. [POST] Welcome Night.",
  "p"
 ],
 [
  "- A post in your Discord forum channel with the semester and year tags, links, the date and venue, the officers, the roles in Config > Post Ping Role IDs (pinged once, when the post is made) and the timeline: a progress count (e.g. 3/7 done) and each task as ✅ done (struck through), ⚠️ overdue or ◽ open, open tasks with a Mark done link if Config > Web App URL is set (Discord limits a message to 2000 characters: when not every link fits, the tasks due soonest get one). The timeline is kept current at 8am, right after a Mark done link is used, on Update event and by Events > Refresh task status now (only edited when something changed; an archived thread is skipped until someone posts in it). The Open Tasks column on the Events tab shows the same count.",
  "p"
 ],
 [
  "",
  "gap"
 ],
 [
  "Discord notifications",
  "h2"
 ],
 [
  "- Event officers (the Event Officers Discord IDs column; the first 10 are used) are @mentioned in every notification for their event: the first post, reminders, \"marked done\", updates and deletion.",
  "p"
 ],
 [
  "- Each morning (around 8am) the event's post gets a list of tasks due within the lead time (Config > Reminder Lead Days) and anything overdue. Tasks can also @mention specific users and roles - set Discord Users / Discord Roles on the Timeline Template (or per event on the Tasks tab).",
  "p"
 ],
 [
  "- Log tab (hidden - View > Hidden sheets > Log): every create, update, delete, mark-done and daily reminder run is recorded (time, who, step, ok / FAILED). If Discord or Google tells the script to slow down it waits and retries by itself - those show as retry. If an Update stops half-way, run it again: steps that already worked are skipped. Very long runs stop cleanly before Google's 6-minute limit and say so. Rows are written as a run goes (at least every 15 seconds, and before any wait), so they can appear in batches.",
  "p"
 ],
 [
  "- Public events list: put a webhook for your public channel in Config > Public Events Webhook URL, then use Events > Create / refresh public events list. It posts one message listing the events in the next two weeks (at most 10): name, date, time and venue only - no links, officers or tasks. The 8am job edits that message each day. Only events whose Status is Created appear; set Status to Cancelled or Archived to take one off the list. The days ahead and the maximum are in Config.",
  "p"
 ],
 [
  "- Discord events on the public server: each upcoming event (Status Created, within Config > Discord Events Days Ahead, 14 by default) gets a Discord event on your PUBLIC server, showing its name, time, venue as the location, and the Public Description column (optional - write it for the public, never put internal links there). Events without a Start Time (blank or TBD), and multi-day events without an End Time, are skipped (and logged) until you fill one in.",
  "p"
 ],
 [
  "- Setting it up (once): 1) discord.com/developers > New Application > Bot > Reset Token and copy it. 2) OAuth2 > URL Generator: tick bot, then the permissions Create Events and Manage Events; open the link and add the bot to the public server. To let Update rename forum posts too, add the bot to the committee server as well with Manage Threads (and View Channels) on the forum channel. 3) Events > Set Discord bot token and paste the token (it is kept in the script's private storage, not in this sheet). 4) Paste the public server's ID into Config > Discord Events Server ID. 5) Events > Sync Discord events now. The bot never needs to be online.",
  "p"
 ],
 [
  "- After that the 8am job creates Discord events as they come within range, edits them when the name, date, time, venue or Public Description changes, and deletes them when you set Status to Cancelled or use Delete selected event. Create and Update selected event do the same straight away for their row; Sync Discord events now does it for every row. The Discord Event ID column links each row to its Discord event. If you delete a row by hand (not with Delete selected event), delete its Discord event by hand too. Every action is recorded on the Log tab as \"discord events\".",
  "p"
 ],
 [
  "- Tasks post: Events > Create / refresh Tasks post in Discord makes a forum post called \"Tasks\" (once). Its message lists the next 20 outstanding tasks across all events, soonest first, with the event, owner, who to ping, and a Mark done link. The daily 8am job edits that message (no new notifications, nobody is pinged by it). The post's ID is kept in Config > Tasks Thread ID. If your forum requires a tag on every post, create the post by hand once instead: tag it, copy its ID and paste it into that Config cell.",
  "p"
 ],
 [
  "- Each task in a reminder has a Mark done link. It opens a small page: type your name (it is remembered; filled in automatically for accounts in the club's Google domain) and press Mark done. The task is ticked here and a message appears in the thread saying who did it.",
  "p"
 ],
 [
  "- Forum tags: new posts are tagged with the event's semester and year, using the tag IDs in the Config rows named \"Tag: Semester 1\", \"Tag: Semester 2\", \"Tag: 2027\" and so on (no semester tag when Semester Start Months = none). If a year (or semester) has no tag ID yet, Create stops and asks you to make the tag in Discord and paste its ID into the Config row it has just added. Tags are set when the post is created; Discord does not let the script change them afterwards, so Update leaves them alone.",
  "p"
 ],
 [
  "- Reminders stop for an event when its Status is Done, Cancelled or Archived, and for individual tasks once they are ticked.",
  "p"
 ],
 [
  "",
  "gap"
 ],
 [
  "Day to day",
  "h2"
 ],
 [
  "- Tick Done on the Tasks tab when a task is finished, or use the Mark done link. Done By and Done At record who and when.",
  "p"
 ],
 [
  "- To take finished tasks off the calendar, set Config > Remove Done Tasks From Calendar to on. The Mark done link removes the task's entry straight away; a tick made here is picked up at 8am or by Events > Refresh task status now. Untick the task and its entry comes back the same way. The event's own calendar entry always stays.",
  "p"
 ],
 [
  "- To change standard tasks, edit the Timeline Template tab. Offset Days is relative to the event date (negative = before, positive = after). For a multi-day event, 0 and negative offsets count from the first day and positive ones from the last, so +1 is the day after it ends. Changes only affect events created afterwards; edit the Tasks tab for events that already exist.",
  "p"
 ],
 [
  "- Calendar Title and Colour control each task's calendar entry. Use {{EVENT_NAME}} where the event name should go. Give each type of task its own colour.",
  "p"
 ],
 [
  "- Known External Events: add other clubs' or the university's events (Date, Event, Club) so they count in the clash check. One date per row: add a row for each day of a longer event.",
  "p"
 ],
 [
  "- Status is a dropdown. Leave it blank until the event is created (the script then sets Created). Choose Done, Cancelled or Archived to stop an event's reminders without deleting any files. Cancelled also removes its event from the public Discord server.",
  "p"
 ],
 [
  "",
  "gap"
 ],
 [
  "Updating an event (Update selected event)",
  "h2"
 ],
 [
  "Changed your mind, or something about the event changed? Edit the event's row on the Events tab, click it, and choose Events > Update selected event. The script compares the row with what it set up last time and applies every difference:",
  "p"
 ],
 [
  "- Date, end date, start time, end time, venue: the text is swapped inside whichever of the Event Details doc (every tab), Slides, Catering Order and Feedback Form the event has; the folder is renamed and moved; task due dates, the Timeline tab and all calendar entries move. A time left blank or TBD is written as \"Start time TBD\" / \"End time TBD\" in the documents, so filling it in later and running Update swaps in the real time.",
  "p"
 ],
 [
  "- Event name: the old name is swapped for the new one inside the documents (like the date and venue); the folder, tasks, calendar entries, the Discord post's first message and the public Discord event use the new name.",
  "p"
 ],
 [
  "- Discord post title (\"yyyy-mm-dd Event Name\"): when the name or date changes, the Discord bot renames the post (it needs Manage Threads in the committee server's forum channel - see Discord events on the public server for setting up the bot). Without a bot, or if renaming fails, the report tells you the new title so you can rename the post by hand.",
  "p"
 ],
 [
  "- Event Officers Discord IDs: the Discord post is refreshed and the update note says who was added or removed; the current officers are @mentioned.",
  "p"
 ],
 [
  "- Semester (or Config > Semester Start Months): the folder moves to the right Sem folder (or into the year folder if semesters are switched off), even when nothing else changed.",
  "p"
 ],
 [
  "- Discord set up after the event was created: if Config > Discord Webhook URL was added later, Update makes the Discord forum post (with the semester and year tags); if Discord Server ID was added later, it fills in the Discord Thread link; if the public Discord events were set up later, it adds the event to the public server (when it is within Discord Events Days Ahead).",
  "p"
 ],
 [
  "Before anything changes, a popup lists exactly what will happen (including how many times each piece of text will be replaced) so you can cancel. Afterwards a report lists each step with a tick or a warning. An update never deletes a Drive file - only Delete selected event does that (it moves the folder to the Drive bin). The clash check only runs when the date changes.",
  "p"
 ],
 [
  "If a step fails, fix the cause and run Update again - parts that already worked are not repeated.",
  "p"
 ],
 [
  "Good to know: events created before this feature existed have no record of their old times, venue or officers, so only the date and name are compared the first time. If someone rewrote a date, time or venue in a document by hand, the script cannot find the old text and says so. The Discord post's tags keep their original values (Discord does not let the script change them).",
  "p"
 ],
 [
  "",
  "gap"
 ],
 [
  "Deleting an event",
  "h2"
 ],
 [
  "Events > Delete selected event moves the folder to the Drive bin (recoverable for 30 days), removes the task rows and the calendar entries, deletes its event on the public Discord server (if it has one), posts a note in Discord and deletes the row. A popup lists what will happen first. The Discord forum post itself has to be deleted by hand.",
  "p"
 ],
 [
  "",
  "gap"
 ],
 [
  "Menu reference",
  "h2"
 ],
 [
  "- Create selected event: build everything for the clicked row.",
  "p"
 ],
 [
  "- Update selected event: apply everything you changed on the event's row (date, times, venue, name, officers).",
  "p"
 ],
 [
  "- Delete selected event: remove the event (see above).",
  "p"
 ],
 [
  "- Re-sync task calendar for selected event: rewrite that event's task calendar entries (titles, colours, dates) without a full update. Done tasks are taken off if Config > Remove Done Tasks From Calendar is on.",
  "p"
 ],
 [
  "- Send reminders now: post today's reminders immediately.",
  "p"
 ],
 [
  "- Refresh task status now: update the Open Tasks column and the timeline in each event's forum post (e.g. after ticking Done on the Tasks tab). Covers Created events until all their tasks are done and the last was due a week ago.",
  "p"
 ],
 [
  "- Install daily reminders (8am): turn on the daily reminders (this also refreshes the Tasks post, the public events list, the public Discord events, the Open Tasks column and the forum post timelines).",
  "p"
 ],
 [
  "- Create / refresh public events list: post the public upcoming-events message if it doesn't exist, or update it now.",
  "p"
 ],
 [
  "- Sync Discord events now: create, update or delete the events on the public Discord server for every row now (the 8am job also does this).",
  "p"
 ],
 [
  "- Set Discord bot token: save (or remove, by leaving it blank) the bot token used for the public server's Discord events and for renaming forum posts on Update.",
  "p"
 ],
 [
  "- Create / refresh Tasks post in Discord: make the \"Tasks\" forum post if it doesn't exist, or update its message now.",
  "p"
 ],
 [
  "- First-time setup: create or repair tabs, dropdowns, notes and this page.",
  "p"
 ],
 [
  "",
  "gap"
 ],
 [
  "The tabs",
  "h2"
 ],
 [
  "- Events: one row per event. Everything left of the green \"<- Manual\" column is yours: Event Name, Date, End Date (only for multi-day events), Start Time, End Time, Venue, Event Officers Discord IDs, optionally Semester and Public Description, plus Tentative Bookings, Type, Sponsor, Collaborators and Notes / Comments (for the committee only - not used by the script). Status is a dropdown. Everything right of \"Auto ->\" is filled in by the script (Open Tasks gives a one-glance count of each event's tasks still to do) - leave the ID columns alone. The hidden \"Applied …\" columns are the script's memory of what it last set up; don't edit them. Empty rows start with Venue TBD and Sponsors TBD.",
  "p"
 ],
 [
  "- Dropdown Options: the lists behind the Sponsor, Venue (Locations), Collaborators and Event Officers (Officers) dropdowns. Add new entries at the bottom of a list; don't remove entries that events already use. Venue and Sponsor only accept values from their list; Collaborators and Officers also accept your own text. Each heading has a note saying what that list needs: keep the TBD / No entries, and write officers as Name (Discord user ID).",
  "p"
 ],
 [
  "- Dropdown style: the script can't choose how dropdowns look. To show them as chips: select the column > Data > Data validation > click the rule > Advanced options > Display style: Chip > Done. First-time setup keeps that unless the dropdown's options change (e.g. a new script version adds a Status).",
  "p"
 ],
 [
  "- Officers list: one person per row as Name (Discord ID), e.g. Alex Smith (123456789012345678). Only the number is used, so the name can be anything. To pick several officers in one cell, turn on multiple selections once: on Events select the Event Officers Discord IDs column > Data > Data validation > click the rule > tick Allow multiple selections > Done. First-time setup never undoes this (if you delete the rule, setup puts a fresh one back).",
  "p"
 ],
 [
  "- Tasks: the timeline of every event, one row per task. Due dates are calculated; Done is yours to tick.",
  "p"
 ],
 [
  "- Timeline Template: the standard tasks every new event gets (offset, owner, calendar title and colour, Discord users and roles). Changes only affect events created afterwards.",
  "p"
 ],
 [
  "- Known External Events: events by other clubs or the university.",
  "p"
 ],
 [
  "- Config: folder, template, Discord, calendar and forum-tag settings, grouped into REQUIRED, OPTIONAL and DISCORD BOT REQUIRED (each row has a note). Add a \"Tag: <year>\" row for each new year.",
  "p"
 ],
 [
  "- Log (hidden): what the script did and any errors. Open it with View > Hidden sheets > Log (or the tab list at the bottom left). It stays visible once you unhide it.",
  "p"
 ],
 [
  "",
  "gap"
 ],
 [
  "Template placeholders",
  "h2"
 ],
 [
  "Type these into your Doc, Slides, Catering Order sheet or Feedback Form template and they are filled in automatically:",
  "p"
 ],
 [
  "{{EVENT_NAME}}   {{DATE}}   {{START_TIME}}   {{END_TIME}}   {{VENUE}}",
  "p"
 ],
 [
  "In the Feedback Form they work in the title and description only. {{TIMELINE}} in the Event Details template is replaced with a pointer to the Timeline tab (you can leave it out).",
  "p"
 ],
 [
  "",
  "gap"
 ],
 [
  "Good to know",
  "h2"
 ],
 [
  "- Run things from the Events menu in this sheet, not from the Apps Script editor's Run button (the popups need the menu).",
  "p"
 ],
 [
  "- If a run fails partway, fix the problem and run it again on the same row. Files, tasks, calendar entries and Discord posts that already exist are not duplicated.",
  "p"
 ],
 [
  "- Discord IDs are long numbers, so their columns must stay formatted as Plain text. If one shows as 1.23E+17, retype it after setting Format > Number > Plain text.",
  "p"
 ],
 [
  "- The Web App URL in Config must end in /exec. A link that works only for people signed in to your Google domain means the deployment's access is not set to Anyone.",
  "p"
 ],
 [
  "- The first time you use a feature, Google asks you to authorise the script.",
  "p"
 ],
 [
  "- Events > First-time setup rebuilds this page when the instructions change, so make your own notes somewhere else.",
  "p"
 ],
 [
  "- Pre-filled examples - change them to suit your club: the Type dropdown list (set by the script; First-time setup resets it, so ask whoever maintains the script to change it), the 7 tasks on the Timeline Template (only added when that tab is empty), the \"Example …\" entries and the John Smith / Jane Doe / Alex Lee officers (fake IDs) on Dropdown Options (added when that tab is first made, or to a list that is empty - replace them), Venue TBD / Sponsors TBD in empty Events rows, and the Config defaults (Public Events Days Ahead 14, Public Events Max 10, Reminder Lead Days 7, Discord Events Days Ahead 14, Semester Start Months 1,7, Tag rows for 2026-2028).",
  "p"
 ],
 [
  "- Privacy: the script runs as the Google account that installed it and uses that account's Drive, Calendar and Docs, so ideally that is a shared club account. Anyone who can edit this sheet can see the Discord webhook URLs on Config and could post with them, so share the sheet with the committee only. Mark done links work for anyone who has the link.",
  "p"
 ]
];

/** Creates the "How to use" tab, and rebuilds it whenever the instructions in this script change. */
function createHelpTab_(ss) {
  const props = PropertiesService.getScriptProperties();
  let sh = ss.getSheetByName(TAB.HELP);
  if (sh && props.getProperty('HELP_VERSION') === HELP_VERSION) return;
  if (sh) sh.clear(); else sh = ss.insertSheet(TAB.HELP);

  sh.getRange(1, 1, HELP_LINES.length, 1).setValues(HELP_LINES.map(l => [l[0]]));
  sh.setColumnWidth(1, 900);
  sh.getRange(1, 1, HELP_LINES.length, 1).setWrap(true).setVerticalAlignment('top').setFontSize(11);
  HELP_LINES.forEach((l, i) => {
    const cell = sh.getRange(i + 1, 1);
    if (l[1] === 'h1') cell.setFontSize(18).setFontWeight('bold');
    else if (l[1] === 'h2') cell.setFontSize(13).setFontWeight('bold').setBackground('#e8f0fe');
  });
  sh.setHiddenGridlines(true);

  // make it the first tab
  ss.setActiveSheet(sh);
  ss.moveActiveSheet(1);
  props.setProperty('HELP_VERSION', HELP_VERSION);
}

/** Puts a hover note on every column heading (see HEADER_NOTES). */
function applyHeaderNotes_(ss) {
  Object.keys(HEADER_NOTES).forEach(tabName => {
    const sh = ss.getSheetByName(tabName);
    if (!sh || sh.getLastColumn() < 1) return;
    const map = headerMap_(sh);
    Object.keys(HEADER_NOTES[tabName]).forEach(h => {
      if (map[h]) sh.getRange(1, map[h]).setNote(HEADER_NOTES[tabName][h]);
    });
  });
}

/** Log tab; hidden when first made (only the script writes to it). Unhiding it later is respected. */
function getOrCreateLogTab_(ss) {
  const isNew = !ss.getSheetByName(TAB.LOG);
  const sh = getOrCreateTab_(ss, TAB.LOG, LOG_HEADERS);
  // Sheets refuses to hide the last visible tab
  if (isNew && ss.getSheets().some(o => o.getName() !== TAB.LOG && !o.isSheetHidden())) sh.hideSheet();
  return sh;
}

function getOrCreateTab_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.getSheets().length === 1 && ss.getSheets()[0].getLastRow() === 0 && ss.getSheets()[0].getName() === 'Sheet1'
      ? ss.getSheets()[0].setName(name)
      : ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  }
  return sh;
}

/** Creates the Dropdown Options tab (banner, headings, starting options) if missing, adds any missing headings, and returns it. */
function setupDropdownOptions_(ss) {
  let sh = ss.getSheetByName(TAB.DROPDOWNS);
  if (!sh) {
    sh = ss.insertSheet(TAB.DROPDOWNS);
    sh.getRange(1, 1, 1, sh.getMaxColumns()).merge();
    sh.getRange(1, 1).setValue(DROPDOWN_BANNER).setFontWeight('bold').setBackground('#ff0000');
    DROPDOWN_LISTS.forEach((d, i) => {
      sh.getRange(DROPDOWN_HEADER_ROW, i + 1).setValue(d[0]).setFontWeight('bold');
      sh.getRange(DROPDOWN_HEADER_ROW + 1, i + 1, d[3].length, 1).setValues(d[3].map(v => [v]));
    });
    sh.getRange(DROPDOWN_HEADER_ROW + 1, DROPDOWN_LISTS.length + 1).setValue(DROPDOWN_NOTE);
    [150, 260, 165, 260].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    sh.setFrozenRows(DROPDOWN_HEADER_ROW);
  } else {
    fillEmptyDropdownLists_(sh);
    const map = dropdownHeaderMap_(sh);
    DROPDOWN_LISTS.forEach(d => {
      if (map[d[0]]) return;
      const used = Object.keys(map).map(k => map[k]);
      const col = used.length ? Math.max.apply(null, used) + 1 : 1;
      const below = sh.getRange(DROPDOWN_HEADER_ROW + 1, col);
      if (below.getValue() === DROPDOWN_NOTE) {                     // the note sat next to the lists: move it out of the new list
        sh.getRange(DROPDOWN_HEADER_ROW + 1, col + 1).setValue(DROPDOWN_NOTE);
        below.setValue('');
      }
      sh.getRange(DROPDOWN_HEADER_ROW, col).setValue(d[0]).setFontWeight('bold');
      map[d[0]] = col;
    });
    fillEmptyDropdownLists_(sh);
  }
  const map = dropdownHeaderMap_(sh);
  DROPDOWN_LISTS.forEach(d => { if (map[d[0]]) sh.getRange(DROPDOWN_HEADER_ROW, map[d[0]]).setNote(DROPDOWN_HEADING_NOTES[d[0]]); });
  return sh;
}

/** Writes the starting options into lists that are empty, or that still hold only the old Officers placeholder. Never touches a list you've filled in. */
function fillEmptyDropdownLists_(sh) {
  const map = dropdownHeaderMap_(sh);
  const rows = Math.max(sh.getLastRow() - DROPDOWN_HEADER_ROW, 1);
  DROPDOWN_LISTS.forEach(d => {
    const col = map[d[0]];
    if (!col) return;
    const vals = sh.getRange(DROPDOWN_HEADER_ROW + 1, col, rows, 1).getValues()
      .map(r => String(r[0]).trim()).filter(v => v !== '' && v !== DROPDOWN_NOTE);
    if (vals.length > 1 || (vals.length === 1 && vals[0] !== OLD_OFFICERS_EXAMPLE)) return;
    sh.getRange(DROPDOWN_HEADER_ROW + 1, col, d[3].length, 1).setValues(d[3].map(v => [v]));
  });
}

/** Headings in row DROPDOWN_HEADER_ROW of the Dropdown Options tab -> column number. */
function dropdownHeaderMap_(sh) {
  const map = {};
  sh.getRange(DROPDOWN_HEADER_ROW, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0]
    .forEach((h, i) => { if (h !== '') map[String(h).trim()] = i + 1; });
  return map;
}

/** Type dropdown, plus Venue / Sponsor / Collaborators / Officers dropdowns that read their options from the Dropdown Options tab.
 *  "keep" lists (Officers) are only set when the column has no rule yet: Apps Script can't set "Allow multiple selections",
 *  so a rule the committee ticked it on by hand must not be replaced. */
function setupEventDropdowns_(events, dropdowns) {
  const map = headerMap_(events);
  const rows = Math.max(events.getMaxRows() - 1, 1);
  setDropdown_(events.getRange(2, map['Type'], rows, 1),
    SpreadsheetApp.newDataValidation().requireValueInList(EVENT_TYPES, true).setAllowInvalid(false).build());
  const dmap = dropdownHeaderMap_(dropdowns);
  const optionRows = Math.max(dropdowns.getMaxRows() - DROPDOWN_HEADER_ROW, 1);
  DROPDOWN_LISTS.forEach(d => {
    if (!dmap[d[0]] || !map[d[1]]) return;
    if (d[4] && events.getRange(2, map[d[1]]).getDataValidation()) return;
    const source = dropdowns.getRange(DROPDOWN_HEADER_ROW + 1, dmap[d[0]], optionRows, 1);
    let rule = SpreadsheetApp.newDataValidation().requireValueInRange(source, true).setAllowInvalid(!d[2]);
    if (d[1] === 'Event Officers Discord IDs') rule = rule.setHelpText(OFFICERS_HELP);
    setDropdown_(events.getRange(2, map[d[1]], rows, 1), rule.build());
  });
}

/** Sets a dropdown rule on a one-column range, unless its first and last cells already have the same rule (same options,
 *  same strictness, same help text). Apps Script can't set a dropdown's display style, so this keeps a Chip style the
 *  committee chose by hand: setup only replaces a rule when its options actually change. */
function setDropdown_(range, rule) {
  const sh = range.getSheet();
  const last = sh.getRange(range.getRow() + range.getNumRows() - 1, range.getColumn());
  if (sameDropdown_(range.getDataValidation(), rule) && sameDropdown_(last.getDataValidation(), rule)) return;
  range.setDataValidation(rule);
}

function sameDropdown_(a, b) {
  if (!a || !b) return false;
  const key = r => JSON.stringify([String(r.getCriteriaType()), r.getAllowInvalid(), r.getHelpText() || '',
    r.getCriteriaValues().map(v => (v && typeof v.getA1Notation === 'function') ? v.getSheet().getName() + '!' + v.getA1Notation()
      : Array.isArray(v) ? v.map(String) : v)]);
  return key(a) === key(b);
}

/** Colours the "<- Manual" / "Auto ->" divider columns and fills their name down every row. */
function setupEventDividers_(events) {
  const map = headerMap_(events);
  const rows = Math.max(events.getMaxRows(), 2);
  DIVIDER_HEADERS.forEach(h => {
    const c = map[h];
    if (!c) return;
    events.getRange(1, c, rows, 1).setBackground(DIVIDER_COLOUR).setFontWeight('bold');
    events.getRange(2, c, rows - 1, 1).setValues(Array.from({ length: rows - 1 }, () => [h]));
    events.setColumnWidth(c, 75);
  });
}

/** Pre-fills EVENT_ROW_DEFAULTS into blank cells of rows that don't hold an event yet (no name, no Event ID). */
function fillEventRowDefaults_(events) {
  const map = headerMap_(events);
  const n = Math.max(events.getMaxRows() - 1, 1);
  const names = events.getRange(2, map['Event Name'], n, 1).getValues();
  const ids = events.getRange(2, map['Event ID'], n, 1).getValues();
  Object.keys(EVENT_ROW_DEFAULTS).forEach(h => {
    if (!map[h]) return;
    const range = events.getRange(2, map[h], n, 1);
    const vals = range.getValues();
    let changed = false;
    vals.forEach((r, i) => {
      if (r[0] === '' && names[i][0] === '' && ids[i][0] === '') { r[0] = EVENT_ROW_DEFAULTS[h]; changed = true; }
    });
    if (changed) range.setValues(vals);
  });
}

/** Renames Events headings whose name changed in a newer version of the script. */
function renameEventColumns_(sheet) {
  const renames = { 'Event Officers': 'Event Officers Discord IDs', 'Tentitive Bookings': 'Tentative Bookings' };
  Object.keys(renames).forEach(from => {
    const map = headerMap_(sheet);
    if (map[from] && !map[renames[from]]) sheet.getRange(1, map[from]).setValue(renames[from]);
  });
}

// ---------------------------------------------------------------- create event

function createSelectedEvent() {
  const ui = SpreadsheetApp.getUi();
  startClock_();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) { ui.alert('Another run is in progress. Try again in a moment.'); return; }

  try {
    const ctx = selectedEvent_();
    if (!ctx) return;
    const { sheet, row, map, ev, cfg } = ctx;

    if (!ev['Event Name'] || !(ev['Date'] instanceof Date)) {
      ui.alert('This row needs an Event Name and a Date (as a real date) first.');
      return;
    }
    if (endDateProblem_(ev)) { ui.alert(endDateProblem_(ev)); return; }
    if (STATUS_VALUES.indexOf(ev['Status']) >= 0) {
      ui.alert('This event has already been created (Status: ' + ev['Status'] + '). Use "Update selected event" if you changed something.');
      return;
    }
    if (!cfg['Root Folder ID']) {
      ui.alert('Root Folder ID needed',
        'Nothing was created. Paste the ID of your top-level events folder (the long string at the end of its Drive URL) ' +
        'into "Root Folder ID" on the Config tab, then run Create selected event again.', ui.ButtonSet.OK);
      return;
    }

    const clashes = findClashes_(cfg, ev, row, null);
    if (clashes.length) {
      const r = ui.alert(
        'Possible clash on ' + whenText_({ 'Date': ev['Date'], 'End Date': ev['End Date'] }, 'EEE d MMM yyyy'),
        clashes.join('\n') + '\n\nCreate the event anyway?',
        ui.ButtonSet.YES_NO
      );
      if (r !== ui.Button.YES) return;
    }

    // ---- Discord forum tags (semester + year). Tags can only be set when the post is created.
    let appliedTags = [];
    if (cfg['Discord Webhook URL'] && !ev['Thread ID']) {
      appliedTags = discordTagsFor_(cfg, ev, ui, 'create the event');
      if (!appliedTags) return;
    }

    const name = cleanName_(ev['Event Name']);
    const dateStr = fmt_(ev['Date'], 'yyyy-MM-dd');
    const vars = placeholderValues_(ev);

    // folder
    const parent = ensureParentFolder_(cfg, ev['Date'], ev['Semester (optional)']);
    const folder = getOrCreateFolder_(parent, dateStr + ' ' + name);
    set_(sheet, row, map, 'Folder', folder.getUrl());
    set_(sheet, row, map, 'Event ID', folder.getId());

    // files: one per template that is set on Config (no template ID = no file)
    const made = copyTemplates_(cfg, folder, vars, null);
    made.files.forEach(f => set_(sheet, row, map, f.column, f.url));
    const fileUrl = col => { const f = made.files.filter(x => x.column === col)[0]; return f ? f.url : ''; };
    const fileNote = made.problems.length ? '\n\n' + made.problems.join('\n') : '';
    // remember the exact text written into the documents so a later update can swap it reliably
    setText_(sheet, row, map, 'Applied Date', vars['{{DATE}}']);
    setText_(sheet, row, map, 'Applied Start', vars['{{START_TIME}}']);
    setText_(sheet, row, map, 'Applied End', vars['{{END_TIME}}']);
    setText_(sheet, row, map, 'Applied Venue', vars['{{VENUE}}']);
    setText_(sheet, row, map, 'Applied Name', vars['{{EVENT_NAME}}']);
    setText_(sheet, row, map, 'Applied Officers', officerIds_(ev).join(',') || '-');

    // timeline
    guard_('building the timeline');
    const timeline = buildTimeline_(ev);
    writeTasks_(folder.getId(), name, timeline);
    let calNote = '';
    try {
      const r = syncTaskCalendar_(cfg, folder.getId(), name, folder.getUrl());
      if (r && r.problems.length) calNote = '\n\nTask calendar entries: ' + r.problems.join('; ');
    } catch (e) { calNote = '\n\nTask calendar entries failed: ' + e.message; }
    if (idFromUrl_(fileUrl('Event Details'))) {
      try { writeTimelineTab_(idFromUrl_(fileUrl('Event Details')), timeline); }
      catch (e) { calNote += '\n\nThe Timeline tab of the Event Details doc failed: ' + e.message; }
    }

    // calendar
    guard_('adding the calendar entry');
    if (cfg['Club Calendar ID'] && !ev['Calendar Event ID']) {
      try {
        const calEventId = createCalendarEvent_(cfg, ev, name);
        set_(sheet, row, map, 'Calendar Event ID', calEventId);
      } catch (e) {
        calNote += '\n\nThe club calendar entry failed: ' + e.message;
      }
    }

    // discord
    guard_('posting to Discord');
    let discordNote = '';
    if (cfg['Discord Webhook URL'] && !ev['Thread ID']) {
      try {
        const links = {
          folder: folder.getUrl(), details: fileUrl('Event Details'), slides: fileUrl('Slides'),
          form: fileUrl('Feedback Form'), catering: fileUrl('Catering Order'),
        };
        const postTimeline = eventTimeline_(folder.getId());
        const threadId = createDiscordPost_(cfg, ev, name, links, postTimeline, appliedTags);
        set_(sheet, row, map, 'Thread ID', threadId);
        setText_(sheet, row, map, 'Applied Post', postFingerprint_(postContent_(cfg, ev, name, links, postTimeline)));
        if (cfg['Discord Server ID']) {
          set_(sheet, row, map, 'Discord Thread', discordThreadLink_(cfg, threadId));
        }
      } catch (e) {
        discordNote = '\n\nThe Discord post failed: ' + e.message;
      }
    }

    set_(sheet, row, map, 'Status', 'Created');
    ev['Status'] = 'Created';
    writeOpenTasks_(sheet, row, map, taskCounts_(eventTimeline_(folder.getId())));

    // public Discord event (only if the event is already within Config > Discord Events Days Ahead; otherwise the 8am job makes it)
    if (discordEventsOn_(cfg)) {
      try {
        const out = syncDiscordEventRow_(cfg, sheet, row, map, ev);
        if (out.kind === 'created') discordNote += '\n\n' + out.line.slice(2);
        else if (out.kind === 'skipped') discordNote += '\n\nNo public Discord event: ' + out.line.replace(/^.*skipped - /, '');
        if (out.kind !== 'none') log_('discord events', name, out.kind, out.kind === 'skipped' ? 'skipped' : 'ok', out.line);
      } catch (e) {
        discordNote += '\n\nThe public Discord event failed: ' + e.message;
        log_('discord events', name, '', 'FAILED', e.message);
      }
    }

    log_('create', name, '', /failed/i.test(discordNote) || calNote || fileNote ? 'ok with problems' : 'ok', (fileNote + discordNote + calNote).trim());
    ui.alert('Event created: ' + dateStr + ' ' + name + fileNote + discordNote + calNote);
  } catch (e) {
    log_('create', '', '', 'FAILED', e.message);
    ui.alert('Something went wrong part-way:\n\n' + e.message +
      '\n\nNothing is duplicated if you fix the problem and run it again on the same row.');
  } finally {
    lock.releaseLock();
    flushLog_();
  }
}

// ---------------------------------------------------------------- update event

function updateSelectedEvent() {
  const ui = SpreadsheetApp.getUi();
  startClock_();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) { ui.alert('Another run is in progress. Try again in a moment.'); return; }

  try {
    const ctx = selectedEvent_();
    if (!ctx) return;
    const { sheet, row, map, ev, cfg } = ctx;

    if (!ev['Event ID']) { ui.alert('This event has not been created yet. Use "Create selected event".'); return; }
    if (!(ev['Date'] instanceof Date)) { ui.alert('The Date cell is not a real date.'); return; }
    if (endDateProblem_(ev)) { ui.alert(endDateProblem_(ev)); return; }

    const name = cleanName_(ev['Event Name']);
    const folder = DriveApp.getFolderById(ev['Event ID']);
    const oldFolderName = folder.getName();
    const newDateStr = fmt_(ev['Date'], 'yyyy-MM-dd');
    const folderNameNow = newDateStr + ' ' + name;

    // ---- work out what has changed since the event was created / last updated
    // name and date before this update: from the folder ("yyyy-mm-dd Name"), or saved by a half-finished update
    // (which may already have renamed the folder)
    const fp = updateFingerprint_(ev, name);
    let prog = { fp: fp, done: [], oldName: oldFolderName.slice(11), oldDate: oldFolderName.slice(0, 10) };
    try {
      const raw = String(ev['Update Progress'] || '');
      if (raw && raw !== '-') {
        const old = JSON.parse(raw);
        if (old && old.fp === fp && Array.isArray(old.done)) prog = Object.assign({}, old, { oldName: old.oldName || prog.oldName, oldDate: old.oldDate || prog.oldDate });
      }
    } catch (e) { /* unreadable: start fresh */ }
    const resuming = prog.done.length > 0;
    const oldName = prog.oldName;
    const oldFolderDate = parseIso_(prog.oldDate);
    const nameChanged = oldName !== name;
    const missingFiles = templatesToCopy_(cfg, ev);                    // templates set on Config since the event was created
    const postTitleNow = postTitle_(ev['Date'], name);
    const postRetitle = !!ev['Thread ID'] && (prog.oldDate + ' ' + oldName).slice(0, 100) !== postTitleNow;
    const officersNow = officerIds_(ev);
    const officersKnown = String(ev['Applied Officers'] || '') !== '';       // older events have no record
    const officersBefore = officersKnown ? idsFrom_(ev['Applied Officers']) : [];
    const officersAdded = officersKnown ? officersNow.filter(x => officersBefore.indexOf(x) < 0) : [];
    const officersRemoved = officersKnown ? officersBefore.filter(x => officersNow.indexOf(x) < 0) : [];

    const targets = docTargets_(ev);
    const plan = buildChangePlan_(ev, oldFolderDate, oldName);
    // the folder name only holds the first day; a changed End Date shows up as a change of the date text
    const dateChanged = (!!oldFolderDate && fmt_(oldFolderDate, 'yyyy-MM-dd') !== newDateStr) || plan.changes.some(c => c.key === 'DATE');
    // e.g. only the Semester column (or Config > Semester Start Months) changed: the folder name stays, but it must move
    const folderMove = prog.done.indexOf('Folder') < 0 && folderMisplaced_(cfg, ev, folder);

    const discordEventChanged = discordEventsOn_(cfg) && !!ev['Discord Event ID'] &&
      String(ev['Applied Discord Event'] || '') !== String(discordEventPayload_(ev).fp || '');
    // Discord set up on Config after the event was created
    const postMissing = !!cfg['Discord Webhook URL'] && !ev['Thread ID'];
    const linkMissing = !!ev['Thread ID'] && !ev['Discord Thread'] && !!discordThreadLink_(cfg, ev['Thread ID']);
    const publicEventMissing = discordEventsOn_(cfg) && !ev['Discord Event ID'] && ev['Status'] === 'Created' &&
      discordEventInWindow_(cfg, ev['Date']);
    const nothing = !plan.changes.length && !plan.warnings.length && !nameChanged && !missingFiles.length && !resuming &&
      !officersAdded.length && !officersRemoved.length && oldFolderName === folderNameNow && !folderMove && !discordEventChanged &&
      !postMissing && !linkMissing && !publicEventMissing;
    if (nothing) { ui.alert('Nothing has changed since this event was created or last updated.'); return; }

    // tags can only be set when a post is made, so ask about missing tag IDs before the dry run
    let newPostTags = [];
    if (postMissing && prog.done.indexOf('Discord post') < 0) {
      newPostTags = discordTagsFor_(cfg, ev, ui, 'make the Discord post');
      if (!newPostTags) return;
    }

    // ---- clash check (only when the date moved)
    if (dateChanged) {
      const clashes = findClashes_(cfg, ev, row, ev['Calendar Event ID']);
      if (clashes.length) {
        const r = ui.alert('Possible clash on ' + whenText_({ 'Date': ev['Date'], 'End Date': ev['End Date'] }, 'EEE d MMM yyyy'),
          clashes.join('\n') + '\n\nUpdate anyway?', ui.ButtonSet.YES_NO);
        if (r !== ui.Button.YES) return;
      }
    }

    // ---- tags can't follow a change of year/semester
    if (oldFolderDate && cfg['Discord Webhook URL'] && ev['Thread ID'] && (folderMove ||
        fmt_(oldFolderDate, 'yyyy') !== fmt_(ev['Date'], 'yyyy') || semesterFor_(oldFolderDate, '', cfg) !== semesterFor_(ev['Date'], ev['Semester (optional)'], cfg))) {
      plan.warnings.push('The Discord post keeps its original year/semester tags - this script cannot change tags on an existing post, so update them by hand in Discord.');
    }

    // ---- dry run: show everything that will happen before touching anything
    const msg = [];
    if (plan.changes.length) msg.push('Text to be replaced in your documents:', '', ...previewChanges_(plan.changes, targets), '');
    if (nameChanged) msg.push('• Name: "' + oldName + '" → "' + name + '" (folder, tasks, calendar and Discord are updated)', '');
    if (folderMove) msg.push('• Folder: moved to the ' + parentFolderLabel_(cfg, ev) + '.', '');
    if (postRetitle) {
      msg.push(botToken_()
        ? '• Discord post title: renamed to "' + postTitleNow + '" by the Discord bot.'
        : '• Discord post title: NOT renamed - no Discord bot is set up (Events > Set Discord bot token). Rename the post by hand to "' + postTitleNow + '".', '');
    }
    if (missingFiles.length) msg.push('• Added from templates: ' + missingFiles.map(t => t.column).join(', ') + ' (an existing file of the same name in the folder is reused).', '');
    if (officersAdded.length || officersRemoved.length) {
      msg.push('• Officers: ' + (officersAdded.length ? officersAdded.length + ' added' : '') + (officersAdded.length && officersRemoved.length ? ', ' : '') + (officersRemoved.length ? officersRemoved.length + ' removed' : ''), '');
    }
    if (postMissing) msg.push('• Discord post: made now in the forum channel (Discord was set up after this event was created).', '');
    if (linkMissing) msg.push('• Discord Thread: the link to the Discord post is filled in.', '');
    if (discordEventChanged) msg.push('• The event on the public Discord server is updated (name, time, venue, Public Description).', '');
    if (publicEventMissing) msg.push('• The event is added to the public Discord server (if it has a Start Time).', '');
    if (plan.warnings.length) msg.push('Notes:', ...plan.warnings.map(w => '• ' + w), '');
    msg.push('No files are deleted by an update. Continue?');
    if (ui.alert('Update "' + ev['Event Name'] + '"?', msg.join('\n'), ui.ButtonSet.YES_NO) !== ui.Button.YES) return;

    const report = [];
    let failed = false;
    // runs one step; a step that finished cleanly is remembered so a re-run after a failure skips it (o.always = cheap, must run every time)
    const step = (label, fn, o) => {
      const always = !!(o && o.always);
      if (!always && prog.done.indexOf(label) >= 0) { report.push('↷ ' + label + ': already done on the previous run'); return; }
      if (tooLate_()) {
        failed = true;
        report.push('⏭ ' + label + ': skipped - ran out of time. Run Update selected event again to finish.');
        log_('update', name, label, 'skipped', 'out of time');
        return;
      }
      const before = failed;
      failed = false;
      let detail = '';
      try { const out = fn(); if (out) { report.push(out); detail = out; } }
      catch (e) { failed = true; detail = e.message; report.push('⚠ ' + label + ': FAILED - ' + e.message); }
      const ok = !failed;
      failed = before || failed;
      if (ok && !always && prog.done.indexOf(label) < 0) prog.done.push(label);
      log_('update', name, label, ok ? 'ok' : 'FAILED', detail);
    };

    // ---- folder (rename / move to the right year and semester)
    step('Folder', () => {
      const parent = ensureParentFolder_(cfg, ev['Date'], ev['Semester (optional)']);
      folder.setName(folderNameNow);
      folder.moveTo(parent);
      return '✓ Folder: ' + folderNameNow;
    });

    // ---- files whose template was set after the event was created (created or reused, never deleted)
    const filesAdded = [];
    step('Files', () => {
      if (!missingFiles.length) return '';
      const made = copyTemplates_(cfg, folder, placeholderValues_(ev), ev);
      made.files.forEach(f => {
        set_(sheet, row, map, f.column, f.url);
        ev[f.column] = f.url;
        filesAdded.push(f.column);
      });
      const lines = made.files.filter(f => !f.note).map(f => '✓ ' + f.column + ': added').concat(made.problems);
      if (made.problems.length) failed = true;
      return lines.join('\n');
    });

    // ---- remaining tasks: recalculate due dates from the offsets
    let timeline = [];
    step('Tasks', () => {
      const tasksSheet = ss_().getSheetByName(TAB.TASKS);
      ensureTaskIds_(tasksSheet);
      const tmap = headerMap_(tasksSheet);
      const last = lastDataRow_(tasksSheet, tmap['Event ID']);
      let n = 0;
      if (last >= 2) {
        const data = tasksSheet.getRange(2, 1, last - 1, tasksSheet.getLastColumn()).getValues();
        data.forEach((r, i) => {
          if (r[tmap['Event ID'] - 1] !== ev['Event ID']) return;
          const offset = Number(r[tmap['Offset Days'] - 1]);
          const due = taskDue_(ev, offset);
          tasksSheet.getRange(i + 2, tmap['Due Date']).setValue(due);
          tasksSheet.getRange(i + 2, tmap['Event Name']).setValue(name);
          timeline.push({ task: r[tmap['Task'] - 1], owner: r[tmap['Owner'] - 1], due: due, offset: offset, taskId: r[tmap['Task ID'] - 1], done: r[tmap['Done'] - 1] === true });
          n++;
        });
      }
      timeline.sort((a, b) => a.due - b.due);
      writeOpenTasks_(sheet, row, map, taskCounts_(timeline));
      return '✓ Tasks: ' + n + ' due dates recalculated';
    }, { always: true });
    step('Task calendar', () => {
      const r = syncTaskCalendar_(cfg, ev['Event ID'], name, ev['Folder']);
      if (!r) return '';
      if (r.problems.length) { failed = true; return '⚠ Task calendar: ' + r.problems.join('; '); }
      return '✓ Task calendar: ' + r.updated + ' updated' + (r.created ? ', ' + r.created + ' created' : '') + (r.removed ? ', ' + r.removed + ' removed (done)' : '');
    });
    step('Timeline tab', () => {
      const id = idFromUrl_(ev['Event Details']);
      if (!id) return '';
      writeTimelineTab_(id, timeline);
      return '✓ Timeline tab rebuilt';
    });

    // ---- date / time / venue text inside the documents
    const totals = plan.changes.map(() => 0);
    targets.forEach(t => step(t.label, () => {
      if (!plan.changes.length) return '';
      const res = applyChanges_(t, plan.changes);
      res.found.forEach((n, i) => { totals[i] += n; });
      const counts = plan.changes.map((c, i) => c.label + ' ×' + res.found[i]).join(', ');
      if (res.problems.length) { failed = true; return '⚠ ' + t.label + ': ' + counts + ' - CHECK MANUALLY: ' + res.problems.join('; '); }
      return '✓ ' + t.label + ': ' + counts;
    }));
    plan.changes.forEach((c, i) => {
      if (totals[i] === 0) report.push('⚠ ' + c.label + ' was not found in any document, so nothing was changed there.');
    });

    // ---- the event's own calendar entry
    if (cfg['Club Calendar ID'] && ev['Calendar Event ID']) {
      step('Calendar', () => {
        const out = updateCalendarEvent_(cfg, ev);
        if (out.charAt(0) === '⚠') failed = true;
        return out;
      });
    }

    // ---- Discord post made now if Discord was set up after the event was created (it shows the current details)
    let postMadeNow = false;
    if (postMissing) {
      step('Discord post', () => {
        const threadId = createDiscordPost_(cfg, ev, name, linksFromEvent_(ev), timeline, newPostTags);
        set_(sheet, row, map, 'Thread ID', threadId);
        ev['Thread ID'] = threadId;
        const fp = postFingerprint_(postContent_(cfg, ev, name, linksFromEvent_(ev), timeline));
        setText_(sheet, row, map, 'Applied Post', fp);
        ev['Applied Post'] = fp;
        const link = discordThreadLink_(cfg, threadId);
        if (link) { set_(sheet, row, map, 'Discord Thread', link); ev['Discord Thread'] = link; }
        postMadeNow = true;
        return '✓ Discord post: made' + (link ? ' - ' + link : '');
      });
    } else if (linkMissing) {
      step('Discord link', () => {
        const link = discordThreadLink_(cfg, ev['Thread ID']);
        set_(sheet, row, map, 'Discord Thread', link);
        ev['Discord Thread'] = link;
        return '✓ Discord Thread: link filled in';
      }, { always: true });
    }

    // ---- Discord: a note about what changed, and the first message refreshed
    if (cfg['Discord Webhook URL'] && ev['Thread ID'] && !postMadeNow && !postMissing) {
      step('Discord', () => {
        const notes = plan.changes.filter(c => !(nameChanged && c.key === 'NAME'))
          .map(c => c.label + ': ' + (c.old || '(blank)') + ' → ' + (c.new || '(blank)'));
        if (nameChanged) notes.push('Name: ' + oldName + ' → ' + name);
        if (folderMove) notes.push('Folder moved to the ' + parentFolderLabel_(cfg, ev));
        filesAdded.forEach(c => notes.push(c + ' added'));
        if (officersAdded.length) notes.push('Officers added: ' + officersAdded.map(u => '<@' + u + '>').join(' '));
        if (officersRemoved.length) notes.push('Officers removed: ' + officersRemoved.map(u => '<@' + u + '>').join(' '));
        if (!notes.length) notes.push('Details refreshed.');
        postEventMessage_(cfg, ev['Thread ID'], officersNow,
          ':pencil2: **Event updated**\n' + notes.join('\n') + (dateChanged ? '\nTask due dates have been updated.' : ''));
        let out = '✓ Discord: update posted';
        try {
          const content = editDiscordPost_(cfg, ev, name, timeline);
          const fp = postFingerprint_(content);
          setText_(sheet, row, map, 'Applied Post', fp);
          ev['Applied Post'] = fp;
          out += ', first message edited';
        }
        catch (e) { out += ' (could not edit the first message: ' + e.message + ')'; }
        return out;
      });
    }

    // ---- the forum post's title ("yyyy-mm-dd Name"): only the bot can rename it. Never fails the update - if it
    //      can't be done the report says to rename the post by hand.
    if (postRetitle && !postMissing) {
      step('Discord post title', () => {
        if (!botToken_()) {
          log_('update', name, 'Discord post title', 'skipped', 'no bot token');
          return '⚠ Discord post title: not renamed - no Discord bot is set up (Events > Set Discord bot token). Rename the post by hand to "' + postTitleNow + '".';
        }
        try { renameDiscordPost_(ev['Thread ID'], postTitleNow); }
        catch (e) {
          log_('update', name, 'Discord post title', 'FAILED', e.message);
          return '⚠ Discord post title: the Discord bot could not rename it (' + e.message + '). Rename the post by hand to "' + postTitleNow + '".';
        }
        return '✓ Discord post title: ' + postTitleNow;
      });
    }

    // ---- the event on the public Discord server (compares with what was last sent, so it is safe to run every time)
    if (discordEventsOn_(cfg)) {
      step('Discord event', () => {
        const out = syncDiscordEventRow_(cfg, sheet, row, map, ev);
        return out.kind === 'none' ? '' : out.line;
      }, { always: true });
    }

    // ---- remember what is now in place (only if nothing failed, so a re-run can finish the job)
    if (failed) {
      setText_(sheet, row, map, 'Update Progress', JSON.stringify(prog));
    } else {
      setText_(sheet, row, map, 'Update Progress', '-');
      const now = placeholderValues_(ev);
      setText_(sheet, row, map, 'Applied Date', now['{{DATE}}']);
      setText_(sheet, row, map, 'Applied Start', now['{{START_TIME}}']);
      setText_(sheet, row, map, 'Applied End', now['{{END_TIME}}']);
      setText_(sheet, row, map, 'Applied Venue', now['{{VENUE}}']);
      setText_(sheet, row, map, 'Applied Name', now['{{EVENT_NAME}}']);
      setText_(sheet, row, map, 'Applied Officers', officersNow.join(',') || '-');
    }

    ui.alert((failed ? 'Updated with problems' : 'Updated') + ' - ' + newDateStr,
      report.join('\n') +
      (failed ? '\n\nSomething did not go through. Fix the cause and run Update again - parts that already worked are not repeated.' : '') +
      '\n\nNo files were deleted.' + (ev['Thread ID'] ? ' The Discord post\'s tags keep their original values (Discord does not let this script change them).' : ''),
      ui.ButtonSet.OK);
  } catch (e) {
    ui.alert('Update failed:\n\n' + e.message);
  } finally {
    lock.releaseLock();
    flushLog_();
  }
}

/** Re-creates/updates the calendar entry of every task of the selected event (titles, colours, dates) without a full update. */
function resyncTaskCalendar() {
  const ui = SpreadsheetApp.getUi();
  try {
    const ctx = selectedEvent_();
    if (!ctx) return;
    const { ev, cfg } = ctx;
    if (!ev['Event ID']) { ui.alert('This event has not been created yet.'); return; }
    const r = syncTaskCalendar_(cfg, ev['Event ID'], cleanName_(ev['Event Name']), ev['Folder']);
    if (!r) { ui.alert('No calendar is set. Add a Task Calendar ID or Club Calendar ID on the Config tab.'); return; }
    ui.alert((r.problems.length ? 'Task calendar synced with problems' : 'Task calendar synced') + '\n\n' +
      r.updated + ' updated, ' + r.created + ' created' + (r.removed ? ', ' + r.removed + ' removed (done)' : '') + (r.problems.length ? '\n\n⚠ ' + r.problems.join('\n⚠ ') : ''));
  } catch (e) {
    ui.alert('Sync failed:\n\n' + e.message);
  }
}

// ---------------------------------------------------------------- update engine (text swaps)

const CHANGE_FIELDS = [
  { key: 'DATE', label: 'Date', col: 'Applied Date', ph: '{{DATE}}' },
  { key: 'START', label: 'Start time', col: 'Applied Start', ph: '{{START_TIME}}' },
  { key: 'END', label: 'End time', col: 'Applied End', ph: '{{END_TIME}}' },
  { key: 'VENUE', label: 'Venue', col: 'Applied Venue', ph: '{{VENUE}}' },
  { key: 'NAME', label: 'Event name', col: 'Applied Name', ph: '{{EVENT_NAME}}' },
];

/**
 * Compares what was last written into the documents (Applied columns) with what the row says now.
 * Returns { changes: [{key,label,old,new}], warnings: [] }.
 */
function buildChangePlan_(ev, folderDate, folderName) {
  const now = placeholderValues_(ev);
  const text = v => (v === undefined || v === null || v instanceof Date) ? '' : String(v);
  const legacy = !text(ev['Applied Date']); // created by an older version: no record of what was written
  const changes = [], warnings = [];

  CHANGE_FIELDS.forEach(f => {
    const nw = now[f.ph];
    let old = text(ev[f.col]);
    if (f.key === 'DATE' && !old && folderDate) old = fmt_(folderDate, 'EEEE d MMMM yyyy'); // fall back to the folder name
    if (f.key === 'NAME' && !old) { if (!folderName) return; old = folderName; }          // older events: the name in the folder
    if (legacy && f.key !== 'DATE' && f.key !== 'NAME') {
      if (nw) warnings.push(f.label + ' cannot be swapped automatically this time: this event was created before the script kept a record of it. Edit it by hand in the documents once; future reschedules will handle it.');
      return;
    }
    if (old === nw) return;
    if (!old) {
      warnings.push(f.label + ' was blank when the documents were created, so there is no text to replace. Add it by hand.');
      return;
    }
    if (old.length < 4) warnings.push('"' + old + '" (' + f.label.toLowerCase() + ') is very short and could also match other words - check the counts above.');
    changes.push({ key: f.key, label: f.label, old: old, new: nw });
  });
  return { changes: changes, warnings: warnings };
}

function docTargets_(ev) {
  const out = [];
  const add = (label, url, kind) => { const id = idFromUrl_(url); if (id) out.push({ label: label, id: id, kind: kind }); };
  add('Event Details', ev['Event Details'], 'doc');
  add('Slides', ev['Slides'], 'slides');
  add('Catering Order', ev['Catering Order'], 'sheet');
  add('Feedback Form', ev['Feedback Form'], 'form');
  return out;
}

function previewChanges_(changes, targets) {
  const lines = [];
  changes.forEach(c => {
    lines.push('• ' + c.label + ': "' + c.old + '" → "' + (c.new || '(blank)') + '"');
    let total = 0, unreadable = false;
    const parts = targets.map(t => {
      try { const n = countText_(t, c.old); total += n; return t.label + ' ×' + n; }
      catch (e) { unreadable = true; return t.label + ' (unreadable)'; }
    });
    lines.push('      ' + parts.join('  |  ') + (total === 0 && !unreadable ? '   ⚠ not found anywhere - edited by hand? it will not be updated' : ''));
  });
  return lines;
}

/**
 * Swaps old text for new in one document. Two phases through unique markers, so swaps can never collide
 * (e.g. start 6pm→7pm while end 8pm→6pm). Phase 2 always runs, which also repairs markers left by an interrupted run.
 */
function applyChanges_(target, changes) {
  const tokens = changes.map((c, i) => '@@RS' + i + c.key + '@@');
  // A range contains its last day ("Friday 5 – Sunday 7 March 2027"), so a repeated run must not swap inside new text that is
  // already there. Dates only: for times, "1:00 PM" inside "11:00 PM" is a different time, not the new text.
  const kept = changes.map((c, i) => c.key === 'DATE' && c.old && c.new.indexOf(c.old) >= 0 ? swapText_(target, c.new, tokens[i]) : 0);
  const found = changes.map((c, i) => kept[i] + (c.old ? swapText_(target, c.old, tokens[i]) : 0));
  changes.forEach((c, i) => swapText_(target, tokens[i], c.new));

  const problems = [];
  changes.forEach((c, i) => {
    if (countText_(target, tokens[i]) > 0) problems.push(c.label + ': temporary marker left behind');
    if (c.new && found[i] > 0 && countText_(target, c.new) < found[i]) problems.push(c.label + ': new text not found after the swap');
  });
  return { found: found, problems: problems };
}

function escapeRegex_(x) { return String(x).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }
function escapeReplacement_(x) { return String(x).replace(/[\\$]/g, '\\$&'); }

function docContainers_(doc) {
  const out = [];
  const walk = tabs => tabs.forEach(t => {
    const dt = t.asDocumentTab();
    if (dt) {
      out.push(dt.getBody());
      const h = dt.getHeader(); if (h) out.push(h);
      const f = dt.getFooter(); if (f) out.push(f);
    }
    walk(t.getChildTabs());
  });
  walk(doc.getTabs());
  return out;
}

/** How many times `find` appears (case-sensitive) in the target. */
function countText_(target, find) {
  if (target.kind === 'doc') {
    const pat = escapeRegex_(find);
    let n = 0;
    docContainers_(DocumentApp.openById(target.id)).forEach(c => {
      let r = c.findText(pat);
      while (r) { n++; r = c.findText(pat, r); }
    });
    return n;
  }
  if (target.kind === 'slides') return SlidesApp.openById(target.id).replaceAllText(find, find, true);
  if (target.kind === 'sheet') return SpreadsheetApp.openById(target.id).createTextFinder(find).matchCase(true).findAll().length;
  if (target.kind === 'form') {
    const f = FormApp.openById(target.id);
    return (f.getTitle() + '\n' + (f.getDescription() || '')).split(find).length - 1;
  }
  return 0;
}

/** Replaces every occurrence of `find` with `repl` in the target; returns how many were replaced. */
function swapText_(target, find, repl) {
  if (target.kind === 'doc') {
    const doc = DocumentApp.openById(target.id);
    const pat = escapeRegex_(find);
    const rep = escapeReplacement_(repl);
    let n = 0;
    docContainers_(doc).forEach(c => {
      let r = c.findText(pat);
      while (r) { n++; r = c.findText(pat, r); }
      c.replaceText(pat, rep);
    });
    doc.saveAndClose();
    return n;
  }
  if (target.kind === 'slides') {
    const pres = SlidesApp.openById(target.id);
    const n = pres.replaceAllText(find, repl, true);
    pres.saveAndClose();
    return n;
  }
  if (target.kind === 'sheet') {
    return SpreadsheetApp.openById(target.id).createTextFinder(find).matchCase(true).replaceAllWith(repl);
  }
  if (target.kind === 'form') {
    const f = FormApp.openById(target.id);
    const title = f.getTitle(), desc = f.getDescription() || '';
    const n = (title + '\n' + desc).split(find).length - 1;
    if (n) { f.setTitle(title.split(find).join(repl)); f.setDescription(desc.split(find).join(repl)); }
    return n;
  }
  return 0;
}

// ---------------------------------------------------------------- delete event

function deleteSelectedEvent() {
  const ui = SpreadsheetApp.getUi();
  startClock_();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) { ui.alert('Another run is in progress. Try again in a moment.'); return; }

  try {
    const ctx = selectedEvent_();
    if (!ctx) return;
    const { sheet, row, ev, cfg } = ctx;
    const label = ev['Event Name'] || '(unnamed row)';

    const created = !!ev['Event ID'];
    const r = ui.alert(
      'Delete "' + label + '"?',
      created
        ? 'This will:\n' +
          '• move the event folder (and all files in it) to your Drive bin\n' +
          '• delete its task rows from the Tasks tab\n' +
          '• remove it, and its task entries, from the calendar\n' +
          '• post a "cancelled" note in its Discord post (the post itself must be deleted by hand in Discord)\n' +
          (ev['Discord Event ID'] ? '• delete its event on the public Discord server\n' : '') +
          '• delete this row from the Events tab\n\n' +
          'Files stay in the Drive bin for 30 days. Continue?'
        : 'This event was never created, so only this row will be deleted. Continue?',
      ui.ButtonSet.YES_NO
    );
    if (r !== ui.Button.YES) return;

    const notes = [];

    if (created) {
      // folder -> bin (recoverable)
      try { DriveApp.getFolderById(ev['Event ID']).setTrashed(true); }
      catch (e) { notes.push('Folder not moved to bin: ' + e.message); }

      // task rows + their calendar entries (bottom-up so row numbers stay valid)
      const tasks = ss_().getSheetByName(TAB.TASKS);
      if (tasks) {
        ensureColumns_(tasks, TASK_HEADERS);
        const tmap = headerMap_(tasks);
        let taskCal = null;
        try { taskCal = taskCalendar_(cfg); } catch (e) { notes.push('Task calendar entries not removed: ' + e.message); }
        const all = tasks.getRange(1, 1, tasks.getMaxRows(), tasks.getLastColumn()).getValues();
        for (let i = all.length - 1; i >= 1; i--) {
          if (all[i][tmap['Event ID'] - 1] !== ev['Event ID']) continue;
          const cid = all[i][tmap['Calendar Event ID'] - 1];
          if (taskCal && cid && cid !== TASK_ENTRY_REMOVED) {
            try { const ce = taskCal.getEventById(cid); if (ce) ce.deleteEvent(); }
            catch (e) { notes.push('Could not remove calendar entry for "' + all[i][tmap['Task'] - 1] + '": ' + e.message); }
          }
          tasks.deleteRow(i + 1);
        }
      }

      // calendar
      if (cfg['Club Calendar ID'] && ev['Calendar Event ID']) {
        try {
          const cal = CalendarApp.getCalendarById(cfg['Club Calendar ID']);
          const ce = cal && cal.getEventById(ev['Calendar Event ID']);
          if (ce) ce.deleteEvent();
        } catch (e) { notes.push('Calendar event not removed: ' + e.message); }
      }

      // discord
      if (cfg['Discord Webhook URL'] && ev['Thread ID']) {
        try {
          postEventMessage_(cfg, ev['Thread ID'], officerIds_(ev), ':x: **This event has been cancelled/deleted.** Reminders have stopped. A moderator can delete this post.');
        } catch (e) { notes.push('Discord note not posted: ' + e.message); }
        if (ev['Discord Thread']) notes.push('Delete the Discord post manually: ' + ev['Discord Thread']);
      }

      // public Discord event
      if (ev['Discord Event ID']) {
        if (!discordEventsOn_(cfg)) {
          notes.push('The public Discord event was not deleted (no bot token / server ID) - delete it by hand in Discord.');
        } else {
          try {
            const res = discordBot_('delete', '/guilds/' + encodeURIComponent(cfg['Discord Events Server ID']) +
              '/scheduled-events/' + encodeURIComponent(ev['Discord Event ID']));
            if (res.getResponseCode() >= 300 && res.getResponseCode() !== 404) throw discordError_(res);
          } catch (e) { notes.push('Public Discord event not deleted: ' + e.message); }
        }
      }
    }

    sheet.deleteRow(row);
    log_('delete', label, '', notes.length ? 'ok with notes' : 'ok', notes.join('; '));
    ui.alert('Deleted "' + label + '".' + (notes.length ? '\n\n' + notes.join('\n') : ''));
  } catch (e) {
    log_('delete', '', '', 'FAILED', e.message);
    ui.alert('Delete failed:\n\n' + e.message);
  } finally {
    lock.releaseLock();
    flushLog_();
  }
}

// ---------------------------------------------------------------- reminders

function installDailyReminders() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'sendDueReminders')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sendDueReminders').timeBased().everyDays(1).atHour(8).create();
  notify_('Done. Reminders will be posted each morning around 8am.');
}

/** Shows a popup when run from the sheet menu; falls back to a toast/log when run from the editor. */
function notify_(message) {
  try {
    SpreadsheetApp.getUi().alert(message);
  } catch (e) {
    Logger.log(message);
    try { SpreadsheetApp.getActiveSpreadsheet().toast(message.slice(0, 200), 'Events', 10); } catch (e2) { /* no UI available */ }
  }
}

function sendDueReminders() {
  startClock_();
  let err = null;
  try { sendDueRemindersNow_(); }
  catch (e) { err = e; log_('reminders', '', '', 'FAILED', e.message); }
  try {                                           // the public list is independent of the private reminders
    const cfg = getConfig_();
    if (cfg['Public Events Webhook URL'] && cfg['Public Events Message ID']) {
      refreshPublicEvents_(cfg, false);
      log_('public events', '', '', 'ok', 'list refreshed');
    }
  } catch (e) { log_('public events', '', '', 'FAILED', e.message); }
  try {                                           // events on the public Discord server (bot token)
    const cfg = getConfig_();
    if (discordEventsOn_(cfg)) syncDiscordEvents_(cfg);
  } catch (e) { log_('discord events', '', '', 'FAILED', e.message); }
  try { refreshTaskStatus_(getConfig_()); }       // Open Tasks column + forum post timelines (ticks made on the Tasks tab, newly overdue tasks)
  catch (e) { log_('task status', '', '', 'FAILED', e.message); }
  try { syncDoneTasks_(getConfig_()); }           // calendar entries of done tasks (Config > Remove Done Tasks From Calendar)
  catch (e) { log_('task calendar', '', '', 'FAILED', e.message); }
  flushLog_();
  if (err) throw err;
}

function sendDueRemindersNow_() {
  const cfg = getConfig_();
  if (!cfg['Discord Webhook URL']) return;
  try { refreshTasksPost_(cfg, false); } catch (e) { Logger.log('Tasks post: ' + e); }   // the shared "Tasks" post, if it has been created
  const lead = Number(cfg['Reminder Lead Days'] || 7);

  const ss = ss_();
  const events = ss.getSheetByName(TAB.EVENTS);
  ensureEventColumns_(events);
  const emap = headerMap_(events);
  const threadByEvent = {};
  const officersByEvent = {};
  const skip = {};
  if (events.getLastRow() > 1) {
    events.getRange(2, 1, events.getLastRow() - 1, events.getLastColumn()).getValues().forEach(r => {
      const id = r[emap['Event ID'] - 1];
      if (!id) return;
      threadByEvent[id] = r[emap['Thread ID'] - 1];
      officersByEvent[id] = idsFrom_(r[emap['Event Officers Discord IDs'] - 1]).slice(0, 10);
      if (['Archived', 'Done', 'Cancelled'].indexOf(r[emap['Status'] - 1]) >= 0) skip[id] = true;
    });
  }

  const tasks = ss.getSheetByName(TAB.TASKS);
  if (!tasks) return;
  ensureColumns_(tasks, TASK_HEADERS);
  ensureTaskIds_(tasks);
  const tmap = headerMap_(tasks);
  const lastRow = lastDataRow_(tasks, tmap['Event ID']);
  if (lastRow < 2) return;
  const rows = tasks.getRange(2, 1, lastRow - 1, tasks.getLastColumn()).getValues();

  const today = startOfDay_(new Date());
  const horizon = addDays_(today, lead);
  const base = webAppBase_(cfg);
  const tabLink = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/edit#gid=' + tasks.getSheetId();
  const groups = {};
  rows.forEach((r, i) => {
    const id = r[tmap['Event ID'] - 1];
    const due = r[tmap['Due Date'] - 1];
    const done = r[tmap['Done'] - 1] === true;
    if (!id || done || skip[id] || !threadByEvent[id] || !(due instanceof Date)) return;
    if (due > horizon) return;
    (groups[id] = groups[id] || []).push({
      task: r[tmap['Task'] - 1], owner: r[tmap['Owner'] - 1], due: due,
      taskId: r[tmap['Task ID'] - 1], row: i + 2,
      users: idsFrom_(r[tmap['Discord Users'] - 1]), roles: idsFrom_(r[tmap['Discord Roles'] - 1]),
    });
  });

  let posted = 0, skippedEvents = 0, failedEvents = 0;
  Object.keys(groups).forEach(id => {
    if (tooLate_()) { skippedEvents++; return; }   // out of time: those events are reminded tomorrow
    const items = groups[id].sort((a, b) => a.due - b.due).map(t => {
      const days = Math.round((startOfDay_(t.due) - today) / 86400000);
      const when = days < 0 ? '**OVERDUE** by ' + (-days) + 'd' : days === 0 ? '**due today**' : 'due in ' + days + 'd';
      const ping = t.users.map(u => '<@' + u + '>').concat(t.roles.map(r => '<@&' + r + '>')).join(' ');
      const link = base
        ? ' — [Mark done](' + base + (base.indexOf('?') >= 0 ? '&' : '?') + 't=' + t.taskId + ')'
        : ' — [open in sheet](' + tabLink + '&range=' + colLetter_(tmap['Done']) + t.row + ')';
      return {
        line: '• ' + t.task + (t.owner ? ' (' + t.owner + ')' : '') + ' — ' + fmt_(t.due, 'EEE d MMM') + ', ' + when + (ping ? ' — ' + ping : '') + link,
        users: t.users, roles: t.roles,
      };
    });

    // Discord messages are limited to 2000 characters, so send in chunks (each chunk only pings the people in it)
    const chunks = [];
    let cur = { text: ':alarm_clock: **Tasks coming up** — [all tasks](' + tabLink + ')', users: [], roles: [] };
    items.forEach(it => {
      if ((cur.text + '\n' + it.line).length > 1800) {
        chunks.push(cur);
        cur = { text: it.line, users: it.users.slice(), roles: it.roles.slice() };
      } else {
        cur.text += '\n' + it.line;
        cur.users = cur.users.concat(it.users);
        cur.roles = cur.roles.concat(it.roles);
      }
    });
    chunks.push(cur);
    chunks.forEach(c => {
      try {
        postEventMessage_(cfg, threadByEvent[id], officersByEvent[id], c.text, {
          users: c.users.filter((v, i, a) => a.indexOf(v) === i),
          roles: c.roles.filter((v, i, a) => a.indexOf(v) === i),
        });
        posted++;
        Utilities.sleep(250);   // gentle pacing: webhooks allow only a few messages per second
      } catch (e) { failedEvents++; Logger.log('Reminder failed for ' + id + ': ' + e); log_('reminders', id, '', 'FAILED', e.message); }
    });
  });
  log_('reminders', '', '', failedEvents || skippedEvents ? 'ok with problems' : 'ok',
    posted + ' message(s) posted' + (failedEvents ? ', ' + failedEvents + ' failed' : '') + (skippedEvents ? ', ' + skippedEvents + ' event(s) left for tomorrow (out of time)' : ''));
}

// ---------------------------------------------------------------- robustness: time budget, retries, log

const RUN_BUDGET_MS = 300000;           // Apps Script stops a run at 6 minutes; stop starting new work after 5
let RUN_START_ = Date.now();
let LOG_BUF_ = [];
let WHO_ = null;

function startClock_() { RUN_START_ = Date.now(); }
function tooLate_() { return Date.now() - RUN_START_ > RUN_BUDGET_MS; }
/** Throws (with a "run it again" message) when there isn't enough time left to start the next phase safely. */
function guard_(what) {
  if (tooLate_()) throw new Error('Ran out of time before ' + what + '. Everything done so far is kept - run the same menu item again on this row to finish.');
}

/** Sleeps for ms unless that would leave too little of the time budget. Returns false (without sleeping) when it can't. */
function sleepWithin_(ms) {
  if (Date.now() - RUN_START_ + ms > RUN_BUDGET_MS) return false;
  if (ms >= 2000) flushLog_();   // a long wait: write what happened so far first
  Utilities.sleep(ms);
  return true;
}

/**
 * UrlFetchApp for Discord that copes with rate limits. A 429 ("slow down") is retried after the wait Discord asks for;
 * with opts.retry5xx a Discord server error is retried with a short backoff (only for requests that are safe to repeat).
 * Always returns the final response; the caller decides what a non-2xx means.
 */
function discordFetch_(url, options, opts) {
  opts = opts || {};
  const req = Object.assign({ muteHttpExceptions: true }, options);
  let res = null;
  for (let attempt = 0; attempt < 5; attempt++) {
    res = UrlFetchApp.fetch(url, req);
    const code = res.getResponseCode();
    const hdr = name => {
      const h = (res.getHeaders && res.getHeaders()) || {};
      const k = Object.keys(h).filter(x => x.toLowerCase() === name)[0];
      return k ? h[k] : '';
    };
    if (code === 429) {
      let wait = 1500;
      try { const j = JSON.parse(res.getContentText()); if (j && j.retry_after !== undefined) wait = Math.ceil(Number(j.retry_after) * 1000); }
      catch (e) { const ra = Number(hdr('retry-after')); if (ra) wait = Math.ceil(ra * 1000); }
      wait = Math.min(wait, 30000) + 100 + Math.floor(Math.random() * 300);
      log_('discord', '', 'rate limit', 'retry', 'Discord asked to wait ' + wait + ' ms (attempt ' + (attempt + 1) + ')');
      if (!sleepWithin_(wait)) return res;
      continue;
    }
    if (code >= 500 && opts.retry5xx && attempt < 3) {
      log_('discord', '', 'server error ' + code, 'retry', 'attempt ' + (attempt + 1));
      if (!sleepWithin_(1000 * Math.pow(2, attempt))) return res;
      continue;
    }
    // stay under the limit next time: if this response says no requests remain, wait out the window
    if (hdr('x-ratelimit-remaining') === '0') {
      const reset = Number(hdr('x-ratelimit-reset-after'));
      if (reset > 0) sleepWithin_(Math.min(Math.ceil(reset * 1000), 5000));
    }
    return res;
  }
  return res;
}

/**
 * Runs fn, retrying a few times when Google says "too many times / try again". With createLike, only the
 * rate-limit message is retried (the request was refused, so nothing was created and a retry cannot duplicate it).
 */
function retry_(fn, label, createLike) {
  const re = createLike ? /too many times|rate limit/i
    : /too many times|rate limit|try again|server error|backend error|internal error|temporar|timed out|unavailable/i;
  for (let n = 0; ; n++) {
    try { return fn(); }
    catch (e) {
      if (n >= 3 || !re.test(String(e && e.message)) || tooLate_()) throw e;
      log_('google', '', label || '', 'retry', String(e.message).slice(0, 200));
      Utilities.sleep(1000 * (n + 1) + Math.floor(Math.random() * 500));
    }
  }
}

const LOG_FLUSH_MS = 15000;   // write queued rows once the oldest is this old, so a run Google kills still leaves its log

/**
 * Queues a Log row. flushLog_ writes the queue at the end of the run (entry points call it in finally), before any
 * long wait, and whenever the oldest queued row is LOG_FLUSH_MS old - a hard stop at 6 minutes skips finally.
 */
function log_(action, event, step, result, detail) {
  if (WHO_ === null) WHO_ = signedInEmail_() || 'automatic';
  LOG_BUF_.push([new Date(), WHO_, action, event || '', step || '', result || '', String(detail || '').slice(0, 500)]);
  if (Date.now() - LOG_BUF_[0][0].getTime() >= LOG_FLUSH_MS) flushLog_();
}

function flushLog_() {
  if (!LOG_BUF_.length) return;
  const rows = LOG_BUF_;
  LOG_BUF_ = [];
  try {
    const sh = getOrCreateLogTab_(ss_());
    sh.setFrozenRows(1);
    const first = Math.max(sh.getLastRow(), 1) + 1;
    sh.getRange(first, 1, rows.length, LOG_HEADERS.length).setValues(rows);
    sh.getRange(first, 1, rows.length, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    if (sh.getLastRow() > 3000) sh.deleteRows(2, 1000);   // keep the tab small
  } catch (e) { Logger.log('Log write failed: ' + e); }
}

/** What an Update would put in place; if it matches what a half-finished Update was aiming for, its finished steps are skipped. */
function updateFingerprint_(ev, name) {
  const v = placeholderValues_(ev);
  return [name, fmt_(ev['Date'], 'yyyy-MM-dd'), v['{{START_TIME}}'], v['{{END_TIME}}'], v['{{VENUE}}'],
    officerIds_(ev).join(','), String(ev['Semester (optional)'] || '')]
    .concat(isMultiDay_(ev) ? [dayKey_(endDate_(ev))] : []).join('|');
}

// ---------------------------------------------------------------- public "upcoming events" list

/** Menu: posts the public events message if there isn't one yet, otherwise refreshes it now. */
function createOrRefreshPublicEvents() {
  startClock_();
  try {
    const cfg = getConfig_();
    requireConfig_(cfg, ['Public Events Webhook URL']);
    const msg = refreshPublicEvents_(cfg, true);
    log_('public events', '', '', 'ok', msg.split('\n')[0]);
    notify_(msg);
  } catch (e) {
    log_('public events', '', '', 'FAILED', e.message);
    notify_('Public events list failed:\n\n' + e.message);
  } finally {
    flushLog_();
  }
}

/** Created events from today (or still running) to N days ahead, soonest first: { shown (up to the max), total }. */
function publicEvents_(cfg) {
  const days = Math.max(1, Number(cfg['Public Events Days Ahead']) || 14);
  const max = Math.min(25, Math.max(1, Number(cfg['Public Events Max']) || 10));
  const sh = ss_().getSheetByName(TAB.EVENTS);
  ensureEventColumns_(sh);
  const map = headerMap_(sh);
  const today = startOfDay_(new Date());
  const last = addDays_(today, days);
  const found = [];
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().forEach(r => {
      const ev = {};
      Object.keys(map).forEach(h => { ev[h] = r[map[h] - 1]; });
      if (ev['Status'] !== 'Created' || !ev['Event Name'] || !(ev['Date'] instanceof Date)) return;
      const d = startOfDay_(ev['Date']);
      if (startOfDay_(endDate_(ev)) < today || d > last) return;
      found.push(ev);
    });
  }
  found.sort((a, b) => a['Date'] - b['Date'] || (timeParts_(a['Start Time']) || [0, 0])[0] - (timeParts_(b['Start Time']) || [0, 0])[0]);
  return { shown: found.slice(0, max), total: found.length, days: days };
}

function buildPublicPayload_(cfg) {
  const r = publicEvents_(cfg);
  const lines = r.shown.map(ev =>
    (isMultiDay_(ev) ? '**' + whenText_(ev, 'EEE d MMM') + '**' : '**' + fmt_(ev['Date'], 'EEE d MMM') + '**' + timeRange_(ev)) + '\n' + cleanName_(ev['Event Name']) +
    (ev['Venue'] ? ' · 📍 ' + ev['Venue'] : ''));
  let body = lines.length ? lines.join('\n\n') : 'No events in the next ' + (r.days === 14 ? 'two weeks' : r.days + ' days') + ' - check back soon!';
  if (r.total > r.shown.length) body += '\n\n…and ' + (r.total - r.shown.length) + ' more coming up';
  return {
    content: '',
    embeds: [{
      title: '📅 Upcoming events',
      description: body.slice(0, 4096),
      color: 5793266,
      footer: { text: 'Updates every day at 8am' },
      timestamp: new Date().toISOString(),
    }],
    allowed_mentions: { parse: [] },
  };
}

/** Edits the public events message (or posts it when createIfMissing). Returns a status line ('' if nothing to do). */
function refreshPublicEvents_(cfg, createIfMissing) {
  const hook = cfg['Public Events Webhook URL'];
  if (!hook) return '';
  const payload = buildPublicPayload_(cfg);
  const id = cfg['Public Events Message ID'];
  if (id) {
    const res = discordFetch_(hook + '/messages/' + encodeURIComponent(id),
      { method: 'patch', contentType: 'application/json', payload: JSON.stringify(payload) }, { retry5xx: true });
    const code = res.getResponseCode();
    if (code < 300) return 'The public events list was updated.';
    if (code !== 404) throw new Error('Discord returned ' + code + ': ' + res.getContentText().slice(0, 200));
    if (!createIfMissing) throw new Error('The public events message no longer exists. Run Events > Create / refresh public events list to post a new one.');
  } else if (!createIfMissing) {
    return '';
  }
  const res = discordFetch_(hook + '?wait=true', { method: 'post', contentType: 'application/json', payload: JSON.stringify(payload) });
  if (res.getResponseCode() >= 300) {
    throw new Error('Discord returned ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200) +
      '\n\nThe webhook must belong to a normal text channel (a forum channel needs a post title).');
  }
  setConfigValue_('Public Events Message ID', JSON.parse(res.getContentText()).id);
  return 'The public events list was posted. Pin it in the channel if you like.';
}

// ---------------------------------------------------------------- Discord events on the public server (bot token)

const DISCORD_API = 'https://discord.com/api/v10';
const BOT_TOKEN_PROP = 'DISCORD_BOT_TOKEN';   // Script Properties: never stored in the sheet

function botToken_() {
  return PropertiesService.getScriptProperties().getProperty(BOT_TOKEN_PROP) || '';
}

/** True when the public-server Discord events feature is set up (server ID in Config + saved bot token). */
function discordEventsOn_(cfg) {
  return !!(cfg['Discord Events Server ID'] && botToken_());
}

/** Menu: asks for the bot token and saves it in Script Properties (blank = remove), then checks it can see the server. */
function setDiscordBotToken() {
  const ui = SpreadsheetApp.getUi();
  startClock_();
  try {
    const r = ui.prompt('Discord bot token',
      'Paste the bot token of your Discord application (Developer Portal > your app > Bot > Reset Token).\n' +
      'It is kept in the script\'s private storage, not in this sheet.\n\nLeave blank and press OK to remove the saved token.',
      ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() !== ui.Button.OK) return;
    const token = String(r.getResponseText() || '').trim().replace(/^Bot\s+/i, '');
    const props = PropertiesService.getScriptProperties();
    if (!token) {
      props.deleteProperty(BOT_TOKEN_PROP);
      log_('discord events', '', 'bot token', 'ok', 'removed');
      ui.alert('The saved bot token was removed. Discord events are no longer created or updated.');
      return;
    }
    props.setProperty(BOT_TOKEN_PROP, token);
    log_('discord events', '', 'bot token', 'ok', 'saved');
    const guild = getConfig_()['Discord Events Server ID'];
    if (!guild) { ui.alert('Token saved.\n\nNow fill in Config > Discord Events Server ID.'); return; }
    const res = discordBot_('get', '/guilds/' + encodeURIComponent(guild));
    const code = res.getResponseCode();
    if (code < 300) {
      let name = '';
      try { name = JSON.parse(res.getContentText()).name || ''; } catch (e) { /* ignore */ }
      ui.alert('Token saved. The bot can see the server' + (name ? ' "' + name + '"' : '') + '.\n\nMake sure its role has Create Events and Manage Events, then use Events > Sync Discord events now.');
    } else {
      log_('discord events', '', 'bot token', 'FAILED', 'server check returned ' + code);
      ui.alert('Token saved, but checking the server failed:\n\n' + discordError_(res).message);
    }
  } catch (e) {
    log_('discord events', '', 'bot token', 'FAILED', e.message);
    ui.alert('Saving the token failed:\n\n' + e.message);
  } finally {
    flushLog_();
  }
}

/** A request to the Discord API as the bot. POSTs are not retried on server errors (a retry could create a duplicate). */
function discordBot_(method, path, body) {
  const token = botToken_();
  if (!token) throw new Error('No Discord bot token saved. Use Events > Set Discord bot token.');
  const req = { method: method, headers: { Authorization: 'Bot ' + token } };
  if (body !== undefined) { req.contentType = 'application/json'; req.payload = JSON.stringify(body); }
  return discordFetch_(DISCORD_API + path, req, { retry5xx: method !== 'post' });
}

/** Error with Discord's message plus a hint for the usual set-up mistakes. */
function discordError_(res) {
  const code = res.getResponseCode();
  const hint = code === 401 ? ' - the bot token is wrong or was reset (Events > Set Discord bot token).'
    : code === 403 ? ' - the bot is not in the public server, or its role lacks Create Events / Manage Events.'
    : code === 404 ? ' - not found (check Config > Discord Events Server ID).' : '';
  return new Error('Discord returned ' + code + ': ' + res.getContentText().slice(0, 200) + hint);
}

/**
 * What the public Discord event should look like: { payload, fp, start, end, desc } or { skip: reason }.
 * Public-safe fields only (name, time, venue, Public Description) - never links, officers or tasks.
 */
function discordEventPayload_(ev) {
  if (!ev['Event Name'] || !(ev['Date'] instanceof Date)) return { skip: 'no Event Name or Date' };
  const t = eventTimes_(ev);
  if (t.allDay && timeParts_(ev['Start Time'])) return { skip: 'no End Time (blank or TBD - a multi-day Discord event needs one) - fill it in to get a Discord event' };
  if (t.allDay) return { skip: 'no Start Time (blank or TBD - Discord events need one) - fill it in to get a Discord event' };
  let end = t.end;
  if (end <= t.start) end = new Date(end.getTime() + 86400000);   // same start and end time: Discord needs an end after the start
  const desc = String(ev['Public Description'] || '').trim().slice(0, 1000);
  const payload = {
    name: String(ev['Event Name']).trim().slice(0, 100),
    privacy_level: 2,                     // guild only
    entity_type: 3,                       // external: has a location instead of a channel
    entity_metadata: { location: (String(ev['Venue'] || '').trim() || 'TBA').slice(0, 100) },
    scheduled_start_time: t.start.toISOString(),
    scheduled_end_time: end.toISOString(),
  };
  const fp = JSON.stringify([payload.name, payload.entity_metadata.location, payload.scheduled_start_time, payload.scheduled_end_time, desc]);
  if (desc) payload.description = desc;
  return { payload: payload, fp: fp, start: t.start, end: end, desc: desc };
}

function discordEventLink_(cfg, id) {
  return 'https://discord.com/events/' + cfg['Discord Events Server ID'] + '/' + id;
}

/**
 * Brings one Events row's public Discord event in line with the row. Returns { kind, line } where kind is
 * created / updated / unchanged / deleted / skipped / none. Throws when Discord refuses.
 *   Cancelled with an event    -> deleted
 *   Created, within the window -> created (if it hasn't started yet)
 *   Created, has an event      -> edited when something changed (even if the date moved out of the window), until it has ended
 *   anything else              -> left alone (Discord ends external events by itself)
 */
function discordEventsDays_(cfg) { return Math.max(1, Number(cfg['Discord Events Days Ahead']) || 14); }

/** True when the date is between today and Config > Discord Events Days Ahead (the window in which public Discord events are made). */
function discordEventInWindow_(cfg, date) {
  if (!(date instanceof Date)) return false;
  const today = startOfDay_(new Date());
  const day = startOfDay_(date);
  return day >= today && day <= addDays_(today, discordEventsDays_(cfg));
}

function syncDiscordEventRow_(cfg, sheet, row, map, ev) {
  const base = '/guilds/' + encodeURIComponent(cfg['Discord Events Server ID']) + '/scheduled-events';
  let id = String(ev['Discord Event ID'] || '').trim();
  const remember = (newId, fp) => {
    setText_(sheet, row, map, 'Discord Event ID', newId);
    setText_(sheet, row, map, 'Applied Discord Event', fp);
    ev['Discord Event ID'] = newId; ev['Applied Discord Event'] = fp;
  };

  if (ev['Status'] === 'Cancelled') {
    if (!id) return { kind: 'none', line: '' };
    const res = discordBot_('delete', base + '/' + encodeURIComponent(id));
    if (res.getResponseCode() >= 300 && res.getResponseCode() !== 404) throw discordError_(res);
    remember('', '');
    return { kind: 'deleted', line: '✓ Discord event: deleted (event cancelled)' };
  }
  if (ev['Status'] !== 'Created' || !(ev['Date'] instanceof Date)) return { kind: 'none', line: '' };

  const now = new Date();
  const days = discordEventsDays_(cfg);
  const inWindow = discordEventInWindow_(cfg, ev['Date']);
  if (!id && !inWindow) return { kind: 'none', line: '' };

  const want = discordEventPayload_(ev);
  if (want.skip) return { kind: 'skipped', line: '⏭ Discord event: skipped - ' + want.skip };

  if (id) {
    if (want.end <= now) return { kind: 'none', line: '' };                         // already over
    if (String(ev['Applied Discord Event'] || '') === want.fp) return { kind: 'unchanged', line: '↷ Discord event: no changes' };
    const patch = Object.assign({}, want.payload, { description: want.desc || null });
    if (want.start <= now) delete patch.scheduled_start_time;                        // Discord can't move the start of a running event
    const res = discordBot_('patch', base + '/' + encodeURIComponent(id), patch);
    const code = res.getResponseCode();
    if (code < 300) {
      remember(id, want.fp);
      return { kind: 'updated', line: '✓ Discord event: updated - ' + discordEventLink_(cfg, id) };
    }
    if (code !== 404) throw discordError_(res);
    remember('', '');                                                                  // deleted in Discord by hand: make a new one
    id = '';
    if (!inWindow) return { kind: 'deleted', line: '⚠ Discord event: it had been deleted in Discord; a new one is made once the event is within ' + days + ' days' };
  }

  if (want.start <= now) return { kind: 'skipped', line: '⏭ Discord event: skipped - the event has already started' };
  const res = discordBot_('post', base, want.payload);
  if (res.getResponseCode() >= 300) throw discordError_(res);
  const newId = String(JSON.parse(res.getContentText()).id);
  remember(newId, want.fp);
  return { kind: 'created', line: '✓ Discord event: created - ' + discordEventLink_(cfg, newId) };
}

/** Syncs every Events row (daily job and menu). Returns { counts, lines }. Stops early when time runs out; the rest is done next run. */
function syncDiscordEvents_(cfg) {
  const sh = ss_().getSheetByName(TAB.EVENTS);
  ensureEventColumns_(sh);
  const map = headerMap_(sh);
  const counts = { created: 0, updated: 0, unchanged: 0, deleted: 0, skipped: 0, failed: 0, left: 0 };
  const lines = [];
  if (sh.getLastRow() < 2) return { counts: counts, lines: lines };
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
  rows.forEach((r, i) => {
    const ev = {};
    Object.keys(map).forEach(h => { ev[h] = r[map[h] - 1]; });
    if (!ev['Event Name'] && !ev['Discord Event ID']) return;
    if (ev['Status'] !== 'Created' && !(ev['Status'] === 'Cancelled' && ev['Discord Event ID'])) return;
    const name = String(ev['Event Name'] || '(unnamed)');
    if (tooLate_()) { counts.left++; return; }
    try {
      const out = syncDiscordEventRow_(cfg, sh, i + 2, map, ev);
      if (out.kind === 'none') return;
      counts[out.kind]++;
      if (out.kind === 'unchanged') return;
      lines.push(name + ': ' + out.line);
      log_('discord events', name, out.kind, out.kind === 'skipped' ? 'skipped' : 'ok', out.line);
    } catch (e) {
      counts.failed++;
      lines.push(name + ': ⚠ Discord event: FAILED - ' + e.message);
      log_('discord events', name, '', 'FAILED', e.message);
    }
  });
  const c = counts;
  log_('discord events', '', 'summary', c.failed || c.left ? 'ok with problems' : 'ok',
    c.created + ' created, ' + c.updated + ' updated, ' + c.deleted + ' deleted, ' + c.unchanged + ' unchanged, ' + c.skipped + ' skipped' +
    (c.failed ? ', ' + c.failed + ' failed' : '') + (c.left ? ', ' + c.left + ' left for the next run (out of time)' : ''));
  return { counts: counts, lines: lines };
}

/** Menu: syncs the public Discord events now and shows what happened. */
function syncDiscordEventsNow() {
  startClock_();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) { notify_('Another run is in progress. Try again in a moment.'); return; }
  try {
    const cfg = getConfig_();
    requireConfig_(cfg, ['Discord Events Server ID']);
    if (!botToken_()) throw new Error('No Discord bot token saved. Use Events > Set Discord bot token first.');
    const r = syncDiscordEvents_(cfg), c = r.counts;
    notify_('Discord events: ' + c.created + ' created, ' + c.updated + ' updated, ' + c.deleted + ' deleted, ' +
      c.unchanged + ' unchanged, ' + c.skipped + ' skipped' + (c.failed ? ', ' + c.failed + ' FAILED' : '') +
      (c.left ? '\n\n' + c.left + ' event(s) not reached (out of time) - run it again.' : '') +
      (r.lines.length ? '\n\n' + r.lines.slice(0, 30).join('\n') + (r.lines.length > 30 ? '\n…see the Log tab for the rest' : '') : ''));
  } catch (e) {
    log_('discord events', '', '', 'FAILED', e.message);
    notify_('Discord events sync failed:\n\n' + e.message);
  } finally {
    lock.releaseLock();
    flushLog_();
  }
}

// ---------------------------------------------------------------- shared "Tasks" forum post

const TASKS_POST_LIMIT = 20;

/** Menu: creates the "Tasks" forum post if it doesn't exist yet, otherwise refreshes its message now. */
function createOrRefreshTasksPost() {
  try {
    const cfg = getConfig_();
    requireConfig_(cfg, ['Discord Webhook URL']);
    const msg = refreshTasksPost_(cfg, true);
    log_('tasks post', '', '', 'ok', msg.split('\n')[0]);
    notify_(msg);
  } catch (e) {
    log_('tasks post', '', '', 'FAILED', e.message);
    notify_('Tasks post failed:\n\n' + e.message);
  } finally {
    flushLog_();
  }
}

/** The next outstanding tasks (any event that isn't Done/Cancelled/Archived), soonest first. */
function upcomingTasks_(cfg) {
  const ss = ss_();
  const events = ss.getSheetByName(TAB.EVENTS);
  ensureEventColumns_(events);
  const emap = headerMap_(events);
  const info = {};
  if (events.getLastRow() > 1) {
    events.getRange(2, 1, events.getLastRow() - 1, events.getLastColumn()).getValues().forEach(r => {
      const id = r[emap['Event ID'] - 1];
      if (id) info[id] = { thread: r[emap['Thread ID'] - 1], skip: ['Archived', 'Done', 'Cancelled'].indexOf(r[emap['Status'] - 1]) >= 0 };
    });
  }
  const tasks = ss.getSheetByName(TAB.TASKS);
  if (!tasks) return [];
  ensureColumns_(tasks, TASK_HEADERS);
  ensureTaskIds_(tasks);
  const tmap = headerMap_(tasks);
  const last = lastDataRow_(tasks, tmap['Event ID']);
  if (last < 2) return [];
  const tabLink = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/edit#gid=' + tasks.getSheetId();
  const base = webAppBase_(cfg);
  const out = [];
  out.undated = 0;   // unticked tasks with no usable due date: can't be listed, but still count as outstanding
  tasks.getRange(2, 1, last - 1, tasks.getLastColumn()).getValues().forEach((r, i) => {
    const id = r[tmap['Event ID'] - 1], due = r[tmap['Due Date'] - 1];
    if (!id || !info[id] || info[id].skip || r[tmap['Done'] - 1] === true) return;
    if (!(due instanceof Date)) { out.undated++; return; }
    const taskId = r[tmap['Task ID'] - 1];
    out.push({
      task: r[tmap['Task'] - 1], event: r[tmap['Event Name'] - 1], owner: r[tmap['Owner'] - 1], due: due,
      users: idsFrom_(r[tmap['Discord Users'] - 1]), roles: idsFrom_(r[tmap['Discord Roles'] - 1]),
      thread: info[id].thread,
      done: base ? base + (base.indexOf('?') >= 0 ? '&' : '?') + 't=' + taskId
                 : tabLink + '&range=' + colLetter_(tmap['Done']) + (i + 2),
    });
  });
  out.sort((a, b) => a.due - b.due);
  return out;
}

/** Embed holding the next 20 tasks; mentions inside embeds show names but never notify anyone. */
function buildTasksPayload_(cfg) {
  const all = upcomingTasks_(cfg);
  const today = startOfDay_(new Date());
  const FOOT = '\n\n-# Updates every day at 8am';
  const render = t => {
    const days = Math.round((startOfDay_(t.due) - today) / 86400000);
    const when = days < 0 ? '🔴 **OVERDUE ' + (-days) + 'd**' : days === 0 ? '🟠 **today**' : 'in ' + days + 'd';
    const ev = (cfg['Discord Server ID'] && t.thread)
      ? '[' + t.event + '](https://discord.com/channels/' + cfg['Discord Server ID'] + '/' + t.thread + ')' : t.event;
    const who = [t.owner ? String(t.owner) : ''].concat(t.users.map(u => '<@' + u + '>'), t.roles.map(r => '<@&' + r + '>')).filter(Boolean).join(' ');
    return '**' + t.task + '** — ' + ev + '\n' + fmt_(t.due, 'EEE d MMM') + ' (' + when + ')' + (who ? ' · ' + who : '') + ' · [Mark done](' + t.done + ')';
  };
  const total = all.length + (all.undated || 0);   // every unticked task on events that are still running
  let shown = all.slice(0, TASKS_POST_LIMIT);
  let body;
  for (;;) {
    const more = total - shown.length;               // everything outstanding that isn't listed above
    body = shown.length ? shown.map(render).join('\n\n') : (more > 0 ? '' : 'Nothing outstanding. 🎉');
    if (more > 0) body += (body ? '\n\n' : '') + '…and ' + more + ' more not shown';
    if (body.length + FOOT.length <= 4000 || shown.length <= 1) break;
    shown = shown.slice(0, shown.length - 1);   // stay inside Discord's embed size limit
  }
  return {
    content: '',
    embeds: [{ title: '📋 Upcoming tasks', description: (body + FOOT).slice(0, 4096), color: 5793266 }],
    allowed_mentions: { parse: [] },
  };
}

/** Edits the Tasks post's message (or creates the post when createIfMissing). Returns a status line. */
function refreshTasksPost_(cfg, createIfMissing) {
  const payload = buildTasksPayload_(cfg);
  const id = cfg['Tasks Thread ID'];
  if (id) {
    const res = discordFetch_(cfg['Discord Webhook URL'] + '/messages/' + encodeURIComponent(id) + '?thread_id=' + encodeURIComponent(id),
      { method: 'patch', contentType: 'application/json', payload: JSON.stringify(payload) }, { retry5xx: true });
    const code = res.getResponseCode();
    if (code < 300) return 'The Tasks post was updated.';
    if (code !== 404) throw new Error('Discord returned ' + code + ': ' + res.getContentText().slice(0, 200));
    if (!createIfMissing) throw new Error('The Tasks post no longer exists. Run Events > Create / refresh Tasks post in Discord to make a new one.');
  } else if (!createIfMissing) {
    return '';
  }
  const body = Object.assign({ thread_name: 'Tasks' }, payload);
  const res = discordFetch_(cfg['Discord Webhook URL'] + '?wait=true',
    { method: 'post', contentType: 'application/json', payload: JSON.stringify(body) });
  if (res.getResponseCode() >= 300) {
    throw new Error('Discord returned ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200) +
      '\n\nIf your forum requires a tag on every post, create the "Tasks" post by hand, tag it, and paste its ID into Config > Tasks Thread ID.');
  }
  const threadId = JSON.parse(res.getContentText()).channel_id;
  setConfigValue_('Tasks Thread ID', threadId);
  return 'The "Tasks" post was created in your forum channel.' + (cfg['Discord Server ID'] ? '\nhttps://discord.com/channels/' + cfg['Discord Server ID'] + '/' + threadId : '');
}

/** Writes a value into the Config tab (as plain text), adding the row if it is missing. */
function setConfigValue_(key, value) {
  const sh = ss_().getSheetByName(TAB.CONFIG);
  const keys = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues().map(r => String(r[0]).trim());
  let at = keys.indexOf(key) + 1;
  if (!at) { sh.appendRow([key, '', '']); at = sh.getLastRow(); }
  const cell = sh.getRange(at, 2);
  cell.setNumberFormat('@');
  cell.setValue(String(value));
}

// ---------------------------------------------------------------- "Mark done" web app

/** Page opened from a Discord reminder link: shows the task and a single button. */
function doGet(e) {
  const id = e && e.parameter && e.parameter.t;
  const found = id ? findTask_(String(id)) : null;
  let body;
  if (!found) {
    body = '<h2>Link not valid</h2><p>This task could not be found. It may have been deleted.</p>';
  } else {
    const m = found.tmap, v = found.vals;
    const done = v[m['Done'] - 1] === true;
    const by = m['Done By'] ? String(v[m['Done By'] - 1] || '') : '';
    const email = signedInEmail_();
    const prefill = email ? nameFromEmail_(email) : '';
    const due = v[m['Due Date'] - 1] instanceof Date ? fmt_(v[m['Due Date'] - 1], 'EEE d MMM yyyy') : '';
    const info = '<p><b>' + esc_(v[m['Task'] - 1]) + '</b><br>' + esc_(v[m['Event Name'] - 1]) + (due ? ' &middot; due ' + due : '') + '</p>';
    body = done
      ? '<h2>Already done ✓</h2>' + info + (by ? '<p>Marked done by ' + esc_(by) + '.</p>' : '')
      : '<h2>Mark this task as done?</h2>' + info +
        '<p><label>Your name<br><input id="n" maxlength="40" placeholder="e.g. Alex" value="' + esc_(prefill) + '"></label>' +
        (email ? '<br><small>Signed in as ' + esc_(email) + '</small>' : '') + '</p>' +
        '<button id="b" onclick="go()">✅ Mark done</button><p id="m"></p>' +
        '<script>' +
        'var n=document.getElementById("n"),b=document.getElementById("b"),m=document.getElementById("m");' +
        'try{if(!n.value){n.value=localStorage.getItem("rs_name")||"";}}catch(e){}' +
        'function go(){var name=n.value.trim();if(!name){m.textContent="Please enter your name.";return;}' +
        'try{localStorage.setItem("rs_name",name);}catch(e){}' +
        'b.disabled=true;m.textContent="";' +
        'google.script.run.withSuccessHandler(function(r){m.textContent=r;b.style.display="none";n.disabled=true;})' +
        '.withFailureHandler(function(e){m.textContent="Something went wrong: "+e.message;b.disabled=false;})' +
        '.markTaskDone(' + JSON.stringify(String(id)) + ',name);}' +
        '</script>';
  }
  return HtmlService.createHtmlOutput(
    '<!DOCTYPE html><html><head><base target="_top"><style>' +
    'body{font-family:Arial,sans-serif;max-width:420px;margin:48px auto;padding:0 16px;color:#222}' +
    'input{font-size:16px;padding:8px;width:100%;box-sizing:border-box;margin-top:4px}' +
    'button{font-size:16px;padding:12px 20px;border:0;border-radius:6px;background:#1a73e8;color:#fff;cursor:pointer}' +
    'button:disabled{opacity:.5}</style></head><body>' + body + '</body></html>'
  ).setTitle('Mark task done').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Called by the page above (must stay public so google.script.run can reach it). */
function markTaskDone(taskId, who) {
  // keep names plain: no line breaks, no Discord/markdown formatting, no @mentions, max 40 characters
  const email = signedInEmail_(); // only available for accounts in the same Google Workspace domain as the owner
  let name = String(who || '').replace(/[\r\n]+/g, ' ').replace(/[*_`~|>@\\<\[\]]/g, '').trim().slice(0, 40);
  if (!name && email) name = nameFromEmail_(email);
  if (!name) throw new Error('Please enter your name.');

  startClock_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    let found = findTask_(String(taskId));
    if (!found) throw new Error('Task not found.');
    ensureColumns_(found.sh, TASK_HEADERS);
    found = findTask_(String(taskId));
    const m = found.tmap, v = found.vals;
    if (v[m['Done'] - 1] === true) {
      const prev = m['Done By'] ? String(v[m['Done By'] - 1] || '') : '';
      return 'Already marked done' + (prev ? ' by ' + prev : '') + ' ✓';
    }
    found.sh.getRange(found.row, m['Done']).setValue(true);
    found.sh.getRange(found.row, m['Done By']).setValue(name);
    if (email) found.sh.getRange(found.row, m['Done By Email']).setValue(email);
    found.sh.getRange(found.row, m['Done At']).setNumberFormat('ddd d mmm h:mm AM/PM').setValue(new Date());

    try {
      const cfg = getConfig_();
      const info = eventDiscordInfo_(v[m['Event ID'] - 1]);
      if (cfg['Discord Webhook URL'] && info.thread) {
        postEventMessage_(cfg, info.thread, info.officers, ':white_check_mark: **' + v[m['Task'] - 1] + '** marked done by **' + name + '**.');
      }
    } catch (err) { Logger.log('Discord confirm failed: ' + err); }
    try {                                         // Open Tasks column and the forum post's timeline show the tick at once
      const found2 = eventRowById_(v[m['Event ID'] - 1]);
      if (found2) {
        const out = refreshEventStatus_(getConfig_(), found2.sheet, found2.row, found2.map, found2.ev);
        if (out.kind === 'failed' || out.kind === 'skipped') log_('task status', v[m['Event Name'] - 1], out.kind, out.kind === 'failed' ? 'FAILED' : 'skipped', out.line);
      }
    } catch (err) { Logger.log('Task status refresh failed: ' + err); }
    try { syncDoneTasks_(getConfig_(), v[m['Event ID'] - 1]); }   // takes the task off the calendar, if that is switched on
    catch (err) { log_('task calendar', v[m['Event Name'] - 1], v[m['Task'] - 1], 'FAILED', err.message); }
    log_('mark done', v[m['Event Name'] - 1], v[m['Task'] - 1], 'ok', 'by ' + name);
    return 'Marked done ✓ - thanks, ' + name + '!';
  } finally {
    lock.releaseLock();
    flushLog_();
  }
}

function findTask_(taskId) {
  const sh = ss_().getSheetByName(TAB.TASKS);
  if (!sh) return null;
  const tmap = headerMap_(sh);
  if (!tmap['Task ID']) return null;
  const ids = sh.getRange(1, tmap['Task ID'], sh.getMaxRows(), 1).getValues();
  for (let i = 1; i < ids.length; i++) {
    if (ids[i][0] === taskId) {
      const vals = sh.getRange(i + 1, 1, 1, sh.getLastColumn()).getValues()[0];
      return { sh: sh, tmap: tmap, row: i + 1, vals: vals };
    }
  }
  return null;
}

function esc_(x) {
  return String(x).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

// ---------------------------------------------------------------- timeline

function buildTimeline_(ev) {
  const sh = ss_().getSheetByName(TAB.TEMPLATE);
  if (!sh || sh.getLastRow() < 2) return [];
  const map = ensureColumns_(sh, TEMPLATE_HEADERS);
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
  const cell = (r, h) => (r[map[h] - 1] === undefined || r[map[h] - 1] === null) ? '' : r[map[h] - 1];
  return rows
    .filter(r => cell(r, 'Task') !== '' && cell(r, 'Offset Days') !== '')
    .map(r => {
      const offset = Number(cell(r, 'Offset Days'));
      return {
        task: cell(r, 'Task'), owner: cell(r, 'Owner'), offset: offset, due: taskDue_(ev, offset),
        users: idsFrom_(cell(r, 'Discord Users')).join(', '), roles: idsFrom_(cell(r, 'Discord Roles')).join(', '),
        calTitle: normaliseTitleColour_(cell(r, 'Calendar Title'), cell(r, 'Colour'))[0],
        colour: normaliseTitleColour_(cell(r, 'Calendar Title'), cell(r, 'Colour'))[1],
      };
    })
    .sort((a, b) => a.due - b.due);
}

function writeTasks_(eventId, eventName, timeline) {
  if (!timeline.length) return;
  const sh = ss_().getSheetByName(TAB.TASKS);
  const tmap = ensureColumns_(sh, TASK_HEADERS);
  const ids = sh.getRange(1, tmap['Event ID'], sh.getMaxRows(), 1).getValues().map(r => r[0]);
  if (ids.indexOf(eventId) >= 0) return; // idempotent: already written by a previous run
  appendTaskRows_(eventId, eventName, timeline);
}

/** Adds task rows for the event after the last row that really has an Event ID, building each row by header name. */
function appendTaskRows_(eventId, eventName, timeline) {
  if (!timeline.length) return;
  const sh = ss_().getSheetByName(TAB.TASKS);
  const tmap = ensureColumns_(sh, TASK_HEADERS);

  // sh.getLastRow() is wrong here: the pre-filled checkboxes in the Done column make Sheets think the sheet is full down to row 1001.
  const start = lastDataRow_(sh, tmap['Event ID']) + 1;
  const width = sh.getLastColumn();
  const values = timeline.map(t => {
    const row = new Array(width).fill('');
    const put = (h, v) => { row[tmap[h] - 1] = v; };
    const fixed = normaliseTitleColour_(t.calTitle, t.colour);
    put('Event ID', eventId);
    put('Event Name', eventName);
    put('Task', t.task);
    put('Owner', t.owner);
    put('Due Date', t.due);
    put('Offset Days', t.offset);
    put('Done', false);
    put('Task ID', newTaskId_());
    put('Calendar Title', fixed[0]);
    put('Colour', fixed[1]);
    put('Discord Users', t.users || '');
    put('Discord Roles', t.roles || '');
    return row;
  });
  const needed = start + values.length - 1;
  if (needed > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), needed - sh.getMaxRows());

  ['Discord Users', 'Discord Roles'].forEach(h => sh.getRange(start, tmap[h], values.length, 1).setNumberFormat('@'));
  sh.getRange(start, 1, values.length, width).setValues(values);
  sh.getRange(start, tmap['Done'], values.length, 1).insertCheckboxes();
  sh.getRange(start, tmap['Due Date'], values.length, 1).setNumberFormat('ddd d mmm yyyy');
}

const TIMELINE_TAB = 'Timeline';

/**
 * Writes the timeline into its own "Timeline" tab of the Event Details doc (creating the tab if needed,
 * and rebuilding its contents if it already exists, e.g. after an update).
 * Needs the Docs advanced service (see appsscript.json) because Apps Script's DocumentApp can't create tabs.
 */
function writeTimelineTab_(docId, timeline) {
  const tabId = ensureTimelineTab_(docId);
  const doc = DocumentApp.openById(docId);
  const body = doc.getTab(tabId).asDocumentTab().getBody();
  body.clear();

  const heading = body.getParagraphs()[0];
  heading.setText('Timeline');
  heading.setHeading(DocumentApp.ParagraphHeading.HEADING1);
  body.appendParagraph('Due dates are calculated from the event date. Tick tasks off on the Tasks tab of the Club Event Manager sheet.');

  const cells = [['Task', 'Owner', 'Due']].concat(
    timeline.map(t => [String(t.task), String(t.owner || ''), fmt_(t.due, 'EEE d MMM yyyy')])
  );
  styleTable_(body.appendTable(cells));
  doc.saveAndClose();
}

function ensureTimelineTab_(docId) {
  const doc = DocumentApp.openById(docId);
  const existing = doc.getTabs().filter(t => t.getTitle() === TIMELINE_TAB);
  doc.saveAndClose();
  if (existing.length) return existing[0].getId();

  const res = Docs.Documents.batchUpdate(
    { requests: [{ addDocumentTab: { tabProperties: { title: TIMELINE_TAB } } }] },
    docId
  );
  return res.replies[0].addDocumentTab.tabProperties.tabId;
}

function styleTable_(table) {
  table.getRow(0).editAsText().setBold(true);
}

// ---------------------------------------------------------------- clash check

/** Returns human-readable clash descriptions for every day of the event. */
function findClashes_(cfg, ev, currentRow, ownCalendarEventId) {
  const date = ev['Date'], lastDate = endDate_(ev), multi = isMultiDay_(ev);
  const out = [];
  const from = dayKey_(date), to = dayKey_(lastDate);
  const onDay = d => multi ? ' (' + fmt_(d, 'EEE d MMM') + ')' : '';   // which day of a multi-day event clashes
  const taskCalIds = taskCalendarEventIds_(); // our own task entries are not clashes

  String(cfg['Clash Calendar IDs'] || '').split(',').map(s => s.trim()).filter(Boolean).forEach(id => {
    let cal = null;
    try { cal = CalendarApp.getCalendarById(id); } catch (e) { /* handled below */ }
    if (!cal) { out.push('(Could not read calendar ' + id + ' - are you subscribed to it?)'); return; }
    (multi ? cal.getEvents(startOfDay_(date), addDays_(lastDate, 1)) : cal.getEventsForDay(date)).forEach(e => {
      if (ownCalendarEventId && e.getId() === ownCalendarEventId) return;
      if (taskCalIds[e.getId()]) return;
      out.push('Calendar "' + cal.getName() + '": ' + e.getTitle() + onDay(e.getStartTime()));
    });
  });

  const ss = ss_();
  const ext = ss.getSheetByName(TAB.EXTERNAL);
  if (ext && ext.getLastRow() > 1) {
    ext.getRange(2, 1, ext.getLastRow() - 1, 3).getValues().forEach(r => {
      if (r[0] instanceof Date && dayKey_(r[0]) >= from && dayKey_(r[0]) <= to) {
        out.push('Known external event: ' + r[1] + (r[2] ? ' (' + r[2] + ')' : '') + onDay(r[0]));
      }
    });
  }

  const events = ss.getSheetByName(TAB.EVENTS);
  const map = headerMap_(events);
  if (events.getLastRow() > 1) {
    events.getRange(2, 1, events.getLastRow() - 1, events.getLastColumn()).getValues().forEach((r, i) => {
      if (i + 2 === currentRow) return;
      const d = r[map['Date'] - 1];
      const status = r[map['Status'] - 1];
      if (!(d instanceof Date) || status === 'Cancelled') return;
      const other = { 'Date': d, 'End Date': map['End Date'] ? r[map['End Date'] - 1] : '' };
      if (dayKey_(d) <= to && dayKey_(endDate_(other)) >= from) {
        out.push('Another event in this sheet: ' + r[map['Event Name'] - 1] + (multi || isMultiDay_(other) ? ' (' + whenText_(other, 'EEE d MMM') + ')' : ''));
      }
    });
  }
  return out;
}

// ---------------------------------------------------------------- calendar

/**
 * When the event runs: { allDay: true, date, lastDate } or { allDay: false, start, end }. Start Time is on the first day, End
 * Time on the last. A single-day event with no End Time gets 2 hours, and one that ends "before" it starts finishes after
 * midnight. A multi-day event needs both times; otherwise it is all-day across its days.
 */
function eventTimes_(ev) {
  const d = ev['Date'], last = endDate_(ev), multi = isMultiDay_(ev);
  const st = timeParts_(ev['Start Time']), en = timeParts_(ev['End Time']);
  if (!st || (multi && !en)) return { allDay: true, date: d, lastDate: last };
  const at = (date, time, plusDays) =>
    new Date(Number(fmt_(date, 'yyyy')), Number(fmt_(date, 'M')) - 1, Number(fmt_(date, 'd')) + (plusDays || 0), time[0], time[1]);
  const start = at(d, st);
  let end = en ? at(last, en) : new Date(start.getTime() + 2 * 3600000);
  if (end < start) end = at(last, en, 1);
  return { allDay: false, start: start, end: end };
}

function createCalendarEvent_(cfg, ev, name) {
  const cal = CalendarApp.getCalendarById(cfg['Club Calendar ID']);
  if (!cal) throw new Error('Cannot open the Club Calendar - check the ID in Config.');
  const t = eventTimes_(ev);
  const opts = { location: ev['Venue'] || '' };
  // the end of an all-day range is exclusive: the day after the last day
  const e = retry_(() => t.allDay
    ? (isMultiDay_(ev) ? cal.createAllDayEvent(name, startOfDay_(t.date), addDays_(t.lastDate, 1), opts) : cal.createAllDayEvent(name, t.date, opts))
    : cal.createEvent(name, t.start, t.end, opts), 'calendar event', true);
  return e.getId();
}

/** Updates the calendar entry and re-reads it to confirm. Returns a short status line. */
function updateCalendarEvent_(cfg, ev) {
  const cal = CalendarApp.getCalendarById(cfg['Club Calendar ID']);
  const e = cal && cal.getEventById(ev['Calendar Event ID']);
  if (!e) return '⚠ Calendar: entry not found (deleted by hand?) - nothing updated';
  const t = eventTimes_(ev);
  retry_(() => {
    e.setTitle(cleanName_(ev['Event Name']));
    if (t.allDay) e.setAllDayDates(startOfDay_(t.date), addDays_(t.lastDate, 1)); else e.setTime(t.start, t.end);
    e.setLocation(String(ev['Venue'] || ''));
  }, 'calendar update');

  const check = cal.getEventById(ev['Calendar Event ID']);
  const venueOk = check.getLocation() === String(ev['Venue'] || '');
  const timeOk = t.allDay
    ? check.isAllDayEvent() && dayKey_(check.getAllDayStartDate()) === dayKey_(t.date) &&
      dayKey_(check.getAllDayEndDate()) === dayKey_(addDays_(t.lastDate, 1))
    : Math.abs(check.getStartTime() - t.start) < 60000 && Math.abs(check.getEndTime() - t.end) < 60000;
  return (timeOk && venueOk ? '✓' : '⚠') + ' Calendar: ' +
    (t.allDay ? 'all-day ' + whenText_({ 'Date': t.date, 'End Date': t.lastDate }, 'EEE d MMM')
      : fmt_(t.start, 'EEE d MMM, h:mm a') + ' - ' + fmt_(t.end, isMultiDay_(ev) ? 'EEE d MMM, h:mm a' : 'h:mm a')) +
    (ev['Venue'] ? ', ' + ev['Venue'] : '') + (timeOk && venueOk ? '' : ' (could not confirm the change - check the calendar)');
}

// ---------------------------------------------------------------- discord

function linksFromEvent_(ev) {
  return {
    folder: ev['Folder'] || '', details: ev['Event Details'] || '', slides: ev['Slides'] || '',
    form: ev['Feedback Form'] || '', catering: ev['Catering Order'] || '',
  };
}

/** The event's tasks from the Tasks tab (with Task ID and Done), soonest first - what the forum post's timeline shows. */
function eventTimeline_(eventId) {
  return tasksByEvent_()[eventId] || [];
}

/** Every task on the Tasks tab, grouped by Event ID, each group soonest first (one read of the tab). */
function tasksByEvent_() {
  const out = {};
  const sh = ss_().getSheetByName(TAB.TASKS);
  if (!sh) return out;
  const tmap = headerMap_(sh);
  if (!tmap['Event ID']) return out;
  const last = lastDataRow_(sh, tmap['Event ID']);
  if (last < 2) return out;
  sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues().forEach(r => {
    const id = r[tmap['Event ID'] - 1];
    if (!id) return;
    (out[id] = out[id] || []).push({
      task: r[tmap['Task'] - 1], owner: r[tmap['Owner'] - 1], due: r[tmap['Due Date'] - 1],
      offset: Number(r[tmap['Offset Days'] - 1]), taskId: tmap['Task ID'] ? r[tmap['Task ID'] - 1] : '', done: r[tmap['Done'] - 1] === true,
    });
  });
  Object.keys(out).forEach(id => out[id].sort((a, b) => a.due - b.due));
  return out;
}

/** { total, done, open, overdue, lastDue } for a timeline. Overdue = not done and due before today (due today is still open). */
function taskCounts_(timeline, today) {
  today = today || startOfDay_(new Date());
  const c = { total: timeline.length, done: 0, open: 0, overdue: 0, lastDue: null };
  timeline.forEach(t => {
    const due = t.due instanceof Date ? t.due : null;
    if (t.done) c.done++;
    else { c.open++; if (due && due < today) c.overdue++; }
    if (due && (!c.lastDue || due > c.lastDue)) c.lastDue = due;
  });
  return c;
}

/** Text for the Events tab "Open Tasks" column: "4 open, 1 overdue" / "4 open" / "All done ✓" / '' (no tasks). */
function openTasksText_(c) {
  if (!c.total) return '';
  if (!c.open) return 'All done ✓';
  return c.open + ' open' + (c.overdue ? ', ' + c.overdue + ' overdue' : '');
}

const OPEN_TASKS_COLOURS = { overdue: '#f4cccc', done: '#d9ead3' };

/** Writes the Open Tasks cell (light red when anything is overdue, light green when all done), only when it changed. */
function writeOpenTasks_(sheet, row, map, c) {
  if (!map['Open Tasks']) return;
  const text = openTasksText_(c);
  const cell = sheet.getRange(row, map['Open Tasks']);
  if (String(cell.getValue()) === text) return;
  cell.setValue(text).setBackground(c.overdue ? OPEN_TASKS_COLOURS.overdue : c.total && !c.open ? OPEN_TASKS_COLOURS.done : null);
}

/** Short fingerprint of the forum post's first message, kept in the hidden "Applied Post" column. */
function postFingerprint_(content) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, content, Utilities.Charset.UTF_8));
}

/** The forum post's first message as it should be now. */
function postContent_(cfg, ev, name, links, timeline) {
  return buildDiscordContent_(ev, name, links, timeline, postPingRoles_(cfg), webAppBase_(cfg));
}

/**
 * Brings one event up to date: its Open Tasks cell, and the timeline in the first message of its forum post (edited only
 * when the content differs from the "Applied Post" fingerprint). Never throws. Returns { kind, line } where kind is
 * none / updated / unchanged / skipped (thread archived) / failed.
 */
function refreshEventStatus_(cfg, sheet, row, map, ev, timeline) {
  try {
    timeline = timeline || eventTimeline_(ev['Event ID']);
    const c = taskCounts_(timeline);
    writeOpenTasks_(sheet, row, map, c);
    if (!cfg['Discord Webhook URL'] || !ev['Thread ID']) return { kind: 'none', line: '' };
    const name = cleanName_(ev['Event Name']);
    const content = postContent_(cfg, ev, name, linksFromEvent_(ev), timeline);
    const fp = postFingerprint_(content);
    if (String(ev['Applied Post'] || '') === fp) return { kind: 'unchanged', line: '↷ Discord post: already up to date' };
    try { editDiscordPost_(cfg, ev, name, timeline, content); }
    catch (e) {
      // Discord refuses edits in an archived thread; the next run tries again (the fingerprint is not stored)
      if (e.discordCode === 50083) return { kind: 'skipped', line: '↷ Discord post: thread is archived, not edited' };
      throw e;
    }
    setText_(sheet, row, map, 'Applied Post', fp);
    ev['Applied Post'] = fp;
    return { kind: 'updated', line: '✓ Discord post: timeline updated (' + c.done + '/' + c.total + ' done)' };
  } catch (e) {
    return { kind: 'failed', line: '⚠ Task status: ' + e.message };
  }
}

/**
 * Refreshes Open Tasks and the forum post timeline of every Created event that still matters: until all its tasks are done
 * and the last one was due 7+ days ago. Stops starting new events when the time budget runs out.
 */
function refreshTaskStatus_(cfg) {
  const counts = { updated: 0, unchanged: 0, skipped: 0, failed: 0, left: 0 };
  const lines = [];
  const sh = ss_().getSheetByName(TAB.EVENTS);
  if (!sh) return { counts: counts, lines: lines };
  ensureEventColumns_(sh);
  const map = headerMap_(sh);
  const last = lastDataRow_(sh, map['Event ID']);
  if (last < 2) return { counts: counts, lines: lines };
  const tasks = tasksByEvent_();
  const today = startOfDay_(new Date());
  const cutoff = addDays_(today, -7);
  sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues().forEach((r, i) => {
    const ev = {};
    Object.keys(map).forEach(h => { ev[h] = r[map[h] - 1]; });
    if (ev['Status'] !== 'Created' || !ev['Event ID']) return;
    const timeline = tasks[ev['Event ID']] || [];
    const c = taskCounts_(timeline, today);
    if (c.total && !c.open && c.lastDue && c.lastDue <= cutoff) return;   // finished long ago: leave the old thread alone
    if (tooLate_()) { counts.left++; return; }
    const out = refreshEventStatus_(cfg, sh, i + 2, map, ev, timeline);
    if (out.kind === 'none') return;
    counts[out.kind]++;
    if (out.kind === 'unchanged') return;
    const name = String(ev['Event Name'] || '(unnamed)');
    lines.push(name + ': ' + out.line);
    log_('task status', name, out.kind, out.kind === 'failed' ? 'FAILED' : out.kind === 'skipped' ? 'skipped' : 'ok', out.line);
  });
  const c = counts;
  log_('task status', '', 'summary', c.failed || c.left ? 'ok with problems' : 'ok',
    c.updated + ' post(s) updated, ' + c.unchanged + ' unchanged, ' + c.skipped + ' skipped (archived)' +
    (c.failed ? ', ' + c.failed + ' failed' : '') + (c.left ? ', ' + c.left + ' left for the next run (out of time)' : ''));
  return { counts: counts, lines: lines };
}

/** Menu: refreshes Open Tasks and the forum post timelines now and shows what happened. */
function refreshTaskStatusNow() {
  startClock_();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) { notify_('Another run is in progress. Try again in a moment.'); return; }
  try {
    const cfg = getConfig_();
    const r = refreshTaskStatus_(cfg), c = r.counts;
    let calNote = '';
    try {
      const d = syncDoneTasks_(cfg);
      if (d) {
        calNote = '\n\nTask calendar: ' + d.removed + ' done task(s) removed, ' + d.restored + ' put back' +
          (d.left ? '. Out of time - run it again to finish.' : '') + (d.problems.length ? '\n⚠ ' + d.problems.slice(0, 10).join('\n⚠ ') : '');
      }
    } catch (e) {
      log_('task calendar', '', '', 'FAILED', e.message);
      calNote = '\n\n⚠ Task calendar: ' + e.message;
    }
    notify_('Task status: ' + c.updated + ' post(s) updated, ' + c.unchanged + ' already up to date, ' + c.skipped + ' skipped (archived thread)' +
      (c.failed ? ', ' + c.failed + ' FAILED' : '') + '. Open Tasks column refreshed.' +
      (c.left ? '\n\n' + c.left + ' event(s) not reached (out of time) - run it again.' : '') +
      calNote +
      (r.lines.length ? '\n\n' + r.lines.slice(0, 30).join('\n') + (r.lines.length > 30 ? '\n…see the Log tab for the rest' : '') : ''));
  } catch (e) {
    log_('task status', '', '', 'FAILED', e.message);
    notify_('Task status refresh failed:\n\n' + e.message);
  } finally {
    lock.releaseLock();
    flushLog_();
  }
}

/** { sheet, row, map, ev } for the Events row with this Event ID, or null. */
function eventRowById_(eventId) {
  const sh = ss_().getSheetByName(TAB.EVENTS);
  if (!sh || !eventId) return null;
  const map = headerMap_(sh);
  const last = lastDataRow_(sh, map['Event ID']);
  if (last < 2) return null;
  const rows = sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (rows[i][map['Event ID'] - 1] !== eventId) continue;
    const ev = {};
    Object.keys(map).forEach(h => { ev[h] = rows[i][map[h] - 1]; });
    return { sheet: sh, row: i + 2, map: map, ev: ev };
  }
  return null;
}

/**
 * Random 12-character Task ID, short so more Mark done links fit in a Discord message. Starts with a letter because Sheets
 * would turn an ID like 123456789012 or 12345678e012 into a number. (Older tasks keep their 36-character IDs.)
 */
function newTaskId_() {
  return 't' + Utilities.getUuid().replace(/-/g, '').slice(0, 11);
}

/** A Drive link without the "usp=..." tracking parameter Google adds; other parameters (e.g. resourcekey) are kept. */
function shortDriveUrl_(url) {
  return String(url).replace(/([?&])usp=[^&#]*(&?)/, (m, start, more) => more ? start : '');
}

/** Mark done link for a task ('' without a web app URL or Task ID). */
function markDoneUrl_(base, taskId) {
  return base && taskId ? base + (base.indexOf('?') >= 0 ? '&' : '?') + 't=' + taskId : '';
}

/**
 * First message of the forum post. The timeline heading shows progress ("3/7 done"); each task is ✅ done (struck through),
 * ⚠️ overdue or ◽ open, and open tasks get a Mark done link when Config > Web App URL is set (base). Discord allows
 * 2000 characters: when the links don't all fit, the tasks due soonest get them and the rest go without.
 */
function buildDiscordContent_(ev, name, links, timeline, roles, base) {
  const lines = [
    '**' + name + '**',
    ':calendar: ' + whenText_(ev, 'EEEE d MMMM yyyy') + (ev['Venue'] ? '  |  :round_pushpin: ' + ev['Venue'] : ''),
    '',
  ];
  // only files that exist (each template is optional)
  [[':file_folder:', 'Event folder', links.folder], [':page_facing_up:', 'Event Details', links.details],
   [':bar_chart:', 'Slides', links.slides], [':clipboard:', 'Feedback form', links.form],
   [':fork_and_knife:', 'Catering order', links.catering]]
    .forEach(l => { if (l[2]) lines.push(l[0] + ' [' + l[1] + '](<' + shortDriveUrl_(l[2]) + '>)'); });
  const officers = officerIds_(ev);
  if (officers.length) lines.push('', ':busts_in_silhouette: **Officers:** ' + officers.map(u => '<@' + u + '>').join(' '));
  if (roles && roles.length) lines.push('', ':loudspeaker: ' + roles.map(r => '<@&' + r + '>').join(' '));
  const today = startOfDay_(new Date());
  const c = taskCounts_(timeline, today);
  lines.push('', '**Timeline**' + (c.total ? ' (' + c.done + '/' + c.total + ' done)' : ''));
  // ✅ done (struck through), ⚠️ overdue (open and due before today), ◽ open
  const urls = timeline.map(t => t.done ? '' : markDoneUrl_(base, t.taskId));
  const linkText = i => ' — [Mark done](<' + urls[i] + '>)';
  const taskLines = timeline.map(t => {
    const text = fmt_(t.due, 'EEE d MMM') + ' — ' + t.task + (t.owner ? ' (' + t.owner + ')' : '');
    if (t.done) return '• ✅ ~~' + text + '~~';
    return '• ' + (t.due instanceof Date && t.due < today ? '⚠️' : '◽') + ' ' + text;
  });
  // add links while they fit, soonest due first
  let room = 2000 - lines.concat(taskLines).join('\n').length;
  timeline.map((t, i) => i).filter(i => urls[i])
    .sort((a, b) => (timeline[a].due - timeline[b].due) || (a - b))
    .every(i => {
      const link = linkText(i);
      if (link.length > room) return false;
      room -= link.length;
      taskLines[i] += link;
      return true;
    });
  return lines.concat(taskLines).join('\n').slice(0, 2000);
}

/**
 * Forum tag IDs (semester + year) for a new Discord post. If a tag ID is missing, adds a blank "Tag: …" row to Config and
 * asks whether to go ahead without it. Returns the tag IDs, or null when the user chose to stop.
 */
function discordTagsFor_(cfg, ev, ui, verb) {
  const tags = [], missing = [];
  tagLabelsFor_(ev, cfg).forEach(label => {
    const id = idsFrom_(cfg['Tag: ' + label])[0];
    if (id) tags.push(id); else missing.push(label);
  });
  if (!missing.length) return tags;
  addConfigTagRows_(missing);
  const r = ui.alert('Discord tag needed',
    'No tag ID is set for: ' + missing.join(', ') + '.\n\n' +
    '1. In your Discord forum channel, create a tag named exactly that.\n' +
    '2. Paste its ID into the matching "Tag: …" row on the Config tab (a blank row has been added for you).\n\n' +
    'Choose YES to ' + verb + ' now WITHOUT ' + (missing.length > 1 ? 'those tags' : 'that tag') +
    ' (Discord does not let this script add tags to a post later), or NO to stop so you can add the tag first.',
    ui.ButtonSet.YES_NO);
  return r === ui.Button.YES ? tags : null;
}

/** Discord thread link for the Discord Thread column ('' when Config > Discord Server ID is blank). */
function discordThreadLink_(cfg, threadId) {
  return cfg['Discord Server ID'] && threadId ? 'https://discord.com/channels/' + cfg['Discord Server ID'] + '/' + threadId : '';
}

/** The forum post's title: "yyyy-mm-dd Event Name" (Discord allows 100 characters). */
function postTitle_(date, name) {
  return (fmt_(date, 'yyyy-MM-dd') + ' ' + name).slice(0, 100);
}

/**
 * Renames a forum post (thread) with the bot - webhooks cannot. An archived post is unarchived first.
 * Throws with a hint when Discord refuses (bot not in the server, missing Manage Threads, wrong token).
 */
function renameDiscordPost_(threadId, title) {
  const path = '/channels/' + encodeURIComponent(threadId);
  let res = discordBot_('patch', path, { name: title });
  if (discordCode_(res) === 50083) {                       // archived: unarchive, then rename
    const un = discordBot_('patch', path, { archived: false });
    if (un.getResponseCode() >= 300) throw postRenameError_(un);
    res = discordBot_('patch', path, { name: title });
  }
  if (res.getResponseCode() >= 300) throw postRenameError_(res);
}

function discordCode_(res) {
  try { return Number(JSON.parse(res.getContentText()).code) || 0; } catch (e) { return 0; }
}

function postRenameError_(res) {
  const code = res.getResponseCode();
  const hint = code === 401 ? ' - the bot token is wrong or was reset (Events > Set Discord bot token).'
    : code === 403 ? ' - the bot is not in the committee server, or lacks Manage Threads in the forum channel.'
    : code === 404 ? ' - the post was not found (deleted, or the bot cannot see the forum channel).' : '';
  return new Error('Discord returned ' + code + ': ' + res.getContentText().slice(0, 200) + hint);
}

function createDiscordPost_(cfg, ev, name, links, timeline, appliedTags) {
  const res = discordFetch_(cfg['Discord Webhook URL'] + '?wait=true', {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({
      thread_name: postTitle_(ev['Date'], name),
      content: postContent_(cfg, ev, name, links, timeline),
      flags: 4,
      allowed_mentions: { parse: [], users: officerIds_(ev), roles: postPingRoles_(cfg) },
      applied_tags: (appliedTags || []).slice(0, 5),
    }),
  });
  if (res.getResponseCode() >= 300) {
    throw new Error('Discord returned ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200));
  }
  // for a forum webhook the returned message's channel_id is the new post (thread) id
  return JSON.parse(res.getContentText()).channel_id;
}

/** Edits the first message of the forum post (its id equals the thread id) so date, time, venue and timeline are current. */
function editDiscordPost_(cfg, ev, name, timeline, content) {
  content = content || postContent_(cfg, ev, name, linksFromEvent_(ev), timeline);
  const res = discordFetch_(
    cfg['Discord Webhook URL'] + '/messages/' + encodeURIComponent(ev['Thread ID']) + '?thread_id=' + encodeURIComponent(ev['Thread ID']),
    {
      method: 'patch',
      contentType: 'application/json',
      // roles stay in the text but are not allowed to ping again (only the new post pings them)
      payload: JSON.stringify({ content: content, allowed_mentions: { parse: [], users: officerIds_(ev) } }),
    },
    { retry5xx: true }
  );
  if (res.getResponseCode() >= 300) {
    const err = new Error('Discord returned ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200));
    try { err.discordCode = Number(JSON.parse(res.getContentText()).code) || 0; } catch (e) { err.discordCode = 0; }
    throw err;
  }
  return content;
}

function postToThread_(cfg, threadId, content, mentions) {
  const res = discordFetch_(cfg['Discord Webhook URL'] + '?thread_id=' + encodeURIComponent(threadId), {
    method: 'post',
    contentType: 'application/json',
    // nobody is pinged unless they are explicitly listed in `mentions`
    payload: JSON.stringify({
      content: content.slice(0, 2000),
      flags: 4,
      allowed_mentions: { parse: [], users: ((mentions && mentions.users) || []).slice(0, 100), roles: ((mentions && mentions.roles) || []).slice(0, 100) },
    }),
  });
  if (res.getResponseCode() >= 300) {
    throw new Error('Discord returned ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200));
  }
}

// ---------------------------------------------------------------- template filling

function placeholderValues_(ev) {
  return {
    '{{EVENT_NAME}}': String(ev['Event Name']),
    '{{DATE}}': dateText_(ev),
    '{{START_TIME}}': timeText_(ev['Start Time'], 'Start time TBD'),
    '{{END_TIME}}': timeText_(ev['End Time'], 'End time TBD'),
    '{{VENUE}}': String(ev['Venue'] || ''),
    '{{TIMELINE}}': 'See the Timeline tab.',
  };
}

/** True when a time cell means "not known yet": blank or TBD. */
function isTbd_(v) {
  return v === '' || v === null || v === undefined || String(v).trim().toLowerCase() === 'tbd';
}

/**
 * Text written for {{START_TIME}} / {{END_TIME}}. Blank or TBD gives a distinct phrase (not a bare "TBD", which
 * also occurs in "Venue TBD") so Update can later swap it for the real time.
 */
function timeText_(v, tbdText) {
  if (isTbd_(v)) return tbdText;
  if (v instanceof Date) return fmt_(v, 'h:mm a');
  const p = timeParts_(v);
  if (!p) return String(v).trim();
  return (p[0] % 12 === 0 ? 12 : p[0] % 12) + ':' + ('0' + p[1]).slice(-2) + (p[0] < 12 ? ' AM' : ' PM');
}

/** Either pass a vars map, or a single (find, replace) pair of literal strings. */
function replaceInDoc_(docId, vars, find, replace) {
  const doc = DocumentApp.openById(docId);
  const pairs = vars ? Object.keys(vars).map(k => [k, vars[k]]) : [[find, replace]];
  const targets = docContainers_(doc);                                   // every tab of the doc, not only the first
  pairs.forEach(p => {
    const pattern = p[0].replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const value = String(p[1]).replace(/[\\$]/g, '\\$&');
    targets.forEach(t => t.replaceText(pattern, value));
  });
  doc.saveAndClose();
}

function replaceInSlides_(id, vars) {
  const pres = SlidesApp.openById(id);
  Object.keys(vars).forEach(k => pres.replaceAllText(k, vars[k]));
  pres.saveAndClose();
}

function replaceInSheet_(id, vars) {
  const ss = SpreadsheetApp.openById(id);
  Object.keys(vars).forEach(k => ss.createTextFinder(k).replaceAllWith(vars[k]));
}

function replaceInForm_(id, vars) {
  const form = FormApp.openById(id);
  let title = form.getTitle();
  let desc = form.getDescription() || '';
  Object.keys(vars).forEach(k => {
    title = title.split(k).join(vars[k]);
    desc = desc.split(k).join(vars[k]);
  });
  form.setTitle(title);
  form.setDescription(desc);
}

// ---------------------------------------------------------------- drive helpers

/** The year (or year/Sem n) folder an event belongs in. lookOnly = create nothing: returns null when that folder doesn't exist yet. */
function ensureParentFolder_(cfg, date, semesterOverride, lookOnly) {
  const root = DriveApp.getFolderById(cfg['Root Folder ID']);
  const year = fmt_(date, 'yyyy');
  // Semesters come from Config > Semester Start Months (default Jan-Jun = 1, Jul-Dec = 2); the "Semester (optional)" column overrides.
  const sem = semesterFor_(date, semesterOverride, cfg);
  const get = (parent, name) => {
    if (!lookOnly) return getOrCreateFolder_(parent, name);
    const it = parent.getFoldersByName(name);
    return it.hasNext() ? it.next() : null;
  };
  const yearFolder = get(root, year);
  if (!yearFolder) return null;
  if (!sem) return yearFolder;                                    // Semester Start Months = none: no Sem folders
  // New name is "Sem n". An existing old-style "semester n" folder is reused (not renamed) so events don't end up split in two.
  for (const old of ['semester ' + sem, 'Semester ' + sem]) {
    if (!yearFolder.getFoldersByName('Sem ' + sem).hasNext() && yearFolder.getFoldersByName(old).hasNext()) {
      return yearFolder.getFoldersByName(old).next();
    }
  }
  return get(yearFolder, 'Sem ' + sem);
}

/** True when the event folder is not (only) in the year / Sem folder it belongs in, e.g. after its Semester changed. */
function folderMisplaced_(cfg, ev, folder) {
  const want = ensureParentFolder_(cfg, ev['Date'], ev['Semester (optional)'], true);
  if (!want) return true;
  const it = folder.getParents();
  while (it.hasNext()) if (it.next().getId() === want.getId()) return false;
  return true;
}

/** "Sem 2 folder of 2027" / "2027 folder": where an Update moves the event folder. */
function parentFolderLabel_(cfg, ev) {
  const sem = semesterFor_(ev['Date'], ev['Semester (optional)'], cfg);
  const year = fmt_(ev['Date'], 'yyyy');
  return sem ? 'Sem ' + sem + ' folder of ' + year : year + ' folder';
}

function getOrCreateFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function copyIfMissing_(folder, name, templateId) {
  const it = folder.getFilesByName(name);
  if (it.hasNext()) return it.next();
  return retry_(() => DriveApp.getFileById(templateId).makeCopy(name, folder), 'copy ' + name, true);
}

/** The files copied from templates. Each is optional: no template ID on Config = no file and no link. */
const TEMPLATE_FILES = [
  { column: 'Event Details', file: 'Event Details', key: 'Event Details Template ID', fill: 'replaceInDoc_' },
  { column: 'Slides', file: 'Slides', key: 'Slides Template ID', fill: 'replaceInSlides_' },
  { column: 'Feedback Form', file: 'Post Event Feedback Form', key: 'Feedback Form Template ID', fill: 'replaceInForm_' },
  { column: 'Catering Order', file: 'Catering Order', key: 'Catering Order Template ID', fill: 'replaceInSheet_' },
];

/** Template files this event should get: its template is set and (when ev is given) its column is still blank. */
function templatesToCopy_(cfg, ev) {
  return TEMPLATE_FILES.filter(t => cfg[t.key] && !(ev && ev[t.column]));
}

/**
 * Copies each template that is set into the folder (an existing file of the same name is reused as it is) and fills in
 * placeholders in new copies. A template that can't be opened is skipped with a warning; the others still go ahead.
 * ev given = only files the event doesn't have a link for yet (Update).
 */
function copyTemplates_(cfg, folder, vars, ev) {
  const fills = { replaceInDoc_: replaceInDoc_, replaceInSlides_: replaceInSlides_, replaceInForm_: replaceInForm_, replaceInSheet_: replaceInSheet_ };
  const out = { files: [], problems: [] };
  templatesToCopy_(cfg, ev).forEach(t => {
    let file;
    const existed = folder.getFilesByName(t.file).hasNext();
    try { file = copyIfMissing_(folder, t.file, cfg[t.key]); }
    catch (e) { out.problems.push('⚠ ' + t.column + ': the template could not be opened, so no file was made (' + e.message + '). Check ' + t.key + ' on the Config tab.'); return; }
    let note = '';
    // on Update a file already in the folder may hold old text; on Create (a re-run after a failure) filling again is harmless
    if (existed && ev) note = 'an existing file was reused as it was - check its date, time and venue';
    else {
      try { fills[t.fill](file.getId(), vars); }
      catch (e) { note = 'copied, but filling in placeholders failed (' + e.message + ')'; }
    }
    out.files.push({ column: t.column, url: file.getUrl(), existed: existed, note: note });
    if (note) out.problems.push('⚠ ' + t.column + ': ' + note);
  });
  return out;
}

function idFromUrl_(url) {
  const m = String(url || '').match(/[-\w]{25,}/);
  return m ? m[0] : null;
}

// ---------------------------------------------------------------- generic helpers

function selectedEvent_() {
  const ui = SpreadsheetApp.getUi();
  const sheet = SpreadsheetApp.getActiveSheet();
  if (sheet.getName() !== TAB.EVENTS) {
    ui.alert('Go to the "' + TAB.EVENTS + '" tab and click a row first.');
    return null;
  }
  const row = sheet.getActiveRange().getRow();
  if (row < 2) { ui.alert('Click on an event row (not the header).'); return null; }
  ensureEventColumns_(sheet);
  const map = headerMap_(sheet);
  const values = sheet.getRange(row, 1, 1, sheet.getLastColumn()).getValues()[0];
  const ev = {};
  Object.keys(map).forEach(h => { ev[h] = values[map[h] - 1]; });
  return { sheet: sheet, row: row, map: map, ev: ev, cfg: getConfig_() };
}

/**
 * Rebuilds the Config tab as CONFIG_GROUPS: a coloured title row per group, its settings, a blank row between groups.
 * Every existing value is kept. Settings the script doesn't know (e.g. "Tag: 2029", or rows you added) are kept too:
 * extra Tag rows go after the other Tag rows, anything else at the end of the OPTIONAL group.
 */
function layoutConfig_(sh) {
  const last = sh.getLastRow();
  const old = last > 1 ? sh.getRange(2, 1, last - 1, 3).getValues() : [];
  const known = {};
  CONFIG_KEYS.forEach(k => { known[k[0]] = true; });
  const values = {}, extraTags = [], extras = [];
  old.forEach(r => {
    const key = String(r[0]).trim();
    if (!key && String(r[1]) === '' && String(r[2]) === '') return;           // blank spacer row
    if (CONFIG_TITLES.indexOf(key) >= 0) return;                              // group title row
    if (key && known[key]) { if (!(key in values) || values[key] === '') values[key] = r[1]; return; }
    (/^Tag: /.test(key) ? extraTags : extras).push([key, r[1], r[2]]);
  });

  const rows = [['Setting', 'Value', 'Notes']];
  const styles = [];                                                          // [rowIndex, background, isTitle]
  CONFIG_GROUPS.forEach((g, gi) => {
    if (gi > 0) rows.push(['', '', '']);
    styles.push([rows.length, g.background, true]);
    rows.push([g.title, '', g.note]);
    let keys = g.keys.map(k => [k[0], k[0] in values ? values[k[0]] : k[1], k[2]]);
    if (g.title === 'OPTIONAL') {
      let lastTag = -1;
      keys.forEach((k, i) => { if (/^Tag: /.test(k[0])) lastTag = i; });
      keys.splice(lastTag + 1, 0, ...extraTags);
      keys = keys.concat(extras);
    }
    keys.forEach(k => {
      if (g.rowBackground) styles.push([rows.length, g.rowBackground, false]);
      rows.push(k);
    });
  });

  sh.getRange(1, 1, Math.max(last, rows.length), 3).clear();
  sh.getRange(2, 2, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('@'); // 18-digit IDs: Sheets would round them
  sh.getRange(1, 1, rows.length, 3).setValues(rows.map(r => r.map(v => (v === null || v === undefined) ? '' : String(v))));
  sh.getRange(1, 1, 1, 3).setFontWeight('bold');
  sh.getRange(1, 1, rows.length, 3).setVerticalAlignment('top').setWrap(true);
  styles.forEach(st => {
    const r = sh.getRange(st[0] + 1, 1, 1, 3).setBackground(st[1]);
    if (st[2]) r.setFontColor('#ffffff').setFontWeight('bold');
  });
}

function getConfig_() {
  const sh = ss_().getSheetByName(TAB.CONFIG);
  if (!sh) throw new Error('Config tab not found. Run Events > First-time setup.');
  const cfg = {};
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => {
      const k = String(r[0]).trim();
      if (k && CONFIG_TITLES.indexOf(k) < 0) cfg[k] = String(r[1]).trim();
    });
  }
  return cfg;
}

function requireConfig_(cfg, keys) {
  const missing = keys.filter(k => !cfg[k]);
  if (missing.length) throw new Error('Fill these in on the Config tab first: ' + missing.join(', '));
}

function headerMap_(sheet) {
  const headers = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0];
  const map = {};
  headers.forEach((h, i) => { if (h !== '') map[String(h).trim()] = i + 1; });
  return map;
}

function set_(sheet, row, map, header, value) {
  sheet.getRange(row, map[header]).setValue(value);
}

function fmt_(date, pattern) {
  return Utilities.formatDate(date, Session.getScriptTimeZone(), pattern);
}

function addDays_(date, days) {
  const y = Number(fmt_(date, 'yyyy')), m = Number(fmt_(date, 'M')) - 1, d = Number(fmt_(date, 'd'));
  return new Date(y, m, d + days);
}

function startOfDay_(date) {
  return addDays_(date, 0);
}

function parseIso_(s) {
  const m = String(s).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : null;
}

/** Accepts a Date (time-of-day cell) or text like "18:30" / "6:30 pm". Returns [h, m] or null. */
function timeParts_(v) {
  if (v === '' || v === null || v === undefined) return null;
  if (v instanceof Date) return [Number(fmt_(v, 'H')), Number(fmt_(v, 'm'))];
  const m = String(v).trim().toLowerCase().match(/^(\d{1,2})(?::(\d{2}))?\s*(am|pm)?$/);
  if (!m) return null;
  let h = Number(m[1]);
  const min = Number(m[2] || 0);
  if (m[3] === 'pm' && h < 12) h += 12;
  if (m[3] === 'am' && h === 12) h = 0;
  return [h, min];
}

function timeRange_(ev) {
  const s = timeParts_(ev['Start Time']);
  if (!s) return '';
  const e = timeParts_(ev['End Time']);
  const f = p => { const h12 = p[0] % 12 === 0 ? 12 : p[0] % 12; return h12 + ':' + ('0' + p[1]).slice(-2) + (p[0] < 12 ? ' am' : ' pm'); };
  return ', ' + f(s) + (e ? ' – ' + f(e) : '');
}

/**
 * Last day of the event: End Date, or Date when End Date is blank, TBD or unusable (endDateProblem_ is what tells the
 * user about an unusable one; the daily job just carries on with a single day).
 */
function endDate_(ev) {
  const start = ev['Date'], end = ev['End Date'];
  return end instanceof Date && dayKey_(end) > dayKey_(start) ? end : start;
}

function dayKey_(date) { return fmt_(date, 'yyyy-MM-dd'); }

function isMultiDay_(ev) { return dayKey_(endDate_(ev)) !== dayKey_(ev['Date']); }

/** Why the End Date cell can't be used, or '' when it is fine (blank or TBD = a single-day event). */
function endDateProblem_(ev) {
  const end = ev['End Date'];
  if (isTbd_(end)) return '';
  if (!(end instanceof Date)) return 'The End Date cell is not a real date. Leave it blank for a single-day event.';
  if (dayKey_(end) < dayKey_(ev['Date'])) {
    return 'The End Date (' + fmt_(end, 'EEE d MMM yyyy') + ') is before the Date (' + fmt_(ev['Date'], 'EEE d MMM yyyy') + '). Leave it blank for a single-day event.';
  }
  return '';
}

/** "Friday 5 March 2027", or "Friday 5 – Sunday 7 March 2027" for a multi-day event (month and year repeated only when they differ). */
function dateText_(ev) {
  const start = ev['Date'], end = endDate_(ev), full = 'EEEE d MMMM yyyy';
  if (!isMultiDay_(ev)) return fmt_(start, full);
  const same = p => fmt_(start, p) === fmt_(end, p);
  return fmt_(start, same('yyyy-MM') ? 'EEEE d' : same('yyyy') ? 'EEEE d MMMM' : full) + ' – ' + fmt_(end, full);
}

/** Date(s) in the given pattern with the times: "Fri 5 Mar, 6:00 pm – 8:00 pm", or "Fri 5 Mar, 6:00 pm – Sun 7 Mar, 4:00 pm". */
function whenText_(ev, pattern) {
  if (!isMultiDay_(ev)) return fmt_(ev['Date'], pattern) + timeRange_(ev);
  const at = (date, time) => fmt_(date, pattern) + timeRange_({ 'Start Time': time });
  return at(ev['Date'], ev['Start Time']) + ' – ' + at(endDate_(ev), ev['End Time']);
}

/** A task's due date: positive offsets count from the event's last day, zero and negative ones from its first. */
function taskDue_(ev, offset) {
  return addDays_(offset > 0 ? endDate_(ev) : ev['Date'], offset);
}

function cleanName_(name) {
  return String(name).replace(/[\\/:*?"<>|]/g, '-').trim();
}

/** The spreadsheet this script belongs to. Cached so the web app (which has no "active" sheet) can find it too. */
function ss_() {
  const props = PropertiesService.getScriptProperties();
  let ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) { /* no active spreadsheet in this context */ }
  if (ss) {
    try { props.setProperty('SS_ID', ss.getId()); } catch (e) { /* ignore */ }
    return ss;
  }
  const id = props.getProperty('SS_ID');
  if (!id) throw new Error('Open the sheet and use the Events menu once so the script knows which spreadsheet to use.');
  return SpreadsheetApp.openById(id);
}

/** Makes sure the Tasks tab has a Task ID column and every task row has a unique id. */
function ensureTaskIds_(sh) {
  let tmap = headerMap_(sh);
  if (!tmap['Task ID']) {
    sh.getRange(1, sh.getLastColumn() + 1).setValue('Task ID').setFontWeight('bold');
    tmap = headerMap_(sh);
  }
  const maxR = sh.getMaxRows();
  const ev = sh.getRange(1, tmap['Event ID'], maxR, 1).getValues();
  const tid = sh.getRange(1, tmap['Task ID'], maxR, 1).getValues();
  let changed = false;
  for (let i = 1; i < maxR; i++) {
    if (ev[i][0] !== '' && tid[i][0] === '') { tid[i][0] = newTaskId_(); changed = true; }
  }
  if (changed) sh.getRange(1, tmap['Task ID'], maxR, 1).setValues(tid);
}

/** Last row that has something in the given column (unlike getLastRow, ignores pre-filled checkboxes elsewhere). */
function lastDataRow_(sh, col) {
  const vals = sh.getRange(1, col, sh.getMaxRows(), 1).getValues();
  let last = 1;
  vals.forEach((r, i) => { if (r[0] !== '') last = i + 1; });
  return last;
}

function colLetter_(n) {
  return String.fromCharCode(64 + n);
}

/** Writes a value as plain text (stops Sheets turning "6:00 PM" into a time value). */
function setText_(sheet, row, map, header, value) {
  sheet.getRange(row, map[header]).setNumberFormat('@').setValue(String(value === undefined || value === null ? '' : value));
}

/** Adds any Events columns introduced by newer versions of the script; the Applied* columns are hidden plain-text. */
function ensureEventColumns_(sheet) {
  renameEventColumns_(sheet);
  let map = headerMap_(sheet);
  let added = false;
  EVENT_HEADERS.forEach(h => {
    if (map[h]) return;
    const col = Math.max(sheet.getLastColumn(), 1) + 1;
    sheet.getRange(1, col).setValue(h).setFontWeight('bold');
    if (h === 'Event Officers Discord IDs' || h === 'Discord Event ID') {
      sheet.getRange(2, col, Math.max(sheet.getMaxRows() - 1, 1), 1).setNumberFormat('@');
    }
    if (h === 'End Date') sheet.getRange(2, col, Math.max(sheet.getMaxRows() - 1, 1), 1).setNumberFormat('ddd d mmm yyyy');
    if (APPLIED_HEADERS.indexOf(h) >= 0) {
      sheet.getRange(2, col, Math.max(sheet.getMaxRows() - 1, 1), 1).setNumberFormat('@');
      sheet.hideColumns(col);
    }
    map = headerMap_(sheet);
    added = true;
  });
  return added;
}

const COLOUR_NAMES = ['PALE_BLUE', 'PALE_GREEN', 'MAUVE', 'PALE_RED', 'YELLOW', 'ORANGE', 'CYAN', 'GRAY', 'BLUE', 'GREEN', 'RED'];

const TEMPLATE_CAL_DEFAULTS = {
  'confirm date and venue': ['[CONFIRM] {{EVENT_NAME}}', 'GRAY'],
  'advertising design done': ['[DESIGN] {{EVENT_NAME}}', 'BLUE'],
  'catering order submitted': ['[CATERING] {{EVENT_NAME}}', 'ORANGE'],
  'social media post live': ['[POST] {{EVENT_NAME}}', 'GREEN'],
  'run sheet finalised': ['[RUN SHEET] {{EVENT_NAME}}', 'MAUVE'],
  'slides complete': ['[SLIDES] {{EVENT_NAME}}', 'PALE_BLUE'],
  'send feedback form': ['[FEEDBACK] {{EVENT_NAME}}', 'YELLOW'],
};

function isColourName_(x) {
  return COLOUR_NAMES.indexOf(String(x || '').trim().toUpperCase().replace(/[ -]/g, '_')) >= 0;
}

/** If a colour name has ended up in the title cell (or vice versa), put them back the right way round. */
function normaliseTitleColour_(title, colour) {
  title = String(title === undefined || title === null ? '' : title);
  colour = String(colour === undefined || colour === null ? '' : colour);
  if (isColourName_(title) && !isColourName_(colour)) {
    const t = colour; colour = title; title = isColourName_(t) ? '' : t; // swapped (or title was lost)
  }
  return [title, colour];
}

/** Adds any missing header columns to the right of the existing ones and returns the header map. */
function ensureColumns_(sheet, headers) {
  let map = headerMap_(sheet);
  headers.forEach(h => {
    if (map[h]) return;
    sheet.getRange(1, Math.max(sheet.getLastColumn(), 1) + 1).setValue(h).setFontWeight('bold');
    map = headerMap_(sheet);
  });
  return map;
}

/** Fills blank Calendar Title / Colour cells in the template with sensible defaults. */
function fillTemplateCalendarDefaults_(sheet) {
  const map = headerMap_(sheet);
  if (sheet.getLastRow() < 2) return;
  const range = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
  const rows = range.getValues();
  let changed = false;
  rows.forEach(r => {
    const task = String(r[map['Task'] - 1]).trim();
    if (!task) return;
    const d = TEMPLATE_CAL_DEFAULTS[task.toLowerCase()];
    const n = normaliseTitleColour_(r[map['Calendar Title'] - 1], r[map['Colour'] - 1]);
    if (n[0] !== String(r[map['Calendar Title'] - 1]) || n[1] !== String(r[map['Colour'] - 1])) {
      r[map['Calendar Title'] - 1] = n[0]; r[map['Colour'] - 1] = n[1]; changed = true; // repair swapped cells
    }
    if (r[map['Calendar Title'] - 1] === '') { r[map['Calendar Title'] - 1] = d ? d[0] : '[' + task.toUpperCase() + '] {{EVENT_NAME}}'; changed = true; }
    if (r[map['Colour'] - 1] === '' && d) { r[map['Colour'] - 1] = d[1]; changed = true; }
  });
  if (changed) range.setValues(rows);
}

/** "[POST] {{EVENT_NAME}}" or "[POST] <event name>" -> "[POST] Welcome Night" */
function fillTitle_(raw, eventName) {
  return String(raw).replace(/\{\{EVENT_NAME\}\}|<event name>/gi, () => eventName);
}

function calColor_(name) {
  if (!name) return null;
  return CalendarApp.EventColor[String(name).trim().toUpperCase().replace(/[ -]/g, '_')] || null;
}

function taskCalendar_(cfg) {
  const id = cfg['Task Calendar ID'] || cfg['Club Calendar ID'];
  if (!id) return null;
  const cal = CalendarApp.getCalendarById(id);
  if (!cal) throw new Error('Cannot open the task calendar - check Task Calendar ID / Club Calendar ID in Config.');
  return cal;
}

/** Written in a task's Calendar Event ID when its entry was taken off the calendar because the task is done. */
const TASK_ENTRY_REMOVED = 'removed';

/** Config > Remove Done Tasks From Calendar is switched on (off / blank / anything else = off). */
function removeDoneTasks_(cfg) {
  return /^(on|yes|true)$/i.test(String(cfg['Remove Done Tasks From Calendar'] || '').trim());
}

/** Deletes one task's calendar entry and marks its row. An entry that is already gone is fine; any other error keeps the ID for a retry. */
function removeTaskEntry_(cal, sh, rowNum, tmap, calId) {
  try {
    retry_(() => { const ce = cal.getEventById(calId); if (ce) ce.deleteEvent(); }, 'task calendar remove');
  } catch (e) {
    if (!/already been deleted|does not exist|not found/i.test(String(e && e.message))) throw e;
  }
  sh.getRange(rowNum, tmap['Calendar Event ID']).setValue(TASK_ENTRY_REMOVED);
}

/**
 * With Config > Remove Done Tasks From Calendar on: removes the calendar entries of done tasks, and puts back those of
 * tasks that were unticked again (Created events only). One event, or all without eventId. The rest waits for the next run
 * when time runs out. Returns { removed, restored, left, problems[] }, or null when switched off / no calendar.
 */
function syncDoneTasks_(cfg, eventId) {
  if (!removeDoneTasks_(cfg)) return null;
  const sh = ss_().getSheetByName(TAB.TASKS);
  if (!sh) return null;
  const tmap = headerMap_(sh);
  if (!tmap['Event ID'] || !tmap['Calendar Event ID']) return null;
  const cal = taskCalendar_(cfg);
  if (!cal) return null;
  const out = { removed: 0, restored: 0, left: false, problems: [] };
  const last = lastDataRow_(sh, tmap['Event ID']);
  if (last < 2) return out;

  const restore = {};
  sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues().forEach((r, i) => {
    const id = r[tmap['Event ID'] - 1], calId = r[tmap['Calendar Event ID'] - 1];
    if (!id || !calId || (eventId && id !== eventId)) return;
    const done = r[tmap['Done'] - 1] === true;
    if (!done) { if (calId === TASK_ENTRY_REMOVED) restore[id] = true; return; }
    if (calId === TASK_ENTRY_REMOVED) return;
    if (tooLate_()) { out.left = true; return; }
    const name = r[tmap['Event Name'] - 1], task = r[tmap['Task'] - 1];
    try {
      removeTaskEntry_(cal, sh, i + 2, tmap, calId);
      out.removed++;
      log_('task calendar', name, task, 'ok', 'done - calendar entry removed');
    } catch (e) {
      out.problems.push(name + ' - ' + task + ': ' + e.message);
      log_('task calendar', name, task, 'FAILED', e.message);
    }
  });

  Object.keys(restore).forEach(id => {
    const found = eventRowById_(id);
    if (!found || found.ev['Status'] !== 'Created') return;
    if (tooLate_()) { out.left = true; return; }
    const name = cleanName_(found.ev['Event Name']);
    try {
      const r = syncTaskCalendar_(cfg, id, name, found.ev['Folder']);
      out.restored += r.created;
      r.problems.forEach(p => out.problems.push(name + ' - ' + p));
      log_('task calendar', name, '', r.problems.length ? 'FAILED' : 'ok', r.problems.join('; ') || r.created + ' entry(s) put back (no longer done)');
    } catch (e) {
      out.problems.push(name + ': ' + e.message);
      log_('task calendar', name, '', 'FAILED', e.message);
    }
  });
  return out;
}

function taskCalendarEventIds_() {
  const out = {};
  const sh = ss_().getSheetByName(TAB.TASKS);
  if (!sh) return out;
  const map = headerMap_(sh);
  if (!map['Calendar Event ID']) return out;
  sh.getRange(1, map['Calendar Event ID'], sh.getMaxRows(), 1).getValues().forEach(r => { if (r[0] && r[0] !== TASK_ENTRY_REMOVED) out[r[0]] = true; });
  return out;
}

function taskCalDescription_(cfg, taskName, owner, eventName, folderUrl, taskId) {
  // Google Calendar shows <a>, <b> and <br> in descriptions, so the links read as short clickable text
  const lines = ['<b>' + esc_(taskName) + ' - ' + esc_(eventName) + '</b>'];
  if (owner) lines.push('Owner: ' + esc_(owner));
  const links = [];
  const base = webAppBase_(cfg);
  if (base && taskId) links.push('<a href="' + esc_(base + (base.indexOf('?') >= 0 ? '&' : '?') + 't=' + taskId) + '">Mark done</a>');
  if (folderUrl) links.push('<a href="' + esc_(folderUrl) + '">📁 Event folder</a>');
  if (links.length) lines.push(links.join(' &nbsp;|&nbsp; '));
  return lines.join('<br>');
}

/**
 * Creates or updates one all-day calendar entry per task of the event (title, colour, date, description),
 * then re-reads each to confirm. Done tasks lose their entry instead when Config > Remove Done Tasks From Calendar is on.
 * Returns { created, updated, removed, problems[] } or null if no calendar is configured.
 */
function syncTaskCalendar_(cfg, eventId, eventName, folderUrl) {
  const cal = taskCalendar_(cfg);
  if (!cal) return null;
  const sh = ss_().getSheetByName(TAB.TASKS);
  ensureColumns_(sh, TASK_HEADERS);
  ensureTaskIds_(sh);
  const tmap = headerMap_(sh);
  const out = { created: 0, updated: 0, removed: 0, problems: [] };
  const removeDone = removeDoneTasks_(cfg);
  const last = lastDataRow_(sh, tmap['Event ID']);
  if (last < 2) return out;

  // template lookup, for tasks created before calendar titles existed
  const tpl = {};
  const tsh = ss_().getSheetByName(TAB.TEMPLATE);
  if (tsh && tsh.getLastRow() > 1) {
    const m = headerMap_(tsh);
    tsh.getRange(2, 1, tsh.getLastRow() - 1, tsh.getLastColumn()).getValues().forEach(r => {
      const n = normaliseTitleColour_(m['Calendar Title'] ? r[m['Calendar Title'] - 1] : '', m['Colour'] ? r[m['Colour'] - 1] : '');
      tpl[String(r[m['Task'] - 1]).trim().toLowerCase()] = { title: n[0], colour: n[1] };
    });
  }

  const rows = sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
  rows.forEach((r, i) => {
    if (r[tmap['Event ID'] - 1] !== eventId) return;
    const rowNum = i + 2;
    const taskName = String(r[tmap['Task'] - 1]);
    const storedId = r[tmap['Calendar Event ID'] - 1];
    const calId = storedId === TASK_ENTRY_REMOVED ? '' : storedId;
    if (removeDone && r[tmap['Done'] - 1] === true) {
      if (!calId) return;
      try { removeTaskEntry_(cal, sh, rowNum, tmap, calId); out.removed++; }
      catch (e) { out.problems.push(taskName + ': ' + e.message); }
      return;
    }
    const due = r[tmap['Due Date'] - 1];
    if (!(due instanceof Date)) return;

    let fixed = normaliseTitleColour_(r[tmap['Calendar Title'] - 1], r[tmap['Colour'] - 1]);
    let rawTitle = fixed[0];
    let colour = fixed[1];
    const wasSwapped = String(r[tmap['Calendar Title'] - 1] || '') !== rawTitle;
    if (wasSwapped && rawTitle) {
      sh.getRange(rowNum, tmap['Calendar Title']).setValue(rawTitle);
      sh.getRange(rowNum, tmap['Colour']).setValue(colour);
    }
    if (!rawTitle) {
      const t = tpl[taskName.trim().toLowerCase()];
      rawTitle = (t && t.title) || (taskName + ' - {{EVENT_NAME}}');
      if (!colour && t) colour = t.colour;
      sh.getRange(rowNum, tmap['Calendar Title']).setValue(rawTitle);
      sh.getRange(rowNum, tmap['Colour']).setValue(colour);
    }
    const title = fillTitle_(rawTitle, eventName);
    const desc = taskCalDescription_(cfg, taskName, r[tmap['Owner'] - 1], eventName, folderUrl, r[tmap['Task ID'] - 1]);

    try {
      let ce = null;
      if (calId) { try { ce = cal.getEventById(calId); } catch (e) { ce = null; } }
      if (ce) {
        retry_(() => { ce.setTitle(title); ce.setAllDayDate(due); ce.setDescription(desc); }, 'task calendar: ' + taskName);
        out.updated++;
      } else {
        ce = retry_(() => cal.createAllDayEvent(title, due, { description: desc }), 'task calendar: ' + taskName, true);
        sh.getRange(rowNum, tmap['Calendar Event ID']).setValue(ce.getId());
        out.created++;
      }
      const color = calColor_(colour);
      if (color) retry_(() => ce.setColor(color), 'task calendar colour');
      else if (colour) out.problems.push(taskName + ': unknown colour "' + colour + '"');

      const back = retry_(() => cal.getEventById(ce.getId()), 'task calendar check');
      if (!back || back.getTitle() !== title || fmt_(back.getAllDayStartDate(), 'yyyy-MM-dd') !== fmt_(due, 'yyyy-MM-dd')) {
        out.problems.push(taskName + ': could not confirm the calendar entry');
      }
    } catch (e) {
      out.problems.push(taskName + ': ' + e.message);
    }
  });
  return out;
}

/** The web app URL from Config, tidied: no query string, and always ending in /exec (a link without it gives a 404). */
function webAppBase_(cfg) {
  let u = String(cfg['Web App URL'] || '').trim();
  if (!u) return '';
  u = u.split('?')[0].replace(/\/+$/, '');
  if (!/\/(exec|dev)$/.test(u)) u += '/exec';
  return u;
}

/** Email of the signed-in visitor, or '' (Google only reveals it for accounts in the same Workspace domain as the owner). */
function signedInEmail_() {
  try { return String(Session.getActiveUser().getEmail() || ''); } catch (e) { return ''; }
}

/** "alex.smith@club.org" -> "Alex Smith" */
function nameFromEmail_(email) {
  const local = String(email).split('@')[0].replace(/[0-9]+/g, '');
  const words = local.split(/[._\-+]+/).filter(Boolean);
  return words.map(w => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase()).join(' ').slice(0, 40);
}

/** Pulls Discord IDs (numbers of 15-25 digits) out of a comma-separated cell. Anything else is ignored. */
function idsFrom_(cell) {
  const found = String(cell === undefined || cell === null ? '' : cell).match(/\d{15,25}/g) || [];
  return found.filter((v, i, a) => a.indexOf(v) === i);
}

/** Event officers' Discord user IDs from the selected event row (max 10 so messages stay under Discord's size limit). */
function officerIds_(ev) {
  return idsFrom_(ev['Event Officers Discord IDs']).slice(0, 10);
}

/** Posts into an event's thread and @mentions its officers on the last line. */
function postEventMessage_(cfg, threadId, officers, content, mentions) {
  officers = officers || [];
  const users = ((mentions && mentions.users) || []).concat(officers).filter((v, i, a) => a.indexOf(v) === i);
  const text = officers.length ? content + '\n:busts_in_silhouette: ' + officers.map(u => '<@' + u + '>').join(' ') : content;
  postToThread_(cfg, threadId, text, { users: users, roles: (mentions && mentions.roles) || [] });
}

/** Config > Post Ping Role IDs: roles @mentioned when an event's forum post is made (max 10). */
function postPingRoles_(cfg) {
  return idsFrom_(cfg['Post Ping Role IDs']).slice(0, 10);
}

/** Thread id and officer IDs for an event, looked up in the Events tab. */
function eventDiscordInfo_(eventId) {
  const sh = ss_().getSheetByName(TAB.EVENTS);
  ensureEventColumns_(sh);
  const map = headerMap_(sh);
  if (sh.getLastRow() < 2) return { thread: '', officers: [] };
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (rows[i][map['Event ID'] - 1] === eventId) {
      return { thread: rows[i][map['Thread ID'] - 1], officers: idsFrom_(rows[i][map['Event Officers Discord IDs'] - 1]).slice(0, 10) };
    }
  }
  return { thread: '', officers: [] };
}

/** Puts the officers column immediately right of "Venue" (run from First-time setup only, so a column you later drag elsewhere stays where you put it). */
function placeOfficersColumn_(sheet) {
  placeColumnAfter_(sheet, 'Event Officers Discord IDs', 'Venue');
}

/** Moves a column so it sits immediately right of another (First-time setup only). */
function placeColumnAfter_(sheet, name, after) {
  const map = headerMap_(sheet);
  const c = map[name], a = map[after];
  if (!c || !a || c === a + 1) return;
  sheet.moveColumns(sheet.getRange(1, c, sheet.getMaxRows(), 1), a + 1);   // index counts columns before the move
}

/** Setup message about time zones: all dates and times use the script's time zone, so it must match the club's and the sheet's. */
function timeZoneMessage_(ss) {
  const script = Session.getScriptTimeZone();
  let sheet = '';
  try { sheet = ss.getSpreadsheetTimeZone(); } catch (e) { /* not available */ }
  if (sheet && sheet !== script) {
    return '⚠ Time zones differ: the script uses ' + script + ' but this spreadsheet uses ' + sheet + '. ' +
      'Set both to your club\'s time zone (Apps Script editor > Project Settings, and File > Settings in this sheet), then run First-time setup again.';
  }
  return 'Time zone: ' + script + '. If that is not your club\'s time zone, change it in the Apps Script editor > Project Settings ' +
    'and in File > Settings in this sheet.';
}

/** Deletes retired columns by header name (data in them is lost). */
function dropColumns_(sheet, names) {
  names.forEach(n => {
    const c = headerMap_(sheet)[n];
    if (c) sheet.deleteColumn(c);
  });
}

/**
 * Months semesters start, from Config > Semester Start Months. Blank = [1, 7]; "none" = [] (no semesters).
 * Throws on anything else that isn't a list of months 1-12.
 */
function semesterStarts_(cfg) {
  const raw = String((cfg && cfg['Semester Start Months']) || '').trim();
  if (!raw) return [1, 7];
  if (raw.toLowerCase() === 'none') return [];
  const parts = raw.split(/[,;\s]+/).filter(Boolean);
  const months = parts.map(Number);
  if (!months.length || months.some(m => !Number.isInteger(m) || m < 1 || m > 12)) {
    throw new Error('Config > Semester Start Months must be months 1-12 separated by commas (e.g. 1,7), or none. It is "' + raw + '".');
  }
  return months.filter((m, i) => months.indexOf(m) === i).sort((a, b) => a - b);
}

/**
 * The event's semester as a string ('1', '2', ...), or '' when Semester Start Months is none.
 * The row's Semester override wins; otherwise the last start month on or before the event's month
 * (months before the first start belong to the last semester).
 */
function semesterFor_(date, override, cfg) {
  const starts = semesterStarts_(cfg);
  if (!starts.length) return '';
  if (override && String(override).trim()) return String(override).trim();
  const n = starts.filter(m => m <= Number(fmt_(date, 'M'))).length;
  return String(n || starts.length);
}

/** Config labels of the forum tags an event should get, e.g. ['Semester 1', '2027'] (no semester tag when semesters are off). */
function tagLabelsFor_(ev, cfg) {
  const sem = semesterFor_(ev['Date'], ev['Semester (optional)'], cfg);
  return (sem ? ['Semester ' + sem] : []).concat([fmt_(ev['Date'], 'yyyy')]);
}

/** Adds blank "Tag: ..." rows to Config (if not there already) so the user only has to paste the ID. */
function addConfigTagRows_(labels) {
  const sh = ss_().getSheetByName(TAB.CONFIG);
  const have = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues().map(r => String(r[0]).trim());
  let added = false;
  labels.forEach(l => {
    const key = 'Tag: ' + l;
    if (have.indexOf(key) >= 0) return;
    sh.appendRow([key, '', 'Optional. Discord forum tag ID. Create a tag named "' + l + '" in the forum channel, then paste its ID here.']);
    added = true;
  });
  if (added) layoutConfig_(sh);                                               // moves the new rows up next to the other Tag rows
}

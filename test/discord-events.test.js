'use strict';
// Discord Scheduled Events on the public server (bot token). Run: npm test
const test = require('node:test');
const assert = require('node:assert');
const { loadCodeGs } = require('./gas-stubs');

const GUILD = '999999999999999999';
const EVENTS_URL = 'https://discord.com/api/v10/guilds/' + GUILD + '/scheduled-events';

function setConfig(h, values) {
  const cfg = h.ss.getSheetByName('Config');
  const rows = cfg.getRange(1, 1, cfg.getLastRow(), 1).getValues().map(r => r[0]);
  Object.keys(values).forEach(k => {
    const i = rows.indexOf(k);
    if (i < 0) cfg.appendRow([k, values[k], '']); else cfg.getRange(i + 1, 2).setValue(values[k]);
  });
}

/** Sheet set up with the feature on; returns helpers to add rows and read cells. */
function setup(opts) {
  opts = opts || {};
  const h = loadCodeGs();
  h.ctx.setupSheets();
  setConfig(h, { 'Discord Events Server ID': GUILD });
  if (opts.token !== false) h.props.DISCORD_BOT_TOKEN = 'TEST_TOKEN';
  let nextId = 700000000000000000n;
  h.setFetchResponder(rec => (rec.method === 'post' ? { code: 200, body: JSON.stringify({ id: String(nextId++) }) } : { code: 200, body: '{}' }));
  const events = h.ss.getSheetByName('Events');
  const em = h.ctx.headerMap_(events);
  const today = h.ctx.startOfDay_(new Date());
  let row = 1;
  const add = vals => {
    row++;
    const v = Object.assign({ 'Status': 'Created', 'Start Time': '6:00 pm', 'End Time': '8:00 pm', 'Venue': 'Hall A' }, vals);
    Object.keys(v).forEach(k => events.getRange(row, em[k]).setValue(v[k]));
    return row;
  };
  const get = (r, col) => events.getRange(r, em[col]).getValue();
  const set = (r, col, val) => events.getRange(r, em[col]).setValue(val);
  const botCalls = () => h.fetches.filter(f => f.url.startsWith('https://discord.com/api/v10/'));
  return { h, events, em, today, add, get, set, botCalls };
}

test('discordEventPayload_ builds a public-safe external event in Adelaide time', () => {
  const { h } = setup();
  const ev = {
    'Event Name': 'Quiz Night', 'Date': new Date(2027, 2, 12), 'Start Time': '6:00 pm', 'End Time': '8:30 pm',
    'Venue': 'Hall A', 'Public Description': '  Bring a pen  ', 'Folder': 'https://drive.google.com/secret',
  };
  const r = h.ctx.discordEventPayload_(ev);
  assert.strictEqual(r.payload.name, 'Quiz Night');
  assert.strictEqual(r.payload.entity_type, 3);
  assert.strictEqual(r.payload.privacy_level, 2);
  assert.strictEqual(r.payload.entity_metadata.location, 'Hall A');
  // 12 Mar 2027 is ACDT (UTC+10:30)
  assert.strictEqual(r.payload.scheduled_start_time, '2027-03-12T07:30:00.000Z');
  assert.strictEqual(r.payload.scheduled_end_time, '2027-03-12T10:00:00.000Z');
  assert.strictEqual(r.payload.description, 'Bring a pen');
  assert.doesNotMatch(JSON.stringify(r.payload), /drive\.google/);

  const noDesc = h.ctx.discordEventPayload_(Object.assign({}, ev, { 'Public Description': '', 'Venue': '' }));
  assert.ok(!('description' in noDesc.payload));
  assert.strictEqual(noDesc.payload.entity_metadata.location, 'TBA');

  const late = h.ctx.discordEventPayload_(Object.assign({}, ev, { 'Start Time': '10:00 pm', 'End Time': '1:00 am' }));
  assert.ok(late.end > late.start, 'end after midnight rolls to the next day');

  assert.ok(h.ctx.discordEventPayload_(Object.assign({}, ev, { 'Start Time': '' })).skip);
  assert.strictEqual(h.ctx.discordEventPayload_(Object.assign({}, ev, { 'Event Name': 'x'.repeat(150) })).payload.name.length, 100);
});

test('sync creates only in-window Created rows with a start time, then leaves them alone', () => {
  const s = setup();
  const soon = s.add({ 'Event Name': 'Soon', 'Date': s.h.ctx.addDays_(s.today, 5) });
  const far = s.add({ 'Event Name': 'Far', 'Date': s.h.ctx.addDays_(s.today, 30) });
  const draft = s.add({ 'Event Name': 'Draft', 'Date': s.h.ctx.addDays_(s.today, 3), 'Status': '' });
  const allDay = s.add({ 'Event Name': 'All day', 'Date': s.h.ctx.addDays_(s.today, 4), 'Start Time': '' });

  s.h.ctx.startClock_();
  const r = s.h.ctx.syncDiscordEvents_(s.h.ctx.getConfig_());
  s.h.ctx.flushLog_();

  const posts = s.botCalls().filter(f => f.method === 'post');
  assert.strictEqual(posts.length, 1);
  assert.strictEqual(posts[0].url, EVENTS_URL);
  assert.strictEqual(posts[0].headers.Authorization, 'Bot TEST_TOKEN');
  assert.strictEqual(posts[0].payload.name, 'Soon');
  assert.match(String(s.get(soon, 'Discord Event ID')), /^\d{18}$/);
  assert.ok(s.get(soon, 'Applied Discord Event'));
  assert.strictEqual(s.get(far, 'Discord Event ID'), '');
  assert.strictEqual(s.get(draft, 'Discord Event ID'), '');
  assert.strictEqual(s.get(allDay, 'Discord Event ID'), '');
  assert.strictEqual(r.counts.created, 1);
  assert.strictEqual(r.counts.skipped, 1);

  const log = s.h.ss.getSheetByName('Log').getRange(2, 1, 20, 7).getValues().filter(x => x[2] === 'discord events');
  assert.ok(log.some(x => x[3] === 'All day' && x[5] === 'skipped'), 'no-start-time skip is logged');
  assert.ok(log.some(x => x[4] === 'summary'), 'summary is logged');

  // second run: nothing changed -> no requests
  const before = s.botCalls().length;
  s.h.ctx.syncDiscordEvents_(s.h.ctx.getConfig_());
  assert.strictEqual(s.botCalls().length, before);
});

test('a change is PATCHed; a 404 recreates; Cancelled deletes and clears the ID', () => {
  const s = setup();
  const r = s.add({ 'Event Name': 'Soon', 'Date': s.h.ctx.addDays_(s.today, 5) });
  const cfg = () => s.h.ctx.getConfig_();
  s.h.ctx.startClock_();
  s.h.ctx.syncDiscordEvents_(cfg());
  const id = String(s.get(r, 'Discord Event ID'));

  // venue + description change -> PATCH to the same event
  s.set(r, 'Venue', 'Hall B');
  s.set(r, 'Public Description', 'Free pizza');
  s.h.ctx.syncDiscordEvents_(cfg());
  const patch = s.botCalls().filter(f => f.method === 'patch');
  assert.strictEqual(patch.length, 1);
  assert.strictEqual(patch[0].url, EVENTS_URL + '/' + id);
  assert.strictEqual(patch[0].payload.entity_metadata.location, 'Hall B');
  assert.strictEqual(patch[0].payload.description, 'Free pizza');

  // deleted in Discord by hand: PATCH 404 -> new event
  s.set(r, 'Venue', 'Hall C');
  s.h.setFetchResponder(rec => (rec.method === 'patch' ? { code: 404, body: '{"message":"Unknown Guild Scheduled Event"}' }
    : rec.method === 'post' ? { code: 200, body: '{"id":"811111111111111111"}' } : { code: 200, body: '{}' }));
  s.h.ctx.syncDiscordEvents_(cfg());
  assert.strictEqual(String(s.get(r, 'Discord Event ID')), '811111111111111111');

  // cancelled -> DELETE, ID cleared
  s.set(r, 'Status', 'Cancelled');
  s.h.setFetchResponder(() => ({ code: 204, body: '' }));
  s.h.ctx.syncDiscordEvents_(cfg());
  const del = s.botCalls().filter(f => f.method === 'delete');
  assert.strictEqual(del.length, 1);
  assert.strictEqual(del[0].url, EVENTS_URL + '/811111111111111111');
  assert.strictEqual(s.get(r, 'Discord Event ID'), '');
});

test('an event moved out of the window keeps being updated rather than recreated', () => {
  const s = setup();
  const r = s.add({ 'Event Name': 'Soon', 'Date': s.h.ctx.addDays_(s.today, 5) });
  s.h.ctx.startClock_();
  s.h.ctx.syncDiscordEvents_(s.h.ctx.getConfig_());
  s.set(r, 'Date', s.h.ctx.addDays_(s.today, 40));
  s.h.ctx.syncDiscordEvents_(s.h.ctx.getConfig_());
  assert.strictEqual(s.botCalls().filter(f => f.method === 'patch').length, 1);
  assert.strictEqual(s.botCalls().filter(f => f.method === 'post').length, 1);
});

test('without a bot token nothing is sent, and the daily job still runs', () => {
  const s = setup({ token: false });
  s.add({ 'Event Name': 'Soon', 'Date': s.h.ctx.addDays_(s.today, 5) });
  s.h.ctx.sendDueReminders();
  assert.strictEqual(s.botCalls().length, 0);
});

test('the daily job creates Discord events when set up', () => {
  const s = setup();
  const r = s.add({ 'Event Name': 'Soon', 'Date': s.h.ctx.addDays_(s.today, 5) });
  s.h.ctx.sendDueReminders();
  assert.strictEqual(s.botCalls().filter(f => f.method === 'post').length, 1);
  assert.ok(s.get(r, 'Discord Event ID'));
});

test('Discord errors are reported with a hint and logged as FAILED', () => {
  const s = setup();
  s.add({ 'Event Name': 'Soon', 'Date': s.h.ctx.addDays_(s.today, 5) });
  s.h.setFetchResponder(() => ({ code: 403, body: '{"message":"Missing Permissions"}' }));
  s.h.ctx.startClock_();
  const r = s.h.ctx.syncDiscordEvents_(s.h.ctx.getConfig_());
  s.h.ctx.flushLog_();
  assert.strictEqual(r.counts.failed, 1);
  assert.match(r.lines[0], /Create Events/);
  const log = s.h.ss.getSheetByName('Log').getRange(2, 1, 20, 7).getValues();
  assert.ok(log.some(x => x[2] === 'discord events' && x[5] === 'FAILED'));
});

test('Update adds the public Discord event when the events server was set up after the event was created', () => {
  const { h, today, add, get, botCalls } = setup();
  const r = add({ 'Event Name': 'Quiz Night', 'Date': h.ctx.addDays_(today, 3), 'Event ID': 'fold1', 'Status': 'Created',
    'Start Time': new Date(1899, 11, 30, 18, 0), 'End Time': new Date(1899, 11, 30, 20, 0) });
  const folderName = h.ctx.fmt_(h.ctx.addDays_(today, 3), 'yyyy-MM-dd') + ' Quiz Night';
  h.ctx.DriveApp = { getFolderById: () => ({ getName: () => folderName, setName: () => {}, moveTo: () => {}, getUrl: () => 'https://f',
    getParents: () => { let done = false; return { hasNext: () => !done, next: () => { done = true; return { getId: () => 'parent' }; } }; } }) };
  h.ctx.ensureParentFolder_ = () => ({ getId: () => 'parent' });
  h.select('Events', r);
  h.answer('YES');
  h.ctx.updateSelectedEvent();
  assert.ok(h.alerts.find(a => /added to the public Discord server/.test(a)), h.alerts.join('\n'));
  assert.strictEqual(botCalls().filter(c => c.method === 'post').length, 1);
  assert.match(String(get(r, 'Discord Event ID')), /^7/);
});

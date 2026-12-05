'use strict';
// Smoke tests for Code.gs. Run: npm test   (sets TZ=Australia/Adelaide so `new Date(y,m,d)` matches the script)
const test = require('node:test');
const assert = require('node:assert');
const { loadCodeGs } = require('./gas-stubs');

function setConfig(h, values) {
  const cfg = h.ss.getSheetByName('Config');
  const rows = cfg.getRange(1, 1, cfg.getLastRow(), 1).getValues().map(r => r[0]);
  Object.keys(values).forEach(k => {
    const i = rows.indexOf(k);
    if (i < 0) cfg.appendRow([k, values[k], '']); else cfg.getRange(i + 1, 2).setValue(values[k]);
  });
}

test('Code.gs loads and setupSheets creates every tab', () => {
  const h = loadCodeGs();
  h.ctx.setupSheets();
  ['Events', 'Timeline Template', 'Tasks', 'Config', 'Known External Events', 'Log', 'How to use', 'Dropdown Options']
    .forEach(n => assert.ok(h.ss.getSheetByName(n), 'missing tab ' + n));
  const ev = h.ss.getSheetByName('Events');
  assert.deepStrictEqual(Object.keys(h.ctx.headerMap_(ev)).sort(), Array.from(h.consts.EVENT_HEADERS).sort());
  assert.strictEqual(h.props.HELP_VERSION, h.consts.HELP_VERSION);
  // running it again must not duplicate Config rows
  h.ctx.setupSheets();
  const keys = h.ss.getSheetByName('Config').getRange(2, 1, 200, 1).getValues().map(r => r[0]).filter(Boolean);
  assert.strictEqual(new Set(keys).size, keys.length);
});

test('every HEADER_NOTES key is a real column header', () => {
  const h = loadCodeGs();
  const c = h.consts;
  const tabs = { Events: c.EVENT_HEADERS, Tasks: c.TASK_HEADERS, 'Timeline Template': c.TEMPLATE_HEADERS,
    Log: ['Time', 'Who', 'Action', 'Event', 'Step', 'Result', 'Detail'], 'Known External Events': ['Date', 'Event', 'Club'] };
  Object.keys(c.HEADER_NOTES).forEach(tab => Object.keys(c.HEADER_NOTES[tab]).forEach(k =>
    assert.ok(tabs[tab].includes(k), tab + ' note for unknown column "' + k + '"')));
});

test('pure helpers', () => {
  const { ctx } = loadCodeGs();
  assert.deepStrictEqual(Array.from(ctx.idsFrom_('123456789012345678, x, 123456789012345678 ,876543210987654321')),
    ['123456789012345678', '876543210987654321']);
  assert.deepStrictEqual(Array.from(ctx.timeParts_('6:30 pm')), [18, 30]);
  assert.deepStrictEqual(Array.from(ctx.timeParts_('12 am')), [0, 0]);
  assert.strictEqual(ctx.semesterFor_(new Date(2027, 2, 1), ''), '1');
  assert.strictEqual(ctx.semesterFor_(new Date(2027, 7, 1), ''), '2');
  assert.strictEqual(ctx.semesterFor_(new Date(2027, 7, 1), '1'), '1');
  assert.strictEqual(ctx.fmt_(ctx.addDays_(new Date(2027, 2, 12), -7), 'yyyy-MM-dd'), '2027-03-05');
  assert.strictEqual(ctx.webAppBase_({ 'Web App URL': 'https://script.google.com/macros/s/ABC/exec?t=1' }), 'https://script.google.com/macros/s/ABC/exec');
  assert.strictEqual(ctx.webAppBase_({ 'Web App URL': 'https://script.google.com/macros/s/ABC' }), 'https://script.google.com/macros/s/ABC/exec');
  assert.strictEqual(ctx.nameFromEmail_('alex.smith2@club.org'), 'Alex Smith');
  const ns = ctx.normaliseTitleColour_('GREEN', '[POST] {{EVENT_NAME}}');
  assert.deepStrictEqual(Array.from(ns), ['[POST] {{EVENT_NAME}}', 'GREEN']);
});

test('buildChangePlan_ detects a moved date and a new venue', () => {
  const { ctx } = loadCodeGs();
  const ev = { 'Event Name': 'Quiz', Date: new Date(2027, 2, 19), 'Start Time': '', 'End Time': '', Venue: 'Hall B',
    'Applied Date': 'Friday 12 March 2027', 'Applied Start': '', 'Applied End': '', 'Applied Venue': 'Hall A' };
  const plan = ctx.buildChangePlan_(ev, new Date(2027, 2, 12));
  const byKey = {}; plan.changes.forEach(c => { byKey[c.key] = c; });
  assert.strictEqual(byKey.DATE.new, 'Friday 19 March 2027');
  assert.strictEqual(byKey.VENUE.old, 'Hall A');
  assert.strictEqual(byKey.VENUE.new, 'Hall B');
});

test('sendDueReminders posts to the event thread and pings only listed users', () => {
  const h = loadCodeGs();
  h.ctx.setupSheets();
  setConfig(h, { 'Discord Webhook URL': 'https://discord.com/api/webhooks/1/abc' });
  const events = h.ss.getSheetByName('Events');
  const em = h.ctx.headerMap_(events);
  const today = h.ctx.startOfDay_(new Date());
  events.getRange(2, em['Event Name']).setValue('Quiz Night');
  events.getRange(2, em['Date']).setValue(h.ctx.addDays_(today, 5));
  events.getRange(2, em['Status']).setValue('Created');
  events.getRange(2, em['Event ID']).setValue('FOLDER_ID_123');
  events.getRange(2, em['Thread ID']).setValue('333333333333333333');
  events.getRange(2, em['Event Officers Discord IDs']).setValue('444444444444444444');
  h.ctx.appendTaskRows_('FOLDER_ID_123', 'Quiz Night', [
    { task: 'Book room', owner: 'Sam', offset: -2, due: h.ctx.addDays_(today, 3), users: '555555555555555555', roles: '' },
    { task: 'Far away', owner: 'Sam', offset: 30, due: h.ctx.addDays_(today, 35), users: '', roles: '' },
  ]);

  h.ctx.sendDueReminders();

  const posts = h.fetches.filter(f => f.method === 'post' && f.url.includes('thread_id=333333333333333333'));
  assert.strictEqual(posts.length, 1);
  assert.strictEqual(h.fetches.filter(f => f.method === 'patch').length, 1, 'the forum post timeline was refreshed too');
  const body = posts[0].payload;
  assert.match(body.content, /Book room/);
  assert.doesNotMatch(body.content, /Far away/);
  assert.deepStrictEqual(body.allowed_mentions.parse, []);
  assert.deepStrictEqual(body.allowed_mentions.users.sort(), ['444444444444444444', '555555555555555555']);
  const log = h.ss.getSheetByName('Log').getRange(2, 1, 10, 7).getValues().filter(r => r[2] === 'reminders');
  assert.ok(log.length >= 1, 'reminder run was logged');
});

test('discordFetch_ retries a 429 using retry_after', () => {
  const h = loadCodeGs();
  h.ctx.setupSheets();
  let n = 0;
  h.setFetchResponder(() => (n++ === 0 ? { code: 429, body: '{"retry_after":0.5}' } : { code: 204, body: '' }));
  h.ctx.startClock_();
  const res = h.ctx.discordFetch_('https://discord.com/api/x', { method: 'post' });
  assert.strictEqual(res.getResponseCode(), 204);
  assert.strictEqual(h.fetches.length, 2);
});

test('blank or TBD times: TBD text in documents, all-day / +2h on the calendar, no Discord event', () => {
  const { ctx } = loadCodeGs();
  const base = { 'Event Name': 'Quiz', Date: new Date(2027, 2, 19), Venue: 'Hall B' };
  ['', 'TBD', ' tbd '].forEach(v => {
    const vars = ctx.placeholderValues_(Object.assign({}, base, { 'Start Time': v, 'End Time': v }));
    assert.strictEqual(vars['{{START_TIME}}'], 'Start time TBD');
    assert.strictEqual(vars['{{END_TIME}}'], 'End time TBD');
    assert.strictEqual(ctx.eventTimes_(Object.assign({}, base, { 'Start Time': v })).allDay, true);
    assert.ok(ctx.discordEventPayload_(Object.assign({}, base, { 'Start Time': v })).skip);
  });
  const real = ctx.placeholderValues_(Object.assign({}, base, { 'Start Time': new Date(1899, 11, 30, 18, 0), 'End Time': '8:30 pm' }));
  assert.strictEqual(real['{{START_TIME}}'], '6:00 PM');
  assert.strictEqual(real['{{END_TIME}}'], '8:30 PM');
  const t = ctx.eventTimes_(Object.assign({}, base, { 'Start Time': '6:00 pm', 'End Time': 'TBD' }));
  assert.strictEqual(t.allDay, false);
  assert.strictEqual(t.end.getHours(), 20);
});

test('buildChangePlan_ swaps "Start time TBD" for the real time once it is filled in', () => {
  const { ctx } = loadCodeGs();
  const ev = { 'Event Name': 'Quiz', Date: new Date(2027, 2, 19), 'Start Time': '6:00 pm', 'End Time': 'TBD', Venue: 'Hall B',
    'Applied Date': 'Friday 19 March 2027', 'Applied Start': 'Start time TBD', 'Applied End': 'End time TBD', 'Applied Venue': 'Hall B' };
  const plan = ctx.buildChangePlan_(ev, new Date(2027, 2, 19));
  assert.strictEqual(plan.changes.length, 1);
  assert.strictEqual(plan.changes[0].key, 'START');
  assert.strictEqual(plan.changes[0].old, 'Start time TBD');
  assert.strictEqual(plan.changes[0].new, '6:00 PM');
  assert.strictEqual(plan.warnings.length, 0);
});

test('log rows are written before a long wait and once the oldest is 15 s old, not only at the end', () => {
  const h = loadCodeGs();
  h.ctx.setupSheets();
  const logRows = () => { const sh = h.ss.getSheetByName('Log'); return sh ? sh.getLastRow() - 1 : 0; };
  const before = logRows();
  h.ctx.startClock_();
  h.ctx.log_('test', '', 'a', 'ok', '');
  assert.strictEqual(logRows(), before);            // short work: still queued
  h.ctx.sleepWithin_(3000);
  assert.strictEqual(logRows(), before + 1);        // written before the wait
  h.ctx.log_('test', '', 'b', 'ok', '');
  const realNow = Date.now;
  try {
    Date.now = () => realNow() + 16000;
    h.ctx.log_('test', '', 'c', 'ok', '');
  } finally { Date.now = realNow; }
  assert.strictEqual(logRows(), before + 3);        // oldest queued row was 15 s+ old
});

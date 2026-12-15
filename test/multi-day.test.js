'use strict';
// Multi-day events (End Date column). Run: npm test
const test = require('node:test');
const assert = require('node:assert');
const { loadCodeGs } = require('./gas-stubs');

const FRI = new Date(2027, 2, 5), SUN = new Date(2027, 2, 7);       // Fri 5 - Sun 7 March 2027
const hackathon = extra => Object.assign({ 'Event Name': 'Hackathon', 'Date': FRI, 'End Date': SUN,
  'Start Time': '6:00 pm', 'End Time': '4:00 pm', 'Venue': 'Hall A' }, extra);
const local = d => [d.getFullYear(), d.getMonth() + 1, d.getDate(), d.getHours(), d.getMinutes()];

function setConfig(h, values) {
  const cfg = h.ss.getSheetByName('Config');
  const rows = cfg.getRange(1, 1, cfg.getLastRow(), 1).getValues().map(r => r[0]);
  Object.keys(values).forEach(k => {
    const i = rows.indexOf(k);
    if (i < 0) cfg.appendRow([k, values[k], '']); else cfg.getRange(i + 1, 2).setValue(values[k]);
  });
}

/** One root folder holding year / Sem / event folders. */
function fakeDrive() {
  let n = 0;
  const byId = {};
  const iter = arr => { let i = 0; return { hasNext: () => i < arr.length, next: () => arr[i++] }; };
  const folder = (name, parent) => {
    const d = { id: 'fold' + String(++n).padStart(30, '0'), name, folders: [], parent,
      getId: () => d.id, getName: () => d.name, getUrl: () => 'https://drive/' + d.id, setName: x => { d.name = x; },
      moveTo: p => { d.parent.folders = d.parent.folders.filter(f => f !== d); d.parent = p; p.folders.push(d); },
      getParents: () => iter(d.parent ? [d.parent] : []),
      getFoldersByName: x => iter(d.folders.filter(f => f.name === x)), getFilesByName: () => iter([]),
      createFolder: x => { const c = folder(x, d); d.folders.push(c); return c; } };
    byId[d.id] = d;
    return d;
  };
  const root = folder('Events', null);
  return { root, DriveApp: { getFolderById: x => { if (!byId[x]) throw new Error('No item'); return byId[x]; } } };
}

/** Calendar that stores entries as { title, allDay, start, end } (all-day end exclusive, like Google's). */
function fakeCalendar(ctx) {
  const entries = new Map();
  let n = 0;
  const add = (title, allDay, start, end) => {
    if (!(end > start)) throw new Error('Event start date must be before event end date.');
    const id = 'cal' + (++n);
    const e = { title, allDay, start, end, location: '',
      getId: () => id, getTitle: () => e.title, setTitle: t => { e.title = t; }, setDescription: () => {}, setColor: () => {},
      setLocation: l => { e.location = l; }, getLocation: () => e.location, isAllDayEvent: () => e.allDay,
      getStartTime: () => e.start, getEndTime: () => e.end, getAllDayStartDate: () => e.start, getAllDayEndDate: () => e.end,
      setTime: (s, f) => { if (!(f > s)) throw new Error('bad range'); e.allDay = false; e.start = s; e.end = f; },
      setAllDayDate: d => { e.allDay = true; e.start = d; e.end = ctx.addDays_(d, 1); },
      setAllDayDates: (s, f) => { if (!(f > s)) throw new Error('bad range'); e.allDay = true; e.start = s; e.end = f; } };
    entries.set(id, e);
    return e;
  };
  const between = (s, f) => [...entries.values()].filter(e => e.start < f && e.end > s);
  const cal = {
    getName: () => 'Club', getEventById: id => entries.get(id) || null, getEvents: between,
    getEventsForDay: d => between(ctx.startOfDay_(d), ctx.addDays_(d, 1)),
    createEvent: (t, s, f, o) => { const e = add(t, false, s, f); e.location = o.location; return e; },
    createAllDayEvent: (t, s, f, o) => {
      const range = f instanceof Date;
      const e = add(t, true, s, range ? f : ctx.addDays_(s, 1));
      e.location = ((range ? o : f) || {}).location || '';
      return e;
    },
  };
  return { cal, entries, add };
}

function setup() {
  const h = loadCodeGs();
  h.ctx.setupSheets();
  const d = fakeDrive(), c = fakeCalendar(h.ctx);
  h.ctx.DriveApp = d.DriveApp;
  h.ctx.CalendarApp = { getCalendarById: id => (id === 'club' ? c.cal : null), EventColor: new Proxy({}, { get: (t, k) => String(k) }) };
  setConfig(h, { 'Root Folder ID': d.root.getId(), 'Club Calendar ID': 'club' });
  const sh = h.ss.getSheetByName('Events'), em = h.ctx.headerMap_(sh);
  const add = (vals, row) => {
    Object.keys(vals).forEach(k => sh.getRange(row || 2, em[k]).setValue(vals[k]));
    h.select('Events', row || 2);
  };
  const get = (col, row) => sh.getRange(row || 2, em[col]).getValue();
  const dues = () => {
    const t = h.ss.getSheetByName('Tasks'), tm = h.ctx.headerMap_(t), out = {};
    t.getRange(2, 1, h.ctx.lastDataRow_(t, tm['Event ID']) - 1, t.getLastColumn()).getValues()
      .forEach(r => { out[r[tm['Offset Days'] - 1]] = h.ctx.fmt_(r[tm['Due Date'] - 1], 'yyyy-MM-dd'); });
    return out;
  };
  h.answer('YES');
  return { h, c, d, sh, em, add, get, dues, entry: () => c.entries.get(get('Calendar Event ID')) };
}

test('date text: month and year are repeated only when they differ; blank, TBD or equal End Date is single-day', () => {
  const { ctx } = loadCodeGs();
  const text = (a, b) => ctx.dateText_({ 'Date': a, 'End Date': b });
  assert.strictEqual(text(FRI, SUN), 'Friday 5 – Sunday 7 March 2027');
  assert.strictEqual(text(new Date(2027, 3, 30), new Date(2027, 4, 2)), 'Friday 30 April – Sunday 2 May 2027');
  assert.strictEqual(text(new Date(2027, 11, 31), new Date(2028, 0, 2)), 'Friday 31 December 2027 – Sunday 2 January 2028');
  ['', undefined, 'TBD', FRI].forEach(end => {
    assert.strictEqual(text(FRI, end), 'Friday 5 March 2027');
    assert.strictEqual(ctx.endDateProblem_({ 'Date': FRI, 'End Date': end }), '');
  });
  // unusable values: reported to the user, treated as single-day by background jobs
  assert.match(ctx.endDateProblem_({ 'Date': FRI, 'End Date': 'Sunday' }), /not a real date/);
  assert.match(ctx.endDateProblem_({ 'Date': SUN, 'End Date': FRI }), /before the Date/);
  assert.strictEqual(text(SUN, FRI), 'Sunday 7 March 2027');
});

test('date and times: unknown times are left out; single-day text is as before', () => {
  const { ctx } = loadCodeGs();
  const when = extra => ctx.whenText_(hackathon(extra), 'EEE d MMM');
  assert.strictEqual(when({}), 'Fri 5 Mar, 6:00 pm – Sun 7 Mar, 4:00 pm');
  assert.strictEqual(when({ 'End Time': 'TBD' }), 'Fri 5 Mar, 6:00 pm – Sun 7 Mar');
  assert.strictEqual(when({ 'Start Time': '', 'End Time': '' }), 'Fri 5 Mar – Sun 7 Mar');
  const single = hackathon({ 'End Date': '', 'End Time': '8:00 pm' });
  assert.strictEqual(ctx.whenText_(single, 'EEE d MMM'), 'Fri 5 Mar, 6:00 pm – 8:00 pm');
  assert.match(ctx.buildDiscordContent_(single, 'X', {}, [], [], ''), /:calendar: Friday 5 March 2027, 6:00 pm – 8:00 pm {2}\|/);
  assert.match(ctx.buildDiscordContent_(hackathon(), 'X', {}, [], [], ''),
    /:calendar: Friday 5 March 2027, 6:00 pm – Sunday 7 March 2027, 4:00 pm {2}\|/);
});

test('eventTimes_: range, past midnight, missing times, daylight saving', () => {
  const { ctx } = loadCodeGs();
  let t = ctx.eventTimes_(hackathon());
  assert.deepStrictEqual([local(t.start), local(t.end)], [[2027, 3, 5, 18, 0], [2027, 3, 7, 16, 0]]);
  ['Start Time', 'End Time'].forEach(k => {
    t = ctx.eventTimes_(hackathon({ [k]: 'TBD' }));
    assert.strictEqual(t.allDay, true);
    assert.deepStrictEqual(local(t.lastDate), [2027, 3, 7, 0, 0]);
  });
  // single-day, finishing after midnight - on the night the clocks go back (4 April 2027) too
  t = ctx.eventTimes_(hackathon({ 'Date': new Date(2027, 3, 3), 'End Date': '', 'Start Time': '8:00 pm', 'End Time': '4:00 am' }));
  assert.deepStrictEqual(local(t.end), [2027, 4, 4, 4, 0]);
  t = ctx.eventTimes_(hackathon({ 'Date': new Date(2027, 3, 2), 'End Date': new Date(2027, 3, 4) }));
  assert.deepStrictEqual(local(t.end), [2027, 4, 4, 16, 0]);
  assert.strictEqual((t.end - t.start) / 3600000, 47);               // 46 hours on the clock, plus the extra one
});

test('public Discord event: real start and end; skipped until a multi-day event has an End Time', () => {
  const { ctx } = loadCodeGs();
  const r = ctx.discordEventPayload_(hackathon());
  assert.strictEqual(r.payload.scheduled_start_time, '2027-03-05T07:30:00.000Z');
  assert.strictEqual(r.payload.scheduled_end_time, '2027-03-07T05:30:00.000Z');
  assert.match(ctx.discordEventPayload_(hackathon({ 'End Time': '' })).skip, /no End Time/);
  assert.match(ctx.discordEventPayload_(hackathon({ 'Start Time': '' })).skip, /no Start Time/);
  // single-day fingerprint is unchanged, so events made by the older script are not edited
  assert.strictEqual(ctx.discordEventPayload_(hackathon({ 'End Date': '', 'End Time': '8:00 pm' })).fp,
    '["Hackathon","Hall A","2027-03-05T07:30:00.000Z","2027-03-05T09:30:00.000Z",""]');
});

test('public list keeps an event until its last day has passed', () => {
  const s = setup();
  const today = s.h.ctx.startOfDay_(new Date()), day = n => s.h.ctx.addDays_(today, n);
  s.add(hackathon({ 'Event Name': 'Ends today', 'Date': day(-2), 'End Date': today, 'Status': 'Created' }), 2);
  s.add(hackathon({ 'Event Name': 'Ended yesterday', 'Date': day(-3), 'End Date': day(-1), 'Status': 'Created' }), 3);
  s.add(hackathon({ 'Event Name': 'Starts in time', 'Date': day(14), 'End Date': day(16), 'Status': 'Created' }), 4);
  const names = Array.from(s.h.ctx.publicEvents_({}).shown, e => e['Event Name']);
  assert.deepStrictEqual(names, ['Ends today', 'Starts in time']);
  assert.match(s.h.ctx.buildPublicPayload_({}).embeds[0].description, /^\*\*\w+ \d+ \w+, 6:00 pm – \w+ \d+ \w+, 4:00 pm\*\*\nEnds today/);
});

test('clash check covers every day of both events', () => {
  const s = setup(), ctx = s.h.ctx, cfg = { 'Clash Calendar IDs': 'club' };
  s.c.add('Sat gig', false, new Date(2027, 2, 6, 19), new Date(2027, 2, 6, 21));
  s.c.add('Mon gig', false, new Date(2027, 2, 8, 9), new Date(2027, 2, 8, 10));
  const ext = s.h.ss.getSheetByName('Known External Events');
  ext.getRange(2, 1, 2, 3).setValues([[SUN, 'Fair', 'Uni'], [new Date(2027, 2, 8), 'Too late', '']]);
  s.add(hackathon(), 2);
  s.add({ 'Event Name': 'Camp', 'Date': SUN, 'End Date': new Date(2027, 2, 9), 'Status': 'Created' }, 3);
  s.add({ 'Event Name': 'After', 'Date': new Date(2027, 2, 8), 'Status': 'Created' }, 4);
  s.add({ 'Event Name': 'Off', 'Date': SUN, 'Status': 'Cancelled' }, 5);
  assert.deepStrictEqual(Array.from(ctx.findClashes_(cfg, hackathon(), 2, null)), [
    'Calendar "Club": Sat gig (Sat 6 Mar)',
    'Known external event: Fair (Uni) (Sun 7 Mar)',
    'Another event in this sheet: Camp (Sun 7 Mar – Tue 9 Mar)',
  ]);
  // a single-day event in the middle of someone else's range
  const one = Array.from(ctx.findClashes_({}, { 'Date': new Date(2027, 2, 6) }, 9, null));
  assert.deepStrictEqual(one, ['Another event in this sheet: Hackathon (Fri 5 Mar – Sun 7 Mar)']);
});

test('an unusable End Date stops Create and Update before anything happens', () => {
  const s = setup();
  s.add(hackathon({ 'End Date': new Date(2027, 2, 1) }));
  s.h.ctx.createSelectedEvent();
  assert.match(s.h.alerts.pop(), /End Date .* is before the Date/);
  assert.strictEqual(s.d.root.folders.length, 0);
  assert.strictEqual(s.get('Status'), '');

  s.add({ 'End Date': SUN });
  s.h.ctx.createSelectedEvent();
  assert.strictEqual(s.get('Status'), 'Created');
  const before = JSON.stringify(s.dues());
  s.add({ 'End Date': 'next week' });
  s.h.ctx.updateSelectedEvent();
  assert.match(s.h.alerts.pop(), /End Date cell is not a real date/);
  assert.strictEqual(JSON.stringify(s.dues()), before);
});

test('Create makes one calendar entry over the range; negative offsets count from the first day, positive from the last', () => {
  const s = setup();
  s.add(hackathon());
  s.h.ctx.createSelectedEvent();
  assert.deepStrictEqual([local(s.entry().start), local(s.entry().end)], [[2027, 3, 5, 18, 0], [2027, 3, 7, 16, 0]]);
  assert.strictEqual(s.get('Applied Date'), 'Friday 5 – Sunday 7 March 2027');
  assert.strictEqual(s.dues()['-7'], '2027-02-26');
  assert.strictEqual(s.dues()['1'], '2027-03-08');
  assert.strictEqual(s.h.ctx.fmt_(s.h.ctx.taskDue_(hackathon(), 0), 'yyyy-MM-dd'), '2027-03-05');
  s.h.ctx.updateSelectedEvent();
  assert.match(s.h.alerts.pop(), /Nothing has changed/);
});

test('Create with no times makes an all-day range; a late finish no longer ends before it starts', () => {
  let s = setup();
  s.add(hackathon({ 'Start Time': '', 'End Time': '' }));
  s.h.ctx.createSelectedEvent();
  assert.strictEqual(s.entry().allDay, true);
  assert.deepStrictEqual([local(s.entry().start), local(s.entry().end)], [[2027, 3, 5, 0, 0], [2027, 3, 8, 0, 0]]);
  s = setup();
  s.add(hackathon({ 'End Date': '', 'Start Time': '8:00 pm', 'End Time': '1:00 am' }));
  s.h.ctx.createSelectedEvent();
  assert.deepStrictEqual(local(s.entry().end), [2027, 3, 6, 1, 0]);
});

test('Update after changing only End Date: clash check, dry run, tasks, calendar and note; folder keeps its name; and back again', () => {
  const s = setup();
  setConfig(s.h, { 'Discord Webhook URL': 'https://discord.com/api/webhooks/1/abc',
    'Tag: Semester 1': '100000000000000001', 'Tag: 2027': '100000000000000002' });
  s.add(hackathon({ 'End Date': '', 'Start Time': '', 'End Time': '' }));
  s.h.ctx.createSelectedEvent();
  s.add({ 'Event Name': 'Sunday thing', 'Date': SUN, 'Status': 'Created' }, 3);
  const folderName = () => s.h.ctx.DriveApp.getFolderById(s.get('Event ID')).getName();
  const day1 = folderName();

  s.add({ 'End Date': SUN });
  s.h.alerts.length = 0; s.h.fetches.length = 0;
  s.h.ctx.updateSelectedEvent();
  assert.ok(s.h.alerts.some(a => /Possible clash on Fri 5 Mar 2027 – Sun 7 Mar 2027[\s\S]*Sunday thing/.test(a)), s.h.alerts.join('\n'));
  assert.ok(s.h.alerts.some(a => /Date: "Friday 5 March 2027" → "Friday 5 – Sunday 7 March 2027"/.test(a)));
  const report = s.h.alerts.pop();
  assert.match(report, /^Updated - /);
  assert.match(report, /✓ Calendar: all-day Fri 5 Mar – Sun 7 Mar/);
  assert.deepStrictEqual(local(s.entry().end), [2027, 3, 8, 0, 0]);
  assert.strictEqual(s.dues()['1'], '2027-03-08');
  assert.strictEqual(folderName(), day1);
  const note = s.h.fetches.find(f => f.method === 'post' && /Event updated/.test(f.payload.content));
  assert.match(note.payload.content, /Task due dates have been updated/);

  s.add({ 'End Date': '' });
  s.h.ctx.updateSelectedEvent();
  assert.match(s.h.alerts.pop(), /✓ Calendar: all-day Fri 5 Mar,/);
  assert.deepStrictEqual(local(s.entry().end), [2027, 3, 6, 0, 0]);
  assert.strictEqual(s.dues()['1'], '2027-03-06');
  s.h.ctx.updateSelectedEvent();
  assert.match(s.h.alerts.pop(), /Nothing has changed/);
});

test('swapping a single date for a range that contains it is safe to repeat; times still swap correctly', () => {
  const { ctx } = loadCodeGs();
  let text = 'When: Sunday 7 March 2027, 1:00 PM to 11:00 PM';
  ctx.swapText_ = (t, find, repl) => { const n = text.split(find).length - 1; text = text.split(find).join(repl); return n; };
  ctx.countText_ = (t, find) => text.split(find).length - 1;
  const date = [{ key: 'DATE', label: 'Date', old: 'Sunday 7 March 2027', new: 'Friday 5 – Sunday 7 March 2027' }];
  for (let i = 0; i < 2; i++) {
    const r = ctx.applyChanges_({}, date);
    assert.strictEqual(text, 'When: Friday 5 – Sunday 7 March 2027, 1:00 PM to 11:00 PM');
    assert.deepStrictEqual([r.found[0], r.problems.length], [1, 0]);
  }
  ctx.applyChanges_({}, [{ key: 'DATE', label: 'Date', old: date[0].new, new: date[0].old }]);
  assert.match(text, /^When: Sunday 7 March 2027,/);
});

test('an older sheet gets End Date next to Date', () => {
  const s = setup();
  const list = s.sh.getRange(1, 1, 1, s.sh.getLastColumn()).getValues()[0];
  assert.strictEqual(list.indexOf('End Date'), list.indexOf('Date') + 1);
});

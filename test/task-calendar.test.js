'use strict';
// Config "Remove Done Tasks From Calendar": entries of done tasks come off the calendar, the event's own entry stays. Run: npm test
const test = require('node:test');
const assert = require('node:assert');
const { loadCodeGs } = require('./gas-stubs');

const CAL = 'club@group.calendar.google.com';

/** In-memory calendar; fail.delete makes deleteEvent throw that message. */
function fakeCalendar() {
  const entries = new Map(), fail = { delete: '' };
  let n = 0;
  const add = (title, date) => {
    const id = 'cal' + (++n);
    const e = {
      title, date, getId: () => id, getTitle: () => e.title, getAllDayStartDate: () => e.date,
      setTitle: t => { e.title = t; }, setAllDayDate: d => { e.date = d; }, setDescription: () => {}, setColor: () => {},
      deleteEvent: () => { if (fail.delete) throw new Error(fail.delete); entries.delete(id); },
    };
    entries.set(id, e);
    return e;
  };
  return { fail, add, titles: () => [...entries.values()].map(e => e.title).sort(),
    cal: { getEventById: id => entries.get(id) || null, createAllDayEvent: add } };
}

/** One Created event with its own calendar entry and three synced tasks (A, B, C). */
function setup(setting) {
  const h = loadCodeGs();
  h.ctx.setupSheets();
  const cfgSheet = h.ss.getSheetByName('Config');
  const set = (k, v) => {
    const i = cfgSheet.getRange(1, 1, cfgSheet.getLastRow(), 1).getValues().findIndex(r => r[0] === k);
    assert.ok(i >= 0, k + ' is on the Config tab');
    cfgSheet.getRange(i + 1, 2).setValue(v);
  };
  set('Club Calendar ID', CAL);
  if (setting !== undefined) set('Remove Done Tasks From Calendar', setting);
  const c = fakeCalendar();
  h.ctx.CalendarApp = { getCalendarById: id => (id === CAL ? c.cal : null), EventColor: {} };

  const today = h.ctx.startOfDay_(new Date());
  const sh = h.ss.getSheetByName('Events'), em = h.ctx.headerMap_(sh);
  const put = (col, v) => sh.getRange(2, em[col]).setValue(v);
  put('Event Name', 'Quiz'); put('Date', h.ctx.addDays_(today, 10)); put('Status', 'Created'); put('Event ID', 'EV1');
  put('Calendar Event ID', c.add('EVENT Quiz', today).getId());
  h.ctx.appendTaskRows_('EV1', 'Quiz', ['A', 'B', 'C'].map((t, i) => ({
    task: t, owner: '', offset: i, due: h.ctx.addDays_(today, i), users: '', roles: '', calTitle: t + ' {{EVENT_NAME}}', colour: '' })));
  const tasks = h.ss.getSheetByName('Tasks'), tm = h.ctx.headerMap_(tasks);
  const cell = (row, col) => tasks.getRange(row, tm[col]);
  const sync = () => h.ctx.syncTaskCalendar_(h.ctx.getConfig_(), 'EV1', 'Quiz', '');
  h.ctx.startClock_();
  assert.strictEqual(sync().created, 3);
  return { h, c, set, put, cell, sync, sweep: () => h.ctx.syncDoneTasks_(h.ctx.getConfig_()) };
}

const ALL = ['A Quiz', 'B Quiz', 'C Quiz', 'EVENT Quiz'];
const WITHOUT_A = ['B Quiz', 'C Quiz', 'EVENT Quiz'];

test('off (the default), blank or unknown: done tasks stay on the calendar', () => {
  for (const v of [undefined, 'off', '', 'maybe']) {
    const s = setup(v);
    s.h.ctx.markTaskDone(s.cell(2, 'Task ID').getValue(), 'Sam');
    assert.strictEqual(s.sweep(), null);
    s.sync();
    assert.deepStrictEqual(s.c.titles(), ALL);
  }
});

test('on: Mark done removes only that task\'s entry; the event stays', () => {
  for (const v of ['on', 'ON', 'yes', true]) {
    const s = setup(v);
    s.h.ctx.markTaskDone(s.cell(2, 'Task ID').getValue(), 'Sam');
    assert.deepStrictEqual(s.c.titles(), WITHOUT_A);
    assert.strictEqual(s.cell(2, 'Calendar Event ID').getValue(), 'removed');
  }
});

test('on: ticks on the Tasks tab are picked up by the 8am job and the menu; unticking puts the entry back once', () => {
  const s = setup('on');
  s.cell(2, 'Done').setValue(true);
  s.h.ctx.sendDueReminders();
  assert.deepStrictEqual(s.c.titles(), WITHOUT_A);
  s.cell(2, 'Done').setValue(false);
  s.h.ctx.refreshTaskStatusNow();
  assert.match(s.h.alerts.pop(), /Task calendar: 0 done task\(s\) removed, 1 put back/);
  assert.deepStrictEqual(s.c.titles(), ALL);
  const again = s.sweep();
  assert.strictEqual(again.removed + again.restored, 0);
  assert.deepStrictEqual(s.c.titles(), ALL);
});

test('an unticked task of a cancelled event is not put back', () => {
  const s = setup('on');
  s.cell(2, 'Done').setValue(true);
  s.sweep();
  s.cell(2, 'Done').setValue(false);
  s.put('Status', 'Cancelled');
  assert.strictEqual(s.sweep().restored, 0);
  assert.deepStrictEqual(s.c.titles(), WITHOUT_A);
});

test('re-sync removes done tasks and does not recreate them, until the setting is switched off', () => {
  const s = setup('on');
  s.cell(2, 'Done').setValue(true);
  assert.strictEqual(s.sync().removed, 1);
  const r = s.sync();
  assert.deepStrictEqual([r.created, r.updated, r.removed], [0, 2, 0]);
  assert.deepStrictEqual(s.c.titles(), WITHOUT_A);
  s.set('Remove Done Tasks From Calendar', 'off');
  assert.strictEqual(s.sync().created, 1);
  assert.deepStrictEqual(s.c.titles(), ALL);
});

test('a calendar error keeps the ID for a retry and the task is still marked done; an entry already gone counts as removed', () => {
  const s = setup('on');
  const id = s.cell(2, 'Calendar Event ID').getValue();
  s.c.fail.delete = 'Action not allowed';
  assert.match(s.h.ctx.markTaskDone(s.cell(2, 'Task ID').getValue(), 'Sam'), /Marked done/);
  assert.strictEqual(s.cell(2, 'Done').getValue(), true);
  assert.strictEqual(s.cell(2, 'Calendar Event ID').getValue(), id);
  assert.strictEqual(s.sweep().problems.length, 1);
  s.c.fail.delete = 'The calendar event does not exist, or it has already been deleted.';
  assert.strictEqual(s.sweep().removed, 1);
  assert.strictEqual(s.cell(2, 'Calendar Event ID').getValue(), 'removed');
});

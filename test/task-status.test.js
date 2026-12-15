'use strict';
// Live task status: forum post timeline markers/progress, Open Tasks column, refresh at 8am / Mark done. Run: npm test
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

/** Sheet with Discord set up and one Created event per entry of `events` ({ name, id, thread, tasks: [{task, days, done}] }). */
function setup(events) {
  const h = loadCodeGs();
  h.ctx.setupSheets();
  setConfig(h, { 'Discord Webhook URL': 'https://discord.com/api/webhooks/1/abc', 'Web App URL': 'https://script.google.com/macros/s/XYZ/exec' });
  const sh = h.ss.getSheetByName('Events');
  const em = h.ctx.headerMap_(sh);
  const today = h.ctx.startOfDay_(new Date());
  events.forEach((e, i) => {
    const row = i + 2;
    sh.getRange(row, em['Event Name']).setValue(e.name);
    sh.getRange(row, em['Date']).setValue(h.ctx.addDays_(today, e.eventDays === undefined ? 10 : e.eventDays));
    sh.getRange(row, em['Status']).setValue(e.status || 'Created');
    sh.getRange(row, em['Event ID']).setValue(e.id);
    if (e.thread) sh.getRange(row, em['Thread ID']).setValue(e.thread);
    h.ctx.appendTaskRows_(e.id, e.name, e.tasks.map(t => ({ task: t.task, owner: '', offset: t.days, due: h.ctx.addDays_(today, t.days), users: '', roles: '' })));
    const tasks = h.ss.getSheetByName('Tasks');
    const tm = h.ctx.headerMap_(tasks);
    const last = h.ctx.lastDataRow_(tasks, tm['Event ID']);
    tasks.getRange(2, 1, last - 1, tasks.getLastColumn()).getValues().forEach((r, j) => {
      const t = e.tasks.find(x => r[tm['Event ID'] - 1] === e.id && x.task === r[tm['Task'] - 1]);
      if (t && t.done) tasks.getRange(j + 2, tm['Done']).setValue(true);
    });
  });
  const cell = (row, col) => sh.getRange(row, em[col]);
  const patches = () => h.fetches.filter(f => f.method === 'patch');
  return { h, sh, em, cell, patches, today };
}

const EV = { 'Date': new Date(2027, 2, 12), 'Start Time': '', 'End Time': '', 'Venue': '', 'Event Officers Discord IDs': '' };

test('timeline shows done / overdue / open markers and a progress count', () => {
  const { ctx } = loadCodeGs();
  const today = ctx.startOfDay_(new Date());
  const text = ctx.buildDiscordContent_(EV, 'Quiz', {}, [
    { task: 'Old done', due: ctx.addDays_(today, -3), done: true, taskId: 'a' },
    { task: 'Late', due: ctx.addDays_(today, -1), taskId: 'b' },
    { task: 'Today', due: today, taskId: 'c' },
    { task: 'Later', due: ctx.addDays_(today, 5), taskId: 'd' },
  ], [], 'https://x/exec');
  assert.match(text, /\*\*Timeline\*\* \(1\/4 done\)/);
  assert.match(text, /• ✅ ~~.*Old done~~/);
  assert.doesNotMatch(text, /t=a\b/);
  assert.match(text, /• ⚠️ .*Late — \[Mark done\]\(<https:\/\/x\/exec\?t=b>\)/);
  assert.match(text, /• ◽ .*Today — \[Mark done\]/, 'due today is open, not overdue');
  assert.match(text, /• ◽ .*Later/);
  assert.doesNotMatch(text, /❌/);
  assert.match(ctx.buildDiscordContent_(EV, 'Quiz', {}, [], []), /\*\*Timeline\*\*$/, 'no count without tasks');
});

test('2000-character limit keeps the links that fit, and keeps every task with the new markers', () => {
  const { ctx } = loadCodeGs();
  const today = ctx.startOfDay_(new Date());
  const timeline = Array.from({ length: 20 }, (_, i) => ({ task: 'Task ' + i, owner: 'Someone', due: ctx.addDays_(today, i - 5), taskId: 'x'.repeat(36), done: i < 2 }));
  const text = ctx.buildDiscordContent_(EV, 'Quiz', {}, timeline, [], 'https://script.google.com/macros/s/' + 'A'.repeat(70) + '/exec');
  assert.ok(text.length <= 2000);
  assert.match(text, /Task 2 \(Someone\) — \[Mark done\]/, 'the soonest open task has a link');
  assert.match(text, /\(2\/20 done\)/);
  assert.match(text, /⚠️ .*Task 2/);
  assert.match(text, /◽ .*Task 19/);
});

test('refresh edits the post once, then only again when something changed; Open Tasks cell text and colour', () => {
  const s = setup([{ name: 'Quiz Night', id: 'EV1', thread: '333333333333333333', tasks: [
    { task: 'Book room', days: -2 }, { task: 'Posters', days: 3 }, { task: 'Done one', days: -4, done: true },
  ] }]);
  const cfg = s.h.ctx.getConfig_();
  let r = s.h.ctx.refreshTaskStatus_(cfg);
  assert.strictEqual(r.counts.updated, 1);
  assert.strictEqual(s.patches().length, 1);
  assert.ok(s.patches()[0].url.includes('/messages/333333333333333333?thread_id=333333333333333333'));
  assert.match(s.patches()[0].payload.content, /\(1\/3 done\)/);
  assert.deepStrictEqual(Array.from(s.patches()[0].payload.allowed_mentions.parse), []);
  assert.ok(String(s.cell(2, 'Applied Post').getValue()), 'fingerprint stored');
  assert.strictEqual(s.cell(2, 'Open Tasks').getValue(), '2 open, 1 overdue');
  assert.strictEqual(s.cell(2, 'Open Tasks').getBackground(), '#f4cccc');

  r = s.h.ctx.refreshTaskStatus_(cfg);
  assert.strictEqual(r.counts.unchanged, 1);
  assert.strictEqual(s.patches().length, 1, 'no edit when nothing changed');

  const tasks = s.h.ss.getSheetByName('Tasks');
  const tm = s.h.ctx.headerMap_(tasks);
  tasks.getRange(2, tm['Done'], 3, 1).setValue(true);
  r = s.h.ctx.refreshTaskStatus_(cfg);
  assert.strictEqual(s.patches().length, 2, 'edited after tasks were ticked on the Tasks tab');
  assert.match(s.patches()[1].payload.content, /\(3\/3 done\)/);
  assert.strictEqual(s.cell(2, 'Open Tasks').getValue(), 'All done ✓');
  assert.strictEqual(s.cell(2, 'Open Tasks').getBackground(), '#d9ead3');
});

test('an archived thread is skipped without failing the run, and retried next time', () => {
  const s = setup([
    { name: 'Old', id: 'EV1', thread: '111111111111111111', tasks: [{ task: 'A', days: 2 }] },
    { name: 'New', id: 'EV2', thread: '222222222222222222', tasks: [{ task: 'B', days: 2 }] },
  ]);
  s.h.setFetchResponder(f => f.method === 'patch' && f.url.includes('111111111111111111')
    ? { code: 400, body: '{"message":"Thread is archived","code":50083}' } : null);
  const r = s.h.ctx.refreshTaskStatus_(s.h.ctx.getConfig_());
  assert.strictEqual(r.counts.skipped, 1);
  assert.strictEqual(r.counts.updated, 1);
  assert.strictEqual(r.counts.failed, 0);
  assert.ok(r.lines.some(l => /Old: ↷ .*archived/.test(l)));
  assert.strictEqual(String(s.cell(2, 'Applied Post').getValue()), '', 'not stored, so it is tried again');
  assert.ok(String(s.cell(3, 'Applied Post').getValue()));
  assert.strictEqual(s.cell(2, 'Open Tasks').getValue(), '1 open', 'the column is still written');

  s.h.setFetchResponder(() => null);
  s.h.ctx.refreshTaskStatus_(s.h.ctx.getConfig_());
  assert.strictEqual(s.patches().filter(f => f.url.includes('111111111111111111')).length, 2);
});

test('other Discord errors are reported as failed, not thrown', () => {
  const s = setup([{ name: 'Quiz', id: 'EV1', thread: '111111111111111111', tasks: [{ task: 'A', days: 2 }] }]);
  s.h.setFetchResponder(f => f.method === 'patch' ? { code: 404, body: '{"code":10008}' } : null);
  const r = s.h.ctx.refreshTaskStatus_(s.h.ctx.getConfig_());
  assert.strictEqual(r.counts.failed, 1);
  assert.match(r.lines[0], /⚠/);
});

test('scope: finished events whose last task was due a week ago, and non-Created events, are left alone', () => {
  const s = setup([
    { name: 'Finished', id: 'EV1', thread: '111111111111111111', eventDays: -20, tasks: [{ task: 'A', days: -10, done: true }] },
    { name: 'Recent done', id: 'EV2', thread: '222222222222222222', eventDays: -3, tasks: [{ task: 'B', days: -3, done: true }] },
    { name: 'Post-event open', id: 'EV3', thread: '333333333333333333', eventDays: -20, tasks: [{ task: 'Feedback', days: -10 }] },
    { name: 'Cancelled', id: 'EV4', thread: '444444444444444444', status: 'Cancelled', tasks: [{ task: 'D', days: 2 }] },
  ]);
  s.h.ctx.refreshTaskStatus_(s.h.ctx.getConfig_());
  const edited = s.patches().map(f => f.url.match(/messages\/(\d+)/)[1]);
  assert.deepStrictEqual(edited.sort(), ['222222222222222222', '333333333333333333']);
  assert.strictEqual(s.cell(5, 'Open Tasks').getValue(), '');
});

test('Mark done refreshes the post timeline and the Open Tasks cell straight away', () => {
  const s = setup([{ name: 'Quiz Night', id: 'EV1', thread: '333333333333333333', tasks: [{ task: 'Book room', days: 2 }, { task: 'Posters', days: 3 }] }]);
  const tasks = s.h.ss.getSheetByName('Tasks');
  const tm = s.h.ctx.headerMap_(tasks);
  const taskId = tasks.getRange(2, tm['Task ID']).getValue();
  assert.match(s.h.ctx.markTaskDone(taskId, 'Sam'), /Marked done/);
  const patch = s.patches()[0];
  assert.ok(patch, 'first message edited');
  assert.match(patch.payload.content, /\(1\/2 done\)/);
  assert.match(patch.payload.content, /✅ ~~.*Book room~~/);
  assert.strictEqual(s.cell(2, 'Open Tasks').getValue(), '1 open');
});

test('Open Tasks sits right after "Auto ->"; Applied Post is hidden plain text', () => {
  const s = setup([]);
  assert.strictEqual(s.em['Open Tasks'], s.em['Auto ->'] + 1);
  assert.ok(s.h.consts.HEADER_NOTES.Events['Open Tasks']);
  assert.ok(s.h.consts.HEADER_NOTES.Events['Applied Post']);
});

test('a new post (0/6 done) slightly over the limit loses one link, not all of them', () => {
  const { ctx } = loadCodeGs();
  const today = ctx.startOfDay_(new Date());
  // latest first, to show links go by due date and not by position
  const timeline = Array.from({ length: 6 }, (_, i) => ({ task: 'Task ' + i, due: ctx.addDays_(today, 10 - i), taskId: 'id' + i + '-'.repeat(33) }));
  const base = 'https://script.google.com/macros/s/' + 'A'.repeat(73) + '/exec';
  const links = n => ({ folder: 'https://drive.google.com/' + 'f'.repeat(n) });
  const count = n => (ctx.buildDiscordContent_(EV, 'Quiz', links(n), timeline, [], base).match(/\[Mark done\]/g) || []).length;
  let n = 0;
  while (count(n) === 6) n++;
  const text = ctx.buildDiscordContent_(EV, 'Quiz', links(n), timeline, [], base);
  assert.ok(n > 0 && text.length <= 2000);
  assert.strictEqual(count(n), 5);
  assert.match(text, /\(0\/6 done\)/);
  assert.match(text, /Task 0$/m, 'the task due last goes without');
  assert.match(text, /Task 5 — \[Mark done\]/);
});

test('new Task IDs are short, unique and never look like a number to Sheets', () => {
  const { h } = setup([{ name: 'Quiz', id: 'E1', tasks: [{ task: 'A', days: 1 }, { task: 'B', days: 2 }] }]);
  const tasks = h.ss.getSheetByName('Tasks');
  const ids = tasks.getRange(2, h.ctx.headerMap_(tasks)['Task ID'], 2, 1).getValues().map(r => r[0]);
  ids.forEach(id => assert.match(id, /^t[0-9a-f]{11}$/));
  assert.notStrictEqual(ids[0], ids[1]);
});

test('file links in the post lose the usp parameter and nothing else', () => {
  const { ctx } = loadCodeGs();
  const u = 'https://docs.google.com/document/d/ID/edit';
  assert.strictEqual(ctx.shortDriveUrl_(u + '?usp=drivesdk'), u);
  assert.strictEqual(ctx.shortDriveUrl_(u + '?usp=drivesdk&resourcekey=0-a'), u + '?resourcekey=0-a');
  assert.strictEqual(ctx.shortDriveUrl_(u + '?resourcekey=0-a&usp=drivesdk'), u + '?resourcekey=0-a');
  assert.strictEqual(ctx.shortDriveUrl_(u + '?usp=drivesdk#gid=0'), u + '#gid=0');
  assert.strictEqual(ctx.shortDriveUrl_(u), u);
  assert.ok(ctx.buildDiscordContent_(EV, 'Quiz', { details: u + '?usp=drivesdk' }, [], []).includes('[Event Details](<' + u + '>)'));
});

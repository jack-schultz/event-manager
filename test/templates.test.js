'use strict';
// Optional templates / settings. Run: npm test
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

/** Minimal in-memory Drive: folders hold folders and files; templates are files that can be copied. */
function fakeDrive() {
  let n = 0;
  const byId = {};
  const id = p => p + String(++n).padStart(30, '0');
  const iter = arr => { let i = 0; return { hasNext: () => i < arr.length, next: () => arr[i++] }; };
  const file = name => {
    const f = { id: id('file'), name, getId: () => f.id, getName: () => f.name, getUrl: () => 'https://drive/' + f.id,
      makeCopy: (nm, folder) => { const c = file(nm); folder.files.push(c); return c; } };
    byId[f.id] = f;
    return f;
  };
  const folder = name => {
    const d = { id: id('fold'), name, folders: [], files: [], parent: null,
      getId: () => d.id, getName: () => d.name, getUrl: () => 'https://drive/' + d.id, setName: x => { d.name = x; },
      moveTo: p => {
        if (d.parent) d.parent.folders = d.parent.folders.filter(f => f !== d);
        d.parent = p; p.folders.push(d);
      },
      getParents: () => iter(d.parent ? [d.parent] : []),
      getFoldersByName: x => iter(d.folders.filter(f => f.name === x)),
      getFilesByName: x => iter(d.files.filter(f => f.name === x)),
      createFolder: x => { const c = folder(x); c.parent = d; d.folders.push(c); return c; } };
    byId[d.id] = d;
    return d;
  };
  const root = folder('Events');
  const templates = { doc: file('T doc'), slides: file('T slides'), form: file('T form'), sheet: file('T sheet') };
  const DriveApp = {
    getFolderById: x => { if (!byId[x]) throw new Error('No item with the given ID could be found'); return byId[x]; },
    getFileById: x => { if (!byId[x]) throw new Error('No item with the given ID could be found'); return byId[x]; },
  };
  return { DriveApp, root, templates };
}

function setup() {
  const h = loadCodeGs();
  h.ctx.setupSheets();
  const d = fakeDrive();
  h.ctx.DriveApp = d.DriveApp;
  const filled = [];
  ['replaceInDoc_', 'replaceInSlides_', 'replaceInForm_', 'replaceInSheet_'].forEach(fn => { h.ctx[fn] = id => filled.push(fn + ':' + id); });
  const events = h.ss.getSheetByName('Events');
  const em = h.ctx.headerMap_(events);
  const add = vals => {
    Object.keys(vals).forEach(k => events.getRange(2, em[k]).setValue(vals[k]));
    h.select('Events', 2);
  };
  const get = col => events.getRange(2, em[col]).getValue();
  return { h, d, filled, add, get };
}

test('every Config note starts with Required, Optional or Filled in by the script', () => {
  const { consts } = loadCodeGs();
  const required = [];
  consts.CONFIG_KEYS.forEach(k => {
    assert.match(k[2], /^(Required\.|Optional\.|Optional \(default [^)]+\)\.|Filled in by the script)/, k[0]);
    if (/^Required/.test(k[2])) required.push(k[0]);
  });
  assert.deepStrictEqual(required, ['Root Folder ID']);
});

test('Create with only Root Folder ID set makes the folder and no files', () => {
  const s = setup();
  setConfig(s.h, { 'Root Folder ID': s.d.root.getId() });
  s.add({ 'Event Name': 'Quiz Night', 'Date': new Date(2027, 2, 12) });
  s.h.ctx.createSelectedEvent();

  assert.strictEqual(s.get('Status'), 'Created', s.h.alerts.join('\n'));
  assert.match(String(s.get('Folder')), /^https:\/\/drive\//);
  ['Event Details', 'Slides', 'Feedback Form', 'Catering Order'].forEach(c => assert.strictEqual(s.get(c), '', c));
  const sem = s.d.root.folders[0].folders[0];
  assert.strictEqual(sem.folders[0].name, '2027-03-12 Quiz Night');
  assert.strictEqual(sem.folders[0].files.length, 0);
  assert.match(s.h.alerts.pop(), /^Event created/);
});

test('Create without Root Folder ID stops with a message', () => {
  const s = setup();
  s.add({ 'Event Name': 'Quiz Night', 'Date': new Date(2027, 2, 12) });
  s.h.ctx.createSelectedEvent();
  assert.match(s.h.alerts.pop(), /^Root Folder ID needed\nNothing was created/);
  assert.strictEqual(s.get('Status'), '');
});

test('Create skips a template that cannot be opened and makes the rest', () => {
  const s = setup();
  setConfig(s.h, {
    'Root Folder ID': s.d.root.getId(),
    'Slides Template ID': s.d.templates.slides.getId(),
    'Catering Order Template ID': 'nonexistent-template-id-000000000',
  });
  s.add({ 'Event Name': 'Quiz Night', 'Date': new Date(2027, 2, 12) });
  s.h.ctx.createSelectedEvent();

  assert.strictEqual(s.get('Status'), 'Created');
  assert.match(String(s.get('Slides')), /^https:\/\/drive\//);
  assert.strictEqual(s.get('Catering Order'), '');
  assert.strictEqual(s.get('Event Details'), '');
  assert.strictEqual(s.filled.length, 1);
  assert.match(s.filled[0], /^replaceInSlides_:/);
  const msg = s.h.alerts.pop();
  assert.match(msg, /Catering Order: the template could not be opened/);
});

test('Update adds a file whose template was set after the event was created', () => {
  const s = setup();
  setConfig(s.h, { 'Root Folder ID': s.d.root.getId() });
  s.add({ 'Event Name': 'Quiz Night', 'Date': new Date(2027, 2, 12) });
  s.h.ctx.createSelectedEvent();
  assert.strictEqual(s.get('Slides'), '');

  // nothing set, nothing changed
  s.h.ctx.updateSelectedEvent();
  assert.match(s.h.alerts.pop(), /Nothing has changed/);

  setConfig(s.h, { 'Slides Template ID': s.d.templates.slides.getId() });
  s.h.answer('YES');
  s.h.ctx.updateSelectedEvent();
  const dry = s.h.alerts.find(a => /Added from templates: Slides/.test(a));
  assert.ok(dry, 'dry run lists the file to add');
  assert.match(String(s.get('Slides')), /^https:\/\/drive\//);
  assert.match(s.h.alerts.pop(), /✓ Slides: added/);
});

test('the Discord post only links files that exist', () => {
  const { ctx } = loadCodeGs();
  const ev = { 'Date': new Date(2027, 2, 12), 'Start Time': '', 'End Time': '', 'Venue': '', 'Event Officers Discord IDs': '' };
  const text = ctx.buildDiscordContent_(ev, 'Quiz', ctx.linksFromEvent_({ 'Folder': 'https://f', 'Slides': 'https://s' }), []);
  assert.match(text, /\[Event folder\]\(<https:\/\/f>\)/);
  assert.match(text, /\[Slides\]\(<https:\/\/s>\)/);
  assert.doesNotMatch(text, /Event Details|Feedback form|Catering order/);
});

test('Update makes the Discord post when the webhook was set after the event was created', () => {
  const s = setup();
  setConfig(s.h, { 'Root Folder ID': s.d.root.getId() });
  s.add({ 'Event Name': 'Quiz Night', 'Date': new Date(2027, 2, 12) });
  s.h.ctx.createSelectedEvent();
  assert.strictEqual(s.get('Thread ID'), '');
  assert.strictEqual(s.h.fetches.length, 0);

  setConfig(s.h, {
    'Discord Webhook URL': 'https://discord.com/api/webhooks/1/abc', 'Discord Server ID': '555555555555555555',
    'Tag: Semester 1': '100000000000000001', 'Tag: 2027': '100000000000000002',
  });
  s.h.answer('YES');
  s.h.ctx.updateSelectedEvent();
  assert.ok(s.h.alerts.find(a => /Discord post: made now/.test(a)), 'dry run lists the post');
  const posts = s.h.fetches.filter(f => f.method === 'post' && f.url.startsWith('https://discord.com/api/webhooks/1/abc'));
  assert.strictEqual(posts.length, 1, 'one post, no separate "Event updated" note');
  assert.strictEqual(posts[0].payload.thread_name, '2027-03-12 Quiz Night');
  assert.deepStrictEqual(Array.from(posts[0].payload.applied_tags), ['100000000000000001', '100000000000000002']);
  assert.strictEqual(String(s.get('Thread ID')), '222222222222222222');
  assert.strictEqual(s.get('Discord Thread'), 'https://discord.com/channels/555555555555555555/222222222222222222');
  assert.match(s.h.alerts.pop(), /✓ Discord post: made/);

  s.h.ctx.updateSelectedEvent();
  assert.match(s.h.alerts.pop(), /Nothing has changed/);
});

test('Post Ping Role IDs are pinged when the post is made, but not when it is edited', () => {
  const s = setup();
  setConfig(s.h, {
    'Root Folder ID': s.d.root.getId(), 'Discord Webhook URL': 'https://discord.com/api/webhooks/1/abc',
    'Tag: Semester 1': '100000000000000001', 'Tag: 2027': '100000000000000002',
    'Post Ping Role IDs': '300000000000000001, 300000000000000002',
  });
  s.add({ 'Event Name': 'Quiz Night', 'Date': new Date(2027, 2, 12), 'Venue': 'Hall' });
  s.h.ctx.createSelectedEvent();
  const post = s.h.fetches.find(f => f.method === 'post' && f.payload && f.payload.thread_name);
  assert.match(post.payload.content, /<@&300000000000000001> <@&300000000000000002>/);
  assert.deepStrictEqual(Array.from(post.payload.allowed_mentions.roles), ['300000000000000001', '300000000000000002']);

  s.add({ 'Venue': 'Library' });
  s.h.answer('YES');
  s.h.ctx.updateSelectedEvent();
  const edit = s.h.fetches.find(f => f.method === 'patch');
  assert.match(edit.payload.content, /<@&300000000000000001>/);
  assert.ok(!edit.payload.allowed_mentions.roles, 'edits do not ping the roles again');
});

test('Update stops without posting when a tag ID is missing and the user says NO', () => {
  const s = setup();
  setConfig(s.h, { 'Root Folder ID': s.d.root.getId() });
  s.add({ 'Event Name': 'Quiz Night', 'Date': new Date(2027, 2, 12) });
  s.h.ctx.createSelectedEvent();
  setConfig(s.h, { 'Discord Webhook URL': 'https://discord.com/api/webhooks/1/abc' });
  s.h.answer('NO');
  s.h.ctx.updateSelectedEvent();
  assert.match(s.h.alerts.pop(), /^Discord tag needed/);
  assert.strictEqual(s.h.fetches.length, 0);
  assert.strictEqual(s.get('Thread ID'), '');
});

test('Update fills in the Discord Thread link when the Server ID was set later', () => {
  const s = setup();
  setConfig(s.h, { 'Root Folder ID': s.d.root.getId(), 'Discord Webhook URL': 'https://discord.com/api/webhooks/1/abc',
    'Tag: Semester 1': '100000000000000001', 'Tag: 2027': '100000000000000002' });
  s.add({ 'Event Name': 'Quiz Night', 'Date': new Date(2027, 2, 12) });
  s.h.ctx.createSelectedEvent();
  assert.strictEqual(s.get('Discord Thread'), '');
  setConfig(s.h, { 'Discord Server ID': '555555555555555555' });
  s.h.answer('YES');
  s.h.ctx.updateSelectedEvent();
  assert.strictEqual(s.get('Discord Thread'), 'https://discord.com/channels/555555555555555555/222222222222222222');
  assert.match(s.h.alerts.pop(), /✓ Discord Thread: link filled in/);
});

test('the forum post timeline has a Mark done link per task, and Update strikes out done tasks', () => {
  const s = setup();
  setConfig(s.h, {
    'Root Folder ID': s.d.root.getId(), 'Discord Webhook URL': 'https://discord.com/api/webhooks/1/abc',
    'Tag: Semester 1': '100000000000000001', 'Tag: 2027': '100000000000000002',
    'Web App URL': 'https://script.google.com/macros/s/XYZ/exec',
  });
  s.add({ 'Event Name': 'Quiz Night', 'Date': new Date(2027, 2, 12), 'Venue': 'Hall' });
  s.h.ctx.createSelectedEvent();
  const tasks = s.h.ss.getSheetByName('Tasks');
  const m = s.h.ctx.headerMap_(tasks);
  const rows = tasks.getRange(2, 1, s.h.ctx.lastDataRow_(tasks, m['Event ID']) - 1, tasks.getLastColumn()).getValues();
  assert.ok(rows.length > 0, 'template tasks were added');
  const post = s.h.fetches.find(f => f.method === 'post' && f.payload && f.payload.thread_name);
  rows.forEach(r => assert.ok(post.payload.content.includes(
    '[Mark done](<https://script.google.com/macros/s/XYZ/exec?t=' + r[m['Task ID'] - 1] + '>)'), 'link for ' + r[m['Task'] - 1]));

  tasks.getRange(2, m['Done']).setValue(true);
  s.add({ 'Venue': 'Library' });
  s.h.answer('YES');
  s.h.ctx.updateSelectedEvent();
  const edit = s.h.fetches.find(f => f.method === 'patch');
  assert.ok(edit.payload.content.includes('~~'), 'done task struck out');
  assert.ok(!edit.payload.content.includes('t=' + rows[0][m['Task ID'] - 1]), 'no link for the done task');
  assert.ok(edit.payload.content.includes('t=' + rows[1][m['Task ID'] - 1]), 'open tasks keep their link');
});

test('the forum post keeps the Mark done links that fit in 2000 characters, soonest due first', () => {
  const { ctx } = loadCodeGs();
  const ev = { 'Date': new Date(2027, 2, 12), 'Start Time': '', 'End Time': '', 'Venue': '', 'Event Officers Discord IDs': '' };
  const timeline = Array.from({ length: 20 }, (_, i) => ({ task: 'Task ' + i, owner: '', due: new Date(2027, 2, i + 1), taskId: 'x'.repeat(36) }));
  const text = ctx.buildDiscordContent_(ev, 'Quiz', {}, timeline, [], 'https://script.google.com/macros/s/' + 'A'.repeat(70) + '/exec');
  assert.ok(text.length <= 2000);
  assert.match(text, /Task 0 — \[Mark done\]\(<[^>]*\?t=x{36}>\)/);
  assert.match(text, /Task 19$/, 'the last task is listed whole, without a link');
  const linked = text.split('\n').filter(l => l.startsWith('•')).map(l => l.includes('[Mark done]'));
  assert.strictEqual(linked.length, 20);
  assert.ok(linked.lastIndexOf(true) < linked.indexOf(false), 'only the latest tasks go without');
});

test('a resumed Update still reports the rename and date move after the folder was already renamed', () => {
  const s = setup();
  setConfig(s.h, { 'Root Folder ID': s.d.root.getId(), 'Discord Webhook URL': 'https://discord.com/api/webhooks/1/abc',
    'Tag: Semester 1': '100000000000000001', 'Tag: 2027': '100000000000000002' });
  s.add({ 'Event Name': 'Quiz Night', 'Date': new Date(2027, 2, 12) });
  s.h.ctx.createSelectedEvent();

  // first Update: the "Event updated" note fails after the folder was renamed
  s.add({ 'Event Name': 'Trivia Night', 'Date': new Date(2027, 2, 19) });
  s.h.setFetchResponder(r => (r.method === 'post' ? { code: 400, body: '{"message":"nope"}' } : null));
  s.h.answer('YES');
  s.h.ctx.updateSelectedEvent();
  assert.match(s.h.alerts.pop(), /^Updated with problems/);
  assert.strictEqual(s.h.ctx.DriveApp.getFolderById(s.get('Event ID')).getName(), '2027-03-19 Trivia Night');

  // re-run: the folder name no longer shows the old name or date, but the note and dry run still do
  s.h.setFetchResponder(() => ({ code: 200, body: '{"id":"111111111111111111","channel_id":"222222222222222222"}' }));
  s.h.fetches.length = 0;
  s.h.ctx.updateSelectedEvent();
  assert.ok(s.h.alerts.find(a => /Name: "Quiz Night" → "Trivia Night"/.test(a)), 'dry run lists the rename');
  const note = s.h.fetches.find(f => f.method === 'post' && /Event updated/.test(f.payload.content));
  assert.match(note.payload.content, /Name: Quiz Night → Trivia Night/);
  assert.match(note.payload.content, /Task due dates have been updated/);
  assert.match(s.h.alerts.pop(), /^Updated - 2027-03-19/);
  assert.strictEqual(s.get('Update Progress'), '-');
});

test('buildChangePlan_ swaps the event name, falling back to the folder name for older events', () => {
  const { ctx } = loadCodeGs();
  const base = { 'Event Name': 'Trivia Night', Date: new Date(2027, 2, 19), 'Start Time': '', 'End Time': '', Venue: 'Hall',
    'Applied Date': 'Friday 19 March 2027', 'Applied Start': 'Start time TBD', 'Applied End': 'End time TBD', 'Applied Venue': 'Hall' };
  let plan = ctx.buildChangePlan_(Object.assign({ 'Applied Name': 'Quiz Night' }, base), new Date(2027, 2, 19), 'Quiz Night');
  assert.deepStrictEqual(Array.from(plan.changes, c => [c.key, c.old, c.new]), [['NAME', 'Quiz Night', 'Trivia Night']]);
  plan = ctx.buildChangePlan_(base, new Date(2027, 2, 19), 'Quiz Night');                 // no Applied Name yet
  assert.deepStrictEqual(Array.from(plan.changes, c => [c.key, c.old]), [['NAME', 'Quiz Night']]);
  plan = ctx.buildChangePlan_(base, new Date(2027, 2, 19));                               // nothing known: no swap, no warning
  assert.strictEqual(plan.changes.length, 0);
  assert.strictEqual(plan.warnings.length, 0);
});

function renameSetup(token) {
  const s = setup();
  setConfig(s.h, { 'Root Folder ID': s.d.root.getId(), 'Discord Webhook URL': 'https://discord.com/api/webhooks/1/abc',
    'Tag: Semester 1': '100000000000000001', 'Tag: 2027': '100000000000000002' });
  if (token) s.h.props.DISCORD_BOT_TOKEN = token;
  s.add({ 'Event Name': 'Quiz Night', 'Date': new Date(2027, 2, 12) });
  s.h.ctx.createSelectedEvent();
  assert.strictEqual(s.get('Applied Name'), 'Quiz Night');
  s.add({ 'Event Name': 'Trivia Night' });
  s.h.fetches.length = 0;
  s.h.answer('YES');
  return s;
}
const renames = s => s.h.fetches.filter(f => f.method === 'patch' && /\/api\/v10\/channels\/222222222222222222$/.test(f.url));

test('Update renames the Discord post with the bot when the name changes', () => {
  const s = renameSetup('bot-token');
  s.h.ctx.updateSelectedEvent();
  assert.ok(s.h.alerts.find(a => /Discord post title: renamed to "2027-03-12 Trivia Night" by the Discord bot/.test(a)));
  const r = renames(s);
  assert.strictEqual(r.length, 1);
  assert.deepStrictEqual(JSON.parse(JSON.stringify(r[0].payload)), { name: '2027-03-12 Trivia Night' });
  assert.strictEqual(r[0].headers.Authorization, 'Bot bot-token');
  assert.match(s.h.alerts.pop(), /✓ Discord post title: 2027-03-12 Trivia Night/);
  assert.strictEqual(s.get('Applied Name'), 'Trivia Night');
  assert.strictEqual(s.get('Update Progress'), '-');
  const note = s.h.fetches.find(f => f.method === 'post' && /Event updated/.test(f.payload.content));
  assert.strictEqual(note.payload.content.match(/Quiz Night → Trivia Night/g).length, 1, 'name change listed once');
});

test('Update without a bot says to rename the Discord post by hand, and still finishes', () => {
  const s = renameSetup('');
  s.h.ctx.updateSelectedEvent();
  assert.ok(s.h.alerts.find(a => /NOT renamed - no Discord bot is set up/.test(a)), 'dry run warns');
  assert.strictEqual(renames(s).length, 0);
  const report = s.h.alerts.pop();
  assert.match(report, /^Updated - /);
  assert.match(report, /⚠ Discord post title: not renamed - no Discord bot is set up .* Rename the post by hand to "2027-03-12 Trivia Night"/);
  assert.strictEqual(s.get('Update Progress'), '-');
});

test('Update reports a failed rename (e.g. wrong token) and still finishes', () => {
  const s = renameSetup('bad-token');
  s.h.setFetchResponder(r => (/\/api\/v10\/channels\//.test(r.url) ? { code: 401, body: '{"message":"401: Unauthorized","code":0}' } : null));
  s.h.ctx.updateSelectedEvent();
  const report = s.h.alerts.pop();
  assert.match(report, /^Updated - /);
  assert.match(report, /⚠ Discord post title: the Discord bot could not rename it \(Discord returned 401.*bot token is wrong.*\)\. Rename the post by hand to "2027-03-12 Trivia Night"/);
});

test('Update unarchives an archived Discord post before renaming it', () => {
  const s = renameSetup('bot-token');
  let archived = true;
  s.h.setFetchResponder(r => {
    if (!/\/api\/v10\/channels\//.test(r.url)) return null;
    if (r.payload && r.payload.archived === false) { archived = false; return { code: 200, body: '{}' }; }
    return archived ? { code: 400, body: '{"message":"Thread is archived","code":50083}' } : { code: 200, body: '{}' };
  });
  s.h.ctx.updateSelectedEvent();
  assert.deepStrictEqual(renames(s).map(f => JSON.stringify(f.payload)),
    ['{"name":"2027-03-12 Trivia Night"}', '{"archived":false}', '{"name":"2027-03-12 Trivia Night"}']);
  assert.match(s.h.alerts.pop(), /✓ Discord post title/);
});

test('Update moves the folder when only the Semester column changed', () => {
  const s = setup();
  setConfig(s.h, { 'Root Folder ID': s.d.root.getId() });
  s.add({ 'Event Name': 'Quiz Night', 'Date': new Date(2027, 2, 12) });
  s.h.ctx.createSelectedEvent();
  const folder = s.h.ctx.DriveApp.getFolderById(s.get('Event ID'));
  assert.strictEqual(folder.parent.name, 'Sem 1');

  s.add({ 'Semester (optional)': '2' });
  s.h.answer('YES');
  s.h.ctx.updateSelectedEvent();
  assert.ok(s.h.alerts.find(a => /Folder: moved to the Sem 2 folder of 2027/.test(a)), s.h.alerts.join('\n'));
  assert.match(s.h.alerts.pop(), /^Updated - 2027-03-12/);
  assert.strictEqual(folder.parent.name, 'Sem 2');
  assert.strictEqual(folder.parent.parent.name, '2027');

  // once it is in place, Update has nothing to do
  s.h.ctx.updateSelectedEvent();
  assert.match(s.h.alerts.pop(), /Nothing has changed/);
});

test('Create reports a club calendar entry that could not be made', () => {
  const s = setup();
  setConfig(s.h, { 'Root Folder ID': s.d.root.getId(), 'Club Calendar ID': 'nope@group.calendar.google.com' });
  s.h.ctx.CalendarApp = { getCalendarById: () => null, EventColor: {} };
  s.add({ 'Event Name': 'Quiz Night', 'Date': new Date(2027, 2, 12) });
  s.h.ctx.createSelectedEvent();
  assert.strictEqual(s.get('Status'), 'Created');
  assert.match(s.h.alerts.pop(), /The club calendar entry failed: Cannot open the Club Calendar/);
});

test('replaceInDoc_ fills placeholders in every tab of the doc, including child tabs', () => {
  const { ctx } = loadCodeGs();
  const container = text => ({ text, replaceText(pat, rep) { this.text = this.text.replace(new RegExp(pat, 'g'), () => rep.replace(/\\(.)/g, '$1')); } });   // Java-style replacement: \$ is a literal $
  const tab = (body, children) => ({ asDocumentTab: () => ({ getBody: () => body, getHeader: () => null, getFooter: () => null }), getChildTabs: () => children || [] });
  const b1 = container('Event {{EVENT_NAME}}'), b2 = container('On {{DATE}}'), b3 = container('At {{VENUE}} costs $5');
  ctx.DocumentApp = { openById: () => ({ getTabs: () => [tab(b1), tab(b2, [tab(b3)])], saveAndClose: () => {} }) };
  ctx.replaceInDoc_('doc', { '{{EVENT_NAME}}': 'Quiz', '{{DATE}}': 'Friday', '{{VENUE}}': 'Hall $1' });
  assert.deepStrictEqual([b1.text, b2.text, b3.text], ['Event Quiz', 'On Friday', 'At Hall $1 costs $5']);
});

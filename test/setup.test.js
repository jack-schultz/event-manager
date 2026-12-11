'use strict';
// First-time setup: Events layout, Dropdown Options tab, dividers and row defaults.
const test = require('node:test');
const assert = require('node:assert');
const { loadCodeGs } = require('./gas-stubs');

function headers(sh) {
  return Array.from(sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]).filter(h => h !== '');
}

test('fresh setup lays out Events in EVENT_HEADERS order and creates Dropdown Options', () => {
  const h = loadCodeGs();
  h.ctx.setupSheets();
  const ev = h.ss.getSheetByName('Events');
  assert.deepStrictEqual(headers(ev), Array.from(h.consts.EVENT_HEADERS));

  const dd = h.ss.getSheetByName('Dropdown Options');
  assert.ok(dd, 'Dropdown Options tab missing');
  assert.strictEqual(dd.getRange(1, 1).getValue(), h.consts.DROPDOWN_BANNER);
  assert.deepStrictEqual(Array.from(dd.getRange(3, 1, 1, 4).getValues()[0]), ['Sponsors', 'Locations', 'Collaborators', 'Officers']);
  assert.strictEqual(dd.getRange(4, 2).getValue(), 'Venue TBD');
  assert.strictEqual(dd.getRange(5, 1).getValue(), 'No Sponsors');

  const map = h.ctx.headerMap_(ev);
  assert.strictEqual(ev.getRange(2, map['<- Manual']).getValue(), '<- Manual');
  assert.strictEqual(ev.getRange(900, map['Auto ->']).getValue(), 'Auto ->');
  assert.strictEqual(ev.getRange(2, map['Venue']).getValue(), 'Venue TBD');
  assert.strictEqual(ev.getRange(2, map['Sponsor']).getValue(), 'Sponsors TBD');

  // a second run doesn't change the options you added
  dd.getRange(9, 2).setValue('My Venue');
  h.ctx.setupSheets();
  assert.strictEqual(dd.getRange(9, 2).getValue(), 'My Venue');
});

test('Officers dropdown: set on a fresh sheet, then left alone so a hand-ticked multi-select survives', () => {
  const h = loadCodeGs();
  h.ctx.setupSheets();
  const ev = h.ss.getSheetByName('Events');
  const map = h.ctx.headerMap_(ev);
  assert.ok(ev.getRange(2, map['Event Officers Discord IDs']).getDataValidation(), 'officers column has no dropdown');
  assert.strictEqual(h.ss.getSheetByName('Dropdown Options').getRange(4, 4).getValue(), 'John Smith (111111111111111111)');

  // stands for a rule changed by hand (e.g. "Allow multiple selections" ticked): different from what setup would set
  const manual = h.ctx.SpreadsheetApp.newDataValidation().requireValueInList(['hand made'], true).build();
  ev.getRange(2, map['Event Officers Discord IDs'], 999, 1).setDataValidation(manual);
  ev.getRange(2, map['Venue'], 999, 1).setDataValidation(manual);
  h.ctx.setupSheets();
  assert.strictEqual(ev.getRange(2, map['Event Officers Discord IDs']).getDataValidation(), manual);
  assert.notStrictEqual(ev.getRange(2, map['Venue']).getDataValidation(), manual, 'other dropdowns are still rebuilt');
});

test('an existing Dropdown Options tab gets the Officers list, and the note moves out of its way', () => {
  const h = loadCodeGs();
  const dd = h.ss.insertSheet('Dropdown Options');
  dd.getRange(3, 1, 1, 3).setValues([['Sponsors', 'Locations', 'Collaborators']]);
  dd.getRange(4, 1).setValue('My Sponsor');
  dd.getRange(4, 4).setValue(h.consts.DROPDOWN_NOTE);
  h.ctx.setupSheets();
  assert.strictEqual(dd.getRange(3, 4).getValue(), 'Officers');
  assert.strictEqual(dd.getRange(4, 4).getValue(), 'John Smith (111111111111111111)');   // empty Officers list gets the examples
  assert.strictEqual(dd.getRange(4, 5).getValue(), h.consts.DROPDOWN_NOTE);
  assert.strictEqual(dd.getRange(4, 1).getValue(), 'My Sponsor');
});

test('officer IDs are read from "Name (ID)" dropdown picks', () => {
  const h = loadCodeGs();
  assert.deepStrictEqual(Array.from(h.ctx.idsFrom_('Alex Smith (111111111111111111), Sam Lee (222222222222222222)')),
    ['111111111111111111', '222222222222222222']);
  assert.deepStrictEqual(Array.from(h.ctx.idsFrom_('Example Name (paste their Discord user ID here)')), []);
});

test('setup on an older sheet adds new columns in place, fixes the typo, and leaves events alone', () => {
  const h = loadCodeGs();
  h.ctx.setupSheets();
  const ss = h.ss;
  ss.sheets = ss.sheets.filter(s => s.name !== 'Events' && s.name !== 'Dropdown Options');
  const ev = ss.insertSheet('Events');
  const old = ['Event Name', 'Date', 'Start Time', 'End Time', 'Tentitive Bookings', 'Venue', 'Event Officers Discord IDs',
    'Type', 'Sponsor', 'Collaborators', 'Notes / Comments', 'Semester (optional)', '<- Manual', 'Status', 'Auto ->',
    'Folder', 'Event Details', 'Slides', 'Catering Order', 'Feedback Form', 'Discord Thread', 'Event ID', 'Thread ID',
    'Calendar Event ID', 'Applied Date', 'Applied Start', 'Applied End', 'Applied Venue', 'Applied Officers', 'Update Progress'];
  ev.getRange(1, 1, 1, old.length).setValues([old]);
  ev.getRange(2, 1).setValue('Real Event');
  ev.getRange(2, 22).setValue('FOLDER_ID');           // Event ID; Venue and Sponsor left blank on purpose

  h.ctx.setupSheets();
  assert.deepStrictEqual(headers(ev), Array.from(h.consts.EVENT_HEADERS));
  const map = h.ctx.headerMap_(ev);
  assert.strictEqual(ev.getRange(2, map['Event Name']).getValue(), 'Real Event');
  assert.strictEqual(ev.getRange(2, map['Event ID']).getValue(), 'FOLDER_ID');
  assert.strictEqual(ev.getRange(2, map['Venue']).getValue(), '', 'an existing event must not get a default venue');
  assert.strictEqual(ev.getRange(3, map['Venue']).getValue(), 'Venue TBD');
  assert.ok(ss.getSheetByName('Dropdown Options'));
});

test('Config is laid out in REQUIRED / OPTIONAL / DISCORD BOT REQUIRED groups and keeps every value', () => {
  const h = loadCodeGs();
  // an older, flat Config tab with values, a script-added tag row and a row the user added
  const cfg = h.ss.insertSheet('Config');
  cfg.getRange(1, 1, 1, 3).setValues([['Setting', 'Value', 'Notes']]);
  cfg.appendRow(['Discord Events Server ID', '999999999999999999', 'old note']);
  cfg.appendRow(['Root Folder ID', 'ROOT', 'old note']);
  cfg.appendRow(['Tag: 2029', '123456789012345678', 'Discord forum tag ID.']);
  cfg.appendRow(['My own setting', 'keep me', 'mine']);
  cfg.appendRow(['Reminder Lead Days', '3', '']);
  h.ctx.setupSheets();

  const rows = () => cfg.getRange(1, 1, cfg.getLastRow(), 3).getValues().map(r => r.map(String));
  const first = rows();
  const col = first.map(r => r[0]);
  const groups = h.consts.CONFIG_GROUPS;
  assert.strictEqual(col[1], 'REQUIRED');
  assert.strictEqual(col[2], 'Root Folder ID');
  assert.strictEqual(col[3], '', 'blank row between groups');
  assert.strictEqual(col[4], 'OPTIONAL');
  const botAt = col.indexOf('DISCORD BOT REQUIRED');
  assert.strictEqual(col[botAt - 1], '');
  assert.match(first[botAt][2], /Events > Set Discord bot token/);
  assert.deepStrictEqual(col.slice(botAt + 1), Array.from(groups[2].keys.map(k => k[0])));
  // every known setting appears exactly once, in its group
  h.consts.CONFIG_KEYS.forEach(k => assert.strictEqual(col.filter(c => c === k[0]).length, 1, k[0]));
  // extra Tag row sits after the other Tag rows; unknown rows go at the end of OPTIONAL
  assert.strictEqual(col.indexOf('Tag: 2029'), col.indexOf('Tag: 2028') + 1);
  assert.strictEqual(col.indexOf('My own setting'), botAt - 2);

  const c = h.ctx.getConfig_();
  assert.strictEqual(c['Root Folder ID'], 'ROOT');
  assert.strictEqual(c['Discord Events Server ID'], '999999999999999999');
  assert.strictEqual(c['Tag: 2029'], '123456789012345678');
  assert.strictEqual(c['My own setting'], 'keep me');
  assert.strictEqual(c['Reminder Lead Days'], '3', 'existing values win over defaults');
  assert.strictEqual(c['Public Events Max'], '10', 'new settings get their default');
  assert.ok(!('REQUIRED' in c) && !('OPTIONAL' in c) && !('DISCORD BOT REQUIRED' in c));
  assert.match(first[col.indexOf('Discord Events Server ID')][2], /^Optional\./, 'notes are refreshed');

  // running setup again changes nothing; a new tag row is moved up into the Tag rows
  h.ctx.setupSheets();
  assert.deepStrictEqual(rows(), first);
  h.ctx.addConfigTagRows_(['2030']);
  const col2 = rows().map(r => r[0]);
  assert.strictEqual(col2.indexOf('Tag: 2030'), col2.indexOf('Tag: 2029') + 1);
  assert.strictEqual(col2[col2.length - 1], 'Discord Events Days Ahead');
});

test('Log tab is hidden when first created, and an unhidden Log stays visible', () => {
  const h = loadCodeGs();
  h.ctx.setupSheets();
  const log = h.ss.getSheetByName('Log');
  assert.strictEqual(log.isSheetHidden(), true);
  assert.strictEqual(h.ss.getSheetByName('Events').isSheetHidden(), false);
  assert.strictEqual(h.ss.getSheetByName('Tasks').isSheetHidden(), false);
  log.showSheet();
  h.ctx.setupSheets();
  h.ctx.log_('test', 'x', 'ok');
  h.ctx.flushLog_();
  assert.strictEqual(h.ss.getSheetByName('Log').isSheetHidden(), false);
});

test('Log made by the first log write is hidden too, but never as the only visible tab', () => {
  const h = loadCodeGs();
  h.ss.getSheets()[0].setName('Events');
  h.ctx.log_('test', 'x', 'ok');
  h.ctx.flushLog_();
  assert.strictEqual(h.ss.getSheetByName('Log').isSheetHidden(), true);

  const h2 = loadCodeGs();   // only an empty Sheet1: it becomes Log and must stay visible
  h2.ctx.log_('test', 'x', 'ok');
  h2.ctx.flushLog_();
  assert.strictEqual(h2.ss.getSheetByName('Log').isSheetHidden(), false);
});

test('dropdowns that already match are left alone (keeps a hand-picked Chip style); changed options are replaced', () => {
  const h = loadCodeGs();
  h.ctx.setupSheets();
  const ev = h.ss.getSheetByName('Events');
  const map = h.ctx.headerMap_(ev);
  const cols = ['Status', 'Type', 'Venue', 'Sponsor', 'Collaborators'];
  const before = cols.map(c => ev.getRange(2, map[c]).getDataValidation());
  const colourBefore = h.ss.getSheetByName('Timeline Template').getRange(2, h.ctx.headerMap_(h.ss.getSheetByName('Timeline Template'))['Colour']).getDataValidation();
  cols.forEach((c, i) => assert.ok(before[i], c + ' has no dropdown'));
  h.ctx.setupSheets();
  cols.forEach((c, i) => assert.strictEqual(ev.getRange(2, map[c]).getDataValidation(), before[i], c + ' rule was rebuilt'));
  const tt = h.ss.getSheetByName('Timeline Template');
  assert.strictEqual(tt.getRange(2, h.ctx.headerMap_(tt)['Colour']).getDataValidation(), colourBefore);

  // a different option list, or a column only partly covered, gets a fresh rule
  const old = h.ctx.SpreadsheetApp.newDataValidation().requireValueInList(['Old'], true).setAllowInvalid(false).build();
  ev.getRange(2, map['Type'], 999, 1).setDataValidation(old);
  ev.getRange(501, map['Status']).setDataValidation(null);
  h.ctx.setupSheets();
  assert.notStrictEqual(ev.getRange(2, map['Type']).getDataValidation(), old);
  assert.ok(ev.getRange(501, map['Status']).getDataValidation(), 'Status rule not refreshed when its last cell had none');
});

test('every How to use line is a [text, style] pair', () => {
  const { consts } = loadCodeGs();
  consts.HELP_LINES.forEach((l, i) => {
    assert.strictEqual(l.length, 2, 'line ' + i + ': ' + String(l[0]).slice(0, 40));
    assert.ok(['h1', 'h2', 'p', 'gap'].includes(l[1]), 'line ' + i + ' style ' + l[1]);
  });
});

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
  assert.deepStrictEqual(Array.from(dd.getRange(3, 1, 1, 3).getValues()[0]), ['Sponsors', 'Locations', 'Collaborators']);
  assert.strictEqual(dd.getRange(4, 2).getValue(), 'Venue TBD');
  assert.strictEqual(dd.getRange(5, 1).getValue(), 'No Sponsors');

  const map = h.ctx.headerMap_(ev);
  assert.strictEqual(ev.getRange(2, map['<- Manual']).getValue(), '<- Manual');
  assert.strictEqual(ev.getRange(900, map['Auto ->']).getValue(), 'Auto ->');
  assert.strictEqual(ev.getRange(2, map['Venue']).getValue(), 'Venue TBD');
  assert.strictEqual(ev.getRange(2, map['Sponsor']).getValue(), 'No Sponsors');

  // a second run doesn't change the options you added
  dd.getRange(9, 2).setValue('My Venue');
  h.ctx.setupSheets();
  assert.strictEqual(dd.getRange(9, 2).getValue(), 'My Venue');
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

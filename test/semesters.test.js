'use strict';
// Semester Start Months and the time-zone check. Run: npm test
const test = require('node:test');
const assert = require('node:assert');
const { loadCodeGs } = require('./gas-stubs');

const cfg = v => ({ 'Semester Start Months': v });

test('semesterStarts_ parses the Config value', () => {
  const { ctx } = loadCodeGs();
  assert.deepStrictEqual(Array.from(ctx.semesterStarts_({})), [1, 7]);
  assert.deepStrictEqual(Array.from(ctx.semesterStarts_(cfg(''))), [1, 7]);
  assert.deepStrictEqual(Array.from(ctx.semesterStarts_(cfg('None'))), []);
  assert.deepStrictEqual(Array.from(ctx.semesterStarts_(cfg('10, 2,6,2'))), [2, 6, 10]);
  assert.deepStrictEqual(Array.from(ctx.semesterStarts_(cfg(7))), [7]);
  assert.throws(() => ctx.semesterStarts_(cfg('Feb, Jul')), /Semester Start Months/);
  assert.throws(() => ctx.semesterStarts_(cfg('0,13')), /Semester Start Months/);
});

test('semesterFor_ follows the start months, the override and none', () => {
  const { ctx } = loadCodeGs();
  const d = (m, day) => new Date(2027, m - 1, day || 15);
  // default 1,7
  assert.strictEqual(ctx.semesterFor_(d(6, 30), '', {}), '1');
  assert.strictEqual(ctx.semesterFor_(d(7, 1), '', {}), '2');
  // 2,7: January belongs to the last semester
  assert.strictEqual(ctx.semesterFor_(d(1), '', cfg('2,7')), '2');
  assert.strictEqual(ctx.semesterFor_(d(2), '', cfg('2,7')), '1');
  // trimesters
  assert.strictEqual(ctx.semesterFor_(d(5), '', cfg('2,6,10')), '1');
  assert.strictEqual(ctx.semesterFor_(d(6), '', cfg('2,6,10')), '2');
  assert.strictEqual(ctx.semesterFor_(d(11), '', cfg('2,6,10')), '3');
  // row override wins, except when semesters are off
  assert.strictEqual(ctx.semesterFor_(d(11), ' 1 ', cfg('2,6,10')), '1');
  assert.strictEqual(ctx.semesterFor_(d(3), '', cfg('none')), '');
  assert.strictEqual(ctx.semesterFor_(d(3), '2', cfg('none')), '');
});

test('tagLabelsFor_ drops the semester tag when semesters are off', () => {
  const { ctx } = loadCodeGs();
  const ev = { 'Date': new Date(2027, 10, 1), 'Semester (optional)': '' };
  assert.deepStrictEqual(Array.from(ctx.tagLabelsFor_(ev, {})), ['Semester 2', '2027']);
  assert.deepStrictEqual(Array.from(ctx.tagLabelsFor_(ev, cfg('2,6,10'))), ['Semester 3', '2027']);
  assert.deepStrictEqual(Array.from(ctx.tagLabelsFor_(ev, cfg('none'))), ['2027']);
});

test('ensureParentFolder_ uses Sem folders, or the year folder when semesters are off', () => {
  const { ctx } = loadCodeGs();
  const iter = arr => { let i = 0; return { hasNext: () => i < arr.length, next: () => arr[i++] }; };
  const folder = name => {
    const f = { name, folders: [], getName: () => f.name,
      getFoldersByName: x => iter(f.folders.filter(c => c.name === x)),
      createFolder: x => { const c = folder(x); f.folders.push(c); return c; } };
    return f;
  };
  const root = folder('Events');
  ctx.DriveApp = { getFolderById: () => root };
  const date = new Date(2027, 2, 1);
  assert.strictEqual(ctx.ensureParentFolder_({ 'Root Folder ID': 'x' }, date, '').getName(), 'Sem 1');
  assert.strictEqual(ctx.ensureParentFolder_({ 'Root Folder ID': 'x', 'Semester Start Months': 'none' }, date, '').getName(), '2027');
  assert.strictEqual(ctx.ensureParentFolder_({ 'Root Folder ID': 'x', 'Semester Start Months': '4,9' }, date, '').getName(), 'Sem 2');
});

test('First-time setup reports the time zone and warns when script and sheet differ', () => {
  let h = loadCodeGs();
  h.ctx.setupSheets();
  const same = h.alerts.pop();
  assert.match(same, /Time zone: Australia\/Adelaide/);
  assert.doesNotMatch(same, /differ/);

  h = loadCodeGs({ spreadsheetTz: 'Europe/London' });
  h.ctx.setupSheets();
  assert.match(h.alerts.pop(), /Time zones differ: the script uses Australia\/Adelaide but this spreadsheet uses Europe\/London/);
});

test('Config gets the Semester Start Months row with its default', () => {
  const h = loadCodeGs();
  h.ctx.setupSheets();
  assert.strictEqual(String(h.ctx.getConfig_()['Semester Start Months']), '1,7');
});

/**
 * Powerlifting Coach Workbook - import lifter data (Google Sheets)
 *
 * Install: in the Coach sheet, Extensions > Apps Script, paste this file, Save, reload the sheet.
 * A "Coach" menu appears. Put each lifter's Google Sheets URL in Configuration > Roster
 * ("Lifter Workbook URL"); you need at least view access to each lifter sheet.
 *
 * Import behaviour: for every lifter/block found in a lifter sheet, any rows already in the
 * coach Data tab for that same lifter + block are replaced. Re-importing during a block
 * therefore updates it as the athlete logs more sessions; older blocks stay untouched.
 * Only rows that were prescribed or logged in Weeks 1-4 are imported (the lifter's
 * "Prev Block" carry-in rows are skipped - they already exist as the earlier block).
 */
const DATA_SHEET = 'Data';
const FIRST_ROW = 5;
const NCOLS = 41;                       // A:AO, identical in lifter and coach workbooks
const C = { WEEK: 1, DAY: 2, SLOT: 6, LINE: 7, LOGGED: 25, PRESC: 26, LIFTER: 35, BLOCK: 36 };  // 0-based

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Coach')
    .addItem('Import all active lifters', 'importAllLifters')
    .addItem('Import one lifter…', 'importOneLifter')
    .addSeparator()
    .addItem('Clear ALL data rows (e.g. remove sample data)', 'clearAllData')
    .addToUi();
}

function roster_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const names = ss.getRangeByName('R_NAMES').getValues().map(r => String(r[0]).trim());
  const urls = ss.getRangeByName('R_URL').getValues().map(r => String(r[0]).trim());
  const status = ss.getRangeByName('R_STATUS').getValues().map(r => String(r[0]).trim());
  return names.map((n, i) => ({ name: n, url: urls[i], status: status[i] }))
              .filter(x => x.name && /^https:\/\//.test(x.url) && x.url.indexOf('<') < 0);
}

function readLifterRows_(url) {
  const sh = SpreadsheetApp.openByUrl(url).getSheetByName(DATA_SHEET);
  if (!sh) throw new Error('No "Data" tab in ' + url);
  const last = sh.getLastRow();
  if (last < FIRST_ROW) return [];
  return sh.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, NCOLS).getValues()
    .filter(r => Number(r[C.WEEK]) > 0 && (Number(r[C.LOGGED]) === 1 || Number(r[C.PRESC]) === 1) && String(r[C.LIFTER]) !== '');
}

function merge_(incoming) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(DATA_SHEET);
  const last = sh.getLastRow();
  const existing = last >= FIRST_ROW ? sh.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, NCOLS).getValues()
                                       .filter(r => String(r[C.LIFTER]) !== '') : [];
  const keys = new Set(incoming.map(r => r[C.LIFTER] + '|' + r[C.BLOCK]));
  const kept = existing.filter(r => !keys.has(r[C.LIFTER] + '|' + r[C.BLOCK]));
  const all = kept.concat(incoming);
  all.sort((a, b) => String(a[C.LIFTER]).localeCompare(String(b[C.LIFTER])) ||
                     a[C.BLOCK] - b[C.BLOCK] || a[C.WEEK] - b[C.WEEK] || a[C.DAY] - b[C.DAY] ||
                     a[C.SLOT] - b[C.SLOT] || a[C.LINE] - b[C.LINE]);
  if (last >= FIRST_ROW) sh.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, NCOLS).clearContent();
  if (all.length) sh.getRange(FIRST_ROW, 1, all.length, NCOLS).setValues(all);
  return { replacedBlocks: keys.size, rows: incoming.length, total: all.length };
}

function importAllLifters() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lifters = roster_().filter(x => x.status !== 'Inactive');
  let incoming = [], log = [];
  lifters.forEach(l => {
    try {
      const rows = readLifterRows_(l.url);
      const wrong = rows.filter(r => String(r[C.LIFTER]).trim() !== l.name).length;
      incoming = incoming.concat(rows);
      log.push(l.name + ': ' + rows.length + ' rows' + (wrong ? ' (WARNING: ' + wrong + ' rows carry a different Athlete Name)' : ''));
    } catch (e) { log.push(l.name + ': FAILED - ' + e.message); }
  });
  const res = merge_(incoming);
  SpreadsheetApp.getUi().alert('Import complete\n\n' + log.join('\n') +
    '\n\nLifter-blocks refreshed: ' + res.replacedBlocks + '\nRows in Data tab: ' + res.total);
}

function importOneLifter() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.prompt('Import one lifter', 'Lifter name exactly as in the roster:', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  const l = roster_().find(x => x.name === resp.getResponseText().trim());
  if (!l) { ui.alert('Not found, or no URL in the roster for that lifter.'); return; }
  const res = merge_(readLifterRows_(l.url));
  ui.alert(l.name + ': ' + res.rows + ' rows imported across ' + res.replacedBlocks + ' block(s).');
}

function clearAllData() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Delete every row in the Data tab?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(DATA_SHEET);
  const last = sh.getLastRow();
  if (last >= FIRST_ROW) sh.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, NCOLS).clearContent();
}

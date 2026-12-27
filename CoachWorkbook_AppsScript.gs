/**
 * Powerlifting Coach Workbook - import lifter data (Google Sheets)
 * Template version 2.0 (must match Configuration!B3 in this workbook and in the lifter workbooks)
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
const NCOLS = 46;                       // A:AT, identical in lifter and coach workbooks
const TEMPLATE_VERSION = 2;
const MIN_DATA_ROWS = 1000;             // the I_ named ranges never get shorter than this
const C = { WEEK: 1, DAY: 2, SLOT: 6, LINE: 7, LOGGED: 25, PRESC: 26, LIFTER: 35, BLOCK: 36, VERSION: 45 };  // 0-based

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Coach')
    .addItem('Import all active lifters', 'importAllLifters')
    .addItem('Import one lifter…', 'importOneLifter')
    .addItem('Refit data ranges (after pasting rows by hand)', 'fitDataRanges')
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
  const cols = Math.min(NCOLS, sh.getMaxColumns());      // version 1 workbooks have only 41 columns
  return sh.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, cols).getValues()
    .map(r => {
      while (r.length < NCOLS) r.push('');
      if (r[C.VERSION] === '') r[C.VERSION] = 1;
      return r;
    })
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
  const missing = FIRST_ROW + all.length - 1 - sh.getMaxRows();
  if (missing > 0) sh.insertRowsAfter(sh.getMaxRows(), missing);
  if (all.length) sh.getRange(FIRST_ROW, 1, all.length, NCOLS).setValues(all);
  fitDataRanges();
  return { replacedBlocks: keys.size, rows: incoming.length, total: all.length };
}

/**
 * Sizes the Data grid and every I_ named range to the imported rows, so the Analysis and Team
 * formulas do not scan thousands of empty rows. Runs after each import.
 */
function fitDataRanges() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(DATA_SHEET);
  const n = Math.max(MIN_DATA_ROWS, sh.getLastRow() - FIRST_ROW + 1);
  const end = FIRST_ROW + n - 1;
  if (sh.getMaxRows() < end) sh.insertRowsAfter(sh.getMaxRows(), end - sh.getMaxRows());
  ss.getNamedRanges().forEach(nr => {
    if (/^I_/.test(nr.getName())) nr.setRange(sh.getRange(FIRST_ROW, nr.getRange().getColumn(), n, 1));
  });
  if (sh.getMaxRows() > end) sh.deleteRows(end + 1, sh.getMaxRows() - end);
}

function versionNote_(rows) {
  const old = rows.filter(r => Number(r[C.VERSION]) !== TEMPLATE_VERSION).length;
  return old ? ' (WARNING: ' + old + ' rows come from a different template version)' : '';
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
      log.push(l.name + ': ' + rows.length + ' rows' + (wrong ? ' (WARNING: ' + wrong + ' rows carry a different Athlete Name)' : '') + versionNote_(rows));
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
  const rows = readLifterRows_(l.url);
  const res = merge_(rows);
  ui.alert(l.name + ': ' + res.rows + ' rows imported across ' + res.replacedBlocks + ' block(s).' + versionNote_(rows));
}

function clearAllData() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Delete every row in the Data tab?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(DATA_SHEET);
  const last = sh.getLastRow();
  if (last >= FIRST_ROW) sh.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, NCOLS).clearContent();
}

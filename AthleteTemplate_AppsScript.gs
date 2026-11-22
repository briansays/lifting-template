/**
 * Powerlifting Block Template - show/hide training days (Google Sheets)
 *
 * Install: in the Google Sheet, Extensions > Apps Script, paste this file, Save.
 * Then reload the sheet. Changing "Training Days per Week" on the Configuration tab
 * hides/shows Day blocks on Week 1-4 automatically. A "Powerlifting" menu is added
 * for a manual refresh.
 */
const WEEK_SHEETS = ['Week 1', 'Week 2', 'Week 3', 'Week 4'];
const GRID_START = 39;   // first row of Day 1
const BLOCK_ROWS = 38;   // rows per day block (header + columns + 5 exercises + spacer)
const MAX_DAYS = 7;

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Powerlifting')
    .addItem('Refresh visible training days', 'applyTrainingDays')
    .addToUi();
  applyTrainingDays();
}

function onEdit(e) {
  const named = e.source.getRangeByName('TrainingDays');
  if (!named) return;
  const r = e.range;
  if (r.getSheet().getName() === named.getSheet().getName() &&
      r.getRow() <= named.getRow() && r.getLastRow() >= named.getRow() &&
      r.getColumn() <= named.getColumn() && r.getLastColumn() >= named.getColumn()) {
    applyTrainingDays();
  }
}

function applyTrainingDays() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const named = ss.getRangeByName('TrainingDays');
  let days = Number(named ? named.getValue() : MAX_DAYS);
  if (!(days >= 1 && days <= MAX_DAYS)) days = MAX_DAYS;
  WEEK_SHEETS.forEach(function (name) {
    const sh = ss.getSheetByName(name);
    if (!sh) return;
    for (let d = 1; d <= MAX_DAYS; d++) {
      const start = GRID_START + (d - 1) * BLOCK_ROWS;
      if (d <= days) sh.showRows(start, BLOCK_ROWS);
      else sh.hideRows(start, BLOCK_ROWS);
    }
  });
}

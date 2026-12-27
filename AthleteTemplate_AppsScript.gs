/**
 * Powerlifting Block Template - show/hide rows and reset data (Google Sheets)
 * Template version 2.0 (must match Configuration!B3)
 *
 * Install: in the Google Sheet, Extensions > Apps Script, paste this file, Save.
 * Then reload the sheet. Changing "Training Days per Week" or "Exercises per Day" on the
 * Configuration tab hides/shows rows on Week 1-4 and in the block protocol automatically.
 * The "Powerlifting" menu has a manual refresh and the reset functions.
 */
const WEEK_SHEETS = ['Week 1', 'Week 2', 'Week 3', 'Week 4'];
const MAX_DAYS = 7;
const MAX_EXERCISES = 8;
const SETS = 5;
const GRID_START = 39;       // first row of Day 1 on the Week tabs
const HEAD_ROWS = 2;         // day header + column header
const SLOT_ROWS = 7;         // exercise header + 5 sets + notes
const BLOCK_ROWS = 59;       // rows per day: 2 header + 8 exercises x 7 + 1 spacer
const PROTOCOL_START = 142;  // first protocol row on the Configuration tab
const PROTOCOL_DAY = 40;     // protocol rows per day: 8 exercises x 5 sets

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Powerlifting')
    .addItem('Refresh visible days & exercises', 'applyTrainingDays')
    .addSeparator()
    .addItem('Reset logged athlete data…', 'resetLoggedData')
    .addItem('Reset training block (protocol + logged data)…', 'resetTrainingBlock')
    .addToUi();
  applyTrainingDays();
}

function onEdit(e) {
  if (!e || !e.range) return;
  const r = e.range;
  const hit = ['TrainingDays', 'ExercisesPerDay'].some(function (name) {
    const n = e.source.getRangeByName(name);
    return n && r.getSheet().getName() === n.getSheet().getName() &&
      r.getRow() <= n.getRow() && r.getLastRow() >= n.getRow() &&
      r.getColumn() <= n.getColumn() && r.getLastColumn() >= n.getColumn();
  });
  if (hit) applyTrainingDays();
}

function setting_(ss, name, max) {
  const n = ss.getRangeByName(name);
  const v = Number(n ? n.getValue() : max);
  return v >= 1 && v <= max ? Math.floor(v) : max;
}

/** Shows the whole grid, then hides unused slots and days in as few calls as possible. */
function applyTrainingDays() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const days = setting_(ss, 'TrainingDays', MAX_DAYS);
  const slots = setting_(ss, 'ExercisesPerDay', MAX_EXERCISES);
  WEEK_SHEETS.forEach(function (name) {
    const sh = ss.getSheetByName(name);
    if (sh) showGrid_(sh, GRID_START, BLOCK_ROWS, HEAD_ROWS, SLOT_ROWS, days, slots);
  });
  showGrid_(ss.getRangeByName('TrainingDays').getSheet(), PROTOCOL_START, PROTOCOL_DAY, 0, SETS, days, slots);
}

function showGrid_(sh, start, dayRows, headRows, slotRows, days, slots) {
  sh.showRows(start, MAX_DAYS * dayRows);
  if (slots < MAX_EXERCISES) {
    for (let d = 0; d < days; d++) {
      sh.hideRows(start + d * dayRows + headRows + slots * slotRows, (MAX_EXERCISES - slots) * slotRows);
    }
  }
  if (days < MAX_DAYS) sh.hideRows(start + days * dayRows, (MAX_DAYS - days) * dayRows);
}

/** A1 ranges of the inputs on one Week tab. firstCol: 'J' = athlete inputs only, 'I' = also Prescribed Load. */
function weekInputs_(firstCol) {
  const out = [];
  for (let d = 0; d < MAX_DAYS; d++) {
    const top = GRID_START + d * BLOCK_ROWS;
    out.push('J' + top, 'M' + top);                       // bodyweight, session RPE
    for (let s = 0; s < MAX_EXERCISES; s++) {
      const head = top + HEAD_ROWS + s * SLOT_ROWS;
      out.push(firstCol + (head + 1) + ':M' + (head + SETS), 'B' + (head + SETS + 1));  // sets, notes
    }
  }
  return out;
}

function clearWeeks_(ss, firstCol) {
  WEEK_SHEETS.forEach(function (name, i) {
    const sh = ss.getSheetByName(name);
    const cells = weekInputs_(firstCol);
    if (i > 0) cells.push('B4');                          // Week 1 B4 belongs to the carry-in
    sh.getRangeList(cells).clearContent();
  });
}

function confirm_(title, text) {
  const ui = SpreadsheetApp.getUi();
  return ui.alert(title, text, ui.ButtonSet.YES_NO) === ui.Button.YES;
}

/** Clears what the athlete typed. Keeps the protocol, prescribed loads and the Week 1 carry-in. */
function resetLoggedData() {
  if (!confirm_('Reset logged athlete data?',
    'This clears every logged load, set, rep, time and RPE, plus notes, bodyweight and session RPE on Week 1-4.\n\n' +
    'The protocol, prescribed loads and Week 1 carry-in stay. To undo, use File > Version history.')) return;
  clearWeeks_(SpreadsheetApp.getActiveSpreadsheet(), 'J');
}

/** Clears the protocol, prescribed loads and logged data; asks separately about the carry-in. */
function resetTrainingBlock() {
  if (!confirm_('Reset the whole training block?',
    'This clears the block protocol (section 7, including overrides and coach notes), all prescribed loads and all logged data.\n\n' +
    'The athlete profile, schedule, weekly plan, settings, exercise library and RPE chart stay. To undo, use File > Version history.')) return;
  const carry = confirm_('Also clear the Week 1 carry-in?',
    'Choose No if you already pasted the starting inputs from the last block.');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  clearWeeks_(ss, 'I');
  const last = PROTOCOL_START + MAX_DAYS * PROTOCOL_DAY - 1;
  const cells = ['D' + PROTOCOL_START + ':K' + last, 'P' + PROTOCOL_START + ':AB' + last];
  for (let r = PROTOCOL_START; r <= last; r += SETS) cells.push('C' + r);   // exercise pickers only
  ss.getRangeByName('TrainingDays').getSheet().getRangeList(cells).clearContent();
  if (carry) ss.getSheetByName('Week 1').getRangeList(['C8:F37', 'B4']).clearContent();
}

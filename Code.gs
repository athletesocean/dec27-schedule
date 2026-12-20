/**
 * Backend for the Dec 27 sign-up page.
 * Paste into Extensions > Apps Script on a Google Sheet, then
 * Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 */
const SHEET_NAME = 'Bookings';
const START = 11 * 60, END = 16 * 60, STEP = 20; // minutes, EST

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['Slot', 'Time (EST)', 'Name', 'Updated']);
  }
  return sh;
}

function fmt_(m) {
  const h = Math.floor(m / 60), min = m % 60;
  return ((h + 11) % 12 + 1) + ':' + String(min).padStart(2, '0') + (h < 12 ? ' AM' : ' PM');
}

function readAll_() {
  const out = {};
  sheet_().getDataRange().getValues().slice(1).forEach(function (r) {
    if (r[0] !== '' && r[2] !== '') out[String(r[0])] = String(r[2]);
  });
  return out;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ ok: true, bookings: readAll_() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const req = JSON.parse(e.postData.contents);
    const m = parseInt(req.slot, 10);
    if (!(m >= START && m < END && (m - START) % STEP === 0)) {
      return json_({ ok: false, error: 'Invalid slot', bookings: readAll_() });
    }
    const slot = String(m);
    const sh = sheet_();
    const rows = sh.getDataRange().getValues();
    let rowIdx = -1;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === slot) { rowIdx = i + 1; break; }
    }
    const current = rowIdx > 0 ? String(rows[rowIdx - 1][2]) : '';

    if (req.action === 'book') {
      let name = String(req.name || '').trim().slice(0, 60);
      if (!name) return json_({ ok: false, error: 'Please enter a name', bookings: readAll_() });
      if (current) return json_({ ok: false, error: 'Sorry, someone just took that slot', bookings: readAll_() });
      if (/^[=+\-@]/.test(name)) name = "'" + name; // keep the sheet from treating it as a formula
      if (rowIdx > 0) sh.getRange(rowIdx, 3, 1, 2).setValues([[name, new Date()]]);
      else sh.appendRow([m, fmt_(m) + ' – ' + fmt_(m + STEP), name, new Date()]);
    } else if (req.action === 'clear') {
      if (rowIdx > 0) sh.getRange(rowIdx, 3, 1, 2).setValues([['', new Date()]]);
    } else {
      return json_({ ok: false, error: 'Unknown action', bookings: readAll_() });
    }
    return json_({ ok: true, bookings: readAll_() });
  } finally {
    lock.releaseLock();
  }
}

// Birthday message board: saves wishes to a Google Sheet.
// Paste into Extensions > Apps Script of the sheet, then deploy as a web app.

const SHEET_NAME = 'Wishes';
const MAX_NAME = 30;
const MAX_MSG = 300;
const INKS = ['#241f4a', '#c2185b', '#1565c0', '#00796b', '#b45309'];

// Returns all wishes, oldest first.
function doGet() {
  const rows = getSheet_().getDataRange().getValues().slice(1);
  const wishes = rows
    .filter(r => r[1] && r[2])
    .map(r => ({
      time: String(r[0]),
      name: String(r[1]),
      msg: String(r[2]),
      ink: String(r[3]),
      gift: String(r[4]) === 'Yes'
    }));
  return json_({ ok: true, wishes: wishes });
}

// Saves one wish. The page sends it as text/plain JSON.
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const name = clean_(data.name, MAX_NAME);
    const msg = clean_(data.msg, MAX_MSG);
    if (!name || !msg) return json_({ ok: false, error: 'Missing name or message' });
    const ink = INKS.indexOf(data.ink) >= 0 ? data.ink : INKS[0];
    const time = Utilities.formatDate(new Date(), 'America/New_York', 'MMM d, h:mm a');
    getSheet_().appendRow([time, name, msg, ink, data.gift ? 'Yes' : '']);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: 'Could not save' });
  }
}

function clean_(value, max) {
  let out = String(value || '').replace(/[\u0000-\u001F<>]/g, '').trim().slice(0, max);
  // Stop a cell being read as a formula
  if (/^[=+\-@]/.test(out)) out = "'" + out;
  return out;
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(['Time', 'Name', 'Message', 'Ink', 'Gift']);
  }
  return sheet;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

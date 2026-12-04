// Birthday message board: saves wishes (and optional photo or video) to a Google Sheet.
// Paste into Extensions > Apps Script of the sheet, then deploy as a web app.
// Uploads go to a Drive folder named FOLDER_NAME in the account that owns the script.

const SHEET_NAME = 'Wishes';
const HEADER = ['Time', 'Name', 'Message', 'Ink', 'Gift', 'Media ID', 'Media Type'];
const MAX_NAME = 30;
const MAX_MSG = 500;
const INKS = ['#241f4a', '#c2185b', '#1565c0', '#00796b', '#b45309'];
const FOLDER_NAME = 'Sweet 16 board uploads';
const MAX_BYTES = 15 * 1024 * 1024;
const MEDIA_EXT = {
  'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp', 'image/gif': 'gif',
  'video/mp4': 'mp4', 'video/quicktime': 'mov', 'video/webm': 'webm'
};

// Returns all wishes, oldest first.
function doGet() {
  const rows = getSheet_().getDataRange().getValues().slice(1);
  const wishes = rows
    .filter(r => r[1] && (r[2] || r[5]))
    .map(r => ({
      time: String(r[0]),
      name: String(r[1]),
      msg: String(r[2]),
      ink: String(r[3]),
      gift: String(r[4]) === 'Yes',
      mediaId: String(r[5] || ''),
      mediaType: String(r[6] || '')
    }));
  return json_({ ok: true, wishes: wishes });
}

// Saves one wish. The page sends it as text/plain JSON.
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const name = clean_(data.name, MAX_NAME);
    const msg = clean_(data.msg, MAX_MSG);
    if (!name || (!msg && !data.media)) return json_({ ok: false, error: 'Missing name or message' });
    const ink = INKS.indexOf(data.ink) >= 0 ? data.ink : INKS[0];
    // Save the file first; if it is refused, nothing is written to the sheet
    const media = data.media ? saveMedia_(data.media) : { id: '', type: '' };
    const time = Utilities.formatDate(new Date(), 'America/New_York', 'MMM d, h:mm a');
    getSheet_().appendRow([time, name, msg, ink, data.gift ? 'Yes' : '', media.id, media.type]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: 'Could not save' });
  }
}

// Stores a base64 photo or video in the Drive folder, shared as view-only by link.
function saveMedia_(m) {
  const ext = MEDIA_EXT[m.mime];
  if (!ext) throw new Error('File type not allowed');
  const data = String(m.data || '');
  if (!data || data.length > MAX_BYTES * 1.4) throw new Error('File too big');
  const bytes = Utilities.base64Decode(data);
  if (!bytes.length || bytes.length > MAX_BYTES) throw new Error('File too big');
  const blob = Utilities.newBlob(bytes, m.mime, 'upload.' + ext);
  const file = getFolder_().createFile(blob).setName('wish-' + Date.now() + '.' + ext);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { id: file.getId(), type: m.mime.indexOf('video/') === 0 ? 'video' : 'image' };
}

function getFolder_() {
  const found = DriveApp.getFoldersByName(FOLDER_NAME);
  return found.hasNext() ? found.next() : DriveApp.createFolder(FOLDER_NAME);
}

// Run this once from the editor (pick authorizeDrive in the menu, then Run)
// so Google asks you to approve Drive access.
function authorizeDrive() {
  getFolder_();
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
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  // Adds the media columns to a sheet made before photos were added
  if (sheet.getLastColumn() < HEADER.length) {
    sheet.getRange(1, 1, 1, HEADER.length).setValues([HEADER]);
  }
  return sheet;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

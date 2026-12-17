/**
 * GAT Placement Test -> Google Sheet
 * Paste this into Extensions > Apps Script of the sheet
 * "GAT Placement Test - Student Results", then Deploy > New deployment > Web app.
 */
const SHEET_NAME = 'Results';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    const clean = v => String(v == null ? '' : v).replace(/^[=+\-@]/, "'$&").slice(0, 300);
    const row = [
      new Date(), d.name, d.school, d.grade, d.tookBefore, d.prevVerbal,
      d.score, d.percent, d.level,
      d.rc, d.sc, d.va, d.ce, d.vc,
      d.minutes, d.lang
    ].concat(d.answers || []);
    sh.appendRow(row.map((v, i) => i === 0 || typeof v === 'number' ? v : clean(v)));
    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput('GAT Placement Test endpoint is running.');
}

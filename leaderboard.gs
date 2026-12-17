// Paste into Google Sheets > Extensions > Apps Script, then Deploy > New deployment > Web app.
// Columns saved: email, nickname, best metres, date. Emails are never sent back to the site.
function sheet() {
  const ss = SpreadsheetApp.getActive();
  return ss.getSheetByName('Scores') || ss.insertSheet('Scores');
}
function topTen() {
  const rows = sheet().getDataRange().getValues().filter(r => r[0]);
  const top = rows.sort((a, b) => b[2] - a[2]).slice(0, 10).map(r => [r[1], r[2]]);
  return ContentService.createTextOutput(JSON.stringify(top))
    .setMimeType(ContentService.MimeType.JSON);
}
function doGet() { return topTen(); }
function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  const clean = v => String(v || '').trim().replace(/^[=+\-@]+/, '');
  const email = clean(d.email).toLowerCase().slice(0, 100);
  const name = clean(d.name).slice(0, 20);
  const m = Math.floor(Number(d.metres));
  if (!/^\S+@\S+\.\S+$/.test(email) || !name || !(m > 0 && m < 100000)) return topTen();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  const s = sheet();
  const rows = s.getDataRange().getValues();
  const i = rows.findIndex(r => r[0] === email);
  if (i < 0) s.appendRow([email, name, m, new Date()]);
  else if (m > rows[i][2]) s.getRange(i + 1, 2, 1, 3).setValues([[name, m, new Date()]]);
  SpreadsheetApp.flush();
  lock.releaseLock();
  return topTen();
}

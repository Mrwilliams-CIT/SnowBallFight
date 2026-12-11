/**
 * Snowball Showdown online scoreboard.
 * Paste this into the Sheet's Apps Script editor (Extensions > Apps Script),
 * then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 *
 * Sheet columns: Time | Name | Score | Wave | Screen
 * To remove a score, just delete its row in the Sheet.
 */

const SHEET_NAME = ''; // leave blank to use the first tab
const MAX_SCORE = 500000;

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return SHEET_NAME ? ss.getSheetByName(SHEET_NAME) : ss.getSheets()[0];
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// GET ?period=all|today|week  ->  {ok:true, top:[{n,s,w,d}]}
function doGet(e) {
  const period = (e && e.parameter && e.parameter.period) || 'all';
  return json_({ ok: true, top: top_(period, 10) });
}

// POST body (text/plain JSON): {n:"Kayla M.", s:1234, w:3, screen:"entrance"}
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(5000);
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const name = String(body.n || '').trim();
    const score = Math.floor(Number(body.s));
    const wave = Math.floor(Number(body.w)) || 1;
    const screen = String(body.screen || '').slice(0, 30);

    // First name (2-10 letters), a space, last initial and a period. Nothing else gets in.
    if (!/^[A-Z][a-z]{1,9} [A-Z]\.$/.test(name)) return json_({ ok: false, error: 'name' });
    if (!(score > 0 && score <= MAX_SCORE)) return json_({ ok: false, error: 'score' });

    const sh = sheet_();
    // Ignore exact duplicates sent within the last minute (a screen retrying a save).
    const last = Math.max(1, sh.getLastRow());
    const recent = sh.getRange(Math.max(2, last - 20), 1, Math.min(21, last), 3).getValues();
    const now = new Date();
    const dupe = recent.some(r => r[1] === name && Number(r[2]) === score && r[0] instanceof Date && (now - r[0]) < 60000);
    if (!dupe) sh.appendRow([now, name, score, wave, screen]);

    return json_({ ok: true, top: top_(body.period || 'all', 10) });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function top_(period, n) {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const rows = sh.getRange(2, 1, last - 1, 4).getValues();
  const tz = Session.getScriptTimeZone();
  const now = new Date();
  const today = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const weekAgo = new Date(now.getTime() - 7 * 24 * 3600 * 1000);
  return rows
    .filter(r => r[1] && Number(r[2]) > 0)
    .filter(r => {
      if (!(r[0] instanceof Date)) return period === 'all';
      if (period === 'today') return Utilities.formatDate(r[0], tz, 'yyyy-MM-dd') === today;
      if (period === 'week') return r[0] >= weekAgo;
      return true;
    })
    .sort((a, b) => Number(b[2]) - Number(a[2]))
    .slice(0, n)
    .map(r => ({ n: String(r[1]), s: Number(r[2]), w: Number(r[3]) || 1, d: r[0] instanceof Date ? r[0].getTime() : 0 }));
}

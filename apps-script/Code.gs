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

// ---- School-friendly name filter (same rules run in the game and in the Google Sheet script) ----
// PART: blocked anywhere inside the name. START: blocked at the start of the name.
// WORD: blocked only as the whole name, so real names like Cassidy or Hancock still work.
const NAME_FILTER = {
  part: ['fuck','fuk','fuc','phuk','shit','shyt','bitch','biatch','cunt','whore','slut','porn','penis','vagina','nigg','niga','nigr','fagg','faggot','retard','rapist','molest','pedo','dildo','boner','horny','nude','nudes','titty','tittie','booty','dickhead','pussy','pusy','jizz','semen','sperm','anus','analsex','asshole','assface','asswipe','asshat','dumbass','jackass','badass','butthole','buttcheek','buttface','buttcrack','testicle','scrot','clit','orgasm','masturb','wank','twat','prick','bastard','douche','skank','thot','hitler','nazi','kkk','killyou','suicide','kys','weed','stoner','cocaine','heroin','vape','drunk','sexy','sexx','hooker','pimp','queer','tranny','dyke','lesbo','gaylord','negro','chink','gook','kike','wetback','beaner','raghead','towelhead','poop','fart','turd','crap','goddamn','wtf','stfu','omfg','lmfao','idiot','stupid','moron','loser','fatass','fatty'],
  start: ['sex','rape','balls','piss','dik','cok','bich','fck','sht','azz','jiz','vag','cock'],
  word: ['ass','tit','tits','sex','gay','butt','boob','boobs','nut','nuts','balls','piss','hore','hoe','pp','dik','dic','dick','cok','cock','cum','anal','arse','pee','poo','hell','damn','fck','sht','azz','nip','nips','bum','fag','fat','die','kill','dead','gun','bomb','drug','drugs','bra','thong','bong','lsd','zaddy','daddy','mommy','sus','simp','rizz','skibidi','ohio','sigma','gyat','gyatt','bussin','mewing','admin','test','null','dumb','ugly','homo','spic','coon','meth','crack','beer','weed']
};
function nameIsClean(first, initial){
  const f=String(first||'').toLowerCase().replace(/[^a-z]/g,'');
  const both=f+String(initial||'').toLowerCase();
  const squash=s=>s.replace(/(.)\1+/g,'$1');            // fuuuuck -> fuck, assss -> as
  const forms=[f,squash(f),both,squash(both)];
  const rev=s=>s.split('').reverse().join('');
  return !forms.some(x=>NAME_FILTER.part.some(w=>x.includes(w)||(w.length>=4&&rev(x).includes(w))) ||
                        NAME_FILTER.start.some(w=>x.startsWith(w)) ||
                        NAME_FILTER.word.includes(x)) && f.length>=2;
}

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
    if (!nameIsClean(name.split(' ')[0], name.split(' ')[1].charAt(0))) return json_({ ok: false, error: 'name' });
    if (!(score > 0 && score <= MAX_SCORE)) return json_({ ok: false, error: 'score' });

    const sh = sheet_();
    // Ignore exact duplicates sent within the last minute (a screen retrying a save).
    const last = Math.max(1, sh.getLastRow());
    const recent = sh.getRange(Math.max(2, last - 20), 1, Math.min(21, last), 3).getValues();
    const now = new Date();
    const dupe = recent.some(r => r[1] === name && Number(r[2]) === score && when_(r[0]) && (now - when_(r[0])) < 60000);
    if (!dupe) sh.appendRow([now, name, score, wave, screen]);

    return json_({ ok: true, top: top_(body.period || 'all', 10) });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function when_(v) { const d = v instanceof Date ? v : new Date(v); return isNaN(d) ? null : d; }

function top_(period, n) {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const rows = sh.getRange(2, 1, last - 1, 4).getValues();
  const tz = Session.getScriptTimeZone();
  const now = new Date();
  const today = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const weekAgo = new Date(now.getTime() - 7 * 24 * 3600 * 1000);
  // The Time column may hold real dates or text that looks like a date; handle both.
  const when = v => { const d = v instanceof Date ? v : new Date(v); return isNaN(d) ? null : d; };
  return rows
    .filter(r => r[1] && Number(r[2]) > 0)
    .filter(r => {
      const d = when(r[0]);
      if (!d) return period === 'all';
      if (period === 'today') return Utilities.formatDate(d, tz, 'yyyy-MM-dd') === today;
      if (period === 'week') return d >= weekAgo;
      return true;
    })
    .sort((a, b) => Number(b[2]) - Number(a[2]))
    .slice(0, n)
    .map(r => { const d = when(r[0]); return { n: String(r[1]), s: Number(r[2]), w: Number(r[3]) || 1, d: d ? d.getTime() : 0 }; });
}

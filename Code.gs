/** @OnlyCurrentDoc
 * Backend for the family trip voting page. It can only open this one spreadsheet.
 * doGet:  open the web app link once and it writes the family link into the Start tab.
 * doPost: the page sends {k, a:'list'} or {k, a:'save', name, votes:[...]}.
 */
const PAGE = 'https://shihongk.github.io/family-trip-vote/';
const HEAD = ['Name', 'Place', 'Activity', 'Vote', 'Comment', 'Updated', 'ID'];
const WORDS = { love: 'Love it', ok: "It's OK", no: 'No thanks', '': '' };

function key_() {
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('KEY')) p.setProperty('KEY', Utilities.getUuid().replace(/-/g, '').slice(0, 16));
  return p.getProperty('KEY');
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName('Votes');
  if (!s) { s = ss.insertSheet('Votes'); s.appendRow(HEAD); s.setFrozenRows(1); }
  return s;
}

function rows_() {
  const s = sheet_(), n = s.getLastRow() - 1;
  return n < 1 ? [] : s.getRange(2, 1, n, 7).getValues();
}

// Text that starts with = + - @ would run as a formula, so it is stored as plain text.
const text_ = (v, max) => { v = String(v == null ? '' : v).slice(0, max); return /^[=+\-@']/.test(v) ? "'" + v : v; };
const code_ = w => Object.keys(WORDS).find(k => WORDS[k] === w) || '';
const list_ = () => rows_().filter(r => r[0] && r[6]).map(r => ({ name: String(r[0]), v: code_(r[3]), c: String(r[4]), id: String(r[6]) }));
const reply_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function doGet() {
  const id = (ScriptApp.getService().getUrl().match(/\/s\/([\w-]+)\//) || [])[1];
  const start = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Start');
  if (start && id) start.getRange('B4').setValue(PAGE + '#s=' + id + '&k=' + key_());
  return ContentService.createTextOutput('Working. The family link is in the Start tab of your spreadsheet.');
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return reply_({ ok: false, error: 'bad request' }); }
  if (b.k !== key_()) return reply_({ ok: false, error: 'key' });
  if (b.a === 'list') return reply_({ ok: true, votes: list_() });
  if (b.a !== 'save') return reply_({ ok: false, error: 'bad request' });

  let name = String(b.name || '').trim().slice(0, 30);
  if (!name || !Array.isArray(b.votes) || b.votes.length > 100) return reply_({ ok: false, error: 'bad request' });
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return reply_({ ok: false, error: 'busy' });
  try {
    const s = sheet_(), rows = rows_();
    const known = rows.find(r => String(r[0]).toLowerCase() === name.toLowerCase());
    if (known) name = String(known[0]);
    const fresh = [];
    b.votes.forEach(v => {
      if (!/^[a-z]{2}(-[a-z0-9]{1,20})?$/.test(v.id) || !(v.v in WORDS)) return;
      const row = [text_(name, 30), text_(v.place, 60), text_(v.item, 80), WORDS[v.v], text_(v.c, 300), new Date(), v.id];
      const i = rows.findIndex(r => String(r[0]) === name && r[6] === v.id);
      if (i >= 0) s.getRange(i + 2, 1, 1, 7).setValues([row]); else fresh.push(row);
    });
    if (rows.length + fresh.length > 5000) return reply_({ ok: false, error: 'full' });
    if (fresh.length) s.getRange(s.getLastRow() + 1, 1, fresh.length, 7).setValues(fresh);
    SpreadsheetApp.flush();
    return reply_({ ok: true, name: name, votes: list_() });
  } finally { lock.releaseLock(); }
}

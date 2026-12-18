/**
 * Lead Caller CRM – backend (Google Apps Script web app).
 * Stores leads in a Google Sheet. New leads arrive as .json files in a Drive
 * folder and are merged in on the next request.
 * The real KEY lives only in the deployed script, never in this repository.
 */
const KEY = '__KEY__';
const SHEET_ID = '1z9vxNZf8eLmWo6oKTgLK-8f2u_LyFsVY0PJbb2VJ8ns';
const FOLDER_ID = '1XPaXC8HB3Kv6QDFj1gn7HCrjgptCJo0i';
const COLS = ['id','name','phone','phoneIntl','category','city','niche','address','rating','reviews','website','mapsUrl','status','callbackDate','notes','attempts','lastCalled','createdAt','offer','opener','findings','source','owners','ownerSource','mapsRank','aiMentions',
  'email','emailSource','emailScript','emailSentAt','emailReply','emailReplyAt',
  'loomUrl','loomSentAt','loomViewedAt','loomReply','loomReplyAt','meetingAt','wonAt'];
const CALL_FIELDS = ['status','callbackDate','notes','attempts','lastCalled'];
// Sales steps, set from the app. Replies are 'positive', 'negative' (or 'bounced' for email).
const SALES_FIELDS = ['email','emailSource','emailScript','emailSentAt','emailReply','emailReplyAt',
  'loomUrl','loomSentAt','loomViewedAt','loomReply','loomReplyAt','meetingAt','wonAt'];
// Import files may fill these research fields; every other sales field is history and import never touches it.
const IMPORT_SALES = ['email','emailSource','emailScript'];
const KEEP_ON_IMPORT = CALL_FIELDS.concat(SALES_FIELDS.filter(function (c) { return IMPORT_SALES.indexOf(c) < 0; }));
const NUMS = ['rating','reviews','attempts','mapsRank'];

/** Run this once from the editor to grant access and format the sheet. */
function setup() {
  sheet_();
  Logger.log('Folder: ' + DriveApp.getFolderById(FOLDER_ID).getName());
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out_({ error: 'bad_request' }); }
  if (!body || body.key !== KEY) return out_({ error: 'unauthorized' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_();
    if (body.action === 'list') {
      const imported = importPending_(sh);
      return out_({ ok: true, imported: imported, leads: readAll_(sh).map(toOut_) });
    }
    if (body.action === 'update') {
      const id = String(body.id || '');
      const cell = sh.getRange('A:A').createTextFinder(id).matchEntireCell(true).findNext();
      if (!id || !cell || cell.getRow() < 2) return out_({ error: 'not_found' });
      const row = cell.getRow();
      const cur = rowToObj_(sh.getRange(row, 1, 1, COLS.length).getValues()[0]);
      const patch = body.patch || {};
      // Guard against emailing the same lead twice (two devices, double tap): only with force:true.
      if (patch.emailSentAt && cur.emailSentAt && !body.force) return out_({ error: 'already_sent', lead: toOut_(cur) });
      CALL_FIELDS.concat(SALES_FIELDS).forEach(function (c) { if (c in patch) cur[c] = patch[c]; });
      writeRow_(sh, row, cur);
      return out_({ ok: true, lead: toOut_(cur) });
    }
    return out_({ error: 'unknown_action' });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return out_({ ok: true, service: 'Lead Caller CRM backend' });
}

function sheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName('Leads');
  if (!sh) { sh = ss.getSheets()[0]; sh.setName('Leads'); }
  // New columns (sales steps) need room: a range past the last column throws.
  const maxC = sh.getMaxColumns();
  if (maxC < COLS.length) {
    sh.insertColumnsAfter(maxC, COLS.length - maxC);
    sh.getRange(1, maxC + 1, sh.getMaxRows(), COLS.length - maxC).setNumberFormat('@');
  }
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('formatted')) {
    sh.getRange(1, 1, sh.getMaxRows(), COLS.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    props.setProperty('formatted', '1');
  }
  const head = sh.getRange(1, 1, 1, COLS.length);
  if (head.getValues()[0].join('|') !== COLS.join('|')) head.setNumberFormat('@').setValues([COLS]).setFontWeight('bold');
  return sh;
}

function readAll_(sh) {
  const n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, COLS.length).getValues()
    .map(function (r, i) { const o = rowToObj_(r); o._row = i + 2; return o; })
    .filter(function (o) { return o.id !== ''; });
}

// Every cell is written as plain text so Sheets never turns phones or dates into numbers.
function writeRow_(sh, row, o) {
  const r = sh.getRange(row, 1, 1, COLS.length);
  r.setNumberFormat('@');
  r.setValues([objToRow_(o)]);
}

/** Maintenance: removes all lead rows (header stays). Run from the editor only when asked. */
function clearLeads() {
  const sh = sheet_();
  const n = sh.getLastRow();
  if (n > 1) sh.deleteRows(2, n - 1);
}

function rowToObj_(r) {
  const o = {};
  COLS.forEach(function (c, j) { o[c] = r[j]; });
  return o;
}

function objToRow_(o) {
  return COLS.map(function (c) {
    const v = o[c];
    if (v === null || v === undefined) return '';
    if (c === 'findings' && typeof v !== 'string') return JSON.stringify(v);
    return String(v);
  });
}

function toOut_(o) {
  const x = {};
  COLS.forEach(function (c) {
    let v = o[c];
    if (v === '' || v === null || v === undefined) return;
    if (v instanceof Date) v = c === 'callbackDate' ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd') : v.toISOString();
    if (c === 'phoneIntl' && typeof v === 'number') v = '+' + v;
    if (NUMS.indexOf(c) >= 0) { const n = Number(v); if (!isNaN(n)) v = n; }
    if (c === 'findings') { try { v = JSON.parse(v); } catch (err) { v = [String(v)]; } }
    x[c] = v;
  });
  return x;
}

function importPending_(sh) {
  const it = DriveApp.getFolderById(FOLDER_ID).getFiles();
  const files = [];
  while (it.hasNext()) {
    const f = it.next();
    if (!f.isTrashed() && /\.json$/i.test(f.getName())) files.push(f);
  }
  if (!files.length) return 0;
  const byId = {};
  readAll_(sh).forEach(function (r) { byId[String(r.id)] = r; });
  let added = 0;
  files.forEach(function (f) {
    let data;
    try { data = JSON.parse(f.getBlob().getDataAsString('UTF-8')); }
    catch (err) { f.setName('ERROR ' + f.getName() + '.txt'); return; }
    (data.leads || []).forEach(function (l) {
      if (!l || !l.id) return;
      const id = String(l.id);
      const ex = byId[id];
      if (ex) {
        // Existing lead: update research fields, never the call or sales history.
        COLS.forEach(function (c) { if (c in l && KEEP_ON_IMPORT.indexOf(c) < 0 && c !== 'id') ex[c] = l[c]; });
        writeRow_(sh, ex._row, ex);
      } else {
        const o = { status: 'new', attempts: 0, createdAt: new Date().toISOString() };
        Object.keys(l).forEach(function (k) { if (KEEP_ON_IMPORT.indexOf(k) < 0 || CALL_FIELDS.indexOf(k) >= 0) o[k] = l[k]; });
        o.id = id;
        o._row = sh.getLastRow() + 1;
        writeRow_(sh, o._row, o);
        byId[id] = o;
        added++;
      }
    });
    f.setName(f.getName() + '.done');
  });
  return added;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

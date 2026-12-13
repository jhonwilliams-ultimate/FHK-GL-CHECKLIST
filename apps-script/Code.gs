/**
 * FHK GL Trip Checklist — Google Sheet receiver
 * Faiz e Husaini, Kuwait
 *
 * Standalone Apps Script project linked to the sheet by SHEET_ID below.
 * After changing this file: run  setup  once, then
 * Deploy → Manage deployments → Edit → Version: New version → Deploy (keeps the same URL).
 *
 * Admin panel: admin.html reads ?action=dash with the PIN in Script properties (DASH_PIN).
 *
 * Admin verification: each GL tab has "Done by GL" (col A, from the site) and "Verified by Admin" (col B, ticked
 * in the sheet). A point counts only when both are ticked. Leaderboard tab ranks trips by verified points.
 *
 * GL list: managed from the Admin panel (add / rename / remove). Feeds the GL checklist dropdown.
 *
 * GL sign-in: each GL has a personal 4–6 digit PIN, set or reset by management in Manage GLs
 * (stored hashed in Script properties). GLs can change it on the checklist site. Ticks and reports
 * are accepted only from the signed-in GL, for their own trips.
 *
 * Schedule: managed from the Admin panel (add / edit / delete tours). Feeds the schedule on both pages.
 *
 * Tabs:
 *   Schedule       tour dates with the allocated GL, bus and tour name
 *   GL list        Group Leaders (Active / Removed) and their previous names
 *   Leaderboard    every trip ranked by verified points (live formulas); no rank until Admin verifies a point;
 *                  columns K–N: GL standings, verified points added up over all trips
 *   Trips          one row per GL trip (overview, with a link to the GL's own tab)
 *   Activity log   every tick / untick, with time
 *   Trip reports   the final report each GL submits at the end of the trip
 *   <GL name · travel date>   one tab per GL trip: the full checklist,
 *                  ticked items green with a check mark, not-done items grey
 */

const TZ = 'Asia/Kuwait';

// The Google Sheet that stores the records (FHK GL Trip Records)
const SHEET_ID = '1uqy8CWvUoRrSlyoAHrmiGuePV303bvZPeyQOA3VSJ8M';
const book_ = () => SpreadsheetApp.openById(SHEET_ID);

const GREEN = '#123526', GOLD = '#b8892f';
const DONE_BG = '#d7f0df', DONE_INK = '#14532d', TODO_BG = '#f1f1ef', TODO_INK = '#8d8d8a';
const PEND_BG = '#fde9c8', PEND_INK = '#8a4b12';
const MAIN = ['Leaderboard', 'Trips', 'Activity log', 'Trip reports', 'GL list', 'Schedule'];
const SCHED_TAB = 'Schedule';
const GL_TAB = 'GL list';
const ADMIN_HEAD = 'Verified by Admin';
const FIRST_ITEM_ROW = 7;

const HEAD = {
  'Trips': ['Trip ID', 'GL name', 'Tour name', 'Tour days', 'Departure date',
            'First update', 'Last update', 'Items done', 'Total items', '% complete',
            'Checkpoints (of 16)', 'Photos (of 9)', 'Last item ticked', 'Report submitted', 'GL tab',
            'Verified points', 'Pending verification', 'Verified %'],
  'Leaderboard': ['Rank', 'GL name', 'Tour name', 'Travel date', 'Verified points', 'Pending verification',
                  'Completion % (verified)', 'Trip ID'],
  'GL list': ['GL name', 'Status', 'Previous names', 'Updated'],
  'Schedule': ['ID', 'Travel date', 'Hijri date', 'Tour days', 'Bus', 'GL', 'Tour', 'Updated'],
  'Activity log': ['Received (Kuwait time)', 'GL name', 'Tour name', 'Departure date', 'Tour days',
                   'Section', 'Item', 'Status', 'Phone time', '% complete', 'Trip ID'],
  'Trip reports': ['Received (Kuwait time)', 'GL name', 'Tour name', 'Departure date', 'Tour days',
                   'Items done', '% complete', 'Checkpoints (of 16)', 'Photos (of 9)',
                   'Items not ticked', 'Checkpoint times', 'Trip ID']
};

/** Run once after pasting: creates / refreshes the three main tabs. */
function setup() {
  const ss = book_();
  MAIN.forEach((name, i) => {
    const sh = sheet_(ss, name);
    const h = HEAD[name];
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold')
      .setBackground(GREEN).setFontColor('#ffffff');
    sh.setFrozenRows(1);
    ss.setActiveSheet(sh); ss.moveActiveSheet(i + 1);
  });
  // Leaderboard: live formulas over Trips — re-ranks the moment Admin ticks a box
  const lb = ss.getSheetByName('Leaderboard');
  lb.getRange('A2').setFormula('=ARRAYFORMULA(IF(B2:B="","",IF(E2:E>0,COUNTIF(E2:E,">"&E2:E)+1,"—")))');
  lb.getRange('B2').setFormula('=IFERROR(SORT(FILTER({Trips!B2:B,Trips!C2:C,Trips!E2:E,Trips!P2:P,Trips!Q2:Q,Trips!R2:R,Trips!A2:A},Trips!A2:A<>""),4,FALSE,3,FALSE),"")');
  lb.getRange('G2:G').setNumberFormat('0%');
  glStandings_(lb);
  lb.getRange('D2:D').setNumberFormat('dd mmm yyyy');
  [70, 220, 260, 120, 120, 150, 170, 150].forEach((w, i) => lb.setColumnWidth(i + 1, w));
  // Older Trips rows: add the verified-points formulas
  const tr = ss.getSheetByName('Trips');
  for (let r = 2; r <= tr.getLastRow(); r++) if (tr.getRange(r, 1).getValue()) verifyFormulas_(tr, r);
  const first = ss.getSheetByName('Sheet1');
  if (first && first.getLastRow() === 0) ss.deleteSheet(first);
}

/* ---------- Admin panel feed (admin.html) ----------
   Needs the PIN saved in Project Settings → Script properties as DASH_PIN.
   ?action=dash&pin=…        all trips (summary)
   ?action=trip&id=…&pin=…   one trip's full checklist                      */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (!p.action) return ContentService.createTextOutput('FHK GL checklist endpoint is running.');
  if (p.action === 'gls') return json_(glPublic_(book_()));   // names only, used by the GL checklist dropdown
  if (p.action === 'sched') return json_(schedPublic_(book_())); // tour schedule, shown on the GL checklist site
  if (p.action === 'login') return json_(glLogin_(book_(), p));      // GL name + personal PIN -> sign-in token
  if (p.action === 'me') { const who = whoIs_(book_(), p.token); return json_(who ? { gl: who } : { error: 'auth' }); }
  if (p.action === 'pinChange') return json_(glPinChange_(book_(), p));
  // Admin PIN: 10 wrong tries lock the Admin login for 15 minutes
  const pin = PropertiesService.getScriptProperties().getProperty('DASH_PIN');
  const cache = CacheService.getScriptCache(), fails = Number(cache.get('fail:admin') || 0);
  if (fails >= 10) return json_({ error: 'locked' });
  if (!pin || String(p.pin || '') !== pin) { cache.put('fail:admin', String(fails + 1), 900); Utilities.sleep(800); return json_({ error: 'pin' }); }
  if (fails) cache.remove('fail:admin');
  const ss = book_();
  if (p.action === 'dash') return json_(dash_(ss));
  if (p.action === 'trip') return json_(tripDetail_(ss, String(p.id || '')));
  if (p.action === 'gl') return json_(glAdmin_(ss, p));
  if (p.action === 'schedEdit') return json_(schedAdmin_(ss, p));
  if (p.action === 'verify') return json_(verifyItems_(ss, p));
  if (p.action === 'activity') return json_(activity_(ss, p));
  if (p.action === 'backup') return json_(backup_(ss));
  return json_({ error: 'action' });
}

function dash_(ss) {
  const sh = sheet_(ss, 'Trips');
  const n = sh.getLastRow() - 1;
  const rows = n > 0 ? sh.getRange(2, 1, n, 18).getDisplayValues() : [];
  const reps = {};
  const rs = sheet_(ss, 'Trip reports');
  if (rs.getLastRow() > 1) rs.getRange(2, 1, rs.getLastRow() - 1, 12).getDisplayValues()
    .forEach(r => { reps[r[11]] = { at: r[0], missed: r[9], cpTimes: r[10], done: r[5], cp: r[7], ph: r[8] }; });
  return {
    now: Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm"),
    trips: rows.filter(r => r[0]).map(r => ({
      id: r[0], gl: r[1], tour: r[2], days: r[3], date: r[4], first: r[5], last: r[6],
      done: +r[7] || 0, total: +r[8] || 0, pct: parseInt(r[9], 10) || 0,
      cp: +r[10] || 0, ph: +r[11] || 0, lastItem: r[12], report: r[13], tab: r[14],
      vp: parseInt(r[15], 10) || 0, pend: parseInt(r[16], 10) || 0, vpct: parseInt(r[17], 10) || 0,
      missed: reps[r[0]] ? reps[r[0]].missed : '',
      rep: reps[r[0]] || null
    }))
  };
}

function tripDetail_(ss, id) {
  const sh = sheet_(ss, 'Trips');
  const hit = id && sh.getRange('A:A').createTextFinder(id).matchEntireCell(true).findNext();
  if (!hit) return { error: 'notfound' };
  const tabName = sh.getRange(hit.getRow(), 15).getDisplayValue();
  const tab = tabName && ss.getSheetByName(tabName);
  if (!tab || tab.getLastRow() < FIRST_ITEM_ROW) return { id, items: [] };
  const admin = tab.getRange(6, 2).getValue() === ADMIN_HEAD;
  const v = tab.getRange(FIRST_ITEM_ROW, 1, tab.getLastRow() - FIRST_ITEM_ROW + 1, admin ? 5 : 4).getValues();
  return { id, admin, items: admin
    ? v.map((r, i) => ({ row: FIRST_ITEM_ROW + i, done: r[0] === true, verified: r[1] === true, section: r[2], item: r[3], at: String(r[4] || '') })).filter(x => x.item)
    : v.map((r, i) => ({ row: FIRST_ITEM_ROW + i, done: r[0] === true, verified: false, section: r[1], item: r[2], at: String(r[3] || '') })).filter(x => x.item) };
}

/** Admin panel: tick or untick "Verified by Admin" for item rows of one trip (rows = "7,8,9", v = 1 or 0). */
function verifyItems_(ss, p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const sh = sheet_(ss, 'Trips');
    const id = String(p.id || '');
    const hit = id && sh.getRange('A:A').createTextFinder(id).matchEntireCell(true).findNext();
    if (!hit) return { error: 'notfound' };
    const tab = ss.getSheetByName(sh.getRange(hit.getRow(), 15).getDisplayValue());
    if (!tab || tab.getRange(6, 2).getValue() !== ADMIN_HEAD) return { error: 'notfound' };
    const last = tab.getLastRow(), val = String(p.v) === '1';
    String(p.rows || '').split(',').map(Number)
      .filter(r => r >= FIRST_ITEM_ROW && r <= last && tab.getRange(r, 4).getValue())
      .forEach(r => tab.getRange(r, 2).setValue(val));
    SpreadsheetApp.flush();
    return Object.assign({ ok: true }, tripDetail_(ss, id));
  } finally {
    lock.releaseLock();
  }
}

/** Admin panel: the latest ticks from the Activity log, newest first. */
function activity_(ss, p) {
  const sh = sheet_(ss, 'Activity log');
  const n = sh.getLastRow() - 1, k = Math.min(n, Math.max(10, Math.min(500, Number(p.n) || 150)));
  if (k <= 0) return { rows: [] };
  return { rows: sh.getRange(sh.getLastRow() - k + 1, 1, k, 11).getDisplayValues().reverse()
    .map(r => ({ at: r[0], gl: r[1], tour: r[2], date: r[3], section: r[5], item: r[6], status: r[7], id: r[10] })) };
}

/** Admin panel: every tab's values, for the "Download backup" button (built into .xlsx in the browser). */
function backup_(ss) {
  return { at: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'), sheets: ss.getSheets().map(sh => {
    const r = sh.getLastRow(), c = sh.getLastColumn();
    const vals = r && c ? sh.getRange(1, 1, r, c).getValues().map(row => row.map(x =>
      x instanceof Date ? Utilities.formatDate(x, TZ, 'yyyy-MM-dd HH:mm:ss') : x)) : [];
    return { name: sh.getName(), values: vals };
  }) };
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = book_();
    const ren = glPublic_(ss).renames;          // a phone still using an old GL name is moved to the new one
    if (d.gl && ren[String(d.gl).trim()]) d.gl = ren[String(d.gl).trim()];
    // Only a signed-in GL may write, and only to their own trips
    const who = whoIs_(ss, d.token);
    if (!who) return out_('auth');
    if (d.type !== 'checklist' && String(d.gl || '').trim() !== who) return out_('not your trip');
    const now = Utilities.formatDate(new Date(), TZ, 'dd-MMM-yyyy HH:mm');
    applyChecklist_(ss, d);
    if (d.type === 'checklist') return out_('ok');
    const tripId = clean_(d.tripId);
    if (!tripId) return out_('missing trip');

    if (d.type === 'tick') {
      sheet_(ss, 'Activity log').appendRow([now, clean_(d.gl), clean_(d.tour), clean_(d.departure), clean_(d.days),
        clean_(d.section), clean_(d.item), clean_(d.status), clean_(d.clientTime), num_(d.pct) + '%', tripId]);
    }
    if (d.type === 'report') {
      sheet_(ss, 'Trip reports').appendRow([now, clean_(d.gl), clean_(d.tour), clean_(d.departure), clean_(d.days),
        num_(d.done) + ' / ' + num_(d.total), num_(d.pct) + '%', num_(d.checkpoints) + ' / ' + (num_(d.cpTotal) || 16), num_(d.photos) + ' / 9',
        clean_(d.missed, 5000) || 'None — all done', clean_(d.checkpointTimes, 5000), tripId]);
    }
    const trips = sheet_(ss, 'Trips');
    const row = tripRow_(trips, tripId);
    const prev = row.existing ? trips.getRange(row.n, 1, 1, 15).getValues()[0] : [];
    const tab = glTab_(ss, d, prev[14] ? String(prev[14]) : '', now, d.type === 'report' ? now : (prev[13] || ''));
    upsertTrip_(trips, row, prev, d, tripId, now, tab);
    return out_('ok');
  } catch (err) {
    return out_('error: ' + err);
  } finally {
    lock.releaseLock();
  }
}

/* ---------- GL list (managed from the Admin panel) ----------
   Tab "GL list": GL name · Status (Active / Removed) · Previous names (old names, separated by |) · Updated.
   - Active names fill the GL checklist dropdown.
   - Rename: also renames the GL in Trips, their GL tabs, Activity log and Trip reports. Old names keep working on phones.
   - Remove: hides the GL from the dropdown. Past trips and scores are kept. Restore brings them back. */
function glRows_(ss) {
  const sh = sheet_(ss, GL_TAB);
  const n = sh.getLastRow() - 1;
  return { sh, rows: n > 0 ? sh.getRange(2, 1, n, 4).getValues().map(r => r.map(String)) : [] };
}
function glPublic_(ss) {
  const rows = glRows_(ss).rows.filter(r => r[0]);
  const renames = {};
  rows.forEach(r => r[2].split('|').map(x => x.trim()).filter(Boolean).forEach(o => { renames[o] = r[0]; }));
  return { gls: rows.map(r => ({ name: r[0], status: r[1] || 'Active', previous: r[2] })), renames };
}
function glAdmin_(ss, p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const { sh, rows } = glRows_(ss);
    const op = String(p.op || ''), name = clean_(p.name), nn = clean_(p.newName);
    const now = Utilities.formatDate(new Date(), TZ, 'dd-MMM-yyyy HH:mm');
    const i = rows.findIndex(r => r[0] === name);
    const taken = x => rows.some(r => r[0].toLowerCase() === x.toLowerCase());
    if (op === 'seed') {
      JSON.parse(p.names || '[]').map(x => clean_(x)).filter(x => x && !taken(x))
        .forEach(x => { sh.appendRow([x, 'Active', '', now]); rows.push([x, 'Active', '', now]); });
    } else if (op === 'add') {
      if (!name) return { error: 'name' };
      if (i >= 0) sh.getRange(i + 2, 2, 1, 3).setValues([['Active', rows[i][2], now]]);
      else if (taken(name)) return { error: 'exists' };
      else sh.appendRow([name, 'Active', '', now]);
    } else if (op === 'remove' || op === 'restore') {
      if (i < 0) return { error: 'notfound' };
      sh.getRange(i + 2, 2, 1, 3).setValues([[op === 'remove' ? 'Removed' : 'Active', rows[i][2], now]]);
    } else if (op === 'rename') {
      if (i < 0) return { error: 'notfound' };
      if (!nn) return { error: 'name' };
      if (nn !== name && taken(nn)) return { error: 'exists' };
      const prev = rows[i][2].split('|').map(x => x.trim()).filter(x => x && x !== nn);
      if (!prev.includes(name) && nn !== name) prev.push(name);
      sh.getRange(i + 2, 1, 1, 4).setValues([[nn, rows[i][1] || 'Active', prev.join(' | '), now]]);
      if (nn !== name) {
        renameEverywhere_(ss, name, nn);
        const a = auth_();                       // the GL keeps their PIN and stays signed in
        if (a[name]) { a[nn] = a[name]; delete a[name]; saveAuth_(a); }
      }
    } else if (op === 'setPin') {
      if (i < 0) return { error: 'notfound' };
      const pin = String(p.newPin || '');
      if (!/^\d{4,6}$/.test(pin)) return { error: 'pinformat' };
      const a = auth_();
      a[name] = newPin_(pin, ((a[name] && a[name].v) || 0) + 1);   // new version signs out every phone
      saveAuth_(a);
      CacheService.getScriptCache().remove('fail:' + name);
    } else if (op === 'logout') {
      const a = auth_();
      if (!a[name]) return { error: 'nopin' };
      a[name].v += 1; saveAuth_(a);
    } else if (op !== 'list') return { error: 'op' };
    return Object.assign({ ok: true }, glPublic_(ss), { pins: Object.keys(auth_()) });
  } finally {
    lock.releaseLock();
  }
}
/* ---------- GL sign-in (personal PIN) ----------
   PINs are kept only as salted SHA-256 hashes in Script properties (GL_AUTH), never in the sheet.
   A sign-in token is the GL name + a version, signed with a secret (AUTH_SECRET). Changing or
   resetting a PIN, or "Log out phones", raises the version, so every older token stops working. */
const AUTH_KEY = 'GL_AUTH', MAX_FAILS = 5, LOCK_SECS = 900;
function auth_() { return JSON.parse(PropertiesService.getScriptProperties().getProperty(AUTH_KEY) || '{}'); }
function saveAuth_(a) { PropertiesService.getScriptProperties().setProperty(AUTH_KEY, JSON.stringify(a)); }
function secret_() {
  const props = PropertiesService.getScriptProperties();
  let k = props.getProperty('AUTH_SECRET');
  if (!k) { k = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('AUTH_SECRET', k); }
  return k;
}
function hex_(bytes) { return bytes.map(b => ('0' + (b & 255).toString(16)).slice(-2)).join(''); }
function hashPin_(pin, salt) { return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pin, Utilities.Charset.UTF_8)); }
function newPin_(pin, v) { const salt = Utilities.getUuid(); return { s: salt, h: hashPin_(pin, salt), v: v }; }
function sign_(gl, v) { return hex_(Utilities.computeHmacSha256Signature(gl + '|' + v, secret_(), Utilities.Charset.UTF_8)); }
function token_(gl, v) { return Utilities.base64EncodeWebSafe(JSON.stringify([gl, v]), Utilities.Charset.UTF_8) + '.' + sign_(gl, v); }
/** The GL a token belongs to (following renames), or '' if it is missing, forged or signed out. */
function whoIs_(ss, tok) {
  try {
    const parts = String(tok || '').split('.');
    if (parts.length !== 2) return '';
    const body = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString());
    const gl = String(body[0]), v = Number(body[1]);
    if (sign_(gl, v) !== parts[1]) return '';
    const ren = glPublic_(ss).renames, cur = ren[gl] || gl, a = auth_()[cur];
    return a && a.v === v ? cur : '';
  } catch (err) { return ''; }
}
function checkPin_(name, pin) {
  const cache = CacheService.getScriptCache(), key = 'fail:' + name;
  const fails = Number(cache.get(key) || 0);
  if (fails >= MAX_FAILS) return { error: 'locked' };
  const a = auth_()[name];
  if (!a) return { error: 'nopin' };
  if (hashPin_(String(pin || ''), a.s) !== a.h) {
    cache.put(key, String(fails + 1), LOCK_SECS); Utilities.sleep(700);
    return { error: fails + 1 >= MAX_FAILS ? 'locked' : 'wrong', left: MAX_FAILS - fails - 1 };
  }
  cache.remove(key);
  return { ok: true, a };
}
function glLogin_(ss, p) {
  const name = clean_(p.gl);
  const g = glPublic_(ss).gls.find(x => x.name === name);
  if (!g || g.status === 'Removed') return { error: 'notfound' };
  const r = checkPin_(name, p.pin);
  return r.ok ? { ok: true, gl: name, token: token_(name, r.a.v) } : r;
}
function glPinChange_(ss, p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const who = whoIs_(ss, p.token);
    if (!who) return { error: 'auth' };
    if (!/^\d{4,6}$/.test(String(p.newPin || ''))) return { error: 'pinformat' };
    const r = checkPin_(who, p.oldPin);
    if (!r.ok) return r;
    const a = auth_();
    a[who] = newPin_(String(p.newPin), a[who].v + 1);   // other phones are signed out
    saveAuth_(a);
    return { ok: true, gl: who, token: token_(who, a[who].v) };
  } finally {
    lock.releaseLock();
  }
}

function renameEverywhere_(ss, oldName, nn) {
  const sc = sheet_(ss, SCHED_TAB);
  if (sc.getLastRow() > 1) {
    const g = sc.getRange(2, 6, sc.getLastRow() - 1, 1);
    g.setValues(g.getValues().map(r => [String(r[0]).split(/\s+or\s+/i).map(x => x.trim() === oldName ? nn : x.trim()).join(' or ')]));
  }
  ['Activity log', 'Trip reports'].forEach(n => {
    const s = sheet_(ss, n);
    if (s.getLastRow() > 1) s.getRange(2, 2, s.getLastRow() - 1, 1).createTextFinder(oldName).matchEntireCell(true).replaceAllWith(nn);
  });
  const tr = sheet_(ss, 'Trips');
  for (let r = 2; r <= tr.getLastRow(); r++) {
    if (String(tr.getRange(r, 2).getValue()) !== oldName) continue;
    tr.getRange(r, 2).setValue(nn);
    const tab = ss.getSheetByName(tr.getRange(r, 15).getDisplayValue());
    if (!tab) continue;
    const cur = tab.getName();
    if (cur.indexOf(oldName + ' · ') === 0) {
      const want = (nn + cur.slice(oldName.length)).replace(/[:\\\/?*\[\]]/g, '-').slice(0, 95);
      if (!ss.getSheetByName(want)) tab.setName(want);
    }
    const t = String(tab.getRange('A1').getValue());
    if (t.indexOf(oldName) === 0) tab.getRange('A1').setValue(nn + t.slice(oldName.length));
    tr.getRange(r, 15).setFormula('=HYPERLINK("#gid=' + tab.getSheetId() + '","' + tab.getName().replace(/"/g, "'") + '")');
  }
}

/* ---------- Tour schedule (managed from the Admin panel) ----------
   Tab "Schedule": ID · Travel date (yyyy-mm-dd) · Hijri date · Tour days · Bus · GL (one name, or "A or B") · Tour · Updated */
function schedRows_(ss) {
  const sh = sheet_(ss, SCHED_TAB);
  sh.getRange('B:B').setNumberFormat('@');
  const n = sh.getLastRow() - 1;
  return { sh, rows: n > 0 ? sh.getRange(2, 1, n, 8).getDisplayValues() : [] };
}
function schedPublic_(ss) {
  return { sched: schedRows_(ss).rows.filter(r => r[0] && /^\d{4}-\d{2}-\d{2}$/.test(r[1]))
    .map(r => ({ id: r[0], date: r[1], hijri: r[2], days: +r[3] || 3, bus: r[4], gl: r[5], tour: r[6] }))
    .sort((a, b) => a.date < b.date ? -1 : a.date > b.date ? 1 : 0) };
}
function schedAdmin_(ss, p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const { sh, rows } = schedRows_(ss);
    const op = String(p.op || '');
    const now = Utilities.formatDate(new Date(), TZ, 'dd-MMM-yyyy HH:mm');
    const row = x => {
      const date = String(x.date || '').trim();
      if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('date');
      if (!clean_(x.gl)) throw new Error('gl');
      return [date, clean_(x.hijri), Math.max(1, Math.min(30, parseInt(x.days, 10) || 3)), clean_(x.bus) || 'B-1', clean_(x.gl), clean_(x.tour), now];
    };
    const newId = () => 'S' + Date.now().toString(36).toUpperCase() + Math.random().toString(36).slice(2, 5).toUpperCase();
    try {
      if (op === 'seed') {
        if (!rows.some(r => r[0])) JSON.parse(p.rows || '[]').forEach((x, k) =>
          sh.appendRow(['S' + (k + 1), ...row({ date: x[0], hijri: x[2], days: x[3], bus: x[4], gl: x[5], tour: x[6] || '' })]));
      } else if (op === 'add') {
        sh.appendRow([newId(), ...row(p)]);
      } else if (op === 'edit' || op === 'delete') {
        const i = rows.findIndex(r => r[0] === String(p.id || ''));
        if (i < 0) return { error: 'notfound' };
        if (op === 'delete') sh.deleteRow(i + 2);
        else sh.getRange(i + 2, 2, 1, 7).setValues([row(p)]);
      } else return { error: 'op' };
    } catch (err) {
      return { error: String(err.message || err) === 'date' ? 'date' : String(err.message || err) === 'gl' ? 'gl' : 'save' };
    }
    return Object.assign({ ok: true }, schedPublic_(ss));
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Master checklist ----------
   The newest checklist seen from the site is kept in Script properties (CHECKLIST).
   - A newer site with more items: every existing GL tab is upgraded (new rows added, all GL/Admin ticks kept).
   - An older, cached site with fewer items: its ticks are mapped onto the master list, so tabs never shrink. */
function keyOf_(sec, item) { return String(item).trim(); }  // items are unique; section titles can change
function checklist_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('CHECKLIST') || 'null'); } catch (e) { return null; }
}
function applyChecklist_(ss, d) {
  if (!Array.isArray(d.state) || !d.state.length) return;
  const inc = d.state.map(s => [clean_(s[1]), clean_(s[2])]);
  let c = checklist_();
  if (!c || inc.length >= c.length) {
    if (!c || JSON.stringify(c) !== JSON.stringify(inc)) {
      PropertiesService.getScriptProperties().setProperty('CHECKLIST', JSON.stringify(inc));
      if (c) upgradeAll_(ss, inc);
    }
    c = inc;
  } else {
    const by = {};
    d.state.forEach(s => { by[keyOf_(clean_(s[1]), clean_(s[2]))] = s[3]; });
    d.state = c.map((k, i) => ['m' + i, k[0], k[1], by[keyOf_(k[0], k[1])] || '']);
  }
  d.total = c.length;
  d.done = d.state.filter(s => s[3]).length;
  d.pct = Math.round(d.done / d.total * 100);
}
/** Brings every existing GL tab onto the master list. Keeps Done by GL, Verified by Admin and times per item. */
function upgradeAll_(ss, c) {
  const tr = sheet_(ss, 'Trips');
  for (let r = 2; r <= tr.getLastRow(); r++) {
    const name = tr.getRange(r, 15).getDisplayValue();
    const sh = name && ss.getSheetByName(name);
    if (!sh || String(sh.getRange(6, 2).getValue()) !== ADMIN_HEAD || sh.getLastRow() < FIRST_ITEM_ROW) continue;
    const v = sh.getRange(FIRST_ITEM_ROW, 1, sh.getLastRow() - FIRST_ITEM_ROW + 1, 5).getValues().filter(x => x[3]);
    if (v.length === c.length && v.every((x, i) => keyOf_(x[2], x[3]) === keyOf_(c[i][0], c[i][1]))) continue;
    const by = {}; v.forEach(x => { by[keyOf_(x[2], x[3])] = x; });
    ensureLayout_(sh, c.length);
    const rows = c.map(k => { const x = by[keyOf_(k[0], k[1])]; return [x ? x[0] === true : false, x ? x[1] === true : false, k[0], k[1], x ? x[4] : '']; });
    sh.getRange(FIRST_ITEM_ROW, 1, rows.length, 5).setValues(rows);
    const done = rows.filter(x => x[0]).length, pct = Math.round(done / c.length * 100);
    sh.getRange('C3').setValue(pct + '%  (' + done + ' / ' + c.length + ')');
    tr.getRange(r, 8, 1, 3).setValues([[done, c.length, pct + '%']]);
  }
}

/* ---------- Trips overview ---------- */

/**
 * Run once after restoring a backup (.xlsx imported into a new Google Sheet).
 * Excel cuts tab names to 31 characters, so this gives each GL trip tab its full name back,
 * relinks it from the Trips tab and rebuilds the verified-points and leaderboard formulas.
 * Admin ticks ("Verified by Admin") are kept.
 */
function restoreAfterImport() {
  const ss = book_();
  const tr = ss.getSheetByName('Trips');
  const n = tr.getLastRow() - 1;
  if (n > 0) {
    const names = tr.getRange(2, 15, n, 1).getDisplayValues();
    names.forEach((r, i) => {
      const full = String(r[0] || '').trim();
      if (!full) return;
      let tab = ss.getSheetByName(full);
      if (!tab) {
        tab = ss.getSheets().find(t => MAIN.indexOf(t.getName()) < 0 && full.indexOf(t.getName()) === 0 && t.getName().length >= 20);
        if (tab) tab.setName(full);
      }
      if (!tab) return;
      tr.getRange(i + 2, 15).setFormula('=HYPERLINK("#gid=' + tab.getSheetId() + '","' + full.replace(/"/g, "'") + '")');
      verifyFormulas_(tr, i + 2);
    });
  }
  setup();
}
function tripRow_(sh, tripId) {
  const hit = sh.getRange('A:A').createTextFinder(tripId).matchEntireCell(true).findNext();
  return hit ? { n: hit.getRow(), existing: true } : { n: sh.getLastRow() + 1, existing: false };
}

function upsertTrip_(sh, row, prev, d, tripId, now, tab) {
  sh.getRange(row.n, 1, 1, 14).setValues([[
    tripId,
    clean_(d.gl) || prev[1] || '',
    clean_(d.tour) || prev[2] || '',
    clean_(d.days) || prev[3] || '',
    clean_(d.departure) || prev[4] || '',
    prev[5] || now,
    now,
    num_(d.done),
    num_(d.total),
    num_(d.pct) + '%',
    num_(d.checkpoints),
    num_(d.photos),
    d.type === 'tick' && d.status === 'Done' ? clean_(d.item) : (prev[12] || ''),
    d.type === 'report' ? now : (prev[13] || '')
  ]]);
  if (tab) {
    sh.getRange(row.n, 15).setFormula('=HYPERLINK("#gid=' + tab.getSheetId() + '","' + tab.getName().replace(/"/g, "'") + '")');
    if (!row.existing || !sh.getRange(row.n, 16).getFormula()) verifyFormulas_(sh, row.n);
  }
}

/** Leaderboard columns K–N: GL standings — verified points added up over every trip a GL leads. */
function glStandings_(lb) {
  lb.getRange('K1').setFormula('=QUERY(Trips!B2:Q,"select B, count(B), sum(P), sum(Q) where B is not null group by B order by sum(P) desc label B \'GL standings\', count(B) \'Trips\', sum(P) \'Verified points (all trips)\', sum(Q) \'Pending\'",0)');
  lb.getRange('K1:N1').setFontWeight('bold').setBackground('#123526').setFontColor('#e8d6a8');
  [220, 70, 190, 90].forEach((w, i) => lb.setColumnWidth(11 + i, w));
}

/** Trips columns P–R: points that are ticked by the GL AND verified by Admin (read live from the GL tab). */
function verifyFormulas_(sh, r) {
  const ref = `"'"&SUBSTITUTE(O${r},"'","''")&"'!`;
  sh.getRange(r, 16, 1, 3).setFormulas([[
    `=IFERROR(COUNTIFS(INDIRECT(${ref}A7:A300"),TRUE,INDIRECT(${ref}B7:B300"),TRUE),0)`,
    `=IFERROR(COUNTIF(INDIRECT(${ref}A7:A300"),TRUE)-P${r},0)`,
    `=IFERROR(P${r}/I${r},0)`
  ]]);
  sh.getRange(r, 18).setNumberFormat('0%');
}

/* ---------- One tab per GL trip ---------- */

function tabName_(d) {
  const gl = clean_(d.gl).replace(/^'/, '') || 'GL';
  let date = 'date not set';
  const m = String(d.departure || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) date = Utilities.formatDate(new Date(+m[1], +m[2] - 1, +m[3]), TZ, 'dd MMM yyyy');
  return (gl + ' · ' + date).replace(/[:\\\/?*\[\]]/g, '-').slice(0, 95);
}

/** Creates or updates this trip's tab. Returns the sheet. */
function glTab_(ss, d, prevName, now, reportTime) {
  const state = Array.isArray(d.state) ? d.state : null;
  const want = tabName_(d);
  let sh = prevName ? ss.getSheetByName(prevName) : null;
  if (!sh) {
    if (!state) return null;
    let name = want, k = 2;
    while (ss.getSheetByName(name)) name = want + ' (' + (k++) + ')';
    sh = ss.insertSheet(name, MAIN.length);
    build_(sh, state.length);
  } else if (sh.getName() !== want && !/^.+ \(\d+\)$/.test(sh.getName()) && !ss.getSheetByName(want)) {
    sh.setName(want);
  }
  if (!state) return sh;

  const pct = num_(d.pct);
  sh.getRange('A1').setValue(clean_(d.gl) + '  —  ' + (clean_(d.tour) || 'Tour name not set'));
  sh.getRange('A3:G3').setValues([[
    clean_(d.departure) ? tabName_(d).split(' · ')[1] : 'Not set',
    clean_(d.days) ? clean_(d.days) + ' days' : '—',
    pct + '%  (' + num_(d.done) + ' / ' + num_(d.total) + ')',
    num_(d.checkpoints) + ' / ' + (num_(d.cpTotal) || 16),
    num_(d.photos) + ' / 9',
    now,
    reportTime || 'Not yet'
  ]]);
  sh.getRange('C4').setFormula('=SPARKLINE(' + pct + ',{"charttype","bar";"max",100;"color1","#2e9a5e";"empty","zero"})');

  // A = Done by GL (from the site) · B = Verified by Admin (ticked in the sheet, never overwritten) · C–E = section, item, time
  const n = state.length;
  ensureLayout_(sh, n);
  const keys = state.map(s => clean_(s[1]) + '\u0001' + clean_(s[2]));
  const ikey = state.map(s => keyOf_('', clean_(s[2])));
  const cur = sh.getRange(FIRST_ITEM_ROW, 3, n, 2).getValues();
  if (!cur.every((r, i) => String(r[0]) + '\u0001' + String(r[1]) === keys[i])) {
    // Item list is new or has changed order: carry each Admin tick over by item, then write the item text
    const ver = {};
    if (sh.getLastRow() >= FIRST_ITEM_ROW) sh.getRange(FIRST_ITEM_ROW, 2, sh.getLastRow() - FIRST_ITEM_ROW + 1, 3).getValues()
      .forEach(r => { if (r[2]) ver[keyOf_('', r[2])] = r[0] === true; });
    sh.getRange(FIRST_ITEM_ROW, 2, n, 1).setValues(ikey.map(k => [ver[k] === true]));
    sh.getRange(FIRST_ITEM_ROW, 3, n, 2).setValues(state.map(s => [clean_(s[1]), clean_(s[2])]));
  }
  sh.getRange(FIRST_ITEM_ROW, 1, n, 1).setValues(state.map(s => [!!s[3]]));
  sh.getRange(FIRST_ITEM_ROW, 5, n, 1).setValues(state.map(s => [s[3] && s[3] !== '✓' ? clean_(s[3]) : (s[3] ? 'Done' : '')]));
  sh.setTabColor(pct >= 100 ? '#2e9a5e' : pct > 0 ? GOLD : '#9e9e9e');
  return sh;
}

/** New GL tab: clears it, then lays it out. */
function build_(sh, n) {
  sh.clear(); sh.clearConditionalFormatRules();
  const last = FIRST_ITEM_ROW + n - 1;
  if (sh.getMaxRows() < last) sh.insertRowsAfter(sh.getMaxRows(), last - sh.getMaxRows());
  if (sh.getMaxRows() > last + 2) sh.deleteRows(last + 3, sh.getMaxRows() - last - 2);
  if (sh.getMaxColumns() > 9) sh.deleteColumns(10, sh.getMaxColumns() - 9);
  layout_(sh, n, FIRST_ITEM_ROW);
}

/** Existing tab: adds the Admin column to tabs made before it existed, and rows if the checklist grew. Keeps all ticks. */
function ensureLayout_(sh, n) {
  const h = String(sh.getRange(6, 2).getValue());
  const need = FIRST_ITEM_ROW + n - 1;
  if (h === ADMIN_HEAD && sh.getMaxRows() >= need && sh.getRange(need, 2).getDataValidation()) return;
  if (h !== ADMIN_HEAD) { sh.insertColumnAfter(1); return layout_(sh, n, FIRST_ITEM_ROW, true); }
  let from = FIRST_ITEM_ROW;
  while (from <= Math.min(need, sh.getMaxRows()) && sh.getRange(from, 2).getDataValidation()) from++;
  layout_(sh, n, from);
}

/** Formatting only (no data cleared). Checkboxes are added from row `from` down, so existing Admin ticks stay. */
function layout_(sh, n, from, keepAdminBlank) {
  const last = FIRST_ITEM_ROW + n - 1;
  if (sh.getMaxRows() < last) sh.insertRowsAfter(sh.getMaxRows(), last - sh.getMaxRows());
  if (sh.getMaxColumns() < 9) sh.insertColumnsAfter(sh.getMaxColumns(), 9 - sh.getMaxColumns());

  sh.getRange('A1:I1').breakApart().merge().setBackground(GREEN).setFontColor('#ffffff').setFontSize(14).setFontWeight('bold')
    .setVerticalAlignment('middle');
  sh.setRowHeight(1, 38);
  sh.getRange('A2:I2').setValues([['Travel date', 'Tour days', 'GL progress', 'Checkpoints', 'Photos', 'Last update', 'Report submitted', 'Verified points', 'Pending verification']])
    .setFontColor(GOLD).setFontWeight('bold').setFontSize(9);
  sh.getRange('A3:I3').setFontWeight('bold').setFontSize(11);
  sh.getRange('H3').setFormula(`=COUNTIFS(A${FIRST_ITEM_ROW}:A${last},TRUE,B${FIRST_ITEM_ROW}:B${last},TRUE)`).setNumberFormat(`0" / ${n}"`).setFontColor(DONE_INK);
  sh.getRange('I3').setFormula(`=COUNTIF(A${FIRST_ITEM_ROW}:A${last},TRUE)-H3`).setFontColor(PEND_INK);
  sh.getRange('A5').setValue('Column A fills automatically from the GL checklist site. Admin: tick column B to verify. Green = verified · Orange = waiting for Admin · Grey = not done.')
    .setFontColor('#9e9e9e').setFontStyle('italic').setFontSize(9);
  sh.getRange('A6:E6').setValues([['Done by GL', ADMIN_HEAD, 'Section', 'Checklist item', 'Done at']])
    .setBackground(GREEN).setFontColor('#ffffff').setFontWeight('bold').setWrap(true);
  sh.getRange('B6').setBackground(GOLD);

  if (from <= last) {
    sh.getRange(from, 1, last - from + 1, 1).insertCheckboxes();
    const b = sh.getRange(from, 2, last - from + 1, 1);
    b.insertCheckboxes();
    if (keepAdminBlank) b.setValue(false);
  }
  const items = sh.getRange(FIRST_ITEM_ROW, 1, n, 5);
  sh.getRange(FIRST_ITEM_ROW, 1, n, 2).setHorizontalAlignment('center');
  items.setVerticalAlignment('middle').setWrap(true);
  sh.getRange(FIRST_ITEM_ROW, 5, n, 1).setHorizontalAlignment('center');

  const a = '$A' + FIRST_ITEM_ROW, v = '$B' + FIRST_ITEM_ROW;
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(`=AND(${a}=TRUE,${v}=TRUE)`)
      .setBackground(DONE_BG).setFontColor(DONE_INK).setRanges([items]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(`=${a}=TRUE`)
      .setBackground(PEND_BG).setFontColor(PEND_INK).setRanges([items]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(`=${a}<>TRUE`)
      .setBackground(TODO_BG).setFontColor(TODO_INK).setRanges([items]).build()
  ]);
  items.setBorder(true, true, true, true, false, true, '#ffffff', SpreadsheetApp.BorderStyle.SOLID_THICK);

  [110, 120, 210, 470, 130, 140, 140, 120, 140].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setFrozenRows(6);
  sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(p => p.remove());
  const pr = sh.protect().setDescription('Filled by the GL checklist site — Admin column B is open for verification').setWarningOnly(true);
  try { pr.setUnprotectedRanges([sh.getRange(FIRST_ITEM_ROW, 2, n, 1)]); } catch (e) { /* warning-only sheets may not allow this; the warning just shows once */ }
}

/* ---------- helpers ---------- */

function sheet_(ss, name) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    const h = HEAD[name];
    sh.appendRow(h);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, h.length).setFontWeight('bold').setBackground(GREEN).setFontColor('#ffffff');
  }
  return sh;
}

/** Plain text only: trims length and stops values being read as formulas. */
function clean_(v, max) {
  let s = String(v == null ? '' : v).slice(0, max || 300).trim();
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}
function num_(v) { const n = Number(v); return isFinite(n) ? n : 0; }
function out_(t) { return ContentService.createTextOutput(t); }

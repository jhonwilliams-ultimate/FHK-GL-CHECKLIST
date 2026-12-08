/**
 * FHK GL Trip Checklist — Google Sheet receiver
 * Faiz e Husaini, Kuwait
 *
 * Standalone Apps Script project linked to the sheet by SHEET_ID below.
 * After changing this file: run  setup  once, then
 * Deploy → Manage deployments → Edit → Version: New version → Deploy (keeps the same URL).
 *
 * Dashboard: dashboard.html reads ?action=dash with the PIN in Script properties (DASH_PIN).
 *
 * Tabs:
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
const MAIN = ['Trips', 'Activity log', 'Trip reports'];
const FIRST_ITEM_ROW = 7;

const HEAD = {
  'Trips': ['Trip ID', 'GL name', 'Tour name', 'Tour days', 'Departure date',
            'First update', 'Last update', 'Items done', 'Total items', '% complete',
            'Checkpoints (of 15)', 'Photos (of 9)', 'Last item ticked', 'Report submitted', 'GL tab'],
  'Activity log': ['Received (Kuwait time)', 'GL name', 'Tour name', 'Departure date', 'Tour days',
                   'Section', 'Item', 'Status', 'Phone time', '% complete', 'Trip ID'],
  'Trip reports': ['Received (Kuwait time)', 'GL name', 'Tour name', 'Departure date', 'Tour days',
                   'Items done', '% complete', 'Checkpoints (of 15)', 'Photos (of 9)',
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
  const first = ss.getSheetByName('Sheet1');
  if (first && first.getLastRow() === 0) ss.deleteSheet(first);
}

/* ---------- Management dashboard feed (dashboard.html) ----------
   Needs the PIN saved in Project Settings → Script properties as DASH_PIN.
   ?action=dash&pin=…        all trips (summary)
   ?action=trip&id=…&pin=…   one trip's full checklist                      */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (!p.action) return ContentService.createTextOutput('FHK GL checklist endpoint is running.');
  const pin = PropertiesService.getScriptProperties().getProperty('DASH_PIN');
  if (!pin || String(p.pin || '') !== pin) { Utilities.sleep(800); return json_({ error: 'pin' }); }
  const ss = book_();
  if (p.action === 'dash') return json_(dash_(ss));
  if (p.action === 'trip') return json_(tripDetail_(ss, String(p.id || '')));
  return json_({ error: 'action' });
}

function dash_(ss) {
  const sh = sheet_(ss, 'Trips');
  const n = sh.getLastRow() - 1;
  const rows = n > 0 ? sh.getRange(2, 1, n, 15).getDisplayValues() : [];
  const reps = {};
  const rs = sheet_(ss, 'Trip reports');
  if (rs.getLastRow() > 1) rs.getRange(2, 1, rs.getLastRow() - 1, 12).getDisplayValues()
    .forEach(r => { reps[r[11]] = { at: r[0], missed: r[9], cpTimes: r[10] }; });
  return {
    now: Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm"),
    trips: rows.filter(r => r[0]).map(r => ({
      id: r[0], gl: r[1], tour: r[2], days: r[3], date: r[4], first: r[5], last: r[6],
      done: +r[7] || 0, total: +r[8] || 0, pct: parseInt(r[9], 10) || 0,
      cp: +r[10] || 0, ph: +r[11] || 0, lastItem: r[12], report: r[13], tab: r[14],
      missed: reps[r[0]] ? reps[r[0]].missed : ''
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
  const v = tab.getRange(FIRST_ITEM_ROW, 1, tab.getLastRow() - FIRST_ITEM_ROW + 1, 4).getValues();
  return { id, items: v.filter(r => r[2]).map(r => ({ done: r[0] === true, section: r[1], item: r[2], at: String(r[3] || '') })) };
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
    const now = Utilities.formatDate(new Date(), TZ, 'dd-MMM-yyyy HH:mm');
    const tripId = clean_(d.tripId);
    if (!tripId) return out_('missing trip');

    if (d.type === 'tick') {
      sheet_(ss, 'Activity log').appendRow([now, clean_(d.gl), clean_(d.tour), clean_(d.departure), clean_(d.days),
        clean_(d.section), clean_(d.item), clean_(d.status), clean_(d.clientTime), num_(d.pct) + '%', tripId]);
    }
    if (d.type === 'report') {
      sheet_(ss, 'Trip reports').appendRow([now, clean_(d.gl), clean_(d.tour), clean_(d.departure), clean_(d.days),
        num_(d.done) + ' / ' + num_(d.total), num_(d.pct) + '%', num_(d.checkpoints) + ' / 15', num_(d.photos) + ' / 9',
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

/* ---------- Trips overview ---------- */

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
  }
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
    num_(d.checkpoints) + ' / 15',
    num_(d.photos) + ' / 9',
    now,
    reportTime || 'Not yet'
  ]]);
  sh.getRange('C4').setFormula('=SPARKLINE(' + pct + ',{"charttype","bar";"max",100;"color1","#2e9a5e";"empty","zero"})');

  const rows = state.map(s => [s[3] ? true : false, clean_(s[1]), clean_(s[2]), s[3] && s[3] !== '✓' ? clean_(s[3]) : (s[3] ? 'Done' : '')]);
  const r = sh.getRange(FIRST_ITEM_ROW, 1, rows.length, 4);
  if (sh.getMaxRows() < FIRST_ITEM_ROW + rows.length) build_(sh, rows.length);
  r.setValues(rows);
  sh.setTabColor(pct >= 100 ? '#2e9a5e' : pct > 0 ? GOLD : '#9e9e9e');
  return sh;
}

/** Lays out a GL tab: summary on top, checklist below, green/grey formatting. */
function build_(sh, n) {
  sh.clear(); sh.clearConditionalFormatRules();
  const last = FIRST_ITEM_ROW + n - 1;
  if (sh.getMaxRows() < last) sh.insertRowsAfter(sh.getMaxRows(), last - sh.getMaxRows());
  if (sh.getMaxRows() > last + 2) sh.deleteRows(last + 3, sh.getMaxRows() - last - 2);
  if (sh.getMaxColumns() > 7) sh.deleteColumns(8, sh.getMaxColumns() - 7);

  sh.getRange('A1:G1').merge().setBackground(GREEN).setFontColor('#ffffff').setFontSize(14).setFontWeight('bold')
    .setVerticalAlignment('middle');
  sh.setRowHeight(1, 38);
  sh.getRange('A2:G2').setValues([['Travel date', 'Tour days', 'Progress', 'Checkpoints', 'Photos', 'Last update', 'Report submitted']])
    .setFontColor(GOLD).setFontWeight('bold').setFontSize(9);
  sh.getRange('A3:G3').setFontWeight('bold').setFontSize(11);
  sh.getRange('A5').setValue('Updated automatically from the GL checklist site — do not edit.').setFontColor('#9e9e9e').setFontStyle('italic').setFontSize(9);
  sh.getRange('A6:D6').setValues([['Done', 'Section', 'Checklist item', 'Done at']])
    .setBackground(GREEN).setFontColor('#ffffff').setFontWeight('bold');

  const items = sh.getRange(FIRST_ITEM_ROW, 1, n, 4);
  sh.getRange(FIRST_ITEM_ROW, 1, n, 1).insertCheckboxes().setHorizontalAlignment('center');
  items.setVerticalAlignment('middle').setWrap(true);
  sh.getRange(FIRST_ITEM_ROW, 4, n, 1).setHorizontalAlignment('center');

  const f = '$A' + FIRST_ITEM_ROW;
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=' + f + '=TRUE')
      .setBackground(DONE_BG).setFontColor(DONE_INK).setRanges([items]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=' + f + '=FALSE')
      .setBackground(TODO_BG).setFontColor(TODO_INK).setRanges([items]).build()
  ]);
  items.setBorder(true, true, true, true, false, true, '#ffffff', SpreadsheetApp.BorderStyle.SOLID_THICK);

  sh.setColumnWidth(1, 110); sh.setColumnWidth(2, 210); sh.setColumnWidth(3, 470); sh.setColumnWidth(4, 130);
  sh.setColumnWidth(5, 90); sh.setColumnWidth(6, 140); sh.setColumnWidth(7, 140);
  sh.setFrozenRows(6);
  sh.protect().setDescription('Filled by the GL checklist site').setWarningOnly(true);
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

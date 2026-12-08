/**
 * FHK GL Trip Checklist — Google Sheet receiver
 * Faiz e Husaini, Kuwait
 *
 * Standalone Apps Script project linked to the sheet by SHEET_ID below.
 * Run  setup  once, then deploy as a Web App (see SETUP.md).
 *
 * Sheets it creates:
 *   Trips          one row per GL trip, updated live (progress, checkpoints, photos)
 *   Activity log   every tick / untick, with time
 *   Trip reports   the final report each GL submits at the end of the trip
 */

const TZ = 'Asia/Kuwait';

// The Google Sheet that stores the records (FHK GL Trip Records)
const SHEET_ID = '1uqy8CWvUoRrSlyoAHrmiGuePV303bvZPeyQOA3VSJ8M';
const book_ = () => SpreadsheetApp.openById(SHEET_ID);

const HEAD = {
  'Trips': ['Trip ID', 'GL name', 'Tour name', 'Tour days', 'Departure date',
            'First update', 'Last update', 'Items done', 'Total items', '% complete',
            'Checkpoints (of 15)', 'Photos (of 9)', 'Last item ticked', 'Report submitted'],
  'Activity log': ['Received (Kuwait time)', 'GL name', 'Tour name', 'Departure date', 'Tour days',
                   'Section', 'Item', 'Status', 'Phone time', '% complete', 'Trip ID'],
  'Trip reports': ['Received (Kuwait time)', 'GL name', 'Tour name', 'Departure date', 'Tour days',
                   'Items done', '% complete', 'Checkpoints (of 15)', 'Photos (of 9)',
                   'Items not ticked', 'Checkpoint times', 'Trip ID']
};

/** Run once from the editor to create the three sheets with headers. */
function setup() {
  const ss = book_();
  Object.keys(HEAD).forEach(name => sheet_(ss, name));
  const first = ss.getSheetByName('Sheet1');
  if (first && first.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(first);
}

function doGet() {
  return ContentService.createTextOutput('FHK GL checklist endpoint is running.');
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = book_();
    const now = Utilities.formatDate(new Date(), TZ, 'dd-MMM-yyyy HH:mm:ss');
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
    upsertTrip_(ss, d, tripId, now);
    return out_('ok');
  } catch (err) {
    return out_('error: ' + err);
  } finally {
    lock.releaseLock();
  }
}

function upsertTrip_(ss, d, tripId, now) {
  const sh = sheet_(ss, 'Trips');
  const hit = sh.getRange('A:A').createTextFinder(tripId).matchEntireCell(true).findNext();
  const row = hit ? hit.getRow() : sh.getLastRow() + 1;
  const prev = hit ? sh.getRange(row, 1, 1, 14).getValues()[0] : [];
  sh.getRange(row, 1, 1, 14).setValues([[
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
}

function sheet_(ss, name) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    const h = HEAD[name];
    sh.appendRow(h);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, h.length).setFontWeight('bold').setBackground('#123526').setFontColor('#ffffff');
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

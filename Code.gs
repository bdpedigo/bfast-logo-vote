/**
 * BFAST logo vote: tally for the static voting page.
 *
 * Paste this into an Apps Script project, then deploy it as a web app
 * (Execute as: Me, Who has access: Anyone). See README.md.
 *
 * Where the votes go:
 *  - If SPREADSHEET_ID is set, into that Sheet.
 *  - Else, if the script was made from a Sheet (Extensions > Apps Script),
 *    into that Sheet.
 *  - Else the script makes a Sheet called "BFAST logo votes" in your Drive.
 *    Run setup() once from the editor to see its link.
 *
 * Each row of the "votes" tab is the latest vote of one browser on one colour
 * pair. A browser that votes again on the same pair replaces its row, so it
 * counts once.
 */

const SPREADSHEET_ID = ''; // optional: the ID from an existing Sheet's URL
const SHEET_NAME = 'votes';
const HEADER = ['key', 'voter', 'combo', 'vote', 'updated'];
const COMBO_RE = /^[a-z]{3,10}-[a-z]{3,10}$/;
const MAX_BATCH = 200;

function doGet() {
  return json_({ ok: true, totals: totals_() });
}

function doPost(e) {
  let data;
  try {
    data = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, error: 'bad json' });
  }
  const voter = String(data.voter || '').slice(0, 64);
  // a batch {votes: {combo: vote, ...}} (whole rows or columns), or one {combo, vote}
  const entries = data.votes && typeof data.votes === 'object'
    ? Object.keys(data.votes).map(function (k) { return [k, data.votes[k]]; })
    : [[data.combo, data.vote]];
  if (!voter || !entries.length || entries.length > MAX_BATCH) {
    return json_({ ok: false, error: 'bad vote' });
  }
  for (let i = 0; i < entries.length; i++) {
    entries[i] = [String(entries[i][0] || ''), Number(entries[i][1])];
    if (!COMBO_RE.test(entries[i][0]) || [-1, 0, 1].indexOf(entries[i][1]) < 0) {
      return json_({ ok: false, error: 'bad vote' });
    }
  }

  const sheet = sheet_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const last = sheet.getLastRow();
    const index = {};
    if (last > 1) {
      sheet.getRange(2, 1, last - 1, 1).getValues().forEach(function (r, i) { index[r[0]] = i + 2; });
    }
    const now = new Date();
    const appends = [];
    entries.forEach(function (e) {
      const key = voter + '|' + e[0];
      const row = [key, voter, e[0], e[1], now];
      if (index[key]) {
        sheet.getRange(index[key], 1, 1, row.length).setValues([row]);
      } else {
        appends.push(row);
      }
    });
    if (appends.length) {
      sheet.getRange(last + 1, 1, appends.length, HEADER.length).setValues(appends);
    }
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true, totals: totals_() });
}

function totals_() {
  const sheet = sheet_();
  const n = sheet.getLastRow() - 1;
  const out = {};
  if (n < 1) return out;
  const rows = sheet.getRange(2, 3, n, 2).getValues(); // combo, vote
  rows.forEach(function (r) {
    const combo = r[0], vote = Number(r[1]);
    if (!out[combo]) out[combo] = { up: 0, down: 0 };
    if (vote === 1) out[combo].up++;
    if (vote === -1) out[combo].down++;
  });
  return out;
}

/** Run this once from the editor: it makes the Sheet if needed and logs its link. */
function setup() {
  const ss = book_();
  sheet_();
  Logger.log('Votes are stored in: ' + ss.getUrl());
}

function book_() {
  if (SPREADSHEET_ID) return SpreadsheetApp.openById(SPREADSHEET_ID);
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SPREADSHEET_ID');
  if (!id) {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      id = props.getProperty('SPREADSHEET_ID');
      if (!id) {
        id = SpreadsheetApp.create('BFAST logo votes').getId();
        props.setProperty('SPREADSHEET_ID', id);
      }
    } finally {
      lock.releaseLock();
    }
  }
  return SpreadsheetApp.openById(id);
}

function sheet_() {
  const ss = book_();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADER);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

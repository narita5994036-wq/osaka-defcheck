/**
 * Google Apps Script for MYKITA Osaka Defcheck backup/restore.
 *
 * Deploy as Web App:
 *   Execute as: Me
 *   Who has access: Anyone
 *
 * Then set BACKUP_PASSWORD in Project Settings > Script Properties.
 *
 * Sheet structure (tab named "Backups"):
 *   Column A: Timestamp (Date)
 *   Column B: JSON blob (full app data)
 *
 * Each BACKUP call appends a new row.
 * RESTORE reads the latest row.
 *
 * GET params:
 *   ?action=load&password=...  → returns latest backup JSON
 *   ?action=list&password=...  → returns list of backups (timestamps only)
 *
 * POST body (JSON):
 *   { password: "...", json: "..." }  → saves new backup row
 */

var BACKUP_SHEET_NAME = 'Backups';
var PASSWORD_PROP = 'BACKUP_PASSWORD';
var TZ = 'Asia/Tokyo';

function doGet(e) {
  var params = e.parameter || {};
  var stored = PropertiesService.getScriptProperties().getProperty(PASSWORD_PROP);
  if (!stored || params.password !== stored) {
    return jsonOut({ ok: false, error: 'invalid password' });
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(BACKUP_SHEET_NAME);

  if (!sheet || sheet.getLastRow() < 1) {
    return jsonOut({ ok: true, found: false });
  }

  if (params.action === 'list') {
    var rows = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues();
    var list = rows.map(function(r, i) {
      var ts = r[0];
      return {
        row: i + 1,
        timestamp: ts instanceof Date ? ts.toISOString() : String(ts),
        display: ts instanceof Date ? Utilities.formatDate(ts, TZ, 'yyyy/MM/dd HH:mm:ss') : String(ts)
      };
    }).reverse();
    return jsonOut({ ok: true, backups: list });
  }

  // action=load (default): return latest row
  var lastRow = sheet.getLastRow();
  var row = sheet.getRange(lastRow, 1, 1, 2).getValues()[0];
  var ts = row[0];
  return jsonOut({
    ok: true,
    found: true,
    timestamp: ts instanceof Date ? ts.toISOString() : String(ts),
    display: ts instanceof Date ? Utilities.formatDate(ts, TZ, 'yyyy/MM/dd HH:mm:ss') : String(ts),
    json: row[1]
  });
}

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var stored = PropertiesService.getScriptProperties().getProperty(PASSWORD_PROP);
    if (!stored || data.password !== stored) {
      return jsonOut({ ok: false, error: 'invalid password' });
    }

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(BACKUP_SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(BACKUP_SHEET_NAME);
    }

    var timestamp = new Date();
    var newRow = sheet.getLastRow() + 1;
    sheet.getRange(newRow, 1, 1, 2).setValues([[timestamp, data.json || '']]);

    return jsonOut({ ok: true, timestamp: timestamp.toISOString() });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

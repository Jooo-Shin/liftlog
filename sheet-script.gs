// Lift log -> Google Sheet. Paste into the sheet's Extensions > Apps Script, then Deploy > Web app (Anyone).
function doPost(e) {
  var d = JSON.parse(e.postData.contents);
  var sh = SpreadsheetApp.getActive().getSheets()[0];
  (d.sessions || []).forEach(function (s) {
    var vals = sh.getDataRange().getValues();
    for (var i = vals.length - 1; i >= 1; i--) if (String(vals[i][10]) === s.sid) sh.deleteRow(i + 1);
    if (s.rows && s.rows.length) sh.getRange(sh.getLastRow() + 1, 1, s.rows.length, s.rows[0].length).setValues(s.rows);
  });
  return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
}

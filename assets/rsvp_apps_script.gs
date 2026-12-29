/**
 * RSVP backend for the wedding website (Google Apps Script, bound to a Google Sheet).
 *
 * SETUP (one time, ~5 minutes) - see also assets/RSVP_SETUP.txt
 *  1. Create a new Google Sheet (sheets.new). Open Extensions > Apps Script.
 *  2. Delete the sample code, paste this whole file, click Save.
 *  3. Pick the function "setup" in the toolbar and click Run (approve the permissions).
 *     This creates the "Responses" sheet, a "Summary" sheet and the pie chart.
 *  4. Deploy > New deployment > type "Web app":  Execute as = Me,  Who has access = Anyone.
 *     Click Deploy and copy the Web app URL.
 *  5. Paste that URL into config.js as  rsvp.scriptUrl  (then copy to deploy/ and push).
 *  To download as Excel: File > Download > Microsoft Excel (.xlsx).
 */
var RESP = "Responses", SUM = "Summary";
var YES = "Joyfully accepts", NO = "Regretfully declines";

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var r = ss.getSheetByName(RESP) || ss.insertSheet(RESP);
  if (r.getLastRow() === 0) {
    r.appendRow(["Timestamp", "Guest Name", "Response", "Message"]);
    r.getRange("A1:D1").setFontWeight("bold").setBackground("#6d1226").setFontColor("#ffffff");
    r.setFrozenRows(1); r.setColumnWidths(1, 1, 160); r.setColumnWidths(2, 1, 240); r.setColumnWidths(3, 1, 170); r.setColumnWidths(4, 1, 420);
  }
  var s = ss.getSheetByName(SUM) || ss.insertSheet(SUM);
  s.clear(); s.getCharts().forEach(function (c) { s.removeChart(c); });
  s.getRange("A1:B1").setValues([["Response", "Count"]]).setFontWeight("bold").setBackground("#6d1226").setFontColor("#ffffff");
  s.getRange("A2:A3").setValues([[YES], [NO]]);
  // Count only each guest's LATEST row, so a guest who RSVPs twice is not counted twice
  s.getRange("B2").setFormula('=ARRAYFORMULA(SUMPRODUCT((Responses!C2:C5000=A2)*(COUNTIFS(Responses!B2:B5000,Responses!B2:B5000,Responses!A2:A5000,">"&Responses!A2:A5000)=0)))');
  s.getRange("B3").setFormula('=ARRAYFORMULA(SUMPRODUCT((Responses!C2:C5000=A3)*(COUNTIFS(Responses!B2:B5000,Responses!B2:B5000,Responses!A2:A5000,">"&Responses!A2:A5000)=0)))');
  s.getRange("A4:B4").setValues([["Total", ""]]).setFontWeight("bold"); s.getRange("B4").setFormula("=B2+B3");
  s.setColumnWidth(1, 180);
  var chart = s.newChart().setChartType(Charts.ChartType.PIE)
    .addRange(s.getRange("A1:B3"))
    .setOption("title", "RSVP Responses")
    .setOption("colors", ["#6d1226", "#d9a5ae"])
    .setOption("pieSliceText", "value-and-percentage")
    .setPosition(6, 1, 0, 0).setOption("width", 460).setOption("height", 320).build();
  s.insertChart(chart);
}

// Guest pressed "Confirm RSVP": every submit adds a new row (a second submit from the same guest does not overwrite the first)
function doPost(e) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var d = JSON.parse(e.postData.contents);
    var name = String(d.name || "").trim().slice(0, 120), resp = String(d.response || "").trim();
    var msg = String(d.message || "").trim().slice(0, 50000);
    if (!name || (resp !== YES && resp !== NO)) return out({ ok: false, error: "bad request" });
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(RESP);
    sh.appendRow([new Date(), name, resp, msg]); // every submit adds a new row; earlier rows are kept
    return out({ ok: true });
  } finally { lock.releaseLock(); }
}

// The website's pie graph reads the counts from here
function doGet() {
  var s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SUM);
  return out({ ok: true, accepted: Number(s.getRange("B2").getValue()) || 0, declined: Number(s.getRange("B3").getValue()) || 0 });
}

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

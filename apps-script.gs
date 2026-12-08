// Google Sheet columns (row 1): name | kind | loc | type | houses | rooms | contact
// Open the Sheet > Extensions > Apps Script > paste this > Deploy > New deployment > Web app
// Execute as: Me   |   Who has access: Anyone
function sheet_(){ return SpreadsheetApp.getActiveSpreadsheet().getSheets()[0]; }

function doGet(){
  const v = sheet_().getDataRange().getValues();
  const h = v.shift();
  const out = v.filter(r => r[0] !== "").map(r => Object.fromEntries(h.map((k,i) => [k, String(r[i])])));
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e){
  const d = JSON.parse(e.postData.contents);
  if(!d.contact) return ContentService.createTextOutput("no contact");
  const s = sheet_();
  const row = s.getLastRow() + 1;
  s.getRange(row, 7).setNumberFormat("@");            // keep the 0 at the start of phone numbers
  s.getRange(row, 1, 1, 7).setValues([[d.name, d.kind, d.loc, d.type, d.houses, d.rooms, d.contact]]);
  return ContentService.createTextOutput("ok");
}

// Google Sheet columns (row 1): name | kind | loc | type | houses | rooms | contact
// Extensions > Apps Script > paste > Deploy > New deployment > Web app (Execute as: Me, Access: Anyone)
function doGet(){
  const v=SpreadsheetApp.getActiveSheet().getDataRange().getValues();
  const h=v.shift();
  const out=v.map(r=>Object.fromEntries(h.map((k,i)=>[k,r[i]])));
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function doPost(e){
  const d=JSON.parse(e.postData.contents);
  if(!d.contact) return ContentService.createTextOutput("no contact");
  SpreadsheetApp.getActiveSheet().appendRow([d.name,d.kind,d.loc,d.type,d.houses,d.rooms,d.contact]);
  return ContentService.createTextOutput("ok");
}

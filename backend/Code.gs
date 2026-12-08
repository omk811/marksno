// Google Apps Script — private spreadsheet lookup, no bulk export.
// Script properties: SHEET_ID, SHEET_NAME. Column K must contain a unique
// 32+ character random access token issued privately to each family.
function doPost(e) {
  const response = value => ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON);
  try {
    const token = String(e.parameter.token || '').trim();
    if (!/^[A-Za-z0-9_-]{32,128}$/.test(token)) return response({ok:false});
    const p = PropertiesService.getScriptProperties();
    const sheet = SpreadsheetApp.openById(p.getProperty('SHEET_ID')).getSheetByName(p.getProperty('SHEET_NAME'));
    const rows = sheet.getLastRow();
    if (rows < 2) return response({ok:false});
    const matches = sheet.getRange(2,11,rows-1,1).createTextFinder(token).matchEntireCell(true).matchCase(true).findAll();
    if (matches.length !== 1) return response({ok:false});
    const c = sheet.getRange(matches[0].getRow(),1,1,10).getValues()[0];
    const grade = (v,max) => v === '' || v === null || !Number.isFinite(Number(v)) || Number(v)<0 || Number(v)>max ? null : Number(v);
    return response({ok:true,grades:{oral:grade(c[2],10),homework:grade(c[3],5),listening:grade(c[4],5),exam1:grade(c[5],15),exam2:grade(c[6],15),writing:grade(c[7],10),final:grade(c[9],40)}});
  } catch (_) { return response({ok:false}); }
}

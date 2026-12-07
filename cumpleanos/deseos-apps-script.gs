// Pega este código en Extensiones > Apps Script de tu Google Sheet.
// Fila 1 de la hoja: t | nombre | mensaje | visible
function doPost(e) {
  var d = JSON.parse(e.postData.contents);
  var n = String(d.nombre || '').trim().slice(0, 40), m = String(d.mensaje || '').trim().slice(0, 1000);
  if (n && m) SpreadsheetApp.getActiveSpreadsheet().getSheets()[0].appendRow([Date.now(), n, m, 'si']);
  return ContentService.createTextOutput('ok');
}
function doGet() {
  var rows = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0].getDataRange().getValues().slice(1);
  var out = rows.filter(function (r) { return r[1] && r[3] !== 'no'; })
                .map(function (r) { return { t: Number(r[0]), nombre: String(r[1]), mensaje: String(r[2]) }; });
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

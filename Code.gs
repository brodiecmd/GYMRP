const ABA = 'Cargas';
function aba_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(ABA);
  if (!s) { s = ss.insertSheet(ABA); s.appendRow(['id','data','treino','exercicio','serie','carga_kg','reps']); s.getRange('B:B').setNumberFormat('@'); }
  return s;
}
function doPost(e) {
  const s = aba_(), d = JSON.parse(e.postData.contents), rows = d.rows || [], del = d.del || [];
  const ids = new Set(s.getLastRow() > 1 ? s.getRange(2,1,s.getLastRow()-1,1).getValues().flat() : []);
  rows.forEach(r => { if (!ids.has(r.id)) s.appendRow([r.id,r.data,r.treino,r.exercicio,r.serie,r.carga,r.reps]); });
  if (del.length) { const v = s.getDataRange().getValues(); for (let i = v.length - 1; i >= 1; i--) if (del.includes(v[i][0])) s.deleteRow(i + 1); }
  return ContentService.createTextOutput('ok');
}
function doGet() {
  const v = aba_().getDataRange().getValues().slice(1).map(r => ({id:r[0],data:String(r[1]),treino:r[2],exercicio:r[3],serie:r[4],carga:r[5],reps:r[6]}));
  return ContentService.createTextOutput(JSON.stringify(v)).setMimeType(ContentService.MimeType.JSON);
}

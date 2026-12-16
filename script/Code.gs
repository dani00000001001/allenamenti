// Script per l'app Allenamenti — incollalo in Estensioni > Apps Script del foglio "Allenamenti - Dati app".
// 1) Cambia la CHIAVE qui sotto con una frase lunga solo tua (la stessa che inserirai nell'app).
// 2) Esegui il deploy come "App web": Esegui come = Me, Chi ha accesso = Chiunque.
const CHIAVE = 'CAMBIA-QUESTA-FRASE-CON-UNA-TUA';

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    if (!CHIAVE || CHIAVE === 'CAMBIA-QUESTA-FRASE-CON-UNA-TUA' || req.key !== CHIAVE) return out({ error: 'chiave non valida' });
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const [name] = String(req.range || '').split('!');
    const sh = ss.getSheetByName(name);
    if (!sh) return out({ error: 'foglio non trovato: ' + name });
    if (req.op === 'get') {
      const vals = ss.getRange(req.range).getDisplayValues();
      while (vals.length && vals[vals.length - 1].every(c => c === '')) vals.pop();
      return out({ range: req.range, values: vals });
    }
    if (req.op === 'append') {
      const rows = req.values || [];
      if (!rows.length) return out({ updates: {} });
      const w = Math.max.apply(null, rows.map(r => r.length));
      const data = rows.map(r => { const x = r.slice(); while (x.length < w) x.push(''); return x; });
      const start = lastDataRow(sh) + 1;
      sh.getRange(start, 1, data.length, w).setValues(data);
      return out({ updates: { updatedRange: name + '!A' + start + ':A' + (start + data.length - 1) } });
    }
    if (req.op === 'update') {
      const r = ss.getRange(req.range);
      const rows = req.values || [];
      const data = rows.map(x => { const y = x.slice(0, r.getNumColumns()); while (y.length < r.getNumColumns()) y.push(''); return y; });
      r.getSheet().getRange(r.getRow(), r.getColumn(), data.length, r.getNumColumns()).setValues(data);
      return out({ updatedRange: req.range });
    }
    return out({ error: 'operazione sconosciuta' });
  } catch (err) {
    return out({ error: String(err) });
  }
}
function lastDataRow(sh) {
  const v = sh.getRange(1, 1, Math.max(1, sh.getLastRow()), 1).getDisplayValues();
  for (let i = v.length - 1; i >= 0; i--) if (v[i][0] !== '') return i + 1;
  return 1;
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

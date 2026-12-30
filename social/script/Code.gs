// Script del foglio "Funnel Social - Dati app": Estensioni > Apps Script, incolla tutto qui.
// 1) Cambia la CHIAVE con una frase lunga solo tua, la stessa che scriverai nell'app.
// 2) Esegui il deployment > Nuovo deployment > App web. Esegui come: Me. Chi ha accesso: Chiunque.
const CHIAVE = 'CAMBIA-QUESTA-FRASE-CON-UNA-TUA';

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const q = JSON.parse(e.postData.contents || '{}');
    if (!CHIAVE || CHIAVE === 'CAMBIA-QUESTA-FRASE-CON-UNA-TUA' || q.key !== CHIAVE) return out({ error: 'chiave non valida' });
    lock.waitLock(20000);
    const ss = SpreadsheetApp.getActiveSpreadsheet(), R = ss.getSheetByName('Registro'), I = ss.getSheetByName('Impostazioni');
    if (q.op === 'leggi') {
      const n = R.getLastRow();
      return out({ r: n > 1 ? R.getRange(2, 1, n - 1, 12).getDisplayValues() : [], i: I.getRange(2, 1, 39, 5).getDisplayValues() });
    }
    if (q.op === 'salva') { // una riga per persona: se l'ID esiste la aggiorna, altrimenti la aggiunge
      const riga = q.riga;
      if (!Array.isArray(riga) || riga.length !== 12 || !riga[0]) return out({ error: 'riga non valida' });
      const n = R.getLastRow(), ids = R.getRange(1, 1, n, 1).getDisplayValues().map(x => x[0]);
      const k = ids.indexOf(String(riga[0])), pos = k > 0 ? k + 1 : n + 1;
      if (pos > R.getMaxRows()) R.insertRowsAfter(R.getMaxRows(), 200);
      R.getRange(pos, 1, 1, 12).setNumberFormats([riga.map(v => typeof v === 'number' ? '0' : '@')]).setValues([riga]);
      return out({ ok: pos });
    }
    if (q.op === 'voce') { // nuova voce in Luoghi (4) o Situazioni (5)
      if (q.col !== 4 && q.col !== 5) return out({ error: 'colonna non valida' });
      const v = I.getRange(2, q.col, 14, 1).getDisplayValues().map(x => x[0]);
      if (v.indexOf(q.nome) >= 0) return out({ ok: 1 });
      const p = v.indexOf('');
      if (p < 0) return out({ error: 'massimo 14 voci' });
      I.getRange(p + 2, q.col).setNumberFormat('@').setValue(String(q.nome).slice(0, 40));
      return out({ ok: 1 });
    }
    if (q.op === 'imposta') {
      I.getRange(2, 2, 4, 1).setValues(q.v.slice(0, 4).map(x => [Number(x)]));
      return out({ ok: 1 });
    }
    return out({ error: 'operazione sconosciuta' });
  } catch (err) {
    return out({ error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

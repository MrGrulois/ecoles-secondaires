// Stockage partagé des choix et notes – à coller dans Extensions > Apps Script de votre feuille Google.
// 1. Remplacez CHANGEZ-MOI par votre code famille (le même que vous taperez sur le site).
// 2. Déployer > Nouveau déploiement > Application Web : « Exécuter en tant que : moi », « Accès : tout le monde ».
const CODE = 'CHANGEZ-MOI';

function feuille_(nom, entetes) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let f = ss.getSheetByName(nom);
  if (!f) { f = ss.insertSheet(nom); f.appendRow(entetes); }
  return f;
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function lignes_(f) {
  const v = f.getDataRange().getValues();
  const h = v.shift();
  return v.map(r => Object.fromEntries(h.map((k, j) => [k, r[j]])));
}

function doGet(e) {
  if (!e.parameter || e.parameter.code !== CODE) return json_({ error: 'code' });
  return json_({
    statuts: lignes_(feuille_('statuts', ['i', 's', 'by', 'at'])),
    notes: lignes_(feuille_('notes', ['i', 'by', 't', 'at']))
  });
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (x) { return json_({ error: 'format' }); }
  if (d.code !== CODE) return json_({ error: 'code' });
  const i = Number(d.i), by = String(d.by || '').slice(0, 40);
  if (!(i >= 0 && i < 200) || !by) return json_({ error: 'format' });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const now = new Date();
    if (d.type === 'statut') {
      if (['garder', 'avoir', 'elimine'].indexOf(d.s) < 0) return json_({ error: 'format' });
      const f = feuille_('statuts', ['i', 's', 'by', 'at']);
      const v = f.getDataRange().getValues();
      const r = v.findIndex((x, k) => k > 0 && Number(x[0]) === i);
      if (r > 0) f.getRange(r + 1, 1, 1, 4).setValues([[i, d.s, by, now]]);
      else f.appendRow([i, d.s, by, now]);
    } else if (d.type === 'note') {
      const t = String(d.t || '').slice(0, 5000);
      const f = feuille_('notes', ['i', 'by', 't', 'at']);
      const v = f.getDataRange().getValues();
      const r = v.findIndex((x, k) => k > 0 && Number(x[0]) === i && x[1] === by);
      if (r > 0) f.getRange(r + 1, 1, 1, 4).setValues([[i, by, t, now]]);
      else f.appendRow([i, by, t, now]);
    } else return json_({ error: 'format' });
    return json_({ ok: true });
  } finally { lock.releaseLock(); }
}

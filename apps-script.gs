// Stockage partagé des choix et notes – à coller dans Extensions > Apps Script de votre feuille Google.
// 1. Remplacez CHANGEZ-MOI par votre code famille (le même que vous taperez sur le site).
// 2. Choisissez la fonction « installer » dans la liste en haut, cliquez sur Exécuter et autorisez l'accès (une seule fois).
// 3. Déployer > Gérer les déploiements > crayon > Version : Nouvelle version > Déployer
//    (Application Web, « Exécuter en tant que : moi », « Qui a accès : Tout le monde »).
const CODE = 'CHANGEZ-MOI';

// Fonctionne que le script soit attaché à une feuille ou non : sinon il crée sa propre feuille.
function classeur_() {
  const actif = SpreadsheetApp.getActiveSpreadsheet();
  if (actif) return actif;
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.create('Écoles secondaires – choix et notes');
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}
function installer() {
  const ss = classeur_();
  feuille_('statuts', ['i', 's', 'by', 'at']);
  feuille_('notes', ['i', 'by', 't', 'at']);
  feuille_('questions', ['k', 'v', 'by', 'at']);
  Logger.log('Feuille prête : ' + ss.getUrl());
}
function feuille_(nom, entetes) {
  const ss = classeur_();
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
    notes: lignes_(feuille_('notes', ['i', 'by', 't', 'at'])),
    kv: lignes_(feuille_('questions', ['k', 'v', 'by', 'at']))
  });
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (x) { return json_({ error: 'format' }); }
  if (d.code !== CODE) return json_({ error: 'code' });
  const i = Number(d.i), by = String(d.by || '').slice(0, 40);
  if (d.type === 'kv') return kv_(d, by);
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

// Réponses des zones parents et élève : une ligne par clé (ex. pa|3|0_1, v|3, int, tr).
function kv_(d, by) {
  const k = String(d.k || ''), v = String(d.v == null ? '' : d.v).slice(0, 5000);
  if (!by || !/^(pa\|\d{1,3}\|\d{1,2}_\d{1,2}|v\|\d{1,3}|el\|\d{1,2}_\d{1,2}|int|tr)$/.test(k)) return json_({ error: 'format' });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const f = feuille_('questions', ['k', 'v', 'by', 'at']);
    const val = f.getDataRange().getValues();
    const r = val.findIndex((x, j) => j > 0 && String(x[0]) === k);
    const row = [k, "'" + v, by, new Date()]; // l'apostrophe garde le texte tel quel (pas de date ni de formule)
    if (r > 0) f.getRange(r + 1, 1, 1, 4).setValues([row]);
    else f.appendRow(row);
    return json_({ ok: true });
  } finally { lock.releaseLock(); }
}

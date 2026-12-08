/**
 * Mon 2040 — collecte anonyme des données (Google Sheets).
 *
 * Installation (5 minutes, une seule fois) :
 * 1. Crée une Google Sheet vide, par ex. « Mon 2040 — données ».
 * 2. Menu Extensions → Apps Script. Remplace tout le code par ce fichier, puis Enregistrer.
 * 3. Déployer → Nouveau déploiement → type « Application Web ».
 *    Exécuter en tant que : Moi. Qui a accès : Tout le monde. → Déployer, puis autoriser.
 * 4. Copie l'URL qui se termine par /exec et colle-la dans index.html (FR et EN) :
 *    const DATA_URL = "https://script.google.com/macros/s/…/exec";
 *
 * Chaque partie du jeu et chaque bilan partagé ajoute une ligne (onglet « devine » ou « profils »).
 * Aucune donnée personnelle : ni nom, ni e-mail, ni adresse IP.
 */
const KINDS = ["devine", "profils"];
const MAX_ROWS_RETURNED = 5000;

function sheet_(kind) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(kind);
  if (!sh) {
    sh = ss.insertSheet(kind);
    sh.appendRow(["recu_le", "json"]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function json_(obj, callback) {
  if (callback && /^[A-Za-z0-9_]+$/.test(callback)) {
    return ContentService.createTextOutput(callback + "(" + JSON.stringify(obj) + ");").setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (KINDS.indexOf(body.kind) < 0 || typeof body.row !== "object") return json_({ ok: false });
    const text = JSON.stringify(body.row);
    if (text.length > 5000) return json_({ ok: false, error: "too large" });
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try { sheet_(body.kind).appendRow([new Date(), text]); } finally { lock.releaseLock(); }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false });
  }
}

function doGet(e) {
  const kind = e && e.parameter && e.parameter.kind;
  const cb = e && e.parameter && e.parameter.callback;
  if (KINDS.indexOf(kind) < 0) return json_({ rows: [] }, cb);
  const sh = sheet_(kind);
  const last = sh.getLastRow();
  if (last < 2) return json_({ rows: [] }, cb);
  const start = Math.max(2, last - MAX_ROWS_RETURNED + 1);
  const values = sh.getRange(start, 2, last - start + 1, 1).getValues();
  const rows = [];
  values.forEach(function (v) { try { rows.push(JSON.parse(v[0])); } catch (err) { } });
  return json_({ rows: rows }, cb);
}

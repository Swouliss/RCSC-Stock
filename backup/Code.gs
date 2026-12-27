const SHEET = 'Stock';
const LOG = 'Journal';
// Onglet Stock : A code | B taille | C quantité | D article | E catégorie | F section | G départ saison | H photo | I seuil | J cible

function doGet(e) {
  const t = HtmlService.createTemplateFromFile('Page');
  t.code = (e && e.parameter && e.parameter.code) || '';
  t.liste = (e && e.parameter && e.parameter.liste) || '';
  t.section = (e && e.parameter && e.parameter.section) || '';
  return t.evaluate()
    .setTitle('RCSC · Kitman')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function sheet_() { return SpreadsheetApp.getActive().getSheetByName(SHEET); }
function titre_(r) { return r[3] + ' (' + r[4] + ' / ' + r[5] + ')'; }
function num_(v) { return (v === '' || v === null || v === undefined || isNaN(Number(v))) ? null : Number(v); }
function photoUrl_(v, w) {
  const m = String(v || '').match(/[-\w]{25,}/);
  return m ? 'https://drive.google.com/thumbnail?id=' + m[0] + '&sz=w' + w : '';
}

// ---------- Stock & Articles ----------
function listArticles() {
  const map = {};
  sheet_().getDataRange().getValues().slice(1).forEach(r => {
    const c = String(r[0] || '').trim();
    if (!c) return;
    const a = map[c] || (map[c] = { code: c, titre: titre_(r), total: 0, photo: '', bas: 0 });
    const q = Number(r[2]) || 0, s = num_(r[8]);
    a.total += q;
    if (s !== null && q < s) a.bas++;
    if (!a.photo && r[7]) a.photo = photoUrl_(r[7], 160);
  });
  return Object.keys(map).map(k => map[k]);
}

function getRows(code) {
  code = String(code || '').trim();
  const data = sheet_().getDataRange().getValues();
  const lignes = [];
  let titre = '', photo = '';
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (String(r[0] || '').trim() !== code) continue;
    if (!titre) titre = titre_(r);
    if (!photo && r[7]) photo = photoUrl_(r[7], 700);
    lignes.push({
      row: i + 1,
      taille: String(r[1]),
      qte: Number(r[2]) || 0,
      seuil: num_(r[8]),
      cible: num_(r[9])
    });
  }
  return { code, titre: titre || 'Article introuvable', photo, lignes };
}

function ensureLogSheet_() {
  const ss = SpreadsheetApp.getActive();
  let log = ss.getSheetByName(LOG);
  if (!log) {
    log = ss.insertSheet(LOG);
    log.appendRow(['Date', 'Code', 'Taille', 'Avant', 'Après', 'Variation', 'Note']);
  }
  return log;
}

function applyChanges(code, changes) {
  code = String(code || '').trim();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    const log = ensureLogSheet_();
    const data = sh.getDataRange().getValues();
    const logRows = [];
    if (changes && typeof changes === 'object') {
      for (let i = 1; i < data.length; i++) {
        const r = data[i];
        if (String(r[0] || '').trim() !== code) continue;
        const taille = String(r[1]);
        const c = changes[taille];
        if (!c) continue;
        const avant = Number(r[2]) || 0;
        const base = (c.set !== null && c.set !== undefined) ? Number(c.set) : avant;
        const apres = Math.min(99999, Math.max(0, Math.floor(base + (Number(c.d) || 0))));
        if (apres === avant) continue;
        sh.getRange(i + 1, 3).setValue(apres);
        logRows.push([new Date(), code, taille, avant, apres, apres - avant, '']);
      }
    }
    if (logRows.length) {
      log.getRange(log.getLastRow() + 1, 1, logRows.length, 7).setValues(logRows);
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return getRows(code);
}

function getOrder() {
  const out = {};
  sheet_().getDataRange().getValues().slice(1).forEach(r => {
    const c = String(r[0] || '').trim();
    const s = num_(r[8]), cible = num_(r[9]), q = Number(r[2]) || 0;
    if (!c || s === null || q >= s) return;
    const n = Math.max(1, (cible !== null ? cible : s) - q);
    const a = out[c] || (out[c] = { code: c, titre: titre_(r), lignes: [] });
    a.lignes.push({ taille: String(r[1]), qte: q, seuil: s, aCommander: n });
  });
  return Object.keys(out).map(k => out[k]);
}

function creerOngletCommande() {
  const ss = SpreadsheetApp.getActive();
  const rows = [];
  getOrder().forEach(g => g.lignes.forEach(l => rows.push([new Date(), g.code, g.titre, l.taille, l.qte, l.seuil, l.aCommander])));
  const sh = ss.getSheetByName('Commande') || ss.insertSheet('Commande');
  sh.clear();
  sh.getRange(1, 1, 1, 7).setValues([['Date', 'Code', 'Article', 'Taille', 'Stock', 'Seuil', 'À commander']]);
  if (rows.length) sh.getRange(2, 1, rows.length, 7).setValues(rows);
  return { n: rows.length, url: ss.getUrl() + '#gid=' + sh.getSheetId() };
}

function getHistorique(code) {
  code = String(code || '').trim();
  const log = SpreadsheetApp.getActive().getSheetByName(LOG);
  if (!log || log.getLastRow() < 2) return { rows: [], annulable: false };
  const tz = Session.getScriptTimeZone();
  const data = log.getRange(2, 1, log.getLastRow() - 1, Math.max(7, log.getLastColumn())).getValues();
  const rows = [];
  let annulable = false;
  for (let i = data.length - 1; i >= 0 && rows.length < 15; i--) {
    const r = data[i];
    if (String(r[1] || '').trim() !== code) continue;
    const note = String(r[6] || '').trim();
    if (!rows.length && !note) annulable = true;
    rows.push({
      date: Utilities.formatDate(new Date(r[0]), tz, 'dd/MM HH:mm'),
      taille: String(r[2]),
      avant: Number(r[3]) || 0,
      apres: Number(r[4]) || 0,
      delta: Number(r[5]) || 0,
      note: note
    });
  }
  return { rows, annulable };
}

function annulerDernier(code) {
  code = String(code || '').trim();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const log = SpreadsheetApp.getActive().getSheetByName(LOG);
    if (!log || log.getLastRow() < 2) throw new Error('Aucun mouvement à annuler');
    const data = log.getRange(2, 1, log.getLastRow() - 1, Math.max(7, log.getLastColumn())).getValues();
    let targetIdx = -1;
    for (let i = data.length - 1; i >= 0; i--) {
      if (String(data[i][1] || '').trim() === code) {
        if (String(data[i][6] || '').trim()) throw new Error('Dernier mouvement déjà annulé');
        targetIdx = i;
        break;
      }
    }
    if (targetIdx < 0) throw new Error('Aucun mouvement à annuler');
    const r = data[targetIdx];
    const taille = String(r[2]);
    const avant = Number(r[3]) || 0;
    const sh = sheet_();
    const sData = sh.getDataRange().getValues();
    for (let i = 1; i < sData.length; i++) {
      if (String(sData[i][0] || '').trim() === code && String(sData[i][1]) === taille) {
        sh.getRange(i + 1, 3).setValue(avant);
        break;
      }
    }
    log.getRange(targetIdx + 2, 7).setValue('Annulé');
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return getRows(code);
}

// ---------- Check-lists ----------
function listesSheet_() { return SpreadsheetApp.getActive().getSheetByName('Listes'); }

function getListes() {
  const sh = listesSheet_();
  if (!sh) return [];
  const map = {}, ordre = [];
  sh.getDataRange().getValues().slice(1).forEach(r => {
    const l = String(r[0] || '').trim();
    if (!l || !String(r[2] || '').trim()) return;
    if (!map[l]) { map[l] = { nom: l, total: 0, fait: 0 }; ordre.push(l); }
    map[l].total++;
    if (r[4] === true) map[l].fait++;
  });
  return ordre.map(k => map[k]);
}

function getListe(nom) {
  const sh = listesSheet_();
  const items = [];
  if (!sh) return items;
  nom = String(nom || '').trim();
  sh.getDataRange().getValues().forEach((r, i) => {
    if (i === 0 || String(r[0] || '').trim() !== nom || !String(r[2] || '').trim()) return;
    items.push({
      row: i + 1,
      section: String(r[1] || '').trim(),
      tache: String(r[2] || '').trim(),
      note: String(r[3] || '').trim(),
      fait: r[4] === true
    });
  });
  return items;
}

function setChecks(nom, batch) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = listesSheet_();
    const listNom = String(nom || '').trim();
    (batch || []).forEach(c => {
      const row = Number(c.row);
      if (row > 1 && row <= sh.getLastRow()) {
        if (!listNom || String(sh.getRange(row, 1).getValue()).trim() === listNom) {
          sh.getRange(row, 5).setValue(!!c.fait);
        }
      }
    });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

function resetListe(nom, section) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = listesSheet_();
    const n = sh.getLastRow() - 1;
    if (n < 1) return;
    const data = sh.getRange(2, 1, n, 5).getValues();
    sh.getRange(2, 5, n, 1).setValues(data.map(r => [
      String(r[0]).trim() === nom && (!section || String(r[1]).trim() === section) ? false : r[4]
    ]));
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

// ---------- Flocages ----------
const MAILLOTS = ['Blanc', 'Doré', 'Noir', 'Vert'];
const TAILLES = ['XXS', 'XS', 'S', 'M', 'L', 'XL', 'XXL', '3XL'];

function estMoinsDe21_(val) {
  if (!val) return false;
  let dob = null;
  if (val instanceof Date && !isNaN(val.getTime())) {
    dob = new Date(val.getFullYear(), val.getMonth(), val.getDate());
  } else {
    const s = String(val).trim();
    let m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (m) dob = new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
    else {
      m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
      if (m) dob = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    }
  }
  if (!dob || isNaN(dob.getTime())) return false;
  const now = new Date();
  const seuil21 = new Date(dob.getFullYear() + 21, dob.getMonth(), dob.getDate());
  const aujourdhui = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  return aujourdhui < seuil21;
}

function joueurs_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Joueurs');
  if (!sh) return [];
  // Colonnes Joueurs : A Numéro | B Gardien | C Nom et Prénom | D Taille | E Vert | F Nom flocage | G Autres tailles | H Date naissance
  return sh.getDataRange().getValues().slice(1).filter(r => String(r[2]).trim()).map(r => {
    const tailleBase = String(r[3] || '').trim();
    const autresRaw = String(r[6] || '').trim();
    const autres = autresRaw
      ? autresRaw.split(/[,;/|\s]+/).map(s => s.trim()).filter(s => s && s !== tailleBase)
      : [];
    return {
      numero: String(r[0] || '').trim(),
      gardien: String(r[1] || '').trim().toLowerCase() === 'oui',
      nom: String(r[2] || '').trim(),
      taille: tailleBase,
      vert: String(r[4] || '').trim(),
      flocage: String(r[5] || '').trim(),
      autres: autres,
      u21: estMoinsDe21_(r[7])
    };
  });
}

function nomFlocage_(j) {
  if (j.flocage) return j.flocage;
  const mots = j.nom.split(/\s+/), out = [];
  for (let i = 0; i < mots.length; i++) {
    if (mots[i] === mots[i].toUpperCase() && /[A-ZÀ-ÝÜ]/.test(mots[i])) out.push(mots[i]);
    else break;
  }
  return (out.length ? out : [mots[0]]).join(' ');
}

function tailleDe_(j, maillot) { return (maillot === 'Vert' && j.vert) ? j.vert : j.taille; }

function flocagesSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Flocages');
  if (!sh) {
    sh = ss.insertSheet('Flocages');
    sh.appendRow(['Joueur', 'Maillot', 'Fait', 'Taille']);
  }
  return sh;
}

function getFlocageData() {
  const js = joueurs_(), byNom = {};
  js.forEach(j => byNom[j.nom] = j);
  const items = [];
  flocagesSheet_().getDataRange().getValues().forEach((r, i) => {
    if (i === 0) return;
    const nom = String(r[0] || '').trim();
    const maillot = String(r[1] || '').trim();
    const j = byNom[nom];
    if (!j || !maillot) return;
    const defTaille = tailleDe_(j, maillot);
    const savedTaille = String(r[3] || '').trim();
    const choix = (savedTaille && savedTaille !== defTaille) ? savedTaille : '';
    items.push({
      row: i + 1,
      joueur: j.nom,
      maillot: maillot,
      choix: choix,
      fait: r[2] === true,
      numero: j.numero,
      nomFloc: nomFlocage_(j),
      taille: choix || defTaille,
      u21: j.u21
    });
  });
  const rang = (a, v) => { const i = a.indexOf(v); return i < 0 ? 99 : i; };
  items.sort((a, b) => rang(MAILLOTS, a.maillot) - rang(MAILLOTS, b.maillot) || rang(TAILLES, a.taille) - rang(TAILLES, b.taille) || (Number(a.numero) || 0) - (Number(b.numero) || 0));
  const joueursOut = js.map(j => ({
    nom: j.nom,
    numero: j.numero,
    gardien: j.gardien,
    nomFloc: nomFlocage_(j),
    taille: j.taille,
    vert: j.vert,
    autres: j.autres || [],
    u21: j.u21
  }));
  return { joueurs: joueursOut, items };
}

function majFlocages(adds, faits) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const js = joueurs_(), byNom = {};
    js.forEach(j => byNom[j.nom] = j);

    const sh = flocagesSheet_();
    const vals = sh.getDataRange().getValues();

    if (Array.isArray(faits)) {
      faits.forEach(f => {
        const row = Number(f.row);
        if (row > 1 && row <= vals.length) {
          sh.getRange(row, 3).setValue(!!f.fait);
        }
      });
    }

    const rowsByKey = {};
    vals.forEach((r, i) => {
      if (i > 0 && r[0] && r[1]) {
        const nom = String(r[0]).trim();
        const maillot = String(r[1]).trim();
        const j = byNom[nom];
        const defTaille = j ? tailleDe_(j, maillot) : '';
        const savedTaille = String(r[3] || '').trim();
        const choix = (savedTaille && savedTaille !== defTaille) ? savedTaille : '';
        const k = nom + '|' + maillot + '|' + choix;
        if (!rowsByKey[k]) rowsByKey[k] = [];
        rowsByKey[k].push({ row: i + 1, fait: r[2] === true });
      }
    });

    const suppr = [];
    if (adds && typeof adds === 'object') {
      Object.values(adds).forEach(a => {
        if (!a || !a.joueur || !a.maillot) return;
        const choix = String(a.choix || '').trim();
        const k = a.joueur + '|' + a.maillot + '|' + choix;
        const j = byNom[a.joueur];
        const tailleReel = choix || (j ? tailleDe_(j, a.maillot) : '');
        const target = Math.max(0, Number(a.qty !== undefined ? a.qty : (a.qte !== undefined ? a.qte : 0)) || 0);
        const existing = rowsByKey[k] || [];
        const diff = target - existing.length;
        if (diff > 0) {
          for (let n = 0; n < diff; n++) sh.appendRow([a.joueur, a.maillot, false, tailleReel]);
        } else if (diff < 0) {
          const sorted = existing.slice().sort((x, y) => (x.fait === y.fait ? y.row - x.row : (x.fait ? 1 : -1)));
          for (let n = 0; n < Math.abs(diff); n++) suppr.push(sorted[n].row);
        }
      });
    }
    suppr.sort((x, y) => y - x).forEach(r => sh.deleteRow(r));
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return getFlocageData();
}

function viderFlocages() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = flocagesSheet_();
    if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

// ---------- Linge non rangé ----------
function lingeSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Linge');
  if (!sh) {
    sh = ss.insertSheet('Linge');
    sh.appendRow(['Joueur', 'Compteur']);
  }
  return sh;
}

function getLinge() {
  const counts = {};
  lingeSheet_().getDataRange().getValues().slice(1).forEach(r => {
    if (r[0]) counts[String(r[0]).trim()] = Number(r[1]) || 0;
  });
  return joueurs_()
    .map(j => ({
      nom: j.nom,
      nomFloc: nomFlocage_(j),
      numero: j.numero,
      n: counts[j.nom] || 0
    }))
    .sort((a, b) => (Number(a.numero) || 999) - (Number(b.numero) || 999));
}

function majLinge(deltas) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = lingeSheet_();
    const rowOf = {};
    const vals = sh.getDataRange().getValues();
    vals.forEach((r, i) => {
      if (i > 0 && r[0]) rowOf[String(r[0]).trim()] = { row: i + 1, qte: Number(r[1]) || 0 };
    });
    Object.keys(deltas || {}).forEach(nom => {
      const d = Number(deltas[nom]) || 0;
      if (rowOf[nom]) {
        const q = Math.max(0, Math.floor(rowOf[nom].qte + d));
        sh.getRange(rowOf[nom].row, 2).setValue(q);
      } else if (d > 0) {
        sh.appendRow([nom, Math.floor(d)]);
      }
    });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return getLinge();
}

function esc_(s) { return String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])); }

function exporterLingePDF() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const liste = getLinge().filter(x => x.n > 0);
    if (!liste.length) throw new Error('Rien à enregistrer : tous les compteurs sont à zéro');
    const total = liste.reduce((s, x) => s + x.n, 0);
    const now = new Date(), tz = Session.getScriptTimeZone();
    const nomFichier = 'Linge non rangé ' + Utilities.formatDate(now, tz, 'yyyy-MM-dd HH-mm') + '.pdf';
    const lignes = liste.map(x => '<tr><td>' + esc_(x.numero) + '</td><td>' + esc_(x.nom) + '</td><td style="text-align:right"><b>' + x.n + '</b></td></tr>').join('');
    const html = '<html><head><meta charset="utf-8"><style>body{font-family:Arial,sans-serif}table{border-collapse:collapse;width:100%}' +
      'td,th{border-bottom:1px solid #bbb;padding:8px;font-size:14px}th{text-align:left;background:#eee}</style></head><body>' +
      '<h2>Linge non rangé dans les malles</h2><p>' + Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm') + '</p>' +
      '<table><tr><th>N°</th><th>Joueur</th><th style="text-align:right">Pièces</th></tr>' + lignes + '</table>' +
      '<p><b>Total : ' + total + ' pièces</b></p></body></html>';
    const pdf = Utilities.newBlob(html, 'text/html', nomFichier).getAs('application/pdf').setName(nomFichier);
    const it = DriveApp.getFoldersByName('Linge non rangé');
    const dossier = it.hasNext() ? it.next() : DriveApp.createFolder('Linge non rangé');
    const fichier = dossier.createFile(pdf);
    const ss = SpreadsheetApp.getActive();
    let hist = ss.getSheetByName('Linge PDF');
    if (!hist) {
      hist = ss.insertSheet('Linge PDF');
      hist.appendRow(['Date', 'Total', 'Joueurs', 'Lien']);
    }
    hist.appendRow([now, total, liste.length, fichier.getUrl()]);
    const sh = lingeSheet_();
    if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
    SpreadsheetApp.flush();
    return { url: fichier.getUrl(), nom: nomFichier, total: total, liste: getLinge() };
  } finally {
    lock.releaseLock();
  }
}

// ---------- Pointage, Heures Supp. & Repos ----------
const CONTRAT_MIN = 38 * 60;

function pointageSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Pointage');
  if (!sh) {
    sh = ss.insertSheet('Pointage');
    sh.appendRow(['Semaine', 'Date', 'Jour', 'Arrivée', 'Départ', 'Minutes', 'Durée', 'Contexte']);
    sh.getRange('A:E').setNumberFormat('@');
  }
  return sh;
}

function reposSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Repos');
  if (!sh) {
    sh = ss.insertSheet('Repos');
    sh.appendRow(['Date', 'Jour', 'Minutes', 'Durée', 'Note']);
    sh.getRange('A:B').setNumberFormat('@');
  }
  return sh;
}

function isoWeek_(d) {
  const dt = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
  const day = dt.getUTCDay() || 7;
  dt.setUTCDate(dt.getUTCDate() + 4 - day);
  const yearStart = new Date(Date.UTC(dt.getUTCFullYear(), 0, 1));
  const wk = Math.ceil((((dt - yearStart) / 86400000) + 1) / 7);
  return dt.getUTCFullYear() + '-S' + String(wk).padStart(2, '0');
}

function jourCourt_(d) { return ['Dim.', 'Lun.', 'Mar.', 'Mer.', 'Jeu.', 'Ven.', 'Sam.'][d.getDay()]; }

function cleanDateStr_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'dd/MM/yyyy');
  const s = String(v || '').trim();
  const m = s.match(/(\d{2}\/\d{2}\/\d{4})/);
  return m ? m[1] : s;
}

function parseDateInput_(s) {
  const str = String(s || '').trim();
  let m = str.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12, 0, 0);
  m = str.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (m) return new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]), 12, 0, 0);
  return null;
}

function dateSortKey_(dtStr, arrStr) {
  const m = String(dtStr || '').match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  const iso = m ? (m[3] + '-' + m[2] + '-' + m[1]) : String(dtStr || '');
  return iso + ' ' + String(arrStr || '');
}

function cleanTimeStr_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'HH:mm');
  const s = String(v || '').trim();
  const m = s.match(/(\d{1,2})[:hH](\d{2})/);
  return m ? String(m[1]).padStart(2, '0') + ':' + m[2] : '';
}

function parseHM_(s) {
  const m = String(s || '').trim().match(/^(\d{1,2})[:hH](\d{2})$/);
  if (!m) return null;
  const h = Number(m[1]), mn = Number(m[2]);
  if (h < 0 || h > 23 || mn < 0 || mn > 59) return null;
  return h * 60 + mn;
}

function fmtHM_(mins) {
  const sign = mins < 0 ? '-' : '';
  const a = Math.abs(Math.round(mins));
  return sign + Math.floor(a / 60) + 'h' + String(a % 60).padStart(2, '0');
}

function calcDiffMin_(arr, dep) {
  const a = parseHM_(arr), b = parseHM_(dep);
  if (a === null || b === null) return 0;
  return b >= a ? (b - a) : (1440 - a + b);
}

function getPointage() {
  const sh = pointageSheet_();
  const tz = Session.getScriptTimeZone();
  const now = new Date();
  const curWeek = isoWeek_(now);
  const raw = sh.getDataRange().getValues();
  let actif = null, weekMin = 0, entries = [], weeksMap = {};

  for (let i = 1; i < raw.length; i++) {
    const r = raw[i];
    const wk = String(r[0] || '').trim();
    if (!wk) continue;
    const dt = cleanDateStr_(r[1], tz);
    const jr = String(r[2] || '').trim().slice(0, 4);
    const arr = cleanTimeStr_(r[3], tz);
    const dep = cleanTimeStr_(r[4], tz);
    const mins = dep ? (Number(r[5]) || calcDiffMin_(arr, dep)) : 0;
    weeksMap[wk] = (weeksMap[wk] || 0) + mins;

    if (!dep && arr) {
      actif = { row: i + 1, date: dt, jour: jr, arrivee: arr, depart: '', contexte: String(r[7] || '') };
    }
    if (wk === curWeek) {
      weekMin += mins;
      entries.push({
        row: i + 1,
        date: dt,
        dateCourt: dt.slice(0, 5),
        jour: jr,
        arrivee: arr,
        depart: dep,
        dureeMin: mins,
        duree: dep ? fmtHM_(mins) : 'En cours',
        contexte: String(r[7] || '')
      });
    }
  }

  let brutSuppMin = 0;
  const allWeeks = Object.keys(weeksMap);
  allWeeks.forEach(w => {
    const extra = weeksMap[w] - CONTRAT_MIN;
    if (extra > 0) brutSuppMin += extra;
  });

  const rSh = reposSheet_();
  const rRaw = rSh.getDataRange().getValues();
  let reposMin = 0;
  const repos = [];
  for (let i = 1; i < rRaw.length; i++) {
    const r = rRaw[i];
    const dt = cleanDateStr_(r[0], tz);
    if (!dt) continue;
    const mins = Number(r[2]) || 480;
    reposMin += mins;
    repos.push({
      row: i + 1,
      date: dt,
      jour: String(r[1] || '').trim().slice(0, 4),
      dureeMin: mins,
      duree: fmtHM_(mins),
      note: String(r[4] || '').trim()
    });
  }

  entries.sort((a, b) => dateSortKey_(b.date, b.arrivee).localeCompare(dateSortKey_(a.date, a.arrivee)));
  repos.sort((a, b) => dateSortKey_(b.date, '').localeCompare(dateSortKey_(a.date, '')));

  const netSuppMin = brutSuppMin - reposMin;
  const semaines = allWeeks.sort().reverse().map(w => ({
    semaine: w,
    total: fmtHM_(weeksMap[w]),
    diff: fmtHM_(weeksMap[w] - CONTRAT_MIN),
    over: weeksMap[w] > CONTRAT_MIN
  }));

  const diff = weekMin - CONTRAT_MIN;
  return {
    semaine: curWeek,
    actif: actif,
    weekMin: weekMin,
    weekStr: fmtHM_(weekMin),
    diffStr: (diff > 0 ? '+' : '') + fmtHM_(diff),
    over: diff > 0,
    brutSuppStr: '+' + fmtHM_(brutSuppMin),
    reposMin: reposMin,
    reposStr: fmtHM_(reposMin),
    netSuppMin: netSuppMin,
    totalSuppStr: (netSuppMin >= 0 ? '+' : '') + fmtHM_(netSuppMin),
    entries: entries,
    repos: repos,
    semaines: semaines,
    sheetUrl: SpreadsheetApp.getActive().getUrl()
  };
}

function pointerToggle(contexte) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = pointageSheet_();
    const tz = Session.getScriptTimeZone();
    const now = new Date();
    const hm = Utilities.formatDate(now, tz, 'HH:mm');
    const rows = sh.getDataRange().getValues();
    let openRow = -1;
    for (let i = rows.length - 1; i >= 1; i--) {
      const arr = cleanTimeStr_(rows[i][3], tz);
      const dep = cleanTimeStr_(rows[i][4], tz);
      if (arr && !dep) { openRow = i + 1; break; }
    }
    if (openRow > 0) {
      const arr = cleanTimeStr_(sh.getRange(openRow, 4).getValue(), tz);
      const mins = calcDiffMin_(arr, hm);
      sh.getRange(openRow, 4, 1, 2).setNumberFormat('@').setValues([[arr, hm]]);
      sh.getRange(openRow, 6, 1, 2).setValues([[mins, fmtHM_(mins)]]);
      if (contexte) sh.getRange(openRow, 8).setValue(contexte);
    } else {
      const nextRow = sh.getLastRow() + 1;
      sh.getRange(nextRow, 1, 1, 5).setNumberFormat('@');
      sh.getRange(nextRow, 1, 1, 8).setValues([[
        isoWeek_(now),
        Utilities.formatDate(now, tz, 'dd/MM/yyyy'),
        jourCourt_(now),
        hm, '', '', '',
        contexte || 'Entraînement'
      ]]);
    }
    SpreadsheetApp.flush();
    return getPointage();
  } finally {
    lock.releaseLock();
  }
}

function addPointage(dateStr, arr, dep, contexte) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = pointageSheet_();
    const tz = Session.getScriptTimeZone();
    const dt = parseDateInput_(dateStr);
    if (!dt) throw new Error('Date invalide');
    const cArr = cleanTimeStr_(arr, tz);
    const cDep = dep ? cleanTimeStr_(dep, tz) : '';
    const mins = cDep ? calcDiffMin_(cArr, cDep) : '';
    const dur = cDep ? fmtHM_(mins) : '';
    const nextRow = sh.getLastRow() + 1;
    sh.getRange(nextRow, 1, 1, 5).setNumberFormat('@');
    sh.getRange(nextRow, 1, 1, 8).setValues([[
      isoWeek_(dt),
      Utilities.formatDate(dt, tz, 'dd/MM/yyyy'),
      jourCourt_(dt),
      cArr, cDep, mins, dur,
      contexte || 'Entraînement'
    ]]);
    SpreadsheetApp.flush();
    return getPointage();
  } finally {
    lock.releaseLock();
  }
}

function editPointage(row, arr, dep, contexte) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = pointageSheet_();
    const tz = Session.getScriptTimeZone();
    const cArr = cleanTimeStr_(arr, tz);
    const cDep = dep ? cleanTimeStr_(dep, tz) : '';
    const mins = cDep ? calcDiffMin_(cArr, cDep) : '';
    const dur = cDep ? fmtHM_(mins) : '';
    sh.getRange(row, 4, 1, 2).setNumberFormat('@').setValues([[cArr, cDep]]);
    sh.getRange(row, 6, 1, 3).setValues([[mins, dur, contexte || '']]);
    SpreadsheetApp.flush();
    return getPointage();
  } finally {
    lock.releaseLock();
  }
}

function delPointage(row) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    pointageSheet_().deleteRow(row);
    SpreadsheetApp.flush();
    return getPointage();
  } finally {
    lock.releaseLock();
  }
}

function addRepos(dateStr, note) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = reposSheet_();
    const tz = Session.getScriptTimeZone();
    const dt = parseDateInput_(dateStr);
    if (!dt) throw new Error('Date invalide');
    const mins = 480;
    const nextRow = sh.getLastRow() + 1;
    sh.getRange(nextRow, 1, 1, 2).setNumberFormat('@');
    sh.getRange(nextRow, 1, 1, 5).setValues([[
      Utilities.formatDate(dt, tz, 'dd/MM/yyyy'),
      jourCourt_(dt),
      mins,
      fmtHM_(mins),
      String(note || 'Récupération').trim()
    ]]);
    SpreadsheetApp.flush();
    return getPointage();
  } finally {
    lock.releaseLock();
  }
}

function delRepos(row) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    reposSheet_().deleteRow(row);
    SpreadsheetApp.flush();
    return getPointage();
  } finally {
    lock.releaseLock();
  }
}

// ---------- Planning Hebdomadaire (PDF) & Programme du Jour (Image) ----------
function planningSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Planning');
  if (!sh) {
    sh = ss.insertSheet('Planning');
    sh.appendRow(['Clé', 'Valeur', 'MisÀJour']);
  }
  return sh;
}

function planningFolder_() {
  const it = DriveApp.getFoldersByName('RCSC Plannings');
  return it.hasNext() ? it.next() : DriveApp.createFolder('RCSC Plannings');
}

function setPlanningKey_(sh, key, val, upd) {
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === key) {
      sh.getRange(i + 1, 2, 1, 2).setValues([[val, upd]]);
      return;
    }
  }
  sh.appendRow([key, val, upd]);
}

function getPlanning() {
  const sh = planningSheet_();
  const rows = sh.getDataRange().getValues();
  const map = {};
  for (let i = 1; i < rows.length; i++) {
    const k = String(rows[i][0] || '').trim();
    if (k) map[k] = { val: String(rows[i][1] || ''), upd: String(rows[i][2] || '') };
  }
  let semaine = null;
  if (map.weekJson && map.weekJson.val) {
    try {
      semaine = JSON.parse(map.weekJson.val);
      const todayFr = ['Dimanche', 'Lundi', 'Mardi', 'Mercredi', 'Jeudi', 'Vendredi', 'Samedi'][new Date().getDay()];
      if (semaine && semaine.jours) {
        semaine.jours.forEach(j => { j.isToday = (j.jour.toLowerCase() === todayFr.toLowerCase()); });
      }
    } catch (e) {}
  }
  const dayId = map.dayImgId ? map.dayImgId.val : '';
  return {
    semaine: semaine,
    jourImg: dayId ? {
      dataUrl: 'https://drive.google.com/thumbnail?id=' + dayId + '&sz=w1600',
      date: map.dayDate ? map.dayDate.val : (map.dayImgId ? map.dayImgId.upd : '')
    } : null
  };
}

function savePlanningJour(dataUrl, dateStr) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = planningSheet_();
    const tz = Session.getScriptTimeZone();
    const upd = Utilities.formatDate(new Date(), tz, 'dd/MM HH:mm');
    if (!dataUrl) {
      setPlanningKey_(sh, 'dayImgId', '', upd);
      setPlanningKey_(sh, 'dayDate', '', upd);
      SpreadsheetApp.flush();
      return;
    }
    const rawB64 = String(dataUrl).replace(/^data:[^;]+;base64,/, '');
    const bytes = Utilities.base64Decode(rawB64);
    const nom = 'Programme_Jour_' + Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd_HH-mm') + '.jpg';
    const blob = Utilities.newBlob(bytes, 'image/jpeg', nom);
    const file = planningFolder_().createFile(blob);
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
    setPlanningKey_(sh, 'dayImgId', file.getId(), upd);
    setPlanningKey_(sh, 'dayDate', dateStr || upd, upd);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

function clearPlanningSemaine() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = planningSheet_();
    const upd = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM HH:mm');
    setPlanningKey_(sh, 'weekJson', '', upd);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

function savePlanningParsed(items, fileName, base64Pdf) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const tz = Session.getScriptTimeZone();
    const now = new Date();
    const cleanName = String(fileName || ('Planning_Semaine_' + Utilities.formatDate(now, tz, 'yyyy-MM-dd') + '.pdf'));

    if (base64Pdf) {
      try {
        const bytes = Utilities.base64Decode(String(base64Pdf));
        const pdfBlob = Utilities.newBlob(bytes, 'application/pdf', cleanName);
        planningFolder_().createFile(pdfBlob);
      } catch (e) {}
    }

    const parsed = parseRcscWeekItems_(items || [], cleanName);
    const sh = planningSheet_();
    const upd = Utilities.formatDate(now, tz, 'dd/MM HH:mm');
    setPlanningKey_(sh, 'weekJson', JSON.stringify(parsed), upd);
    SpreadsheetApp.flush();
    return { semaine: parsed };
  } finally {
    lock.releaseLock();
  }
}

function parseRcscWeekItems_(items, fileName) {
  const JOURS = ['Lundi', 'Mardi', 'Mercredi', 'Jeudi', 'Vendredi', 'Samedi', 'Dimanche'];
  const MOIS_FR = ['jan', 'fév', 'mar', 'avr', 'mai', 'juin', 'juil', 'aoû', 'sep', 'oct', 'nov', 'déc'];
  const todayFr = ['Dimanche', 'Lundi', 'Mardi', 'Mercredi', 'Jeudi', 'Vendredi', 'Samedi'][new Date().getDay()];

  const jours = JOURS.map(j => ({
    jour: j,
    date: '',
    sousTitre: '',
    match: false,
    isToday: j === todayFr,
    events: []
  }));

  let titreSemaine = String(fileName || '').replace(/\.pdf$/i, '').trim();
  const fnDateMatch = titreSemaine.match(/^(\d{4})\.(\d{2})\.(\d{2})\s*-\s*\d{4}\.\d{2}\.\d{2}\s*-\s*(.+)$/);
  if (fnDateMatch) {
    const startDt = new Date(Number(fnDateMatch[1]), Number(fnDateMatch[2]) - 1, Number(fnDateMatch[3]), 12, 0, 0);
    titreSemaine = fnDateMatch[4].replace(/_\d+$/, '').trim();
    for (let i = 0; i < 7; i++) {
      const d = new Date(startDt.getTime() + i * 86400000);
      jours[i].date = d.getDate() + '/' + MOIS_FR[d.getMonth()];
    }
  }

  const titleItem = items.find(it => /RCSC\s+SEMAINE/i.test(it.text));
  if (titleItem) titreSemaine = titleItem.text;

  const dayAnchors = [];
  items.forEach(it => {
    const idx = JOURS.findIndex(j => new RegExp('^' + j + '\\b', 'i').test(it.text));
    if (idx >= 0 && !dayAnchors.some(a => a.dIdx === idx)) {
      dayAnchors.push({ dIdx: idx, x: it.x, y: it.y, w: it.w || 40, raw: it.text });
      const sub = it.text.replace(new RegExp('^' + JOURS[idx] + '\\s*[-–]?\\s*', 'i'), '').trim();
      if (sub) jours[idx].sousTitre = sub;
      if (/match/i.test(it.text)) jours[idx].match = true;
    }
  });
  dayAnchors.sort((a, b) => a.x - b.x);

  if (dayAnchors.length >= 5) {
    const centers = dayAnchors.map(a => ({ dIdx: a.dIdx, cx: a.x + (a.w / 2), y: a.y }));
    const avgColW = (centers[centers.length - 1].cx - centers[0].cx) / (centers.length - 1);
    const cols = centers.map((c, i) => ({
      dIdx: c.dIdx,
      minX: i === 0 ? (c.cx - avgColW * 0.55) : (centers[i - 1].cx + c.cx) / 2,
      maxX: i === centers.length - 1 ? (c.cx + avgColW * 0.55) : (c.cx + centers[i + 1].cx) / 2
    }));

    const headerY = Math.max(...dayAnchors.map(a => a.y));
    const pmItem = items.find(it => /^PM$/i.test(it.text.trim()));
    const pmY = pmItem ? pmItem.y : -9999;

    const byDay = Array.from({ length: 7 }, () => []);
    items.forEach(it => {
      if (it.y >= headerY - 4) return;
      if (/^(DATE|AM|PM|JOUR|PROGRAMME)$/i.test(it.text.trim())) return;
      if (/RCSC\s+SEMAINE/i.test(it.text)) return;
      const itemCx = it.x + ((it.w || 0) / 2);
      const col = cols.find(c => itemCx >= c.minX && itemCx < c.maxX);
      if (!col) return;
      if (/^\d{1,2}\/[a-zA-Zéû0-9\.]{2,5}$/.test(it.text.trim())) {
        jours[col.dIdx].date = it.text.trim();
        return;
      }
      byDay[col.dIdx].push(it);
    });

    byDay.forEach((list, dIdx) => {
      if (!list.length) return;
      list.sort((a, b) => b.y - a.y);
      const visualRows = [];
      list.forEach(it => {
        const last = visualRows[visualRows.length - 1];
        if (last && Math.abs(last.y - it.y) <= 7) {
          last.parts.push(it);
          last.y = (last.y + it.y) / 2;
        } else {
          visualRows.push({ y: it.y, parts: [it] });
        }
      });

      const timeRe = /^(\d{1,2}[hH:]\d{2})$/;
      const inlineTimeRe = /^(\d{1,2}[hH:]\d{2})\s+(.+)$/;
      let curEvt = null, lastY = null;

      visualRows.forEach(r => {
        r.parts.sort((a, b) => a.x - b.x);
        const rowText = r.parts.map(p => p.text).join(' ').replace(/\s+/g, ' ').trim();
        if (!rowText) return;
        let periode = (pmY > -9000 && r.y <= pmY + 12) ? 'PM' : 'AM';
        const timePart = r.parts.find(p => timeRe.test(p.text.trim()));
        const inlineMatch = !timePart ? rowText.match(inlineTimeRe) : null;
        const bigGap = (lastY !== null && (lastY - r.y) > 22);
        lastY = r.y;

        if (timePart || inlineMatch) {
          if (curEvt) {
            if (!curEvt.texte) curEvt.texte = curEvt.heure;
            jours[dIdx].events.push(curEvt);
          }
          let rawH = timePart ? timePart.text.trim() : inlineMatch[1];
          let h = rawH.replace(':', 'h').toLowerCase();
          if (pmY <= -9000 && parseInt(h, 10) >= 13) periode = 'PM';
          let txt = timePart
            ? r.parts.filter(p => p !== timePart).map(p => p.text).join(' · ').trim()
            : inlineMatch[2].trim();
          if (/kick-?off|match|vs\b/i.test(txt)) jours[dIdx].match = true;
          curEvt = { periode, heure: h, texte: txt };
        } else {
          if (/kick-?off|match|vs\b/i.test(rowText)) jours[dIdx].match = true;
          if (curEvt && !bigGap && !/^(OFF|REPOS|CONGÉ|\+)$/i.test(rowText)) {
            curEvt.texte = curEvt.texte ? (curEvt.texte + ' · ' + rowText) : rowText;
          } else {
            if (curEvt) {
              if (!curEvt.texte) curEvt.texte = curEvt.heure;
              jours[dIdx].events.push(curEvt);
            }
            curEvt = { periode, heure: '', texte: rowText };
          }
        }
      });

      if (curEvt) {
        if (!curEvt.texte) curEvt.texte = curEvt.heure;
        jours[dIdx].events.push(curEvt);
      }
    });
  }

  return { titre: titreSemaine || 'Planning de la semaine', jours };
}

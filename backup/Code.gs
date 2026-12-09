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
function photoUrl_(v, w) { const m = String(v || '').match(/[-\w]{25,}/); return m ? 'https://drive.google.com/thumbnail?id=' + m[0] + '&sz=w' + w : ''; }

function buildResult_(data, code) {
  const rows = data.slice(1).filter(r => String(r[0]) === code);
  const withPhoto = rows.find(r => r[7]);
  return {
    code: code,
    titre: rows.length ? titre_(rows[0]) : 'Article introuvable',
    photo: withPhoto ? photoUrl_(withPhoto[7], 700) : '',
    lignes: rows.map(r => ({
      taille: String(r[1]),
      qte: Number(r[2]) || 0,
      seuil: num_(r[8]),
      cible: num_(r[9])
    }))
  };
}

function getRows(code) { return buildResult_(sheet_().getDataRange().getValues(), String(code)); }

function listArticles() {
  const map = {};
  sheet_().getDataRange().getValues().slice(1).forEach(r => {
    const c = String(r[0]);
    if (!c) return;
    const a = map[c] || (map[c] = { code: c, titre: titre_(r), total: 0, photo: '', bas: 0 });
    const q = Number(r[2]) || 0, s = num_(r[8]);
    a.total += q;
    if (s !== null && q < s) a.bas++;
    if (!a.photo && r[7]) a.photo = photoUrl_(r[7], 160);
  });
  return Object.keys(map).map(k => map[k]);
}

function getOrder() {
  const out = {};
  sheet_().getDataRange().getValues().slice(1).forEach(r => {
    const c = String(r[0]);
    const s = num_(r[8]), cible = num_(r[9]), q = Number(r[2]) || 0;
    if (!c || s === null || q >= s) return;
    const n = Math.max(0, (cible !== null ? cible : s) - q);
    if (!n) return;
    const a = out[c] || (out[c] = { code: c, titre: titre_(r), lignes: [] });
    a.lignes.push({ taille: String(r[1]), qte: q, seuil: s, aCommander: n });
  });
  return Object.keys(out).map(k => out[k]);
}

function applyChanges(code, changes) {
  code = String(code);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(SHEET);
    let log = ss.getSheetByName(LOG);
    if (!log) {
      log = ss.insertSheet(LOG);
      log.appendRow(['Date', 'Code', 'Taille', 'Avant', 'Après', 'Variation', 'Note']);
    }
    const data = sh.getDataRange().getValues();
    const logRows = [];
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) !== code) continue;
      const c = changes[String(data[i][1])];
      if (!c) continue;
      const avant = Number(data[i][2]) || 0;
      const hasSet = c.set !== null && c.set !== undefined;
      const base = hasSet ? Math.min(99999, Math.max(0, Math.floor(Number(c.set)) || 0)) : avant;
      const apres = Math.min(99999, Math.max(0, base + (Number(c.d) || 0)));
      if (apres === avant) continue;
      sh.getRange(i + 1, 3).setValue(apres);
      data[i][2] = apres;
      logRows.push([new Date(), code, String(data[i][1]), avant, apres, apres - avant]);
    }
    if (logRows.length) {
      log.getRange(log.getLastRow() + 1, 1, logRows.length, 6).setValues(logRows);
    }
    SpreadsheetApp.flush();
    return buildResult_(data, code);
  } finally {
    lock.releaseLock();
  }
}

function initialiserSeuils() {
  const sh = sheet_();
  const n = sh.getLastRow() - 1;
  sh.getRange(1, 9, 1, 2).setValues([['Seuil', 'Cible']]);
  const dep = sh.getRange(2, 7, n, 1).getValues();
  const cur = sh.getRange(2, 9, n, 2).getValues();
  const out = cur.map((r, i) => {
    const d = Number(dep[i][0]) || 0;
    return [
      (r[0] === '' && d > 0) ? Math.max(1, Math.round(d * 0.3)) : r[0],
      (r[1] === '' && d > 0) ? d : r[1]
    ];
  });
  sh.getRange(2, 9, n, 2).setValues(out);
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

// ---------- Check-lists ----------
function listesSheet_() { return SpreadsheetApp.getActive().getSheetByName('Listes'); }

function getListes() {
  const sh = listesSheet_();
  if (!sh) return [];
  const map = {}, ordre = [];
  sh.getDataRange().getValues().slice(1).forEach(r => {
    const l = String(r[0]).trim();
    if (!l || !String(r[2]).trim()) return;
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
  sh.getDataRange().getValues().forEach((r, i) => {
    if (i === 0 || String(r[0]).trim() !== nom || !String(r[2]).trim()) return;
    items.push({ row: i + 1, section: String(r[1]), tache: String(r[2]), note: String(r[3] || ''), fait: r[4] === true });
  });
  return items;
}

function setChecks(nom, changes) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = listesSheet_();
    changes.forEach(c => {
      if (String(sh.getRange(c.row, 3).getValue()) === c.tache && String(sh.getRange(c.row, 1).getValue()).trim() === nom) {
        sh.getRange(c.row, 5).setValue(!!c.fait);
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
    sh.getRange(2, 5, n, 1).setValues(data.map(r => [String(r[0]).trim() === nom && (!section || String(r[1]).trim() === section) ? false : r[4]]));
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

// ---------- Historique et annulation ----------
function getHistorique(code) {
  code = String(code);
  const log = SpreadsheetApp.getActive().getSheetByName(LOG);
  const res = { rows: [], annulable: false };
  if (!log || log.getLastRow() < 2) return res;
  const rows = log.getRange(2, 1, log.getLastRow() - 1, 7).getValues();
  for (let i = rows.length - 1; i >= 0 && res.rows.length < 10; i--) {
    const r = rows[i];
    if (String(r[1]) !== code) continue;
    const note = String(r[6] || '');
    if (!res.rows.length && note === '') res.annulable = true;
    else if (note === '' && !res.annulable) res.annulable = true;
    res.rows.push({
      date: Utilities.formatDate(new Date(r[0]), Session.getScriptTimeZone(), 'dd/MM HH:mm'),
      taille: String(r[2]),
      avant: r[3],
      apres: r[4],
      note: note
    });
  }
  return res;
}

function annulerDernier(code) {
  code = String(code);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const log = SpreadsheetApp.getActive().getSheetByName(LOG);
    if (!log || log.getLastRow() < 2) throw new Error('Aucun mouvement à annuler');
    const n = log.getLastRow() - 1;
    const rows = log.getRange(2, 1, n, 7).getValues();
    let idx = -1;
    for (let i = n - 1; i >= 0; i--) {
      if (String(rows[i][1]) === code && String(rows[i][6] || '') === '') {
        idx = i;
        break;
      }
    }
    if (idx < 0) throw new Error('Aucun mouvement à annuler pour cet article');
    const r = rows[idx];
    const sh = sheet_();
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === code && String(data[i][1]) === String(r[2])) {
        if ((Number(data[i][2]) || 0) !== Number(r[4])) throw new Error('Le stock a changé depuis ce mouvement : annulation impossible');
        sh.getRange(i + 1, 3).setValue(Number(r[3]));
        data[i][2] = Number(r[3]);
        log.getRange(1, 7).setValue('Note');
        log.getRange(idx + 2, 7).setValue('annulé');
        log.getRange(log.getLastRow() + 1, 1, 1, 7).setValues([[new Date(), code, String(r[2]), Number(r[4]), Number(r[3]), Number(r[3]) - Number(r[4]), 'annulation']]);
        SpreadsheetApp.flush();
        return buildResult_(data, code);
      }
    }
    throw new Error('Ligne du stock introuvable');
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
  return sh.getDataRange().getValues().slice(1).filter(r => String(r[2]).trim()).map(r => ({
    numero: String(r[0]).trim(),
    gardien: String(r[1]).trim().toLowerCase() === 'oui',
    nom: String(r[2]).trim(),
    taille: String(r[3]).trim(),
    vert: String(r[4]).trim(),
    flocage: String(r[5] || '').trim(),
    autres: String(r[6] || '').split(/[,;\s]+/).filter(Boolean),
    u21: estMoinsDe21_(r[7])
  }));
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
  } else if (!String(sh.getRange(1, 4).getValue())) sh.getRange(1, 4).setValue('Taille');
  return sh;
}

function getFlocageData() {
  const js = joueurs_(), byNom = {};
  js.forEach(j => byNom[j.nom] = j);
  const items = [];
  flocagesSheet_().getDataRange().getValues().slice(1).forEach((r, idx) => {
    const j = byNom[String(r[0])];
    if (!j || !String(r[1])) return;
    const choix = String(r[3] || '').trim();
    items.push({
      row: idx + 2,
      joueur: j.nom,
      maillot: String(r[1]),
      choix: choix,
      fait: r[2] === true,
      numero: j.numero,
      nomFloc: nomFlocage_(j),
      taille: choix || tailleDe_(j, String(r[1])),
      u21: j.u21
    });
  });
  const rang = (a, v) => { const i = a.indexOf(v); return i < 0 ? 99 : i; };
  items.sort((a, b) => rang(MAILLOTS, a.maillot) - rang(MAILLOTS, b.maillot) || rang(TAILLES, a.taille) - rang(TAILLES, b.taille) || (Number(a.numero) || 0) - (Number(b.numero) || 0));
  return {
    joueurs: js.map(j => ({ nom: j.nom, numero: j.numero, gardien: j.gardien, taille: j.taille, vert: j.vert, autres: j.autres, u21: j.u21 })),
    items: items
  };
}

function majFlocages(adds, faits) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = flocagesSheet_();
    const cle = (j, m, c) => j + '|' + m + '|' + (c || '');
    const vals = sh.getDataRange().getValues();
    const rowsByKey = {};
    vals.forEach((r, i) => {
      if (i > 0 && r[0]) {
        const k = cle(r[0], r[1], r[3]);
        if (!rowsByKey[k]) rowsByKey[k] = [];
        rowsByKey[k].push({ row: i + 1, fait: r[2] === true });
      }
    });

    const suppr = [];
    Object.keys(adds).forEach(k => {
      const a = adds[k];
      const key = cle(a.joueur, a.maillot, a.choix);
      const targetQty = Math.max(0, Number(a.qty) || 0);
      const existing = rowsByKey[key] || [];
      const diff = targetQty - existing.length;

      if (diff > 0) {
        for (let n = 0; n < diff; n++) {
          sh.appendRow([a.joueur, a.maillot, '', a.choix || '']);
        }
      } else if (diff < 0) {
        // Supprime en priorité les lignes non cochées "Fait", en partant du bas
        const sorted = existing.slice().sort((x, y) => (x.fait === y.fait ? y.row - x.row : (x.fait ? 1 : -1)));
        for (let n = 0; n < Math.abs(diff); n++) {
          suppr.push(sorted[n].row);
        }
      }
    });

    suppr.sort((x, y) => y - x).forEach(r => sh.deleteRow(r));

    if (faits && faits.length) {
      // On met à jour par numéro de ligne exact (ou recalcul après suppression)
      faits.forEach(f => {
        if (f.row && !suppr.includes(f.row)) {
          // Décalage éventuel si des lignes au-dessus ont été supprimées
          const shift = suppr.filter(r => r < f.row).length;
          const realRow = f.row - shift;
          if (realRow > 1 && realRow <= sh.getLastRow()) {
            sh.getRange(realRow, 3).setValue(!!f.fait);
          }
        }
      });
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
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

function lingeData_() {
  const counts = {};
  lingeSheet_().getDataRange().getValues().slice(1).forEach(r => { if (r[0]) counts[String(r[0])] = Number(r[1]) || 0; });
  return joueurs_()
    .map(j => ({ nom: j.nom, nomFloc: nomFlocage_(j).toUpperCase(), numero: j.numero, n: counts[j.nom] || 0 }))
    .sort((a, b) => Number(a.numero) - Number(b.numero));
}

function getLinge() { return lingeData_(); }

function majLinge(deltas) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = lingeSheet_();
    const rowOf = {};
    sh.getDataRange().getValues().forEach((r, i) => { if (i > 0 && r[0]) rowOf[String(r[0])] = i + 1; });
    Object.keys(deltas).forEach(nom => {
      const d = Number(deltas[nom]) || 0;
      if (!d) return;
      if (rowOf[nom]) {
        const cur = Number(sh.getRange(rowOf[nom], 2).getValue()) || 0;
        sh.getRange(rowOf[nom], 2).setValue(Math.max(0, cur + d));
      } else if (d > 0) {
        sh.appendRow([nom, d]);
      }
    });
    SpreadsheetApp.flush();
    return lingeData_();
  } finally {
    lock.releaseLock();
  }
}

function esc_(s) { return String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])); }

function exporterLingePDF() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const liste = lingeData_().filter(x => x.n > 0);
    if (!liste.length) throw new Error('Rien à enregistrer : tous les compteurs sont à zéro');
    const total = liste.reduce((s, x) => s + x.n, 0);
    const now = new Date(), tz = Session.getScriptTimeZone();
    const nomFichier = 'Linge non rangé ' + Utilities.formatDate(now, tz, 'yyyy-MM-dd HH-mm');
    const lignes = liste.map(x => '<tr><td>' + esc_(x.numero) + '</td><td>' + esc_(x.nomFloc) + '</td><td style="text-align:right"><b>' + x.n + '</b></td></tr>').join('');
    const html = '<html><head><meta charset="utf-8"><style>body{font-family:Arial,sans-serif}table{border-collapse:collapse;width:100%}' +
      'td,th{border-bottom:1px solid #bbb;padding:8px;font-size:14px}th{text-align:left;background:#eee}</style></head><body>' +
      '<h2>Linge non rangé dans les malles</h2><p>' + Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm') + '</p>' +
      '<table><tr><th>N°</th><th>Joueur</th><th style="text-align:right">Pièces</th></tr>' + lignes + '</table>' +
      '<p><b>Total : ' + total + ' pièces</b></p></body></html>';
    const pdf = Utilities.newBlob(html, 'text/html', nomFichier + '.html').getAs('application/pdf').setName(nomFichier + '.pdf');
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
    return { url: fichier.getUrl(), total: total, liste: lingeData_() };
  } finally {
    lock.releaseLock();
  }
}

function autoriserDrive() { Logger.log('Drive autorisé : ' + DriveApp.getRootFolder().getName()); }

// ---------- Pointage, Heures Supp. & Repos ----------
const CONTRAT_MIN = 38 * 60;
const REPOS_MIN = 8 * 60;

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
  const ss = SpreadsheetApp.getActive();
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
      actif = { row: i + 1, date: dt, jour: jr, arrivee: arr, contexte: String(r[7] || '') };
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
        mins: mins,
        duree: dep ? fmtHM_(mins) : 'En cours',
        contexte: String(r[7] || '')
      });
    }
  }

  entries.sort((a, b) => dateSortKey_(b.date, b.arrivee).localeCompare(dateSortKey_(a.date, a.arrivee)));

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
    const jr = String(r[1] || '').trim().slice(0, 4);
    const mins = Number(r[2]) || REPOS_MIN;
    reposMin += mins;
    repos.push({
      row: i + 1,
      date: dt,
      jour: jr,
      mins: mins,
      duree: fmtHM_(mins),
      note: String(r[4] || '').trim()
    });
  }
  repos.sort((a, b) => dateSortKey_(b.date, '').localeCompare(dateSortKey_(a.date, '')));

  const netSuppMin = brutSuppMin - reposMin;
  const netSign = netSuppMin > 0 ? '+' : '';

  const semaines = allWeeks.sort().reverse().map(w => ({
    semaine: w,
    total: fmtHM_(weeksMap[w]),
    diff: fmtHM_(weeksMap[w] - CONTRAT_MIN),
    over: weeksMap[w] > CONTRAT_MIN
  }));

  return {
    semaine: curWeek,
    actif: actif,
    weekMin: weekMin,
    weekStr: fmtHM_(weekMin),
    diffStr: (weekMin >= CONTRAT_MIN ? '+' : '') + fmtHM_(weekMin - CONTRAT_MIN),
    over: weekMin > CONTRAT_MIN,
    brutSuppStr: '+' + fmtHM_(brutSuppMin),
    reposMin: reposMin,
    reposStr: fmtHM_(reposMin),
    netSuppMin: netSuppMin,
    netSuppStr: netSign + fmtHM_(netSuppMin),
    totalSuppStr: netSign + fmtHM_(netSuppMin),
    repos: repos,
    entries: entries,
    semaines: semaines,
    sheetUrl: ss.getUrl() + '#gid=' + sh.getSheetId()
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
      const rng = sh.getRange(openRow, 4, 1, 4);
      rng.setNumberFormat('@');
      sh.getRange(openRow, 4, 1, 2).setValues([[arr, hm]]);
      sh.getRange(openRow, 6, 1, 2).setValues([[mins, fmtHM_(mins)]]);
      if (contexte) sh.getRange(openRow, 8).setValue(contexte);
    } else {
      const nextRow = sh.getLastRow() + 1;
      sh.getRange(nextRow, 1, 1, 5).setNumberFormat('@');
      sh.getRange(nextRow, 1, 1, 8).setValues([[
        isoWeek_(now),
        Utilities.formatDate(now, tz, 'dd/MM/yyyy'),
        jourCourt_(now),
        hm,
        '',
        '',
        '',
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
    if (!cArr) throw new Error('Heure d\'arrivée invalide');
    if (dep && !cDep) throw new Error('Heure de départ invalide');
    const mins = cDep ? calcDiffMin_(cArr, cDep) : '';
    const dur = cDep ? fmtHM_(mins) : '';
    const nextRow = sh.getLastRow() + 1;
    sh.getRange(nextRow, 1, 1, 5).setNumberFormat('@');
    sh.getRange(nextRow, 1, 1, 8).setValues([[
      isoWeek_(dt),
      Utilities.formatDate(dt, tz, 'dd/MM/yyyy'),
      jourCourt_(dt),
      cArr,
      cDep,
      mins,
      dur,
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
    const cArr = cleanTimeStr_(arr, Session.getScriptTimeZone());
    const cDep = dep ? cleanTimeStr_(dep, Session.getScriptTimeZone()) : '';
    if (!cArr) throw new Error('Heure d\'arrivée invalide');
    if (dep && !cDep) throw new Error('Heure de départ invalide');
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
    const sh = pointageSheet_();
    sh.deleteRow(row);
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
    const nextRow = sh.getLastRow() + 1;
    sh.getRange(nextRow, 1, 1, 2).setNumberFormat('@');
    sh.getRange(nextRow, 1, 1, 5).setValues([[
      Utilities.formatDate(dt, tz, 'dd/MM/yyyy'),
      jourCourt_(dt),
      REPOS_MIN,
      fmtHM_(REPOS_MIN),
      String(note || '').trim()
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
    const sh = reposSheet_();
    sh.deleteRow(row);
    SpreadsheetApp.flush();
    return getPointage();
  } finally {
    lock.releaseLock();
  }
}

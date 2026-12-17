/**
 * COMPTABILITÉ MENSUELLE — Serveur de données (Google Apps Script)
 * L'interface est hébergée sur GitHub Pages et dialogue avec ce script (fonction doPost).
 *
 * Onglets créés automatiquement dans ce Google Sheets :
 *   - "Mois"       : une ligne par mois (rétrocession, jours) + calculs automatiques
 *   - "CA"         : les éléments de chiffre d'affaires de chaque mois
 *   - "Frais"      : les frais de chaque mois
 *   - "Catégories" : la liste des catégories de frais (commune à tous les mois)
 *   - "Libellés CA" : la liste des intitulés de CA (en majuscules), communs à tous les mois
 *   - "Activités"  : les périodes d'activité (intitulé, mois de début, mois de fin facultatif)
 *   - "Réglages"   : les paramètres de l'application (nom, couleur, icône…)
 *
 * Calculs :
 *   CA mensuel             = somme des éléments de CA du mois
 *   CA après rétrocession  = CA mensuel − Rétrocession
 *   Bénéfice               = CA après rétrocession − total des frais du mois
 *   CA journalier          = CA après rétrocession / Nombre de jours facturés
 *   Km total               = Km jour × Nombre de jours travaillés
 */

const SHEETS = {
  mois:  { name: 'Mois',       headers: ['Mois', 'Rétrocession', 'Jours facturés', 'Jours travaillés', 'CA mensuel', 'CA après rétrocession', 'Frais', 'Bénéfice', 'CA journalier (CA après rétro ÷ jours facturés)', 'Km jour', 'Km total'] },
  ca:    { name: 'CA',         headers: ['ID', 'Mois', 'Libellé', 'Montant', 'Créé le'] },
  frais: { name: 'Frais',      headers: ['ID', 'Mois', 'Libellé', 'Montant', 'Catégorie', 'Créé le'] },
  cat:   { name: 'Catégories', headers: ['ID', 'Libellé'] },
  act:   { name: 'Activités',  headers: ['ID', 'Intitulé', 'Début', 'Fin'] },
  libca: { name: 'Libellés CA', headers: ['ID', 'Libellé'] },
  set:   { name: 'Réglages',   headers: ['Clé', 'Valeur'] }
};

const DEFAULT_CATEGORIES = [
  'Voiture (péage, recharges, assurance, frais)',
  'Logiciel',
  'Loyer',
  'Téléphone',
  'Frais de bouche',
  'Cadeaux',
  'Pharmacie',
  'Comptable',
  'Prévoyance',
  'Électro',
  'Aménagement cabinet',
  'Alimentation cabinet / fournitures'
];

const DEFAULT_SETTINGS = {
  titre: 'Ma compta',
  logo: '',
  couleur: '#2563eb',
  theme: 'auto',       // clair | sombre | auto
  police: 'Inter',
  arrondi: '14',
  devise: '€',
  icone: 'infirmiere', // infirmiere | logo | aucune
  favicon: ''          // lien d'une image (ex. Google Drive) pour l'icône de l'onglet / du raccourci
};

/* ================= Page web ================= */

/**
 * Cette adresse (/exec) sert désormais de « serveur de données » à l'application hébergée
 * sur GitHub Pages. Ouverte dans un navigateur, elle n'affiche aucune donnée.
 */
function doGet() {
  return HtmlService.createHtmlOutput(
    '<div style="font-family:system-ui,sans-serif;padding:40px;text-align:center;color:#334155">' +
    '<h2>Serveur de données</h2><p>Cette adresse est utilisée par l’application. Ouvrez l’application depuis son adresse habituelle.</p></div>')
    .setTitle('Serveur de données');
}

/* ================= API (application hébergée sur GitHub Pages) =================
 * L'application envoie : { pw: mot de passe, fn: action, args: [...] }
 * Chaque appel est refusé si le mot de passe est faux. Seules les actions listées sont permises.
 */
function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!verifierMotDePasse_(req.pw)) {
      Utilities.sleep(1500); // ralentit les essais au hasard
      return json_({ ok: false, code: 'auth', error: 'Mot de passe incorrect.' });
    }
    const actions = {
      getAll: getAll, saveItem: saveItem, deleteItem: deleteItem, addMany: addMany, saveMonth: saveMonth,
      saveCategory: saveCategory, deleteCategory: deleteCategory, saveLibelleCA: saveLibelleCA,
      deleteLibelleCA: deleteLibelleCA, saveActivite: saveActivite, deleteActivite: deleteActivite,
      saveSettings: saveSettings
    };
    if (!Object.prototype.hasOwnProperty.call(actions, req.fn)) throw new Error('Action inconnue.');
    out = { ok: true, data: actions[req.fn].apply(null, Array.isArray(req.args) ? req.args : []) };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return json_(out);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/**
 * À EXÉCUTER UNE FOIS pour choisir le mot de passe de l'application :
 * 1. remplacez CHANGEZ-MOI par votre mot de passe (12 caractères ou plus conseillés),
 * 2. ▷ Exécuter « definirMotDePasse »,
 * 3. remettez CHANGEZ-MOI à la place et enregistrez (le mot de passe n'est conservé que sous forme chiffrée).
 */
function definirMotDePasse() {
  const MOT_DE_PASSE = 'CHANGEZ-MOI';
  if (MOT_DE_PASSE === 'CHANGEZ-MOI' || MOT_DE_PASSE.length < 8) {
    throw new Error("Remplacez CHANGEZ-MOI par un mot de passe d'au moins 8 caractères, puis relancez.");
  }
  const salt = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperties({ API_SALT: salt, API_HASH: hash_(salt + MOT_DE_PASSE) });
  Logger.log('Mot de passe enregistré. Remettez « CHANGEZ-MOI » dans le code et enregistrez.');
}

function verifierMotDePasse_(pw) {
  const p = PropertiesService.getScriptProperties();
  const salt = p.getProperty('API_SALT'), h = p.getProperty('API_HASH');
  if (!salt || !h || !pw) return false;
  return hash_(salt + String(pw)) === h;
}

function hash_(s) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8));
}

/** Transforme un lien de partage Google Drive en lien direct vers l'image. */
function faviconUrl_(u) {
  u = String(u || '').trim();
  if (!/^https:\/\//.test(u)) return '';
  const m = u.match(/drive\.google\.com\/(?:file\/d\/|open\?id=|uc\?(?:.*&)?id=)([\w-]{10,})/);
  return m ? 'https://lh3.googleusercontent.com/d/' + m[1] : u;
}

/** À lancer une fois depuis l'éditeur : crée les onglets et demande l'autorisation. */
function setup() {
  ensureSetup_();
}

/**
 * À lancer depuis l'éditeur pour remplacer la liste des catégories
 * par celle de DEFAULT_CATEGORIES. Les frais déjà saisis ne sont pas modifiés.
 */
function reinitialiserCategories() {
  ensureSetup_();
  withLock_(function () {
    const sh = sheet_(SHEETS.cat);
    const last = sh.getLastRow();
    if (last >= 2) sh.getRange(2, 1, last - 1, 2).clearContent();
    const rows = DEFAULT_CATEGORIES.map(function (c) { return [Utilities.getUuid(), c]; });
    sh.getRange(2, 1, rows.length, 2).setValues(rows);
  });
}

/* ================= Lecture ================= */

function getAll() {
  ensureSetup_();
  const ss = ss_();
  const mois = readRows_(SHEETS.mois).filter(r => r[0] !== '').map(r => ({
    mois: monthKey_(r[0]),
    retrocession: num_(r[1]),
    joursFactures: num_(r[2]),
    joursTravailles: num_(r[3]),
    kmJour: r[9] === '' ? '' : num_(r[9])
  }));
  const ca = readRows_(SHEETS.ca).filter(r => r[0] !== '').map(r => ({
    id: String(r[0]), mois: monthKey_(r[1]), libelle: String(r[2]), montant: num_(r[3])
  }));
  const frais = readRows_(SHEETS.frais).filter(r => r[0] !== '').map(r => ({
    id: String(r[0]), mois: monthKey_(r[1]), libelle: String(r[2]), montant: num_(r[3]), categorie: String(r[4])
  }));
  const categories = readRows_(SHEETS.cat).filter(r => r[0] !== '' && r[1] !== '').map(r => ({
    id: String(r[0]), libelle: String(r[1])
  }));
  return { settings: getSettings_(), url: ss.getUrl(), mois: mois, ca: ca, frais: frais, categories: categories,
    activites: readActivites_(), bornes: bornes_(),
    libellesCA: readRows_(SHEETS.libca).filter(function (r) { return r[0] !== '' && r[1] !== ''; })
      .map(function (r) { return { id: String(r[0]), libelle: String(r[1]) }; }) };
}

/* ================= CA et Frais ================= */

/** kind = 'ca' ou 'frais'. Sans id : ajout. Avec id : modification. */
function saveItem(kind, item) {
  return withLock_(function () {
    const def = itemSheet_(kind);
    const sh = sheet_(def);
    const mois = checkMonth_(item.mois);
    let libelle = safe_(item.libelle);
    if (!libelle) throw new Error('Le libellé est obligatoire.');
    libelle = upper_(libelle); // CA et frais : intitulés en majuscules
    if (kind === 'ca') ensureLibelleCA_(libelle, item.libId);
    const montant = money_(item.montant);
    const categorie = kind === 'frais' ? safe_(item.categorie, 80) : '';
    if (kind === 'frais' && !categorie) throw new Error('La catégorie est obligatoire.');
    const values = kind === 'frais'
      ? [mois, libelle, montant, categorie]
      : [mois, libelle, montant];
    if (!item.nouveau) {
      const row = findRow_(sh, item.id);
      if (!row) throw new Error('Élément introuvable (supprimé entre-temps ?).');
      sh.getRange(row, 2, 1, values.length).setValues([values]);
    } else {
      sh.appendRow([newId_(item.id)].concat(values, [new Date()]));
    }
    ensureMonthRow_(mois);
    return { ok: true };
  });
}

/** Ajoute plusieurs éléments de CA ou frais d'un coup (bouton « Dupliquer le mois précédent »). */
function addMany(kind, list) {
  return withLock_(function () {
    if (!Array.isArray(list) || !list.length) return { ok: true };
    const sh = sheet_(itemSheet_(kind));
    const now = new Date();
    const months = {};
    const rows = list.slice(0, 500).map(function (f) {
      const mois = checkMonth_(f.mois);
      months[mois] = true;
      let libelle = safe_(f.libelle);
      if (!libelle) throw new Error('Libellé manquant.');
      libelle = upper_(libelle);
      if (kind === 'ca') ensureLibelleCA_(libelle);
      return kind === 'frais'
        ? [newId_(f.id), mois, libelle, money_(f.montant), safe_(f.categorie, 80), now]
        : [newId_(f.id), mois, libelle, money_(f.montant), now];
    });
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
    Object.keys(months).forEach(ensureMonthRow_);
    return { ok: true };
  });
}

function deleteItem(kind, id) {
  return withLock_(function () {
    const sh = sheet_(itemSheet_(kind));
    const row = findRow_(sh, id);
    if (row) sh.deleteRow(row);
    return { ok: true };
  });
}

/* ================= Saisie du mois ================= */

function saveMonth(m) {
  return withLock_(function () {
    const mois = checkMonth_(m.mois);
    const row = ensureMonthRow_(mois);
    const sh = sheet_(SHEETS.mois);
    sh.getRange(row, 2, 1, 3).setValues([[
      money_(m.retrocession || 0), count_(m.joursFactures), count_(m.joursTravailles)
    ]]);
    sh.getRange(row, 10).setValue(count_(m.kmJour));
    return { ok: true };
  });
}

/* ================= Intitulés de CA ================= */

function saveLibelleCA(l) {
  return withLock_(function () {
    const sh = sheet_(SHEETS.libca);
    const libelle = upper_(safe_(l.libelle, 120));
    if (!libelle) throw new Error("L'intitulé est obligatoire.");
    const other = findLibelleCA_(libelle);
    if (other && (l.nouveau || other.id !== String(l.id))) throw new Error('Cet intitulé existe déjà.');
    if (l.nouveau) {
      sh.appendRow([newId_(l.id), libelle]);
    } else {
      const r = findRow_(sh, l.id);
      if (!r) throw new Error('Intitulé introuvable.');
      const old = String(sh.getRange(r, 2).getValue());
      sh.getRange(r, 2).setValue(libelle);
      // Renomme aussi le CA déjà saisi avec cet intitulé
      const cs = sheet_(SHEETS.ca), last = cs.getLastRow();
      if (last >= 2 && old !== libelle) {
        const rg = cs.getRange(2, 3, last - 1, 1);
        rg.setValues(rg.getValues().map(function (x) { return [upper_(x[0]) === upper_(old) ? libelle : x[0]]; }));
      }
    }
    return { ok: true };
  });
}

function deleteLibelleCA(id) {
  return withLock_(function () {
    const sh = sheet_(SHEETS.libca);
    const r = findRow_(sh, id);
    if (r) sh.deleteRow(r);
    return { ok: true };
  });
}

function findLibelleCA_(libelle) {
  const k = upper_(libelle);
  const rows = readRows_(SHEETS.libca);
  for (let i = 0; i < rows.length; i++) if (rows[i][0] !== '' && upper_(rows[i][1]) === k) return { id: String(rows[i][0]) };
  return null;
}

/** Ajoute l'intitulé au catalogue s'il n'y est pas encore. */
function ensureLibelleCA_(libelle, id) {
  if (!findLibelleCA_(libelle)) sheet_(SHEETS.libca).appendRow([newId_(id), libelle]);
}

function upper_(v) { return String(v == null ? '' : v).trim().toLocaleUpperCase('fr-FR'); }

/* ================= Activités ================= */

/** a = { id, intitule, debut: 'AAAA-MM', fin: 'AAAA-MM' ou '' (en cours), nouveau } */
function saveActivite(a) {
  return withLock_(function () {
    const sh = sheet_(SHEETS.act);
    const intitule = safe_(a.intitule, 120);
    if (!intitule) throw new Error("L'intitulé est obligatoire.");
    const max = bornes_().max;
    const debut = monthFormat_(a.debut);
    const fin = a.fin ? monthFormat_(a.fin) : '';
    if (debut > max) throw new Error("Le début ne peut pas dépasser décembre " + max.slice(0, 4) + '.');
    if (fin && fin > max) throw new Error("La fin ne peut pas dépasser décembre " + max.slice(0, 4) + '.');
    if (fin && fin < debut) throw new Error('Le mois de fin doit être après le mois de début.');
    const end = fin || max;
    readActivites_().forEach(function (o) {
      if (!a.nouveau && o.id === String(a.id)) return;
      const oEnd = o.fin || max;
      if (debut <= oEnd && o.debut <= end) throw new Error('Ces dates chevauchent l\'activité « ' + o.intitule + ' ».');
    });
    const row = [intitule, debut, fin];
    if (a.nouveau) {
      sh.appendRow([newId_(a.id)].concat(row));
    } else {
      const r = findRow_(sh, a.id);
      if (!r) throw new Error('Activité introuvable.');
      sh.getRange(r, 2, 1, 3).setValues([row]);
    }
    _bornes = null;
    return { ok: true };
  });
}

function deleteActivite(id) {
  return withLock_(function () {
    const sh = sheet_(SHEETS.act);
    if (readActivites_().length <= 1) throw new Error('Il faut garder au moins une activité.');
    const r = findRow_(sh, id);
    if (r) sh.deleteRow(r);
    _bornes = null;
    return { ok: true };
  });
}

function readActivites_() {
  return readRows_(SHEETS.act).filter(function (r) { return r[0] !== '' && r[2] !== ''; }).map(function (r) {
    return { id: String(r[0]), intitule: String(r[1]), debut: monthKey_(r[2]), fin: r[3] === '' ? '' : monthKey_(r[3]) };
  }).sort(function (x, y) { return x.debut < y.debut ? -1 : 1; });
}

/* ================= Catégories ================= */

function saveCategory(c) {
  return withLock_(function () {
    const sh = sheet_(SHEETS.cat);
    const libelle = safe_(c.libelle, 80);
    if (!libelle) throw new Error('Le libellé est obligatoire.');
    const existing = readRows_(SHEETS.cat);
    const dup = existing.some(function (r) {
      return String(r[1]).toLowerCase() === libelle.toLowerCase() && (c.nouveau || String(r[0]) !== String(c.id || ''));
    });
    if (dup) throw new Error('Cette catégorie existe déjà.');
    if (!c.nouveau) {
      const row = findRow_(sh, c.id);
      if (!row) throw new Error('Catégorie introuvable.');
      const old = String(sh.getRange(row, 2).getValue());
      sh.getRange(row, 2).setValue(libelle);
      // Renomme aussi la catégorie dans les frais déjà saisis
      if (old && old !== libelle) {
        const fs = sheet_(SHEETS.frais);
        const last = fs.getLastRow();
        if (last >= 2) {
          const rg = fs.getRange(2, 5, last - 1, 1);
          const vals = rg.getValues().map(function (r) { return [String(r[0]) === old ? libelle : r[0]]; });
          rg.setValues(vals);
        }
      }
    } else {
      sh.appendRow([newId_(c.id), libelle]);
    }
    return { ok: true };
  });
}

function deleteCategory(id) {
  return withLock_(function () {
    const sh = sheet_(SHEETS.cat);
    const row = findRow_(sh, id);
    if (row) sh.deleteRow(row);
    return { ok: true };
  });
}

/* ================= Apparence ================= */

function saveSettings(obj) {
  return withLock_(function () {
    const st = sheet_(SHEETS.set);
    const cur = getSettings_();
    Object.keys(obj || {}).forEach(function (k) {
      if (k in DEFAULT_SETTINGS) cur[k] = String(obj[k] == null ? '' : obj[k]).slice(0, 500);
    });
    const rows = Object.keys(DEFAULT_SETTINGS).map(function (k) { return [k, safe_(cur[k], 500)]; });
    const last = st.getLastRow();
    if (last >= 2) st.getRange(2, 1, last - 1, 2).clearContent();
    st.getRange(2, 1, rows.length, 2).setNumberFormat('@').setValues(rows);
    return { ok: true };
  });
}

function getSettings_() {
  const st = sheet_(SHEETS.set);
  const out = Object.assign({}, DEFAULT_SETTINGS);
  const last = st.getLastRow();
  if (last >= 2) {
    st.getRange(2, 1, last - 1, 2).getValues().forEach(function (r) {
      if (r[0] !== '' && r[0] in DEFAULT_SETTINGS) out[String(r[0])] = String(r[1]);
    });
  }
  return out;
}

/* ================= Mise en place des onglets ================= */

function ensureSetup_() {
  const ss = ss_();

  // Ancienne version de l'app : on met l'ancien onglet "Frais" de côté
  const oldFrais = ss.getSheetByName(SHEETS.frais.name);
  if (oldFrais && String(oldFrais.getRange(1, 2).getValue()) !== 'Mois') {
    oldFrais.setName('Frais (ancienne version)');
  }

  let oldCats = null;
  const oldSet = ss.getSheetByName(SHEETS.set.name);
  if (oldSet && oldSet.getLastRow() >= 2) {
    oldSet.getRange(2, 1, oldSet.getLastRow() - 1, 2).getValues().forEach(function (r) {
      if (r[0] === 'categories' && r[1]) oldCats = String(r[1]).split(/\n|,/).map(function (s) { return s.trim(); }).filter(String);
    });
  }

  let sh = ss.getSheetByName(SHEETS.mois.name);
  if (!sh) {
    sh = createSheet_(SHEETS.mois, 0);
    sh.getRange('A2:A').setNumberFormat('@');
    sh.getRange('B2:B').setNumberFormat('#,##0.00');
    sh.getRange('E2:I').setNumberFormat('#,##0.00');
    sh.getRange(1, 5, 1, 5).setBackground('#dcfce7');
  }
  if (String(sh.getRange(1, 9).getValue()) !== SHEETS.mois.headers[8]) {
    // CA journalier désormais calculé sur les jours facturés : met à jour la formule des mois existants
    sh.getRange(1, 9).setValue(SHEETS.mois.headers[8]);
    const lastJ = sh.getLastRow();
    for (let r = 2; r <= lastJ; r++) sh.getRange(r, 9).setValue(journalierFormula_(r));
  }
  if (String(sh.getRange(1, 10).getValue()) !== 'Km jour') {
    // Ajoute les colonnes Km jour / Km total (et la formule sur les mois existants)
    sh.getRange(1, 10, 1, 2).setValues([['Km jour', 'Km total']]).setFontWeight('bold');
    sh.getRange(1, 10).setBackground('#e8eefc');
    sh.getRange(1, 11).setBackground('#dcfce7');
    const last = sh.getLastRow();
    for (let r = 2; r <= last; r++) sh.getRange(r, 11).setValue(kmFormula_(r));
  }
  sh = ss.getSheetByName(SHEETS.ca.name);
  if (!sh) {
    sh = createSheet_(SHEETS.ca, 1);
    sh.getRange('B2:B').setNumberFormat('@');
    sh.getRange('D2:D').setNumberFormat('#,##0.00');
    sh.getRange('E2:E').setNumberFormat('dd/mm/yyyy hh:mm');
  }
  sh = ss.getSheetByName(SHEETS.frais.name);
  if (!sh) {
    sh = createSheet_(SHEETS.frais, 2);
    sh.getRange('B2:B').setNumberFormat('@');
    sh.getRange('D2:D').setNumberFormat('#,##0.00');
    sh.getRange('F2:F').setNumberFormat('dd/mm/yyyy hh:mm');
  }
  sh = ss.getSheetByName(SHEETS.cat.name);
  if (!sh) {
    sh = createSheet_(SHEETS.cat, 3);
    const cats = (oldCats && oldCats.length ? oldCats : DEFAULT_CATEGORIES)
      .map(function (c) { return [Utilities.getUuid(), c]; });
    sh.getRange(2, 1, cats.length, 2).setValues(cats);
  }
  sh = ss.getSheetByName(SHEETS.libca.name);
  if (!sh) {
    sh = createSheet_(SHEETS.libca);
    sh.setColumnWidth(2, 260);
    // Reprend les intitulés du CA déjà saisi (en majuscules, sans doublon)
    const seen = {}, seed = [];
    readRows_(SHEETS.ca).forEach(function (r) {
      const l = upper_(r[2]);
      if (r[0] !== '' && l && !seen[l]) { seen[l] = true; seed.push([Utilities.getUuid(), l]); }
    });
    if (seed.length) sh.getRange(2, 1, seed.length, 2).setValues(seed);
  }
  sh = ss.getSheetByName(SHEETS.act.name);
  if (!sh) {
    sh = createSheet_(SHEETS.act);
    sh.getRange('C2:D').setNumberFormat('@');
    sh.getRange(2, 1, 1, 4).setValues([[Utilities.getUuid(), 'Activité', PREMIERE_ANNEE + '-01', '']]);
    sh.setColumnWidth(2, 240);
  }
  sh = ss.getSheetByName(SHEETS.set.name);
  if (!sh) {
    sh = createSheet_(SHEETS.set);
    const rows = Object.keys(DEFAULT_SETTINGS).map(function (k) { return [k, DEFAULT_SETTINGS[k]]; });
    sh.getRange(2, 1, rows.length, 2).setNumberFormat('@').setValues(rows);
  }
}

function createSheet_(def, index) {
  const ss = ss_();
  const sh = index == null ? ss.insertSheet(def.name) : ss.insertSheet(def.name, Math.min(index, ss.getSheets().length));
  sh.getRange(1, 1, 1, def.headers.length).setValues([def.headers]).setFontWeight('bold').setBackground('#e8eefc');
  sh.setFrozenRows(1);
  return sh;
}

/** Crée la ligne du mois dans l'onglet "Mois" (avec ses formules) si elle n'existe pas. */
/** CA journalier = CA après rétrocession ÷ Nombre de jours facturés */
function journalierFormula_(r) { return '=IF(N(C' + r + ')>0,F' + r + '/C' + r + ',"")'; }

/** Km total = Km jour × Nombre de jours travaillés */
function kmFormula_(r) { return '=IF(AND(N(J' + r + ')>0,N(D' + r + ')>0),J' + r + '*D' + r + ',"")'; }

function ensureMonthRow_(mois) {
  const sh = sheet_(SHEETS.mois);
  const last = sh.getLastRow();
  if (last >= 2) {
    const keys = sh.getRange(2, 1, last - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) if (monthKey_(keys[i][0]) === mois) return i + 2;
  }
  // Insère le mois à sa place (ordre chronologique)
  let r = last + 1;
  if (last >= 2) {
    const keys = sh.getRange(2, 1, last - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (monthKey_(keys[i][0]) > mois) { r = i + 2; sh.insertRowBefore(r); break; }
    }
  }
  sh.getRange(r, 1).setNumberFormat('@').setValue(mois);
  sh.getRange(r, 2, 1, 8).setValues([[
    0, '', '',
    '=SUMPRODUCT((CA!$B$2:$B=$A' + r + ')*CA!$D$2:$D)',
    '=E' + r + '-B' + r,
    '=SUMPRODUCT((Frais!$B$2:$B=$A' + r + ')*Frais!$D$2:$D)',
    '=F' + r + '-G' + r,
    journalierFormula_(r)
  ]]);
  sh.getRange(r, 11).setValue(kmFormula_(r));
  sh.getRange(r, 2).setNumberFormat('#,##0.00');
  sh.getRange(r, 5, 1, 5).setNumberFormat('#,##0.00');
  return r;
}

/* ================= Outils ================= */

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function sheet_(def) {
  const sh = ss_().getSheetByName(def.name);
  if (!sh) { ensureSetup_(); return ss_().getSheetByName(def.name); }
  return sh;
}

function itemSheet_(kind) {
  if (kind === 'ca') return SHEETS.ca;
  if (kind === 'frais') return SHEETS.frais;
  throw new Error('Type inconnu.');
}

function readRows_(def) {
  const sh = sheet_(def);
  const last = sh.getLastRow();
  return last < 2 ? [] : sh.getRange(2, 1, last - 1, def.headers.length).getValues();
}

/** Identifiant fourni par l'application (création instantanée), sinon généré ici. */
function newId_(id) {
  return /^[A-Za-z0-9-]{8,64}$/.test(String(id || '')) ? String(id) : Utilities.getUuid();
}

function findRow_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}

function monthKey_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM');
  return String(v).trim();
}

/** Premier mois de saisie : début de la première activité (2023-01 par défaut).
 *  Dernier : décembre de l'année en cours (pas d'année N+1). */
const PREMIERE_ANNEE = 2023;
let _bornes = null;
function bornes_() {
  if (_bornes) return _bornes;
  const y = Number(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy'));
  const acts = readActivites_();
  _bornes = { min: acts.length ? acts[0].debut : PREMIERE_ANNEE + '-01', max: y + '-12' };
  return _bornes;
}

function monthFormat_(m) {
  m = String(m || '');
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(m)) throw new Error('Mois invalide.');
  return m;
}

function checkMonth_(m) {
  m = monthFormat_(m);
  const b = bornes_();
  if (m < b.min) throw new Error('Les saisies commencent en ' + b.min.slice(5) + '/' + b.min.slice(0, 4) + ' (début de la première activité).');
  if (m > b.max) throw new Error("Impossible d'aller au-delà de décembre " + b.max.slice(0, 4) + '.');
  return m;
}

function num_(v) {
  const n = typeof v === 'number' ? v : parseFloat(String(v).replace(/\s/g, '').replace(',', '.'));
  return isFinite(n) ? n : 0;
}

function money_(v) {
  const n = parseFloat(String(v).replace(/\s/g, '').replace(',', '.'));
  if (!isFinite(n)) throw new Error('Montant invalide.');
  return Math.round(n * 100) / 100;
}

function count_(v) {
  if (v === '' || v == null) return '';
  const n = parseFloat(String(v).replace(',', '.'));
  if (!isFinite(n) || n < 0) throw new Error('Nombre de jours invalide.');
  return n;
}

/** Empêche qu'un texte saisi soit interprété comme une formule. */
function safe_(v, max) {
  let s = String(v == null ? '' : v).trim().slice(0, max || 200);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { return fn(); } finally { lock.releaseLock(); }
}

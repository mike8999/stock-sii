/**
 * Stock SII — passerelle entre la base Notion BDD_SII_COMPOSANTS
 * et le Google Sheets « commandes ».
 *
 * Propriété du script à créer (Paramètres du projet → Propriétés du script) :
 *   NOTION_TOKEN = secret de l'intégration Notion (ntn_…)
 *   PIN          = code commun de l'équipe (facultatif : sans lui, pas de contrôle)
 *   PIN_PORTAIL  = code professeur du portail mike8999.github.io/portail (réglages partagés)
 * Puis exécuter une fois installer() et déployer en application web
 * (Exécuter en tant que : moi — Accès : tout le monde).
 */

const SHEET_ID = '1LEkR3IGGeAGDbsfJJzH7mLh6CeV4eLdPC8665jKg4DM';
const NOTION_DB = '396325f758c08094a754d36333e86f90';
const NOTION_VERSION = '2022-06-28';
const PREMIERE_LIGNE = 6; // première ligne de commande dans chaque onglet

// Colonnes du Sheets (1 = A)
const C = {
  fournisseur: 1, lien: 2, ref: 3, qte: 4, unite: 5, designation: 6,
  aPasser: 7, passee: 8, recue: 9, pu: 10, demandeur: 13, motif: 14,
  notionId: 18, stockAjoute: 19 // R et S : remplies par l'appli
};

/* ---------------- Application web ---------------- */

function doGet(e) {
  const action = (e.parameter.action || 'init');
  try {
    if (action === 'portail') return json_({ ok: true, reglages: lirePortail_() }); // lecture publique
    verifierPin_(e.parameter.pin);
    if (action === 'init') return json_({ ok: true, ...init_() });
    if (action === 'stock') return json_({ ok: true, stock: lireStock_() });
    if (action === 'commandes') return json_({ ok: true, ...lireCommandes_() });
    return json_({ ok: false, erreur: 'Action inconnue' });
  } catch (err) {
    return json_({ ok: false, erreur: String(err.message || err) });
  }
}

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'portail') { ecrirePortail_(d.pin, d.reglages); return json_({ ok: true }); }
    verifierPin_(d.pin);
    if (d.action === 'commander') return json_({ ok: true, ...commander_(d) });
    return json_({ ok: false, erreur: 'Action inconnue' });
  } catch (err) {
    return json_({ ok: false, erreur: String(err.message || err) });
  }
}

function verifierPin_(pin) {
  const attendu = PropertiesService.getScriptProperties().getProperty('PIN');
  if (attendu && String(pin || '').trim() !== String(attendu).trim()) throw new Error('PIN incorrect');
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function init_() {
  const feuille = ongletCourant_();
  const modele = feuille.getRange(PREMIERE_LIGNE, 1, 1, C.demandeur);
  return {
    onglet: feuille.getName(),
    demandeurs: optionsValidation_(feuille.getRange(PREMIERE_LIGNE, C.demandeur))
      .filter(v => v.toLowerCase() !== 'choisir'),
    fournisseurs: unique_(optionsValidation_(feuille.getRange(PREMIERE_LIGNE, C.fournisseur))
      .filter(v => v.toLowerCase() !== 'choisir')),
    unites: optionsValidation_(feuille.getRange(PREMIERE_LIGNE, C.unite))
      .filter(v => v.toLowerCase() !== 'choisir'),
    stock: lireStock_(),
    ...lireCommandes_()
  };
}

/* ---------------- Google Sheets ---------------- */

function classeur_() { return SpreadsheetApp.openById(SHEET_ID); }

/** L'onglet le plus récent = celui placé en première position. */
function ongletCourant_() { return classeur_().getSheets()[0]; }

function optionsValidation_(cellule) {
  const v = cellule.getDataValidation();
  if (!v || v.getCriteriaType() !== SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) return [];
  return v.getCriteriaValues()[0].map(String);
}

function unique_(liste) {
  const vus = {};
  return liste.filter(x => { const k = norm_(x); if (vus[k]) return false; vus[k] = 1; return true; });
}

function norm_(s) {
  return String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/[^a-z0-9]/g, '');
}

/** Rapproche le fournisseur Notion d'une entrée de la liste du Sheets. */
function fournisseurSheet_(nom, liste) {
  const n = norm_(nom);
  if (!n) return '';
  const trouve = liste.find(x => norm_(x) === n) ||
    liste.find(x => n.indexOf(norm_(x)) === 0 || norm_(x).indexOf(n) === 0) ||
    liste.find(x => n.indexOf(norm_(x)) >= 0 || norm_(x).indexOf(n) >= 0);
  return trouve || nom;
}

/** Lignes de commande de l'onglet courant + quantités en cours par composant (tous onglets). */
function lireCommandes_() {
  const ss = classeur_();
  const feuilles = ss.getSheets();
  const courant = feuilles[0];
  const enCours = {}; // notionId -> quantité commandée non reçue

  feuilles.forEach((f, i) => {
    const der = f.getLastRow();
    if (der < PREMIERE_LIGNE || f.getMaxColumns() < C.notionId) return;
    const val = f.getRange(PREMIERE_LIGNE, 1, der - PREMIERE_LIGNE + 1, C.notionId).getValues();
    val.forEach(r => {
      const id = String(r[C.notionId - 1] || '');
      if (id && r[C.recue - 1] !== true) enCours[id] = (enCours[id] || 0) + (Number(r[C.qte - 1]) || 0);
    });
  });

  const der = courant.getLastRow();
  const lignes = [];
  if (der >= PREMIERE_LIGNE) {
    const nb = der - PREMIERE_LIGNE + 1;
    const largeur = Math.min(courant.getMaxColumns(), C.notionId);
    const val = courant.getRange(PREMIERE_LIGNE, 1, nb, largeur).getValues();
    val.forEach((r, i) => {
      const des = String(r[C.designation - 1] || '').trim();
      if (!des) return;
      const qte = Number(r[C.qte - 1]) || 0;
      const pu = Number(r[C.pu - 1]) || 0;
      lignes.push({
        ligne: PREMIERE_LIGNE + i,
        fournisseur: String(r[C.fournisseur - 1] || ''),
        ref: String(r[C.ref - 1] || ''),
        designation: des,
        qte: qte, unite: String(r[C.unite - 1] || ''),
        pu: pu, totalHT: Math.round(qte * pu * 100) / 100,
        demandeur: String(r[C.demandeur - 1] || ''),
        motif: String(r[C.motif - 1] || ''),
        statut: r[C.recue - 1] === true ? 'recue' : r[C.passee - 1] === true ? 'passee'
          : r[C.aPasser - 1] === true ? 'a_passer' : 'preparation',
        notionId: largeur >= C.notionId ? String(r[C.notionId - 1] || '') : ''
      });
    });
  }
  return { onglet: courant.getName(), lignes: lignes, enCours: enCours };
}

/** Ajoute une ligne de commande sur la première ligne libre de l'onglet courant. */
function commander_(d) {
  const qte = Number(d.qte);
  if (!d.designation || !(qte > 0)) throw new Error('Désignation et quantité obligatoires');
  if (!d.demandeur) throw new Error('Choisis ton nom');

  const verrou = LockService.getScriptLock();
  verrou.waitLock(20000);
  try {
    const f = ongletCourant_();
    if (f.getMaxColumns() < C.stockAjoute) f.insertColumnsAfter(f.getMaxColumns(), C.stockAjoute - f.getMaxColumns());

    // première ligne où Fournisseur et Désignation sont vides
    const der = Math.max(f.getLastRow(), PREMIERE_LIGNE);
    const val = f.getRange(PREMIERE_LIGNE, 1, der - PREMIERE_LIGNE + 1, C.designation).getValues();
    let ligne = 0;
    for (let i = 0; i < val.length; i++) {
      if (!String(val[i][C.fournisseur - 1]).trim() && !String(val[i][C.designation - 1]).trim()) {
        ligne = PREMIERE_LIGNE + i; break;
      }
    }
    if (!ligne) { // plus de ligne libre : on recopie la dernière (formats, cases, formules)
      f.insertRowAfter(der);
      ligne = der + 1;
      f.getRange(der, 1, 1, f.getMaxColumns()).copyTo(f.getRange(ligne, 1, 1, f.getMaxColumns()));
      f.getRange(ligne, 1, 1, C.designation).clearContent();
      [C.aPasser, C.passee, C.recue].forEach(c => f.getRange(ligne, c).setValue(false));
      [C.pu, C.demandeur, C.motif, C.notionId, C.stockAjoute].forEach(c => f.getRange(ligne, c).clearContent());
    }

    const listeF = optionsValidation_(f.getRange(PREMIERE_LIGNE, C.fournisseur));
    f.getRange(ligne, C.fournisseur).setValue(fournisseurSheet_(d.fournisseur, listeF));
    if (d.lien) { // lien cliquable sans formule (évite #ERROR! en paramètres régionaux français)
      f.getRange(ligne, C.lien).setRichTextValue(SpreadsheetApp.newRichTextValue()
        .setText('lien').setLinkUrl(String(d.lien)).build());
    }
    f.getRange(ligne, C.ref).setValue(d.ref || '');
    f.getRange(ligne, C.qte).setValue(qte);
    f.getRange(ligne, C.unite).setValue(d.unite || 'unité');
    f.getRange(ligne, C.designation).setValue(d.designation);
    f.getRange(ligne, C.aPasser).setValue(d.aPasser === true);
    if (d.pu !== '' && d.pu != null && !isNaN(Number(d.pu))) f.getRange(ligne, C.pu).setValue(Number(d.pu));
    f.getRange(ligne, C.demandeur).setValue(d.demandeur);
    f.getRange(ligne, C.motif).setValue(d.motif || '');
    f.getRange(ligne, C.notionId).setValue(d.notionId || '');
    SpreadsheetApp.flush();
    return { onglet: f.getName(), ligne: ligne };
  } finally {
    verrou.releaseLock();
  }
}

/* ---------------- Réception : case « Reçue » → stock Notion ---------------- */

/** Déclencheur installable « à la modification » du classeur (créé par installer()). */
function surModification(e) {
  const r = e.range;
  const f = r.getSheet();
  if (r.getLastColumn() < C.recue || r.getColumn() > C.recue) return;
  if (r.getLastRow() < PREMIERE_LIGNE) return;
  if (f.getMaxColumns() < C.stockAjoute) return;

  const debut = Math.max(r.getRow(), PREMIERE_LIGNE);
  const nb = r.getLastRow() - debut + 1;
  const val = f.getRange(debut, 1, nb, C.stockAjoute).getValues();

  val.forEach((l, i) => {
    const id = String(l[C.notionId - 1] || '').trim();
    if (!id) return;
    const qte = Number(l[C.qte - 1]) || 0;
    const recue = l[C.recue - 1] === true;
    const deja = String(l[C.stockAjoute - 1] || '');
    const cellule = f.getRange(debut + i, C.stockAjoute);
    try {
      if (recue && !deja && qte > 0) {
        const nouveau = ajusterStock_(id, qte);
        cellule.setValue('+' + qte + ' le ' + Utilities.formatDate(new Date(), 'Europe/Paris', 'dd/MM/yyyy') + ' (stock ' + nouveau + ')');
      } else if (!recue && deja) {
        const n = Number((deja.match(/^\+(\d+(?:\.\d+)?)/) || [])[1]) || qte;
        ajusterStock_(id, -n);
        cellule.clearContent();
      }
    } catch (err) {
      cellule.setValue('Erreur Notion : ' + err.message);
    }
  });
}

/* ---------------- Notion ---------------- */

function notion_(chemin, methode, corps) {
  const jeton = PropertiesService.getScriptProperties().getProperty('NOTION_TOKEN');
  if (!jeton) throw new Error('NOTION_TOKEN manquant dans les propriétés du script');
  const rep = UrlFetchApp.fetch('https://api.notion.com/v1/' + chemin, {
    method: methode || 'get',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + jeton, 'Notion-Version': NOTION_VERSION },
    payload: corps ? JSON.stringify(corps) : undefined,
    muteHttpExceptions: true
  });
  const data = JSON.parse(rep.getContentText());
  if (rep.getResponseCode() >= 300) throw new Error(data.message || ('HTTP ' + rep.getResponseCode()));
  return data;
}

function texte_(p) {
  if (!p) return '';
  const t = p.title || p.rich_text || [];
  return t.map(x => x.plain_text).join('');
}

function lireStock_() {
  const res = [];
  let curseur;
  do {
    const corps = { page_size: 100, sorts: [{ property: 'Désignation', direction: 'ascending' }] };
    if (curseur) corps.start_cursor = curseur;
    const d = notion_('databases/' + NOTION_DB + '/query', 'post', corps);
    d.results.forEach(pg => {
      const p = pg.properties;
      const img = (p['Aperçu images'] && p['Aperçu images'].files || [])[0];
      const stock = p['Quantité en stock'] ? p['Quantité en stock'].number : null;
      const seuil = p['Seuil mini'] ? p['Seuil mini'].number : null;
      res.push({
        id: pg.id.replace(/-/g, ''),
        designation: texte_(p['Désignation']),
        ref: texte_(p['Référence TS']),
        fournisseur: texte_(p['Fournisseur']),
        categorie: p['Catégorie'] && p['Catégorie'].select ? p['Catégorie'].select.name : '',
        prix: p['Prix HT'] ? p['Prix HT'].number : null,
        stock: stock == null ? 0 : stock,
        seuil: seuil,
        aCommander: seuil != null && (stock || 0) <= seuil,
        fiche: p['Fiche produit'] ? p['Fiche produit'].url || '' : '',
        image: img ? (img.file ? img.file.url : img.external ? img.external.url : '') : '',
        url: pg.url
      });
    });
    curseur = d.has_more ? d.next_cursor : null;
  } while (curseur);
  return res;
}

function ajusterStock_(id, delta) {
  const pg = notion_('pages/' + id);
  const actuel = (pg.properties['Quantité en stock'] && pg.properties['Quantité en stock'].number) || 0;
  const nouveau = Math.max(0, actuel + delta);
  notion_('pages/' + id, 'patch', { properties: { 'Quantité en stock': { number: nouveau } } });
  return nouveau;
}

/* ---------------- Portail : réglages partagés (rubriques, masquages, ajouts) ---------------- */

const PORTAIL_MORCEAU = 8000; // une propriété de script = 9 Ko maximum

function lirePortail_() {
  const p = PropertiesService.getScriptProperties();
  const n = Number(p.getProperty('PORTAIL_N') || 0);
  if (!n) return null;
  let txt = '';
  for (let i = 0; i < n; i++) txt += p.getProperty('PORTAIL_' + i) || '';
  try { return JSON.parse(txt); } catch (e) { return null; }
}

function ecrirePortail_(pin, reglages) {
  const p = PropertiesService.getScriptProperties();
  const attendu = p.getProperty('PIN_PORTAIL');
  if (!attendu) throw new Error('PIN_PORTAIL non configuré dans le script');
  if (String(pin || '').trim() !== String(attendu).trim()) throw new Error('Code professeur incorrect');
  if (!reglages || typeof reglages !== 'object') throw new Error('Réglages manquants');
  const txt = JSON.stringify(reglages);
  if (txt.length > 400000) throw new Error('Réglages trop volumineux');
  const verrou = LockService.getScriptLock();
  verrou.waitLock(20000);
  try {
    const ancien = Number(p.getProperty('PORTAIL_N') || 0);
    const morceaux = {};
    let n = 0;
    for (let i = 0; i < txt.length; i += PORTAIL_MORCEAU) morceaux['PORTAIL_' + (n++)] = txt.slice(i, i + PORTAIL_MORCEAU);
    morceaux.PORTAIL_N = String(n);
    p.setProperties(morceaux);
    for (let i = n; i < ancien; i++) p.deleteProperty('PORTAIL_' + i);
  } finally {
    verrou.releaseLock();
  }
}

/* ---------------- Installation ---------------- */

/** À exécuter une fois : vérifie Notion et crée le déclencheur de réception. */
function installer() {
  const stock = lireStock_();
  Logger.log('Notion OK : ' + stock.length + ' composants lus.');
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'surModification')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('surModification').forSpreadsheet(SHEET_ID).onEdit().create();
  Logger.log('Déclencheur « Reçue → stock Notion » installé. Onglet courant : ' + ongletCourant_().getName());
}

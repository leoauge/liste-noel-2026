/**
 * Listes de Noël — lit et écrit les réservations dans le Google Sheet.
 *
 * Un onglet par enfant : « Nino » et « Ariane ».
 * Dans chaque onglet, en-têtes en ligne 4, cadeaux à partir de la ligne 5 :
 *   A Cadeau | B Photo (adresse d'une image) | C Lien | D Réservé par | E (code secret, rempli par le script)
 *
 * Première fois : lance la fonction separerEnDeuxOnglets (menu en haut ▸ Exécuter) pour
 * répartir l'ancien onglet « Listes de Noël » dans les deux onglets.
 *
 * Déploiement : Déployer → Gérer les déploiements → crayon → Version : Nouvelle version → Déployer
 * (l'adresse /exec reste la même).
 */
const KIDS = [{ id: 'nino', tab: 'Nino' }, { id: 'ariane', tab: 'Ariane' }];
const OLD_TAB = 'Listes de Noël';
const FIRST_ROW = 5;
const NCOL = 5;

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function kidByTab_(tab) {
  return KIDS.find(k => k.tab === tab);
}

/* ---------- Mise en place (à lancer une fois) ---------- */

function separerEnDeuxOnglets() {
  const ss = SpreadsheetApp.getActive();
  const old = ss.getSheetByName(OLD_TAB);
  const rows = {};
  KIDS.forEach(k => rows[k.id] = []);
  if (old && old.getLastRow() >= FIRST_ROW) {
    const n = old.getLastRow() - FIRST_ROW + 1;
    const vals = old.getRange(FIRST_ROW, 1, n, 6).getValues();
    const links = old.getRange(FIRST_ROW, 4, n, 1).getRichTextValues();
    vals.forEach((r, i) => {
      const kid = norm_(r[0]);
      if (!rows[kid] || !String(r[1]).trim()) return;
      const link = (links[i][0] && links[i][0].getLinkUrl()) || (/^https?:/.test(String(r[3])) ? String(r[3]) : '');
      rows[kid].push([r[1], /^https?:/.test(String(r[2])) ? r[2] : '', link, r[4], r[5]]);
    });
  }
  KIDS.forEach((k, i) => {
    let sh = ss.getSheetByName(k.tab);
    if (!sh) sh = ss.insertSheet(k.tab, i);
    else if (sh.getLastRow() >= FIRST_ROW) {
      throw new Error('L\'onglet « ' + k.tab + ' » contient déjà des cadeaux : rien n\'a été modifié.');
    }
    styleTab_(sh, k.tab);
    if (rows[k.id].length) sh.getRange(FIRST_ROW, 1, rows[k.id].length, NCOL).setValues(rows[k.id]);
  });
  if (old) { old.setName(OLD_TAB + ' (ancienne version)'); old.hideSheet(); }
  ss.setActiveSheet(ss.getSheetByName(KIDS[0].tab));
  SpreadsheetApp.flush();
}

function styleTab_(sh, tab) {
  const green = '#0f3b2e', red = '#d8322c';
  sh.getRange(1, 1, 1, NCOL).merge().setValue('🎄 Liste de Noël de ' + tab)
    .setFontSize(18).setFontWeight('bold').setFontColor('#ffffff').setBackground(green).setVerticalAlignment('middle');
  sh.getRange(2, 1, 1, NCOL).merge()
    .setValue('Une ligne par cadeau. Photo : colle l\'adresse d\'une image (clic droit sur la photo du produit ▸ « Copier l\'adresse de l\'image »). Ne touche pas à la colonne « code ».')
    .setFontStyle('italic').setWrap(true).setVerticalAlignment('middle');
  sh.setRowHeight(1, 40); sh.setRowHeight(2, 40);
  sh.getRange(4, 1, 1, NCOL).setValues([['Cadeau', 'Photo (adresse de l\'image)', 'Lien', 'Réservé par', 'code']])
    .setFontWeight('bold').setFontColor('#ffffff').setBackground(red).setHorizontalAlignment('center');
  [280, 260, 220, 160, 80].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.getRange(FIRST_ROW, 1, 200, NCOL).setVerticalAlignment('middle').setWrap(true);
  sh.getRange(FIRST_ROW, 5, 200, 1).setFontColor('#bbbbbb').setFontSize(8);
  sh.setFrozenRows(4);
  const rule = SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=LEN($D' + FIRST_ROW + ')>0').setBackground('#d9ead3')
    .setRanges([sh.getRange(FIRST_ROW, 1, 200, NCOL)]).build();
  sh.setConditionalFormatRules([rule]);
}

function norm_(s) {
  return String(s).trim().toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
}

/* ---------- Lecture ---------- */

function readGifts_() {
  const ss = SpreadsheetApp.getActive();
  const out = [];
  KIDS.forEach(k => {
    const sh = ss.getSheetByName(k.tab);
    if (!sh || sh.getLastRow() < FIRST_ROW) return;
    const n = sh.getLastRow() - FIRST_ROW + 1;
    const vals = sh.getRange(FIRST_ROW, 1, n, 4).getValues();
    const links = sh.getRange(FIRST_ROW, 3, n, 1).getRichTextValues();
    vals.forEach((r, i) => {
      const title = String(r[0]).trim();
      if (!title) return;
      let link = (links[i][0] && links[i][0].getLinkUrl()) || String(r[2]).trim();
      if (!/^https?:\/\//.test(link)) link = '';
      let photo = String(r[1]).trim();
      if (!/^https?:\/\//.test(photo)) photo = '';
      out.push({ kid: k.id, tab: k.tab, row: FIRST_ROW + i, title, photo, link, by: String(r[3]).trim() });
    });
  });
  return out;
}

function doGet() {
  return json_({ ok: true, gifts: readGifts_() });
}

/* ---------- Réserver / annuler ---------- */

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad_request' }); }
  const kid = kidByTab_(req.tab);
  if (!kid) return json_({ ok: false, error: 'not_found' });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(kid.tab);
    const row = Number(req.row);
    if (!sh || !(row >= FIRST_ROW) || row > sh.getLastRow()) return json_({ ok: false, error: 'not_found', gifts: readGifts_() });
    const v = sh.getRange(row, 1, 1, NCOL).getValues()[0];
    if (String(v[0]).trim() !== String(req.title || '').trim()) return json_({ ok: false, error: 'changed', gifts: readGifts_() });

    if (req.action === 'reserve') {
      const name = String(req.name || '').trim().slice(0, 40);
      if (!name) return json_({ ok: false, error: 'no_name' });
      if (String(v[3]).trim()) return json_({ ok: false, error: 'taken', gifts: readGifts_() });
      const token = Utilities.getUuid();
      sh.getRange(row, 4, 1, 2).setValues([[name, token]]);
      return json_({ ok: true, token, gifts: readGifts_() });
    }
    if (req.action === 'cancel') {
      if (!req.token || String(v[4]) !== String(req.token)) return json_({ ok: false, error: 'forbidden' });
      sh.getRange(row, 4, 1, 2).clearContent();
      return json_({ ok: true, gifts: readGifts_() });
    }
    return json_({ ok: false, error: 'bad_action' });
  } finally {
    lock.releaseLock();
  }
}

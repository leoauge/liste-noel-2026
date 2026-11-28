/**
 * Listes de Noël — petit serveur qui lit et écrit les réservations dans le Google Sheet.
 *
 * Colonnes attendues dans l'onglet (en-têtes en ligne 4, cadeaux à partir de la ligne 5) :
 *   A Enfant | B Cadeau | C Photo (adresse d'une image) | D Lien | E Réservé par | F (code secret, rempli par le script)
 *
 * Adresse d'envoi des colis : onglet « Adresse », cellule A1 (jamais publiée sur GitHub,
 * elle n'est envoyée qu'à la personne qui vient de réserver).
 *
 * Déploiement : Déployer → Nouveau déploiement → Application Web
 *   Exécuter en tant que : Moi    Qui a accès : Tout le monde
 */
const SHEET_NAME = 'Listes de Noël';
const FIRST_ROW = 5;

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  return ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function readGifts_() {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < FIRST_ROW) return [];
  const values = sh.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, 5).getValues();
  const links = sh.getRange(FIRST_ROW, 4, last - FIRST_ROW + 1, 1).getRichTextValues();
  const out = [];
  values.forEach((r, i) => {
    const kid = String(r[0]).trim(), title = String(r[1]).trim();
    if (!kid || !title) return;
    let link = String(r[3]).trim();
    const rich = links[i][0] && links[i][0].getLinkUrl();
    if (rich) link = rich;
    if (link && !/^https?:\/\//.test(link)) link = '';
    let photo = String(r[2]).trim();
    if (!/^https?:\/\//.test(photo)) photo = '';
    out.push({ row: FIRST_ROW + i, kid, title, photo, link, by: String(r[4]).trim() });
  });
  return out;
}

function address_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Adresse');
  return sh ? String(sh.getRange('A1').getDisplayValue()).trim() : '';
}

function doGet() {
  return json_({ ok: true, gifts: readGifts_() });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad_request' }); }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    const row = Number(req.row);
    if (!(row >= FIRST_ROW) || row > sh.getLastRow()) return json_({ ok: false, error: 'not_found' });
    const cells = sh.getRange(row, 1, 1, 6);
    const v = cells.getValues()[0];
    if (String(v[1]).trim() !== String(req.title || '').trim()) return json_({ ok: false, error: 'changed', gifts: readGifts_() });

    if (req.action === 'reserve') {
      const name = String(req.name || '').trim().slice(0, 40);
      if (!name) return json_({ ok: false, error: 'no_name' });
      if (String(v[4]).trim()) return json_({ ok: false, error: 'taken', gifts: readGifts_() });
      const token = Utilities.getUuid();
      sh.getRange(row, 5, 1, 2).setValues([[name, token]]);
      return json_({ ok: true, token, address: address_(), gifts: readGifts_() });
    }
    if (req.action === 'cancel') {
      if (!req.token || String(v[5]) !== String(req.token)) return json_({ ok: false, error: 'forbidden' });
      sh.getRange(row, 5, 1, 2).clearContent();
      return json_({ ok: true, gifts: readGifts_() });
    }
    return json_({ ok: false, error: 'bad_action' });
  } finally {
    lock.releaseLock();
  }
}

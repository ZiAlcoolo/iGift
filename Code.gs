/* Backend central. Déployer > Nouveau déploiement > Application Web
   Exécuter en tant que : moi / Accès : tout le monde. Copier l'URL /exec dans index.html (const API). */
const TABLES = {
  Personnes: ['id','nom','notes','champs','updatedAt','deleted','anniv'],
  Idees: ['id','titre','personneId','notes','statut','champs','updatedAt','deleted','occasion','medias'],
  Remboursements: ['id','personneId','montant','sens','motif','date','paye','updatedAt','deleted'],
  Occasions: ['id','nom','date','personneId','budget','annuel','updatedAt','deleted','personnes']
};
const out_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);


const AIDE = [
  'GUIDE : comment fonctionnent ce Sheet et l\u2019application Cadeaux',
  '',
  'PRINCIPE',
  'L\u2019application garde une copie de vos donn\u00e9es sur chaque appareil (elle marche hors ligne) et la synchronise avec ce Sheet d\u00e8s qu\u2019elle a du r\u00e9seau. Ce Sheet est la sauvegarde commune \u00e0 tous vos appareils.',
  '',
  'LES ONGLETS',
  'Personnes : une ligne par destinataire (id, nom, notes, champs, updatedAt, deleted).',
  'Idees : une ligne par id\u00e9e (id, titre, personneId, notes, statut, champs, updatedAt, deleted). personneId renvoie \u00e0 l\u2019id d\u2019une personne. statut : 0 = Id\u00e9e, 1 = Achet\u00e9, 2 = Offert (archiv\u00e9).',
  'Remboursements : une ligne par remboursement. sens : dm = on me doit, jd = je dois. montant = somme totale, paye = d\u00e9j\u00e0 rembours\u00e9 (reste = montant - paye). date au format AAAAMMJJ. Un remboursement est sold\u00e9 quand paye = montant.',
  'Colonnes ajout\u00e9es : anniv (Personnes, AAAAMMJJ), occasion (Idees, id de l\u2019occasion), medias (Idees, liste JSON des photos : liens ou drive:ID), personnes (Occasions, liste d\u2019id au format JSON).',
  'Occasions : une ligne par occasion (nom, date AAAAMMJJ, personneId, budget, annuel : 1 = se r\u00e9p\u00e8te chaque ann\u00e9e).',
  'Config : contient le jeton secret (B1). Ne le partagez pas : sans lui, personne ne peut lire ni \u00e9crire dans ce Sheet via l\u2019application.',
  'Aide : cette page.',
  '',
  'LES CHAMPS PERSONNALIS\u00c9S',
  'La colonne champs contient les champs ajout\u00e9s avec \u00ab + champ \u00bb, au format JSON, par exemple [{"k":"prix","v":"25"}]. Chaque champ n\u2019existe que sur la fiche o\u00f9 il a \u00e9t\u00e9 ajout\u00e9.',
  '',
  'IDENTIFIANTS ET SUPPRESSIONS',
  'Ne modifiez pas les colonnes id. Une suppression met deleted \u00e0 1 : la ligne reste dans le Sheet pour que tous vos appareils la voient dispara\u00eetre.',
  '',
  'MODIFIER \u00c0 LA MAIN',
  'C\u2019est possible, mais l\u2019application ne r\u00e9cup\u00e8re que les lignes dont updatedAt est plus r\u00e9cent que sa derni\u00e8re synchronisation (heure en millisecondes). Apr\u00e8s une modification manuelle, mettez \u00e0 jour updatedAt avec une valeur plus grande, sinon l\u2019application ne la verra pas.',
  '',
  'CONFLITS',
  'Si la m\u00eame ligne est modifi\u00e9e sur deux appareils, la modification la plus r\u00e9cente gagne.',
  '',
  'CONFIDENTIALIT\u00c9',
  'Ce Sheet est partag\u00e9 en \u00e9dition avec le compte qui h\u00e9berge le service Apps Script : ce compte peut donc techniquement lire ces donn\u00e9es.',
  '',
  'Version du guide : 5'
];
function aide_(ss) {
  const s = ss.getSheetByName('Aide') || ss.insertSheet('Aide');
  s.clear().setColumnWidth(1, 720);
  s.getRange(1, 1, AIDE.length, 1).setValues(AIDE.map(l => [l])).setWrap(true).setVerticalAlignment('top');
  AIDE.forEach((l, i) => { if (l && l === l.toUpperCase() || i === 0) s.getRange(i + 1, 1).setFontWeight('bold'); });
}

function doPost(e) {
  try {
    const r = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.openByUrl(r.sheet);
    const c = ss.getSheetByName('Config') || ss.insertSheet('Config');
    let token = c.getRange('B1').getValue();
    if (r.action === 'init' && !token) {            // première connexion : crée onglets + jeton
      token = Utilities.getUuid();
      c.getRange('A1:B1').setValues([['token', token]]);
      Object.keys(TABLES).forEach(n => {
        const s = ss.getSheetByName(n) || ss.insertSheet(n);
        if (!s.getLastRow()) s.appendRow(TABLES[n]);
      });
    } else if (!token || r.token !== token) return out_({ error: 'auth' });
    Object.keys(TABLES).forEach(n => {              // cr\u00e9e les onglets manquants et ajoute les colonnes nouvelles
      const cols = TABLES[n]; let s = ss.getSheetByName(n);
      if (!s) { ss.insertSheet(n).appendRow(cols); return; }
      if (s.getRange(1, 1, 1, cols.length).getValues()[0].join() !== cols.join()) s.getRange(1, 1, 1, cols.length).setValues([cols]);
    });
    const a = ss.getSheetByName('Aide');            // guide recr\u00e9\u00e9 s'il manque ou s'il est p\u00e9rim\u00e9
    if (!a || a.getRange(a.getLastRow(), 1).getValue() !== AIDE[AIDE.length - 1]) aide_(ss);
    if (r.action === 'init') return out_({ token });
    if (r.action === 'meta') return out_(meta_(r.url));
    if (r.action === 'upload') return out_(upload_(r));
    return out_(sync_(ss, r));
  } catch (err) { return out_({ error: String(err) }); }
}

function sync_(ss, r) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  const res = { rows: {} };
  try {
    Object.keys(TABLES).forEach(n => {
      const cols = TABLES[n], u = cols.indexOf('updatedAt'), s = ss.getSheetByName(n);
      const v = s.getDataRange().getValues(), idx = {};
      v.forEach((row, i) => { if (i) idx[row[0]] = i; });
      (r.changes || []).filter(x => x.t === n).forEach(x => {
        const row = cols.map(k => x.row[k] === undefined ? '' : x.row[k]);
        const i = idx[x.row.id];
        if (i === undefined) { s.appendRow(row); v.push(row); idx[x.row.id] = v.length - 1; }
        else if (row[u] >= v[i][u]) { s.getRange(i + 1, 1, 1, cols.length).setValues([row]); v[i] = row; }
      });
      res.rows[n] = v.slice(1).filter(row => row[u] > (r.since || 0))
        .map(row => Object.fromEntries(cols.map((k, j) => [k, row[j]])));
    });
  } finally { lock.releaseLock(); }
  return res;
}

// Fonction publique (sans _ final) : \u00e0 ex\u00e9cuter UNE fois dans l'\u00e9diteur Apps Script (menu Ex\u00e9cuter) pour autoriser l'acc\u00e8s r\u00e9seau, puis red\u00e9ployer une nouvelle version.
function autoriser() { UrlFetchApp.fetch('https://example.com'); DriveApp.getRootFolder(); }

// Extraction d'infos produit (titre, image, prix) depuis un lien
function meta_(url) {
  if (!/^https?:\/\//.test(url || '')) throw new Error('lien invalide');
  const resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true,
    headers: { 'User-Agent': 'Mozilla/5.0 (compatible; facebookexternalhit/1.1; +http://www.facebook.com/externalhit_uatext.php)', 'Accept-Language': 'fr-FR,fr;q=0.9' } });
  const t = resp.getContentText().slice(0, 400000);
  const m = re => { const x = t.match(re); return x ? x[1] : ''; };
  const dec = s => s.replace(/&amp;/g, '&').replace(/&#39;|&apos;/g, "'").replace(/&quot;/g, '"');
  const og = p => m(new RegExp('<meta[^>]+(?:property|name)=["\']' + p + '["\'][^>]*content=["\']([^"\']*)["\']', 'i'))
               || m(new RegExp('<meta[^>]+content=["\']([^"\']*)["\'][^>]*(?:property|name)=["\']' + p + '["\']', 'i'));
  return {
    code: resp.getResponseCode(),
    title: dec(og('og:title') || og('twitter:title') || m(/<title[^>]*>([^<]*)</i)).trim(),
    image: dec(og('og:image') || og('twitter:image')),
    price: og('product:price:amount') || og('og:price:amount') || m(/itemprop=["']price["'][^>]*content=["']([\d.,]+)/i) || m(/"price"\s*:\s*"?(\d+(?:[.,]\d+)?)/i)
  };
}

// Photos import\u00e9es depuis la PWA : dossier Drive d\u00e9di\u00e9 (cr\u00e9\u00e9 au premier envoi), lisibles par toute personne ayant le lien
function folder_() {
  const p = PropertiesService.getScriptProperties(), id = p.getProperty('MEDIA_FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const it = DriveApp.getFoldersByName('iGift m\u00e9dias');
  const f = it.hasNext() ? it.next() : DriveApp.createFolder('iGift m\u00e9dias');
  p.setProperty('MEDIA_FOLDER', f.getId());
  return f;
}
function upload_(r) {
  const file = folder_().createFile(Utilities.newBlob(Utilities.base64Decode(r.data), r.mime || 'image/jpeg', r.name || 'photo.jpg'));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { id: file.getId() };
}
const NIVEAUX = ['A1','A2','B1','B2','C1','C2'], EXAMENS = ['Goethe','telc','ÖSD','ECL'];

function doPost(e) {
  let out;
  try {
    const q = JSON.parse(e.postData.contents);
    const actions = { inscrire, resultat, demander, repondre, supprimer };
    if (!Object.prototype.hasOwnProperty.call(actions, q.name)) throw new Error('طلب ماشي معروف.');
    out = { data: actions[q.name](q.body) ?? null };
  } catch (err) { out = { error: err.message }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function feuille_(nom, titres) {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('db');
  if (!id) { id = SpreadsheetApp.create('Deutsch Lkolchy DB').getId(); props.setProperty('db', id); }
  const ss = SpreadsheetApp.openById(id);
  let f = ss.getSheetByName(nom);
  if (!f) {
    f = ss.insertSheet(nom);
    f.getRange(1, 1, f.getMaxRows(), titres.length).setNumberFormat('@');
    f.appendRow(titres);
  }
  return f;
}
const users_ = () => feuille_('users', ['code','id','nom','contact','ville','niveau','examen','date']);
const liens_ = () => feuille_('liens', ['de','vers','etat']);
const lire_ = f => f.getDataRange().getDisplayValues().slice(1).map((r, i) => ({ r, ligne: i + 2 }));
const user_ = x => ({ ligne: x.ligne, code: x.r[0], id: x.r[1], nom: x.r[2], contact: x.r[3], ville: x.r[4], niveau: x.r[5], examen: x.r[6] });
const tous_ = () => lire_(users_()).map(user_);

function moi_(code, tous) {
  const u = tous.find(x => x.code === String(code));
  if (!u) throw new Error('هاد الكود ما كاينش.');
  return u;
}
function verrou_(action) {
  const l = LockService.getScriptLock();
  l.waitLock(20000);
  try { const r = action(); SpreadsheetApp.flush(); return r; } finally { l.releaseLock(); }
}

function inscrire(b) {
  const nom = String(b.p_nom || '').trim();
  const contact = String(b.p_contact || '').trim().replace(/^\+/, '00');
  const ville = String(b.p_ville || '').trim();
  if (!nom || nom.length > 40 || /^[=+]/.test(nom)) throw new Error('السمية ماشي صحيحة.');
  if (!/^(@[a-z0-9_]{4,32}|[0-9][0-9 ().-]{8,20})$/i.test(contact)) throw new Error('دخل @username ولا نمرة صحيحة.');
  if (!ville || ville.length > 30 || /^[=+]/.test(ville) || !NIVEAUX.includes(b.p_niveau) || !EXAMENS.includes(b.p_examen)) throw new Error('المعلومات ناقصة.');
  return verrou_(() => {
    if (tous_().some(u => u.contact === contact)) throw new Error('هاد الكونطاكت مسجل من قبل. دخل بالكود ديالك.');
    const code = Utilities.getUuid();
    users_().appendRow([code, Utilities.getUuid(), nom, contact, ville, b.p_niveau, b.p_examen, new Date().toISOString()]);
    return code;
  });
}

function resultat(b) {
  const tous = tous_(), me = tous.find(x => x.code === String(b.p_code));
  if (!me) return null;
  const liens = lire_(liens_()).map(x => x.r);
  const d = { ville: me.ville, niveau: me.niveau, examen: me.examen, recus: [], amis: [], memeExamen: [], autreExamen: [], caches: 0 };
  tous.filter(u => u.id !== me.id).forEach(u => {
    const l = liens.find(r => (r[0] === me.id && r[1] === u.id) || (r[1] === me.id && r[0] === u.id));
    const p = { id: u.id, nom: u.nom, examen: u.examen, etat: '' };
    if (l && l[2] === 'oui') { p.etat = 'ami'; p.contact = u.contact; d.amis.push(p); return; }
    if (l && l[2] === 'non') return;
    if (l && l[1] === me.id) { p.etat = 'recu'; d.recus.push(p); return; }
    if (u.ville !== me.ville) return;
    if (u.niveau !== me.niveau) { d.caches++; return; }
    if (l) p.etat = 'envoye';
    (u.examen === me.examen ? d.memeExamen : d.autreExamen).push(p);
  });
  d.caches = Math.min(d.caches, 6);
  return d;
}

function demander(b) {
  verrou_(() => {
    const tous = tous_(), me = moi_(b.p_code, tous);
    const u = tous.find(x => x.id === String(b.p_id));
    if (!u || u.id === me.id || u.ville !== me.ville || u.niveau !== me.niveau) throw new Error('ما يمكنش تصيفط هاد الطلب.');
    const deja = lire_(liens_()).some(x => [x.r[0], x.r[1]].includes(me.id) && [x.r[0], x.r[1]].includes(u.id));
    if (!deja) liens_().appendRow([me.id, u.id, 'attente']);
  });
}

function repondre(b) {
  verrou_(() => {
    const me = moi_(b.p_code, tous_());
    const l = lire_(liens_()).find(x => x.r[0] === String(b.p_id) && x.r[1] === me.id && x.r[2] === 'attente');
    if (l) liens_().getRange(l.ligne, 3).setValue(b.p_oui === true ? 'oui' : 'non');
  });
}

function supprimer(b) {
  verrou_(() => {
    const me = moi_(b.p_code, tous_());
    const liens = liens_();
    lire_(liens).reverse().forEach(x => { if (x.r[0] === me.id || x.r[1] === me.id) liens.deleteRow(x.ligne); });
    users_().deleteRow(me.ligne);
  });
}

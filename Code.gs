/**
 * IL MILIONE — codice del Foglio Google
 *
 * Questo script salva le visite (città e giorno) e i viaggi inseriti a mano,
 * e li passa all'app Il Milione. Le posizioni esatte non arrivano mai qui:
 * l'app le trasforma in città sul telefono, durante l'import.
 *
 * L'unica cosa da cambiare è la parola segreta qui sotto.
 * Sceglila tu (solo lettere e numeri, senza spazi).
 */
const CHIAVE = 'cambiami123';

const PREFISSO_VISITE = 'Visite ';
const PREFISSO_VISITE_FOTO = 'Visite foto ';
const INTESTAZIONI_VISITE = ['giorno', 'città', 'paese', 'regione', 'lat città', 'lon città', 'ore'];
const FOGLIO_VIAGGI = 'Viaggi';
const INTESTAZIONI_VIAGGI = ['id', 'persona', 'città', 'paese', 'lat', 'lon', 'dal', 'al'];

// Fogli della versione precedente, con le posizioni esatte: servono solo per convertirli
const VECCHIO_PUNTI = 'Punti';
const VECCHIO_IMPORT = 'Import ';
const VECCHIO_FOTO = 'Foto ';

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.k !== CHIAVE) return testo_('ERRORE: parola segreta sbagliata');
  if (p.azione === 'visite') return testo_(JSON.stringify(leggiVisite_()));
  if (p.azione === 'viaggi') return testo_(JSON.stringify(leggiViaggi_()));
  if (p.azione === 'vecchi') return testo_(leggiVecchi_());
  return testo_('Il Milione è collegato e funziona.');
}

function doPost(e) {
  let corpo = null;
  try { corpo = JSON.parse((e && e.postData && e.postData.contents) || ''); } catch (err) { corpo = null; }
  if (!corpo || !corpo.azione) return testo_('ERRORE: richiesta non valida');
  if (corpo.k !== CHIAVE) return testo_('ERRORE: parola segreta sbagliata');
  if (corpo.azione === 'importa') return testo_('OK ' + importa_(corpo.persona, corpo.righe, corpo.primo, corpo.da, corpo.tipo));
  if (corpo.azione === 'viaggio') return testo_('OK ' + aggiungiViaggio_(corpo));
  if (corpo.azione === 'eliminaViaggio') return testo_('OK ' + eliminaViaggio_(corpo.id));
  if (corpo.azione === 'converti') return testo_('OK ' + converti_(corpo.visite));
  return testo_('ERRORE: azione sconosciuta');
}

function testo_(s) {
  return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.TEXT);
}

/* ---------- Visite (città e giorno) ---------- */

function nomeFoglioVisite_(persona, tipo) {
  return (tipo === 'foto' ? PREFISSO_VISITE_FOTO : PREFISSO_VISITE) + persona;
}

/** Controlla una riga [giorno, città, paese, regione, lat, lon, ore] e la prepara per il Foglio. */
function rigaValida_(r) {
  if (!r || r.length !== 7) return null;
  const giorno = String(r[0]);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(giorno) || !/^[A-Z]{2}$/.test(String(r[2]))) return null;
  const num = function (x) { return x === '' || x === null || x === undefined ? '' : (isFinite(x) ? Math.round(Number(x) * 1e5) / 1e5 : null); };
  const lat = num(r[4]), lon = num(r[5]), ore = Number(r[6]);
  if (lat === null || lon === null || !isFinite(ore)) return null;
  // le date restano testo (con l'apostrofo) così il Foglio non le converte
  return ["'" + giorno, String(r[1] || '').slice(0, 80), String(r[2]), String(r[3] || '').slice(0, 12), lat, lon, Math.round(ore * 10) / 10];
}

function leggiVisite_() {
  const visite = {};
  const vecchi = {};
  SpreadsheetApp.getActive().getSheets().forEach(function (sh) {
    const nome = sh.getName();
    const n = sh.getLastRow();
    let persona = null, fonte = null;
    if (nome.indexOf(PREFISSO_VISITE_FOTO) === 0) { persona = nome.slice(PREFISSO_VISITE_FOTO.length); fonte = 'foto'; }
    else if (nome.indexOf(PREFISSO_VISITE) === 0) { persona = nome.slice(PREFISSO_VISITE.length); fonte = 'cronologia'; }
    else if (n > 1 && (nome.indexOf(VECCHIO_IMPORT) === 0 || nome.indexOf(VECCHIO_FOTO) === 0)) {
      vecchi[nome.slice(nome.indexOf(VECCHIO_IMPORT) === 0 ? VECCHIO_IMPORT.length : VECCHIO_FOTO.length)] = true;
      return;
    } else if (n > 1 && nome === VECCHIO_PUNTI) {
      sh.getRange(2, 2, n - 1, 1).getValues().forEach(function (r) { if (r[0] !== '') vecchi[String(r[0])] = true; });
      return;
    } else return;
    if (n < 2) return;
    const v = sh.getRange(2, 1, n - 1, 7).getValues();
    const lista = visite[persona] = visite[persona] || [];
    for (let i = 0; i < v.length; i++) {
      if (v[i][0] === '') continue;
      lista.push([dataTesto_(v[i][0]), String(v[i][1]), String(v[i][2]), String(v[i][3]), v[i][4], v[i][5], Number(v[i][6]) || 0, fonte]);
    }
  });
  return { visite: visite, vecchi: Object.keys(vecchi) };
}

/**
 * Salva le visite di un import.
 * Al primo pezzo tiene le visite già salvate dei giorni prima della nuova cronologia (giorno "da")
 * e cancella le altre, che vengono sostituite: così reimportare non crea doppioni
 * e non si perde lo storico vecchio se Google nel frattempo l'ha cancellato.
 */
function importa_(persona, righe, primo, da, tipo) {
  persona = pulisciNome_(persona);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = foglio_(nomeFoglioVisite_(persona, tipo), INTESTAZIONI_VISITE);
    if (primo && sh.getLastRow() > 1) {
      const vecchie = sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues();
      const limite = /^\d{4}-\d{2}-\d{2}$/.test(String(da)) ? String(da) : '9999';
      const tenute = vecchie
        .filter(function (r) { return r[0] !== '' && dataTesto_(r[0]) < limite; })
        .map(function (r) { r[0] = "'" + dataTesto_(r[0]); return r; });
      sh.getRange(2, 1, vecchie.length, 7).clearContent();
      if (tenute.length) sh.getRange(2, 1, tenute.length, 7).setValues(tenute);
    }
    const valide = (righe || []).map(rigaValida_).filter(Boolean);
    if (valide.length) sh.getRange(sh.getLastRow() + 1, 1, valide.length, 7).setValues(valide);
    return valide.length;
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Conversione dalla versione precedente ---------- */

/** I punti esatti della versione precedente: persona \t fonte \t ora \t lat \t lon. */
function leggiVecchi_() {
  const righe = [];
  SpreadsheetApp.getActive().getSheets().forEach(function (sh) {
    const nome = sh.getName();
    const n = sh.getLastRow();
    if (n < 2) return;
    if (nome === VECCHIO_PUNTI) {
      const v = sh.getRange(2, 1, n - 1, 4).getValues();
      for (let i = 0; i < v.length; i++) {
        if (v[i][0] === '' || v[i][2] === '') continue;
        righe.push(v[i][1] + '\tcronologia\t' + v[i][0] + '\t' + v[i][2] + '\t' + v[i][3]);
      }
    } else if (nome.indexOf(VECCHIO_IMPORT) === 0 || nome.indexOf(VECCHIO_FOTO) === 0) {
      const foto = nome.indexOf(VECCHIO_FOTO) === 0;
      const persona = nome.slice(foto ? VECCHIO_FOTO.length : VECCHIO_IMPORT.length);
      const v = sh.getRange(2, 1, n - 1, 3).getValues();
      for (let i = 0; i < v.length; i++) {
        if (v[i][0] === '' || v[i][1] === '') continue;
        righe.push(persona + '\t' + (foto ? 'foto' : 'cronologia') + '\t' + v[i][0] + '\t' + v[i][1] + '\t' + v[i][2]);
      }
    }
  });
  return righe.join('\n');
}

/**
 * Salva le visite ricavate dai punti vecchi (solo per i giorni che non ci sono già)
 * e poi cancella i fogli con le posizioni esatte.
 */
function converti_(visite) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let tot = 0;
  try {
    const ss = SpreadsheetApp.getActive();
    Object.keys(visite || {}).forEach(function (p) {
      const persona = pulisciNome_(p);
      ['cronologia', 'foto'].forEach(function (tipo) {
        const righe = ((visite[p] || {})[tipo] || []).map(rigaValida_).filter(Boolean);
        if (!righe.length) return;
        const sh = foglio_(nomeFoglioVisite_(persona, tipo), INTESTAZIONI_VISITE);
        const giorni = {};
        if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r) { giorni[dataTesto_(r[0])] = true; });
        const nuove = righe.filter(function (r) { return !giorni[r[0].slice(1)]; });
        if (nuove.length) sh.getRange(sh.getLastRow() + 1, 1, nuove.length, 7).setValues(nuove);
        tot += nuove.length;
      });
    });
    ss.getSheets().forEach(function (sh) {
      const nome = sh.getName();
      if (nome === VECCHIO_PUNTI || nome.indexOf(VECCHIO_IMPORT) === 0 || nome.indexOf(VECCHIO_FOTO) === 0) {
        if (ss.getSheets().length > 1) ss.deleteSheet(sh); else sh.clear();
      }
    });
    const props = PropertiesService.getScriptProperties();
    props.getKeys().forEach(function (k) { if (k.indexOf('ultimo_') === 0) props.deleteProperty(k); });
    return tot;
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Viaggi inseriti a mano ---------- */

function leggiViaggi_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(FOGLIO_VIAGGI);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues()
    .filter(function (r) { return r[0] !== ''; })
    .map(function (r) {
      return { id: String(r[0]), persona: String(r[1]), citta: String(r[2]), cc: String(r[3]), lat: Number(r[4]), lon: Number(r[5]), da: dataTesto_(r[6]), a: dataTesto_(r[7]) };
    });
}

function aggiungiViaggio_(v) {
  const lat = Number(v.lat), lon = Number(v.lon);
  const reData = /^\d{4}-\d{2}-\d{2}$/;
  if (!isFinite(lat) || !isFinite(lon) || !reData.test(v.da) || !reData.test(v.a)) throw new Error('Viaggio non valido');
  const id = Utilities.getUuid().slice(0, 8);
  const sh = foglio_(FOGLIO_VIAGGI, INTESTAZIONI_VIAGGI);
  // le date restano testo (con l'apostrofo) così il Foglio non le converte
  sh.appendRow([id, pulisciNome_(v.persona), String(v.citta || '').slice(0, 80), String(v.cc || '').slice(0, 2), lat, lon, "'" + v.da, "'" + v.a]);
  return id;
}

function eliminaViaggio_(id) {
  const sh = SpreadsheetApp.getActive().getSheetByName(FOGLIO_VIAGGI);
  if (!sh || sh.getLastRow() < 2) return 0;
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0]) === String(id)) { sh.deleteRow(i + 2); return 1; }
  }
  return 0;
}

function dataTesto_(x) {
  if (x instanceof Date) return Utilities.formatDate(x, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(x);
}

/* ---------- Utilità ---------- */

function pulisciNome_(s) {
  s = String(s || '').replace(/[\t\n\r]/g, ' ').trim().slice(0, 30);
  return s || 'Senza nome';
}

function foglio_(nome, intestazioni) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(nome);
  if (!sh) {
    sh = ss.insertSheet(nome);
    sh.appendRow(intestazioni);
    sh.setFrozenRows(1);
  }
  return sh;
}

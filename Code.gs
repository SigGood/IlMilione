/**
 * IL MILIONE — codice del Foglio Google
 *
 * Questo script riceve le posizioni da GPSLogger, le salva nel Foglio
 * e le passa all'app Il Milione.
 *
 * L'unica cosa da cambiare è la parola segreta qui sotto.
 * Sceglila tu (solo lettere e numeri, senza spazi).
 */
const CHIAVE = 'cambiami123';

const FOGLIO_PUNTI = 'Punti';
const PREFISSO_IMPORT = 'Import ';
const PREFISSO_FOTO = 'Foto ';
const FOGLIO_VIAGGI = 'Viaggi';
const INTESTAZIONI_VIAGGI = ['id', 'persona', 'città', 'paese', 'lat', 'lon', 'dal', 'al'];
const METRI_MINIMI = 150;    // sotto questa distanza un punto nuovo viene ignorato...
const SECONDI_MINIMI = 1200; // ...a meno che siano passati 20 minuti

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.k !== CHIAVE) return testo_('ERRORE: parola segreta sbagliata');
  if (p.azione === 'dati') return testo_(leggiDati_());
  if (p.azione === 'viaggi') return testo_(JSON.stringify(leggiViaggi_()));
  if (p.lat !== undefined && p.lon !== undefined) return testo_(registraPunto_(p));
  return testo_('Il Milione è collegato e funziona.');
}

function doPost(e) {
  let corpo = null;
  try { corpo = JSON.parse((e && e.postData && e.postData.contents) || ''); } catch (err) { corpo = null; }
  if (corpo && corpo.azione) {
    if (corpo.k !== CHIAVE) return testo_('ERRORE: parola segreta sbagliata');
    if (corpo.azione === 'importa') return testo_('OK ' + importa_(corpo.persona, corpo.righe, corpo.primo, corpo.da, corpo.tipo));
    if (corpo.azione === 'viaggio') return testo_('OK ' + aggiungiViaggio_(corpo));
    if (corpo.azione === 'eliminaViaggio') return testo_('OK ' + eliminaViaggio_(corpo.id));
  }
  return doGet(e); // GPSLogger impostato su POST
}

function testo_(s) {
  return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.TEXT);
}

/* ---------- Ricezione dei punti da GPSLogger ---------- */

function registraPunto_(p) {
  const persona = pulisciNome_(p.u);
  const lat = parseFloat(p.lat);
  const lon = parseFloat(p.lon);
  if (!isFinite(lat) || !isFinite(lon) || Math.abs(lat) > 90 || Math.abs(lon) > 180 || (lat === 0 && lon === 0)) {
    return 'ERRORE: coordinate non valide';
  }
  const acc = parseFloat(p.acc);
  if (isFinite(acc) && acc > 1000) return 'OK (scartato: poco preciso)';

  // L'ora può arrivare come numero (secondi o millisecondi) o come data (%TIME di GPSLogger)
  const grezzo = String(p.t || '').trim();
  let t = /^\d+(\.\d+)?$/.test(grezzo) ? Number(grezzo) : Date.parse(grezzo) / 1000;
  if (!isFinite(t) || t <= 0) t = Date.now() / 1000;
  if (t > 1e11) t = t / 1000; // arrivato in millisecondi
  t = Math.floor(t);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const props = PropertiesService.getScriptProperties();
    const chiaveUltimo = 'ultimo_' + persona;
    const ultimo = JSON.parse(props.getProperty(chiaveUltimo) || 'null');
    if (ultimo && t >= ultimo.t) {
      const metri = distanzaMetri_(ultimo.lat, ultimo.lon, lat, lon);
      if (metri < METRI_MINIMI && t - ultimo.t < SECONDI_MINIMI) return 'OK (fermo)';
    }
    foglio_(FOGLIO_PUNTI, ['ora (unix)', 'persona', 'lat', 'lon', 'precisione m'])
      .appendRow([t, persona, arrotonda_(lat), arrotonda_(lon), isFinite(acc) ? Math.round(acc) : '']);
    if (!ultimo || t >= ultimo.t) {
      props.setProperty(chiaveUltimo, JSON.stringify({ t: t, lat: lat, lon: lon }));
    }
  } finally {
    lock.releaseLock();
  }
  return 'OK';
}

/* ---------- Dati per l'app ---------- */

/** Tutti i punti come testo: persona \t ora \t lat \t lon, una riga per punto. */
function leggiDati_() {
  const righe = [];
  SpreadsheetApp.getActive().getSheets().forEach(function (sh) {
    const nome = sh.getName();
    const n = sh.getLastRow();
    if (n < 2) return;
    if (nome === FOGLIO_PUNTI) {
      const v = sh.getRange(2, 1, n - 1, 4).getValues();
      for (let i = 0; i < v.length; i++) {
        if (v[i][0] === '' || v[i][2] === '') continue;
        righe.push(v[i][1] + '\t' + v[i][0] + '\t' + v[i][2] + '\t' + v[i][3]);
      }
    } else if (nome.indexOf(PREFISSO_IMPORT) === 0 || nome.indexOf(PREFISSO_FOTO) === 0) {
      const persona = nome.slice(nome.indexOf(PREFISSO_IMPORT) === 0 ? PREFISSO_IMPORT.length : PREFISSO_FOTO.length);
      const v = sh.getRange(2, 1, n - 1, 3).getValues();
      for (let i = 0; i < v.length; i++) {
        if (v[i][0] === '' || v[i][1] === '') continue;
        righe.push(persona + '\t' + v[i][0] + '\t' + v[i][1] + '\t' + v[i][2]);
      }
    }
  });
  return righe.join('\n');
}

/**
 * Salva un pezzo della cronologia di Google.
 * Al primo pezzo tiene i punti già importati più vecchi della nuova cronologia (data "da")
 * e cancella gli altri, che vengono sostituiti: così reimportare non crea doppioni
 * e non si perde lo storico vecchio se Google nel frattempo l'ha cancellato.
 */
function importa_(persona, righe, primo, da, tipo) {
  persona = pulisciNome_(persona);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = foglio_((tipo === 'foto' ? PREFISSO_FOTO : PREFISSO_IMPORT) + persona, ['ora (unix)', 'lat', 'lon']);
    if (primo && sh.getLastRow() > 1) {
      const vecchi = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
      const limite = isFinite(da) ? Number(da) : Infinity;
      const tenuti = vecchi.filter(function (r) { return r[0] !== '' && Number(r[0]) < limite; });
      sh.getRange(2, 1, vecchi.length, 3).clearContent();
      if (tenuti.length) sh.getRange(2, 1, tenuti.length, 3).setValues(tenuti);
    }
    const valide = (righe || []).filter(function (r) {
      return r && r.length === 3 && isFinite(r[0]) && isFinite(r[1]) && isFinite(r[2]);
    });
    if (valide.length) {
      const inizio = sh.getLastRow() + 1;
      sh.getRange(inizio, 1, valide.length, 3).setValues(valide);
    }
    return valide.length;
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

function arrotonda_(x) {
  return Math.round(x * 1e5) / 1e5;
}

function distanzaMetri_(lat1, lon1, lat2, lon2) {
  const r = Math.PI / 180;
  const a = Math.sin((lat2 - lat1) * r / 2) ** 2 +
    Math.cos(lat1 * r) * Math.cos(lat2 * r) * Math.sin((lon2 - lon1) * r / 2) ** 2;
  return 2 * 6371000 * Math.asin(Math.sqrt(a));
}

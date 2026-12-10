/**
 * ACRUX Vacuum · Backend (Google Apps Script)
 * Pegar en: Google Sheets > Extensiones > Apps Script
 * Roles: admin (acceso total) y supervisor (solo combustible y consulta de flota)
 */
const SHEETS = {
  Combustible:   ['id','truckId','date','time','liters','fullTank','ticketCode','ticketUrl','registradoPor','createdAt','updatedAt'],
  Flota:         ['id','code','placa','marca','modelo','carga','status','updatedAt'],
  Turnos:        ['id','truckId','start','end','status','normalHours','overtimeHours','totalHours','updatedAt'],
  Alertas:       ['id','truckId','type','displayDate','createdAt'],
  Mantenimiento: ['id','truckId','system','type','date','costUsd','description','status','updatedAt']
};
const PERMS = {
  supervisor: { read: ['Combustible','Flota'], write: ['Combustible'] },
  admin:      { read: Object.keys(SHEETS),     write: Object.keys(SHEETS) }
};
const SESSION_TTL = 21600;   // 6 h
const TICKET_FOLDER = 'ACRUX Tickets';

/* ---------- Endpoints ---------- */
function doGet(e) {
  try {
    const p = e.parameter || {};
    if (p.action === 'ping') return json_({ ok: true, time: new Date().toISOString() });
    const s = requireSession_(p.token);
    if (p.action !== 'list') throw new Error('Acción no válida');
    if (!PERMS[s.role].read.includes(p.sheet)) throw new Error('Sin permiso para esta hoja');
    return json_({ ok: true, rows: readAll_(p.sheet) });
  } catch (err) { return json_({ ok: false, error: err.message }); }
}

// POST como text/plain para evitar preflight CORS desde GitHub Pages
function doPost(e) {
  try {
    const body = JSON.parse((e.postData && e.postData.contents) || '{}');
    if (body.action === 'login') return json_(login_(body));
    const s = requireSession_(body.token);
    if (body.action === 'upsert') return json_(upsert_(s, body.sheet, body.record || {}));
    throw new Error('Acción no válida');
  } catch (err) { return json_({ ok: false, error: err.message }); }
}

/* ---------- Autenticación ---------- */
function login_(b) {
  const cache = CacheService.getScriptCache();
  const props = PropertiesService.getScriptProperties();
  const role = b.role === 'admin' ? 'admin' : 'supervisor';
  const prefix = role.toUpperCase();
  const key = 'f:' + role;
  if (Number(cache.get(key) || 0) >= 5) throw new Error('Demasiados intentos. Espere 15 minutos.');

  const ok = String(b.user || '') === props.getProperty(prefix + '_USER') &&
             sha256_(String(b.pass || '')) === props.getProperty(prefix + '_HASH');
  if (!ok) {
    cache.put(key, String(Number(cache.get(key) || 0) + 1), 900);
    throw new Error('Credenciales inválidas');
  }
  cache.remove(key);
  const session = { role: role, user: String(b.user) };
  const token = Utilities.getUuid();
  cache.put('s:' + token, JSON.stringify(session), SESSION_TTL);
  return { ok: true, token: token, session: session };
}

function requireSession_(token) {
  const raw = token && CacheService.getScriptCache().get('s:' + token);
  if (!raw) throw new Error('Sesión expirada, vuelva a iniciar sesión');
  return JSON.parse(raw);
}

/* ---------- Escritura con bloqueo ---------- */
function upsert_(s, sheet, rec) {
  if (!SHEETS[sheet] || !PERMS[s.role].write.includes(sheet)) throw new Error('Sin permiso para esta hoja');
  if (!rec.id) throw new Error('Registro sin id');

  if (sheet === 'Combustible') {
    if (rec.ticketImage) rec.ticketUrl = saveTicket_(rec.ticketImage, rec.id);
    rec.registradoPor = s.user;
  }
  delete rec.ticketImage;

  const now = new Date().toISOString();
  rec.updatedAt = now;
  if (!rec.createdAt) rec.createdAt = now;

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ss_().getSheetByName(sheet);
    const data = sh.getDataRange().getValues();
    const idx = data.findIndex((r, i) => i > 0 && String(r[0]) === String(rec.id));
    const row = SHEETS[sheet].map(h => (rec[h] === undefined ? '' : rec[h]));
    if (idx > 0) sh.getRange(idx + 1, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
  } finally { lock.releaseLock(); }
  return { ok: true, id: rec.id };
}

/* ---------- Tickets: foto comprimida en Drive (no en la celda) ---------- */
function saveTicket_(dataUrl, id) {
  const m = /^data:(image\/[a-z+]+);base64,(.+)$/i.exec(dataUrl);
  if (!m) throw new Error('Imagen inválida');
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], 'ticket-' + id + '.jpg');
  const it = DriveApp.getFoldersByName(TICKET_FOLDER);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(TICKET_FOLDER);
  return folder.createFile(blob).getUrl();
}

/* ---------- Utilidades ---------- */
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function readAll_(name) {
  const v = ss_().getSheetByName(name).getDataRange().getValues();
  if (v.length < 2) return [];
  const h = v[0];
  return v.slice(1).filter(r => r[0] !== '').map(r => Object.fromEntries(h.map((k, i) => [k, r[i]])));
}
function sha256_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(b => (b < 0 ? b + 256 : b).toString(16).padStart(2, '0')).join('');
}

/* ---------- Configuración: ejecutar UNA vez desde el editor ---------- */
function setup() {
  for (const [name, headers] of Object.entries(SHEETS)) {
    const sh = ss_().getSheetByName(name) || ss_().insertSheet(name);
    if (sh.getLastRow() === 0) sh.appendRow(headers);
    sh.setFrozenRows(1);
  }
}

// Edite AQUÍ, en el editor de Apps Script, el usuario y la clave de cada rol. Luego ejecute UNA vez.
// Las claves nunca se guardan en texto plano: solo queda su hash SHA-256.
function definirAccesos() {
  const ADMIN_USER = 'EDITE_USUARIO_ADMIN';
  const ADMIN_PASS = 'EDITE_CLAVE_ADMIN';
  const SUP_USER   = 'EDITE_USUARIO_SUPERVISOR';
  const SUP_PASS   = 'EDITE_CLAVE_SUPERVISOR';
  PropertiesService.getScriptProperties().setProperties({
    ADMIN_USER: ADMIN_USER,      ADMIN_HASH: sha256_(ADMIN_PASS),
    SUPERVISOR_USER: SUP_USER,   SUPERVISOR_HASH: sha256_(SUP_PASS)
  });
}

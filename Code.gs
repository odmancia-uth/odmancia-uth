/**
 * GESTOR DE ENLACES DINÁMICOS ACADÉMICOS — Backend (Google Apps Script)
 *
 * Se pega dentro de una Hoja de Cálculo de Google (Extensiones > Apps Script).
 * - doGet  : API PÚBLICA de solo lectura. Devuelve el perfil y UN solo enlace (por id).
 * - doPost : API del PANEL. Exige el PIN guardado en Propiedades del script (ADMIN_PIN).
 *
 * Las pestañas "Enlaces" y "Perfil" se crean solas la primera vez.
 */

const HOJA_ENLACES = 'Enlaces';
const HOJA_PERFIL = 'Perfil';
// 'fecha' va al final para no desordenar las filas que ya tengas guardadas.
const COLS = ['id', 'titulo', 'asignatura', 'destino', 'modo', 'estado', 'mensaje', 'abrir', 'actualizado', 'fecha', 'recursos'];
const PERFIL_DEF = {
  nombre: 'Oscar David Mancia Rivera',
  carrera: 'Tu carrera o título',
  universidad: 'Tu universidad',
  foto: '',
  pie: 'Entrega académica',
  whatsapp: '',
  correo: ''
};

/* ---------- Utilidades ---------- */

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Evita que un texto que empiece con = + - @ se interprete como fórmula en la hoja.
function limpiar_(v, max) {
  let s = String(v == null ? '' : v).trim().slice(0, max || 200);
  if (/^[=+\-@]/.test(s)) s = ' ' + s;
  return s;
}

function urlValida_(u) {
  return u === '' || /^https?:\/\/[^\s]+$/i.test(u);
}

function hojaEnlaces_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(HOJA_ENLACES);
  if (!sh) {
    sh = ss.insertSheet(HOJA_ENLACES);
    sh.setFrozenRows(1);
  }
  // Asegura la cabecera completa (también en hojas creadas con versiones anteriores)
  // y deja la columna "fecha" como texto para que Sheets no la convierta en fecha.
  if (sh.getRange(1, COLS.length).getValue() !== COLS[COLS.length - 1]) {
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]);
    sh.getRange(1, COLS.indexOf('fecha') + 1, sh.getMaxRows(), 1).setNumberFormat('@');
  }
  return sh;
}

function hojaPerfil_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(HOJA_PERFIL);
  if (!sh) {
    sh = ss.insertSheet(HOJA_PERFIL);
    Object.keys(PERFIL_DEF).forEach(function (k) { sh.appendRow([k, PERFIL_DEF[k]]); });
  }
  return sh;
}

function leerPerfil_() {
  const perfil = Object.assign({}, PERFIL_DEF);
  hojaPerfil_().getDataRange().getValues().forEach(function (r) {
    if (r[0] in PERFIL_DEF) perfil[r[0]] = String(r[1]);
  });
  return perfil;
}

function leerEnlaces_() {
  const sh = hojaEnlaces_();
  const n = sh.getLastRow();
  if (n < 2) return [];
  const v = sh.getRange(2, 1, n - 1, COLS.length).getValues(); // sin la cabecera
  return v.filter(function (r) { return r[0] !== ''; }).map(function (r) {
    const o = {};
    COLS.forEach(function (c, i) {
      const x = r[i];
      if (x instanceof Date) {
        o[c] = c === 'fecha' ? Utilities.formatDate(x, Session.getScriptTimeZone(), 'yyyy-MM-dd') : x.toISOString();
      } else {
        o[c] = x == null ? '' : String(x);
      }
    });
    try { o.recursos = JSON.parse(o.recursos || '[]'); } catch (err) { o.recursos = []; }
    return o;
  });
}

/* ---------- Contador de visitas (pestaña "Visitas") ---------- */

const HOJA_VISITAS = 'Visitas';

function hojaVisitas_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(HOJA_VISITAS);
  if (!sh) { sh = ss.insertSheet(HOJA_VISITAS); sh.appendRow(['id', 'total', 'ultima']); sh.setFrozenRows(1); }
  return sh;
}

function leerVisitas_() {
  const sh = hojaVisitas_(), n = sh.getLastRow(), m = {};
  if (n < 2) return m;
  sh.getRange(2, 1, n - 1, 3).getValues().forEach(function (r) {
    m[String(r[0])] = { visitas: Number(r[1]) || 0, ultima: r[2] instanceof Date ? r[2].toISOString() : String(r[2] || '') };
  });
  return m;
}

function contarVisita_(id) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(3000)) return; // si hay mucho tráfico, se omite en vez de hacer esperar al docente
  try {
    const sh = hojaVisitas_(), n = sh.getLastRow();
    const ids = n >= 2 ? sh.getRange(2, 1, n - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
    const i = ids.indexOf(id), ahora = new Date().toISOString();
    if (i >= 0) {
      const c = sh.getRange(i + 2, 2);
      c.setValue((Number(c.getValue()) || 0) + 1);
      sh.getRange(i + 2, 3).setValue(ahora);
    } else {
      sh.appendRow([id, 1, ahora]);
    }
  } finally { lock.releaseLock(); }
}

function enlacesAdmin_() {
  const v = leerVisitas_();
  return leerEnlaces_().map(function (e) {
    const x = v[e.id] || { visitas: 0, ultima: '' };
    e.visitas = x.visitas; e.ultima = x.ultima;
    return e;
  });
}

/* ---------- API pública (solo lectura) ---------- */

function doGet(e) {
  if (e && e.parameter && e.parameter.clase) return json_(estadoClase_(String(e.parameter.clase).toUpperCase().slice(0, 8)));
  const id = String((e && e.parameter && e.parameter.id) || '').trim().toLowerCase();
  const enlace = leerEnlaces_().filter(function (x) { return x.id === id; })[0] || null;
  if (enlace) {
    delete enlace.actualizado;
    if (e.parameter.contar === '1') contarVisita_(id); // solo cuenta ids que existen
  }
  return json_({ ok: true, perfil: leerPerfil_(), enlace: enlace });
}

/* ---------- API del panel (protegida por PIN) ---------- */

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); }
  catch (err) { return json_({ ok: false, error: 'Solicitud inválida' }); }

  // Actividades de clase: públicas (el moderador se identifica con su propio token)
  if (d.accion === 'clase_crear') return json_(crearClase_(d));
  if (d.accion === 'clase_responder') return json_(responderClase_(d));
  if (d.accion === 'clase_control') return json_(controlClase_(d));

  const pin = PropertiesService.getScriptProperties().getProperty('ADMIN_PIN');
  if (!pin || String(d.pin) !== String(pin)) {
    Utilities.sleep(1500); // frena intentos de adivinar el PIN
    return json_({ ok: false, error: 'PIN incorrecto' });
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (d.accion === 'guardar') guardar_(d.enlace || {});
    else if (d.accion === 'eliminar') eliminar_(String(d.id || ''));
    else if (d.accion === 'perfil') guardarPerfil_(d.perfil || {});
    else if (d.accion !== 'listar') return json_({ ok: false, error: 'Acción desconocida' });
    return json_({ ok: true, enlaces: enlacesAdmin_(), perfil: leerPerfil_() });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function guardar_(en) {
  const id = String(en.id || '').trim().toLowerCase();
  if (!/^[a-z0-9_-]{1,40}$/.test(id)) throw new Error('El ID solo admite letras minúsculas, números, guion y guion bajo (máx. 40).');
  const destino = String(en.destino || '').trim();
  if (!urlValida_(destino)) throw new Error('La URL de destino debe empezar con http:// o https://');
  const fecha = String(en.fecha || '').trim();
  if (fecha !== '' && !/^\d{4}-\d{2}-\d{2}$/.test(fecha)) throw new Error('La fecha debe tener el formato AAAA-MM-DD.');

  const recursos = [];
  (Array.isArray(en.recursos) ? en.recursos : []).slice(0, 8).forEach(function (r) {
    const u = String((r && r.u) || '').trim();
    if (!u) return;
    if (!/^https?:\/\/[^\s]+$/i.test(u)) throw new Error('Cada recurso adicional necesita una URL http(s) válida.');
    recursos.push({ t: limpiar_(r.t, 40) || 'Recurso', u: u.slice(0, 1000) });
  });

  const fila = [
    id,
    limpiar_(en.titulo, 120),
    limpiar_(en.asignatura, 120),
    destino.slice(0, 1000),
    en.modo === 'directo' ? 'directo' : 'puente',
    en.estado === 'disponible' ? 'disponible' : 'pendiente',
    limpiar_(en.mensaje, 300),
    en.abrir === 'misma' ? 'misma' : 'nueva',
    new Date().toISOString(),
    fecha,
    JSON.stringify(recursos)
  ];

  const sh = hojaEnlaces_();
  const ids = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues().map(function (r) { return String(r[0]); });
  const idx = ids.indexOf(id); // 0 = cabecera, así que una coincidencia real es >= 1
  if (idx >= 1) sh.getRange(idx + 1, 1, 1, COLS.length).setValues([fila]);
  else sh.appendRow(fila);
}

function eliminar_(id) {
  const sh = hojaEnlaces_();
  const ids = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues().map(function (r) { return String(r[0]); });
  const idx = ids.indexOf(id);
  if (idx >= 1) sh.deleteRow(idx + 1);
}

function guardarPerfil_(p) {
  const sh = hojaPerfil_();
  const claves = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues().map(function (r) { return String(r[0]); });
  Object.keys(PERFIL_DEF).forEach(function (k) {
    if (!(k in p)) return;
    const valor = k === 'foto' ? String(p[k]).trim().slice(0, 1000) : limpiar_(p[k], 150);
    if (k === 'foto' && !urlValida_(valor)) throw new Error('La foto debe ser una URL http(s).');
    const i = claves.indexOf(k);
    if (i >= 0) sh.getRange(i + 1, 2).setValue(valor);
    else sh.appendRow([k, valor]);
  });
}


/* =====================================================================
 * CLASE INTERACTIVA: votación en vivo, preguntas, nube de palabras y quiz
 * Pestañas "Clases" y "Respuestas" (se crean solas). Sin cuentas: quien crea
 * una actividad recibe un token de moderador que guarda su navegador.
 * Las actividades expiran a las 24 h. Para limpiar la hoja, borra filas de
 * "Clases" y "Respuestas" cuando no haya ninguna actividad en curso.
 * ===================================================================== */
const HOJA_CLASES = 'Clases', HOJA_RESP = 'Respuestas';
const TIPOS_CLASE = ['encuesta', 'preguntas', 'nube', 'quiz'];
const VIDA_MS = 24 * 3600 * 1000, MAX_RESP = 600;

function hojaClase_(nombre, cab) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(nombre);
  if (!sh) {
    sh = ss.insertSheet(nombre);
    sh.appendRow(cab);
    sh.setFrozenRows(1);
    if (nombre === HOJA_RESP) sh.getRange('D:D').setNumberFormat('@'); // que "3-4" no se vuelva fecha
  }
  return sh;
}
function clases_() { return hojaClase_(HOJA_CLASES, ['codigo', 'token', 'tipo', 'titulo', 'opciones', 'correcta', 'estado', 'creada']); }
function resp_() { return hojaClase_(HOJA_RESP, ['codigo', 'quien', 'tipo', 'valor', 'nombre', 'ts', 'oculta']); }

function buscarClase_(codigo) {
  const sh = clases_(), n = sh.getLastRow();
  if (n < 2) return null;
  const v = sh.getRange(2, 1, n - 1, 8).getValues();
  for (let i = 0; i < v.length; i++) {
    if (String(v[i][0]) !== codigo) continue;
    const r = v[i];
    return { fila: i + 2, codigo: codigo, token: String(r[1]), tipo: String(r[2]), titulo: String(r[3]),
             opciones: JSON.parse(r[4] || '[]'), correcta: r[5] === '' ? -1 : Number(r[5]),
             estado: String(r[6]), creada: Number(r[7]) };
  }
  return null;
}

function crearClase_(d) {
  const tipo = String(d.tipo || ''), titulo = limpiar_(d.titulo, 200);
  if (TIPOS_CLASE.indexOf(tipo) < 0 || !titulo) return { ok: false, error: 'Falta el título o el tipo de actividad.' };
  let ops = [];
  if (tipo === 'encuesta' || tipo === 'quiz') {
    ops = (Array.isArray(d.opciones) ? d.opciones : []).map(function (o) { return limpiar_(o, 80); }).filter(Boolean).slice(0, 6);
    if (ops.length < 2) return { ok: false, error: 'Escribe al menos 2 opciones.' };
  }
  const correcta = tipo === 'quiz' ? Number(d.correcta) : -1;
  if (tipo === 'quiz' && !(correcta >= 0 && correcta < ops.length)) return { ok: false, error: 'Elige la respuesta correcta.' };
  const cache = CacheService.getScriptCache(), k = 'crea_' + Math.floor(Date.now() / 3600000);
  const n = Number(cache.get(k) || 0);
  if (n >= 80) return { ok: false, error: 'Se crearon demasiadas actividades esta hora. Intenta más tarde.' };
  cache.put(k, String(n + 1), 3600);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const alf = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
    let codigo;
    do { codigo = ''; for (let i = 0; i < 5; i++) codigo += alf[Math.floor(Math.random() * alf.length)]; } while (buscarClase_(codigo));
    const token = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
    clases_().appendRow([codigo, token, tipo, titulo, JSON.stringify(ops), correcta, 'abierta', Date.now()]);
    return { ok: true, codigo: codigo, token: token };
  } finally { lock.releaseLock(); }
}

// Estado público (lo consultan cada 3 s el docente y el grupo). Se guarda 3 s en caché.
function estadoClase_(codigo) {
  const c = buscarClase_(codigo);
  if (!c || Date.now() - c.creada > VIDA_MS) return { ok: true, clase: null };
  const cache = CacheService.getScriptCache(), hit = cache.get('st_' + codigo);
  if (hit) return JSON.parse(hit);
  const sh = resp_(), n = sh.getLastRow();
  const rs = (n < 2 ? [] : sh.getRange(2, 1, n - 1, 7).getValues()).map(function (r, i) {
    return { id: i + 2, c: String(r[0]), quien: String(r[1]), tipo: String(r[2]), valor: String(r[3]), nombre: String(r[4]), ts: Number(r[5]), o: String(r[6]) };
  }).filter(function (x) { return x.c === codigo && x.o !== 'x'; });
  const out = { ok: true, participantes: new Set(rs.map(function (x) { return x.quien; })).size,
                clase: { codigo: codigo, tipo: c.tipo, titulo: c.titulo, opciones: c.opciones, estado: c.estado, creada: c.creada } };
  const resp = rs.filter(function (x) { return x.tipo === 'r'; });
  if (c.tipo === 'encuesta' || c.tipo === 'quiz') {
    out.cuentas = c.opciones.map(function () { return 0; });
    resp.forEach(function (x) { const i = Number(x.valor); if (i >= 0 && i < out.cuentas.length) out.cuentas[i]++; });
    if (c.tipo === 'quiz' && c.estado === 'cerrada') {
      out.correcta = c.correcta; // la respuesta correcta se revela al cerrar
      out.ranking = resp.filter(function (x) { return Number(x.valor) === c.correcta; }).map(function (x) {
        return { nombre: x.nombre || 'Anónimo', pts: Math.max(100, 1000 - Math.floor((x.ts - c.creada) / 1000) * 10) };
      }).sort(function (a, b) { return b.pts - a.pts; }).slice(0, 8);
    }
  } else if (c.tipo === 'nube') {
    const t = {};
    resp.forEach(function (x) { t[x.valor] = (t[x.valor] || 0) + 1; });
    out.palabras = Object.keys(t).map(function (w) { return [w, t[w]]; }).sort(function (a, b) { return b[1] - a[1]; }).slice(0, 60);
  } else {
    const likes = {};
    rs.filter(function (x) { return x.tipo === 'l'; }).forEach(function (x) { likes[x.valor] = (likes[x.valor] || 0) + 1; });
    out.preguntas = resp.filter(function (x) { return x.o !== '1'; }).map(function (x) {
      return { id: x.id, texto: x.valor, nombre: x.nombre, likes: likes[String(x.id)] || 0 };
    }).sort(function (a, b) { return b.likes - a.likes || a.id - b.id; }).slice(0, 60);
  }
  cache.put('st_' + codigo, JSON.stringify(out), 3);
  return out;
}

function responderClase_(d) {
  const codigo = String(d.codigo || '').toUpperCase(), quien = String(d.quien || '').slice(0, 40);
  if (!quien) return { ok: false, error: 'Solicitud inválida.' };
  const lock = LockService.getScriptLock(); lock.waitLock(8000);
  try {
    const c = buscarClase_(codigo);
    if (!c || Date.now() - c.creada > VIDA_MS) return { ok: false, error: 'La actividad no existe o ya expiró.' };
    if (c.estado !== 'abierta') return { ok: false, error: 'La actividad está cerrada.' };
    const sh = resp_(), n = sh.getLastRow();
    const rs = (n < 2 ? [] : sh.getRange(2, 1, n - 1, 7).getValues()).filter(function (r) { return String(r[0]) === codigo && String(r[6]) !== 'x'; });
    if (rs.length >= MAX_RESP) return { ok: false, error: 'Se alcanzó el límite de respuestas.' };
    const mias = rs.filter(function (r) { return String(r[1]) === quien; });
    const nombre = limpiar_(d.nombre, 30);
    let tipo = 'r', valor = '';
    if (c.tipo === 'encuesta' || c.tipo === 'quiz') {
      const i = Number(d.valor);
      if (!(i >= 0 && i < c.opciones.length)) return { ok: false, error: 'Opción inválida.' };
      if (mias.length) return { ok: false, error: 'Ya respondiste.' };
      valor = String(i);
    } else if (c.tipo === 'nube') {
      valor = limpiar_(d.valor, 30).toLowerCase();
      if (!valor) return { ok: false, error: 'Escribe una palabra.' };
      if (mias.length >= 3) return { ok: false, error: 'Máximo 3 palabras por persona.' };
    } else if (d.like) {
      tipo = 'l'; valor = String(Number(d.like));
      if (mias.some(function (r) { return String(r[2]) === 'l' && String(r[3]) === valor; })) return { ok: false, error: 'Ya apoyaste esa pregunta.' };
    } else {
      valor = limpiar_(d.valor, 200);
      if (!valor) return { ok: false, error: 'Escribe tu pregunta.' };
      if (mias.filter(function (r) { return String(r[2]) === 'r'; }).length >= 3) return { ok: false, error: 'Máximo 3 preguntas por persona.' };
    }
    sh.appendRow([codigo, quien, tipo, valor, nombre, Date.now(), '']);
    CacheService.getScriptCache().remove('st_' + codigo);
    return { ok: true };
  } finally { lock.releaseLock(); }
}

function controlClase_(d) {
  const codigo = String(d.codigo || '').toUpperCase(), c = buscarClase_(codigo);
  if (!c || String(d.token) !== c.token) return { ok: false, error: 'No tienes permiso sobre esta actividad.' };
  const lock = LockService.getScriptLock(); lock.waitLock(8000);
  try {
    if (d.op === 'cerrar' || d.op === 'abrir') {
      clases_().getRange(c.fila, 7).setValue(d.op === 'cerrar' ? 'cerrada' : 'abierta');
    } else if (d.op === 'reiniciar') { // marca las respuestas como borradas y reinicia el cronómetro del quiz
      const sh = resp_(), n = sh.getLastRow();
      if (n >= 2) {
        const a = sh.getRange(2, 1, n - 1, 1).getValues(), g = sh.getRange(2, 7, n - 1, 1).getValues();
        for (let i = 0; i < a.length; i++) if (String(a[i][0]) === codigo) g[i][0] = 'x';
        sh.getRange(2, 7, n - 1, 1).setValues(g);
      }
      clases_().getRange(c.fila, 7).setValue('abierta');
      clases_().getRange(c.fila, 8).setValue(Date.now());
    } else if (d.op === 'ocultar') {
      const id = Number(d.id), sh = resp_();
      if (id >= 2 && String(sh.getRange(id, 1).getValue()) === codigo) sh.getRange(id, 7).setValue('1');
    } else return { ok: false, error: 'Operación desconocida.' };
    CacheService.getScriptCache().remove('st_' + codigo);
    return { ok: true };
  } finally { lock.releaseLock(); }
}

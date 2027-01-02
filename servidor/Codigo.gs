/**
 * APP RRHH - Vacaciones · servidor
 * Va dentro de la hoja "APP RRHH - Vacaciones" (Extensiones > Apps Script).
 * La app del móvil le envía peticiones y este código lee y escribe en las pestañas.
 */

const CFG = {
  DIAS_ANUALES: 22,      // días de vacaciones de un año completo
  DIAS_FIJOS: 10,        // días que fija el administrador cada año (no en el año de arranque)
  ANIO_INICIO: 2026,     // año en que se empieza a usar la app
  PIN_PROV: '1234',      // PIN provisional de los empleados nuevos
  HORAS_SESION: 6,       // tiempo que dura una sesión abierta
  DIAS_RECORDAR: 90,     // con "Recordarme en este móvil": días sin volver a pedir el PIN (se renueva al usarla)
  INTENTOS: 5,           // intentos fallidos de PIN antes de bloquear 15 minutos
  MAX_ADELANTO: 5,       // un empleado sin días puede adelantar como mucho estos días del año siguiente
  DIAS_RECORDATORIO: 15, // aviso al administrador cuando falten estos días para una solicitud pendiente
  HORA_RECORDATORIO: 8   // hora de la revisión diaria
};

// Avisos al móvil (Firebase Cloud Messaging). Identificador del proyecto de Firebase:
const FIREBASE_PROYECTO = 'rrhh-jamones-granadinos';

// Versión de este código. La hoja se actualiza sola cuando en GitHub hay una versión distinta.
const VERSION_SERVIDOR = '2027-01-02 a';
const REPO_RAW = 'https://raw.githubusercontent.com/jamonesgranadinos-hub/app-rrhh/main/servidor/';

const inv = o => Object.fromEntries(Object.entries(o).map(([k, v]) => [v, k]));
const HOJA = { emp: 'Empleados', vac: 'Vacaciones', aus: 'Ausencias y bajas', ext: 'Días extra', fest: 'Festivos', reg: 'Registro horario', snom: 'Peticiones de nóminas', via: 'Viajes', not: 'Notificaciones', nen: 'Notificaciones enviadas', nbo: 'Notificaciones borradores' };

// Nóminas: carpeta RRHH › Nóminas del Drive (con subcarpetas por año y por mes).
// Cada PDF se llama "2026-10 Nómina - Apellidos Nombre.pdf" y se empareja con el empleado que tenga exactamente esos nombres.
const NOMINAS = {
  CARPETA: '1Se4AOpOY-szDwxvQY1dZWejNgTR4uUg9',
  MESES: 12,        // el empleado ve las nóminas de los últimos 12 meses
  DIAS_ACCESO: 7,   // cuando pide las antiguas y el administrador le da acceso, las ve durante estos días
  HORAS_CACHE: 2    // la lista de PDFs se guarda este tiempo (cada hora se renueva sola y se puede forzar desde la app)
};
const ESTADO_SNOM = { pendiente: 'Pendiente', acceso: 'Acceso dado', atendida: 'Atendida' };
const ESTADO_SNOM_I = inv(ESTADO_SNOM);
const ORIGEN_REG = { movil: 'Fichado en el móvil', panel: 'Fichado en el panel de producción', admin: 'Apuntado por el administrador', corregido: 'Corregido por el administrador' };
const ORIGEN_REG_I = Object.fromEntries(Object.entries(ORIGEN_REG).map(([k, v]) => [v, k]));

const ORIGEN = { empleado: 'Pedida por el empleado', admin: 'Días fijos', previa: 'Aprobada antes de la app', dada: 'Dada por el administrador', regalo: 'Día regalado' };
const ESTADO = { pendiente: 'Pendiente', aprobada: 'Aprobada', rechazada: 'Rechazada' };
const TIPO   = { horas: 'Ausencia por horas', baja: 'Baja', permiso: 'Permiso', falta: 'Falta puntual', retraso: 'Retraso' };
const ORIGEN_I = inv(ORIGEN), ESTADO_I = inv(ESTADO), TIPO_I = inv(TIPO);

/* ================= Entrada ================= */

function doGet() { return salida_({ ok: true, app: 'APP RRHH' }); }

function doPost(e) {
  let r;
  try {
    const p = JSON.parse(e.postData.contents);
    r = despachar_(p);
  } catch (err) {
    r = { ok: false, error: String(err && err.message || err) };
  }
  return salida_(r);
}

function salida_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function despachar_(p) {
  if (p.accion === 'entrar') return entrar_(p);
  if (p.accion === 'salir') { cerrarSesion_(p.token); quitarDispositivo_(p.fcm); return { ok: true }; }
  const ses = sesion_(p.token);
  if (!ses) return { ok: false, error: 'SESION', mensaje: 'La sesión ha caducado. Vuelve a entrar.' };
  const f = ses.rol === 'admin' ? ADMIN_[p.accion] : EMP_[p.accion];
  if (!f) throw new Error('Acción no permitida.');
  // leer no necesita esperar a nadie; solo las escrituras van de una en una
  const soloLectura = ['estado', 'nominas', 'verNomina', 'viajesDatos', 'viajesAdmin', 'notificaciones', 'notifPdfs'].indexOf(p.accion) >= 0;
  const lock = soloLectura ? null : LockService.getScriptLock();
  if (lock) lock.waitLock(20000);
  let r;
  COLA_AVISOS_ = []; COLA_PDF_ = [];
  try {
    r = f(ses, p) || {};
    if (!soloLectura) SpreadsheetApp.flush();
  } finally {
    if (lock) lock.releaseLock();
  }
  // devuelve ya los datos actualizados para que la app no tenga que pedirlos otra vez
  if (p.conEstado && !soloLectura) r.datos = Object.assign({ ok: true }, (ses.rol === 'admin' ? ADMIN_ : EMP_).estado(ses, {}));
  enviarCola_();
  if (COLA_PDF_.length) { try { guardarPdfs_(COLA_PDF_, 5); } catch (e) { console.warn('PDF: ' + e.message); } }   // si falla, se reintenta cada hora
  return Object.assign({ ok: true }, r);
}

/* ================= Sesiones y PIN ================= */

function sal_() {
  const pr = PropertiesService.getScriptProperties();
  let s = pr.getProperty('SAL');
  if (!s) { s = Utilities.getUuid(); pr.setProperty('SAL', s); }
  return s;
}
function hash_(pin) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, sal_() + '|' + pin, Utilities.Charset.UTF_8);
  return 'h:' + Utilities.base64Encode(b);
}
function pinOk_(guardado, pin) {
  guardado = String(guardado || '');
  return guardado.indexOf('h:') === 0 ? guardado === hash_(pin) : guardado === String(pin);
}
function sesion_(token) {
  if (!token) return null;
  const cache = CacheService.getScriptCache();
  const t = cache.get('t:' + token);
  if (t) return JSON.parse(t);
  // sesión recordada en el móvil
  const pr = PropertiesService.getScriptProperties();
  const g = pr.getProperty('s:' + token);
  if (!g) return null;
  const d = JSON.parse(g);
  if (!(d.exp > Date.now())) { pr.deleteProperty('s:' + token); return null; }
  d.exp = Date.now() + CFG.DIAS_RECORDAR * 86400000;
  pr.setProperty('s:' + token, JSON.stringify(d));
  const datos = { rol: d.rol, id: d.id };
  cache.put('t:' + token, JSON.stringify(datos), CFG.HORAS_SESION * 3600);
  return datos;
}
function abrirSesion_(datos, recordar) {
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('t:' + token, JSON.stringify(datos), CFG.HORAS_SESION * 3600);
  if (recordar) {
    const pr = PropertiesService.getScriptProperties();
    limpiarSesiones_(pr, null);
    pr.setProperty('s:' + token, JSON.stringify(Object.assign({ exp: Date.now() + CFG.DIAS_RECORDAR * 86400000 }, datos)));
  }
  return token;
}
function cerrarSesion_(token) {
  if (!token) return;
  CacheService.getScriptCache().remove('t:' + token);
  PropertiesService.getScriptProperties().deleteProperty('s:' + token);
}
/** Borra sesiones recordadas caducadas y, si se indica, todas las de un empleado (PIN restablecido o salida). */
function limpiarSesiones_(pr, idEmpleado) {
  const todo = pr.getProperties(), ahora = Date.now(), cache = CacheService.getScriptCache();
  Object.keys(todo).forEach(k => {
    if (k.indexOf('s:') !== 0) return;
    let d; try { d = JSON.parse(todo[k]); } catch (e) { d = {}; }
    if (!(d.exp > ahora) || (idEmpleado && d.id === idEmpleado)) { pr.deleteProperty(k); cache.remove('t:' + k.slice(2)); }
  });
}
function normDni_(v) { return String(v || '').toUpperCase().replace(/[\s.-]/g, ''); }

function entrar_(p) {
  const cache = CacheService.getScriptCache();
  const clave = 'i:' + (p.modo === 'admin' ? 'admin' : normDni_(p.usuario));
  const fallos = Number(cache.get(clave) || 0);
  if (fallos >= CFG.INTENTOS) return { ok: false, mensaje: 'Demasiados intentos. Espera 15 minutos y vuelve a probar.' };
  const fallo = msg => { cache.put(clave, String(fallos + 1), 900); return { ok: false, mensaje: msg }; };

  if (p.modo === 'admin') {
    const h = PropertiesService.getScriptProperties().getProperty('ADMIN_PIN');
    if (!h) return { ok: false, mensaje: 'Falta configurar el PIN del administrador. Hazlo desde la hoja: menú App RRHH > Cambiar PIN del administrador.' };
    if (String(p.usuario || '').trim().toLowerCase() !== 'admin' || hash_(p.pin) !== h) return fallo('Usuario o PIN incorrectos.');
    cache.remove(clave);
    return { ok: true, token: abrirSesion_({ rol: 'admin' }, !!p.recordar), rol: 'admin' };
  }

  const dni = normDni_(p.usuario);
  const t = tabla_(HOJA.emp);
  const fila = t.filas.find(f => normDni_(f[2]) === dni);
  if (!fila || !pinOk_(fila[3], p.pin)) return fallo('DNI o PIN incorrectos.');
  if (String(fila[5]).trim() === 'No') return { ok: false, mensaje: 'Este usuario ya no tiene acceso a la app.' };
  cache.remove(clave);
  return { ok: true, token: abrirSesion_({ rol: 'emp', id: fila[0] }, !!p.recordar), rol: 'emp', cambiarPin: String(fila[4]).trim() !== 'Sí' };
}

/* ================= Lectura de la hoja ================= */

function zona_() { return SpreadsheetApp.getActive().getSpreadsheetTimeZone(); }
function hoy_() { return Utilities.formatDate(new Date(), zona_(), 'yyyy-MM-dd'); }
function esFecha_(v) { return v != null && typeof v === 'object' && typeof v.getTime === 'function'; }
function fecha_(v) {
  if (v === '' || v == null) return '';
  if (esFecha_(v)) return Utilities.formatDate(v, zona_(), 'yyyy-MM-dd');
  const s = String(v).trim();
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/); if (m) return m[0];
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/); if (m) return `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  return s;
}
function hora_(v) {
  if (v === '' || v == null) return '';
  if (esFecha_(v)) return Utilities.formatDate(v, zona_(), 'HH:mm');
  return String(v).trim().slice(0, 5);
}
function hoja_(nombre) {
  const h = SpreadsheetApp.getActive().getSheetByName(nombre);
  if (!h) throw new Error('No encuentro la pestaña "' + nombre + '" en la hoja.');
  return h;
}
/** Devuelve las filas con datos (sin cabecera) y el número de fila real de cada una. */
function tabla_(nombre) {
  const h = hoja_(nombre);
  const n = h.getLastRow() - 1, c = h.getLastColumn();
  const filas = n > 0 ? h.getRange(2, 1, n, c).getValues() : [];
  const res = [];
  filas.forEach((f, i) => { if (String(f[0]).trim() !== '') { f.fila = i + 2; res.push(f); } });
  return { hoja: h, filas: res };
}
function buscar_(nombre, id) {
  const t = tabla_(nombre);
  const f = t.filas.find(x => String(x[0]) === String(id));
  if (!f) throw new Error('No encuentro ese registro. Puede que alguien lo haya borrado; recarga la app.');
  return { hoja: t.hoja, f };
}
let CONTADOR_ID_ = 0;
function nuevoId_(letra) { return letra + Date.now().toString(36).toUpperCase() + (CONTADOR_ID_++).toString(36).toUpperCase() + Math.floor(Math.random() * 1296).toString(36).toUpperCase(); }
function nombre_(id) { const f = tabla_(HOJA.emp).filas.find(x => x[0] === id); return f ? f[1] : ''; }

function leerTodo_() {
  const empleados = [], inicial = {};
  tabla_(HOJA.emp).filas.forEach(f => {
    empleados.push({ id: f[0], nombre: f[1], dni: normDni_(f[2]), pinCambiado: String(f[4]).trim() === 'Sí',
      activo: String(f[5]).trim() !== 'No', salida: fecha_(f[7]), horario: String(f[9] || '').trim() === 'Sí' });
    if (f[6] !== '' && f[6] != null) inicial[f[0]] = Number(f[6]);
  });
  const vac = tabla_(HOJA.vac).filas.map(f => {
    const v = { id: String(f[0]), anio: Number(f[1]) || Number(fecha_(f[4]).slice(0, 4)), emp: f[2], desde: fecha_(f[4]), hasta: fecha_(f[5]), medio: !!f[6], dias: Number(f[7]) || 0,
      origen: ORIGEN_I[f[8]] || 'empleado', estado: ESTADO_I[f[9]] || 'pendiente', creada: fecha_(f[10]) };
    if (f[6]) v.franja = String(f[6]).toLowerCase();
    if (f[12]) v.motivoRechazo = f[12];
    return v;
  });
  const aus = tabla_(HOJA.aus).filas.map(f => {
    const a = { id: String(f[0]), emp: f[2], tipo: TIPO_I[f[4]] || 'falta', desde: fecha_(f[5]), hasta: fecha_(f[6]) || null, motivo: f[13] || '' };
    if (a.tipo === 'retraso') { a.prevista = hora_(f[7]); a.llegada = hora_(f[8]); }
    if (a.tipo === 'horas') { a.salida = hora_(f[10]); a.vuelta = hora_(f[11]); a.categoria = f[12] || 'Cita médica';
      a.origen = String(f[14]).trim() === 'Sí' ? 'empleado' : 'admin'; a.visto = String(f[15]).trim() === 'Sí'; }
    return a;
  });
  const extras = tabla_(HOJA.ext).filas.map(f => ({ id: String(f[0]), anio: Number(f[1]), emp: f[2], dias: Number(f[4]) || 0, motivo: f[5] || '' }));
  const festivos = tabla_(HOJA.fest).filas.map(f => ({ fecha: fecha_(f[0]), nombre: f[2], ambito: f[3] || '' })).filter(x => x.fecha);
  return { empleados, inicial, vac, aus, extras, festivos };
}

/* ================= Cálculo de días (igual que en la app) ================= */

function sumar_(s, n) { const d = new Date(s + 'T00:00:00Z'); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); }
function laborables_(desde, hasta, festivos) {
  const fs = new Set(festivos.map(f => f.fecha)); let n = 0;
  for (let s = desde; s <= hasta; s = sumar_(s, 1)) { const w = new Date(s + 'T00:00:00Z').getUTCDay(); if (w > 0 && w < 6 && !fs.has(s)) n++; }
  return n;
}
function saldo_(D, id, a) {
  const fijosObj = a === CFG.ANIO_INICIO ? 0 : CFG.DIAS_FIJOS;
  const vs = D.vac.filter(v => v.emp === id && v.anio === a);   // año al que cuentan los días
  const extra = D.extras.filter(x => x.emp === id && x.anio === a).reduce((t, x) => t + x.dias, 0);
  const base = a === CFG.ANIO_INICIO ? Number(D.inicial[id] || 0) : CFG.DIAS_ANUALES;
  const arrastre = a > CFG.ANIO_INICIO ? sobrante_(D, id, a - 1) : 0;
  const total = base + extra + arrastre;
  const apro = vs.filter(v => v.estado === 'aprobada' && v.origen !== 'regalo');   // los días regalados no se descuentan
  const fijos = apro.filter(v => v.origen === 'admin').reduce((t, v) => t + v.dias, 0);
  const pedidos = apro.filter(v => v.origen !== 'admin').reduce((t, v) => t + v.dias, 0);
  const pend = vs.filter(v => v.estado === 'pendiente').reduce((t, v) => t + v.dias, 0);
  // para pedir, del año anterior solo se arrastra lo que de verdad queda libre (sin contar lo ya pedido y pendiente)
  const arrastrePedir = a > CFG.ANIO_INICIO ? Math.max(0, saldo_(D, id, a - 1).pedir) : 0;
  return { total, fijos, pedidos, pend, pedir: total - arrastre + arrastrePedir - Math.max(fijosObj, fijos) - pedidos - pend };
}
function sobrante_(D, id, a) { if (a < CFG.ANIO_INICIO) return 0; const s = saldo_(D, id, a); return Math.max(0, s.total - s.fijos - s.pedidos); }

function calcularDias_(desde, hasta, medio, festivos) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(desde) || !/^\d{4}-\d{2}-\d{2}$/.test(hasta)) throw new Error('Fechas no válidas.');
  if (hasta < desde) throw new Error('La fecha final es anterior a la inicial.');
  if (desde.slice(0, 4) !== hasta.slice(0, 4)) throw new Error('Las vacaciones tienen que estar dentro del mismo año.');
  if (medio && desde !== hasta) throw new Error('El medio día tiene que ser un solo día.');
  const l = laborables_(desde, hasta, festivos);
  if (!l) throw new Error('En esas fechas no hay ningún día laborable.');
  return medio ? 0.5 : l;
}
function solapa_(D, emp, desde, hasta, franja) {
  return D.vac.find(v => v.emp === emp && v.estado !== 'rechazada' && v.desde <= hasta && v.hasta >= desde &&
    !(franja && v.medio && v.franja && v.franja !== franja));
}

/* ================= Escritura ================= */

function filaVac_(v) {
  return [v.id, v.anio || Number(v.desde.slice(0, 4)), v.emp, nombre_(v.emp), v.desde, v.hasta, v.medio ? (v.franja === 'tarde' ? 'Tarde' : 'Mañana') : '',
    v.dias, ORIGEN[v.origen], ESTADO[v.estado], hoy_(), v.estado === 'pendiente' ? '' : hoy_(), ''];
}
function crearVac_(v) { hoja_(HOJA.vac).appendRow(filaVac_(v)); }
/** Guarda unas vacaciones aprobadas repartidas entre años si hace falta. Devuelve los días que pasan al año siguiente. */
function crearVacRepartida_(D, v) {
  const trozos = repartirAnios_(D, v), a = v.anio || Number(v.desde.slice(0, 4));
  trozos.forEach((t, i) => crearVac_(Object.assign(t, { id: i ? nuevoId_('V') : v.id })));
  return trozos.filter(t => t.anio > a).reduce((s, t) => s + t.dias, 0);
}
function laborablesLista_(desde, hasta, festivos) {
  const fs = new Set(festivos.map(f => f.fecha)), out = [];
  for (let s = desde; s <= hasta; s = sumar_(s, 1)) { const w = new Date(s + 'T00:00:00Z').getUTCDay(); if (w > 0 && w < 6 && !fs.has(s)) out.push(s); }
  return out;
}
/**
 * Un año nunca se queda en negativo: si al empleado ya no le quedan días de ese año, lo que falta
 * cuenta como días adelantados del año siguiente (las mismas fechas, apuntadas al año siguiente).
 * Si le queda medio día, ese día se parte: la mañana para este año y la tarde para el siguiente.
 */
/** Parte unas vacaciones: los primeros "cuantos" días laborables cuentan para anioA y el resto para anioB (medio día si hace falta). */
function partirDias_(D, base, cuantos, anioA, anioB) {
  if (cuantos >= base.dias) return [Object.assign({}, base, { anio: anioA })];
  if (cuantos <= 0 || base.medio) return [Object.assign({}, base, { anio: anioB })];
  const L = laborablesLista_(base.desde, base.hasta, D.festivos);
  const k = Math.floor(cuantos), partir = cuantos - k >= 0.5, trozos = [];
  if (k > 0) trozos.push(Object.assign({}, base, { anio: anioA, hasta: L[k - 1], medio: false, franja: null, dias: k }));
  if (partir) {
    trozos.push(Object.assign({}, base, { anio: anioA, desde: L[k], hasta: L[k], medio: true, franja: 'mañana', dias: 0.5 }));
    trozos.push(Object.assign({}, base, { anio: anioB, desde: L[k], hasta: L[k], medio: true, franja: 'tarde', dias: 0.5 }));
  }
  const resto = L.slice(k + (partir ? 1 : 0));
  if (resto.length) trozos.push(Object.assign({}, base, { anio: anioB, desde: resto[0], hasta: base.hasta, medio: false, franja: null, dias: resto.length }));
  return trozos;
}
const num_ = x => String(x).replace('.', ',');
/** Cuántos días del año siguiente puede adelantar aún: tope CFG.MAX_ADELANTO (contando los ya adelantados) y sin pasar de los que tiene libres ese año. */
function margenAdelanto_(D, id, anio) {
  const ya = D.vac.filter(v => v.emp === id && v.anio === anio + 1 && Number(v.desde.slice(0, 4)) === anio && v.origen !== 'regalo' &&
    (v.estado === 'pendiente' || v.estado === 'aprobada')).reduce((x, v) => x + v.dias, 0);
  const libres = Math.max(0, saldo_(D, id, anio + 1).pedir);
  return { ya, max: Math.max(0, Math.min(CFG.MAX_ADELANTO - ya, libres)) };
}
/** Días del año anterior que el empleado aún puede gastar (lo que le queda libre, sin lo ya pedido). */
function quedanAnterior_(D, id, anio) {
  const a = anio - 1;
  if (a < CFG.ANIO_INICIO || (a === CFG.ANIO_INICIO && D.inicial[id] == null)) return 0;
  return Math.max(0, saldo_(D, id, a).pedir);
}
function repartirAnios_(D, v) {
  const a = v.anio || Number(v.desde.slice(0, 4));
  const base = Object.assign({}, v, { anio: a });
  if (v.origen === 'regalo' || !(v.dias > 0)) return [base];
  if (a === CFG.ANIO_INICIO && D.inicial[v.emp] == null) return [base];   // sin los días de arranque cargados no se sabe cuántos quedan
  const s = saldo_(D, v.emp, a), quedan = Math.max(0, s.total - s.fijos - s.pedidos);
  return partirDias_(D, base, quedan, a, a + 1);
}
const textoAdelanto_ = (n, a) => n ? ' (' + (n === 0.5 ? 'medio día cuenta' : n === 1 ? '1 día cuenta' : String(n).replace('.', ',') + ' días cuentan') + ' para ' + a + ' porque ya no le quedan de ' + (a - 1) + ')' : '';

function crearAus_(a) {
  const t = a.tipo;
  hoja_(HOJA.aus).appendRow([a.id, Number(a.desde.slice(0, 4)), a.emp, nombre_(a.emp), TIPO[t], a.desde, a.hasta || '',
    t === 'retraso' ? "'" + a.prevista : '', t === 'retraso' ? "'" + a.llegada : '', t === 'retraso' ? minutos_(a.prevista, a.llegada) : '',
    t === 'horas' ? "'" + a.salida : '', t === 'horas' ? "'" + a.vuelta : '', t === 'horas' ? a.categoria : '', a.motivo || '',
    t === 'horas' ? (a.origen === 'empleado' ? 'Sí' : 'No') : '', t === 'horas' ? (a.visto ? 'Sí' : 'No') : '', hoy_()]);
}
function minutos_(p, l) { const [a, b] = p.split(':').map(Number), [c, d] = l.split(':').map(Number); return (c * 60 + d) - (a * 60 + b); }
function borrarFila_(nombre, id) { const r = buscar_(nombre, id); r.hoja.deleteRow(r.f.fila); return r.f; }
function texto_(s, max) { return String(s || '').trim().slice(0, max || 300); }
function fechaValida_(s) { if (!/^\d{4}-\d{2}-\d{2}$/.test(String(s))) throw new Error('Fecha no válida.'); return s; }
function horaValida_(s) { if (!/^\d{2}:\d{2}$/.test(String(s))) throw new Error('Hora no válida.'); return s; }

/* ================= Acciones del empleado ================= */

const EMP_ = {
  estado(ses) {
    const D = leerTodo_(), id = ses.id, yo = D.empleados.find(e => e.id === id);
    if (!yo || !yo.activo) throw new Error('Este usuario ya no tiene acceso a la app.');
    const conductor = conductores_().indexOf(id) >= 0;
    return { hoy: hoy_(), cfg: CFG, festivos: D.festivos, modulos: { nominas: nominasListas_(), viajes: conductor, gasoil: conductor, repostar: conductor }, viajes: conductor ? viajesDe_(id) : [], notis: notificacionesDe_(id),
      empleados: [{ id: yo.id, nombre: yo.nombre, pinCambiado: yo.pinCambiado, activo: true, horario: yo.horario }],
      registro: yo.horario ? leerRegistro_(sumar_(hoy_(), -70)).filter(r => r.emp === id) : [],
      inicial: D.inicial[id] != null ? { [id]: D.inicial[id] } : {},
      vac: D.vac.filter(v => v.emp === id), extras: D.extras.filter(x => x.emp === id),
      aus: D.aus.filter(a => a.emp === id && a.tipo === 'horas' && a.origen === 'empleado') };
  },
  cambiarPin(ses, p) {
    const pin = String(p.pin || '');
    if (!/^\d{4,8}$/.test(pin)) throw new Error('El PIN tiene que tener entre 4 y 8 cifras, solo números.');
    if (pin === CFG.PIN_PROV) throw new Error('No puedes usar el PIN provisional. Elige otro.');
    const r = buscar_(HOJA.emp, ses.id);
    r.hoja.getRange(r.f.fila, 4, 1, 2).setValues([[hash_(pin), 'Sí']]);
  },
  pedir(ses, p) {
    const D = leerTodo_(), desde = fechaValida_(p.desde), hasta = p.medio ? desde : fechaValida_(p.hasta || p.desde);
    const franja = p.medio ? (p.franja === 'tarde' ? 'tarde' : 'mañana') : null;
    const dias = calcularDias_(desde, hasta, !!p.medio, D.festivos);
    if (desde < hoy_()) throw new Error('No puedes pedir días que ya han pasado.');
    if (solapa_(D, ses.id, desde, hasta, franja)) throw new Error('Ya tienes vacaciones o una solicitud en esas fechas.');
    const anio = Number(desde.slice(0, 4)), s = saldo_(D, ses.id, anio), propios = Math.max(0, s.pedir);
    // sin días suficientes de este año: puede adelantar días del año siguiente, con un tope (CFG.MAX_ADELANTO)
    if (dias > propios) {
      const m = margenAdelanto_(D, ses.id, anio);
      if (dias > propios + m.max) throw new Error((propios ? 'Solo te quedan ' + num_(propios) + ' días de ' + anio + '. ' : 'No te quedan días de ' + anio + '. ') +
        (m.max > 0 ? 'Puedes adelantar como mucho ' + num_(m.max) + ' de ' + (anio + 1) + '.' : 'Ya no puedes adelantar más días de ' + (anio + 1) + ' (el tope es ' + CFG.MAX_ADELANTO + ').'));
    }
    // reparto: primero lo que queda del año anterior, luego los de este año y, si no llegan, días adelantados del siguiente
    const base = { emp: ses.id, desde, hasta, medio: !!p.medio, franja, dias, origen: 'empleado', estado: 'pendiente' };
    let previos = quedanAnterior_(D, ses.id, anio);
    const trozos = [];
    partirDias_(D, base, propios, anio, anio + 1).forEach(t => {
      if (t.anio !== anio || previos <= 0) { trozos.push(t); return; }
      partirDias_(D, t, previos, anio - 1, anio).forEach(x => { if (x.anio < anio) previos -= x.dias; trozos.push(x); });
    });
    trozos.forEach(t => crearVac_(Object.assign(t, { id: nuevoId_('V') })));
    const delAnterior = trozos.filter(t => t.anio < anio).reduce((x, t) => x + t.dias, 0);
    const adelantados = trozos.filter(t => t.anio > anio).reduce((x, t) => x + t.dias, 0);
    avisar_('admin', 'Nueva solicitud de vacaciones', nombreCorto_(ses.id) + ': ' + periodo_(desde, hasta, franja) + ' (' + diasTexto_(dias) +
      (delAnterior ? ', ' + (delAnterior === dias ? 'todos' : num_(delAnterior)) + ' de los que le quedaban de ' + (anio - 1) : '') +
      (adelantados ? ', ' + (adelantados === dias ? 'todos' : num_(adelantados)) + ' adelantados de ' + (anio + 1) : '') + ')');
    return { delAnterior, anioAnterior: anio - 1, adelantados, anioSiguiente: anio + 1 };
  },
  anular(ses, p) {
    const r = buscar_(HOJA.vac, p.id);
    if (r.f[2] !== ses.id || r.f[9] !== ESTADO.pendiente) throw new Error('Solo puedes anular tus solicitudes pendientes.');
    r.hoja.deleteRow(r.f.fila);
  },
  aviso(ses, p) {
    const desde = fechaValida_(p.desde), salida = horaValida_(p.salida), vuelta = horaValida_(p.vuelta);
    if (minutos_(salida, vuelta) <= 0) throw new Error('La hora de vuelta tiene que ser posterior a la de salida.');
    if (desde < hoy_()) throw new Error('Ese día ya ha pasado.');
    crearAus_({ id: nuevoId_('A'), emp: ses.id, tipo: 'horas', desde, hasta: desde, salida, vuelta,
      categoria: p.categoria === 'Otro motivo' ? 'Otro motivo' : 'Cita médica', motivo: texto_(p.motivo), origen: 'empleado', visto: false });
    avisar_('admin', 'Aviso de cita', nombreCorto_(ses.id) + ' sale el ' + fechaCorta_(desde) + ' de ' + salida + ' a ' + vuelta);
  },
  registrarAviso(ses, p) { guardarDispositivo_(p.fcm, ses.id); },
  fichar(ses, p) {
    const yo = tabla_(HOJA.emp).filas.find(f => f[0] === ses.id);
    if (!yo || String(yo[9] || '').trim() !== 'Sí') throw new Error('No tienes acceso al registro horario.');
    const ahora = new Date(), fecha = hoy_(), hora = Utilities.formatDate(ahora, zona_(), 'HH:mm');
    const t = tabla_(hojaRegistro_().getName());
    const abiertos = t.filas.filter(f => f[2] === ses.id && !hora_(f[6])).sort((a, b) => (fecha_(b[4]) + hora_(b[5])).localeCompare(fecha_(a[4]) + hora_(a[5])));
    const abiertoHoy = abiertos.find(f => fecha_(f[4]) === fecha);
    if (p.tipo === 'salida') {
      if (!abiertoHoy) throw new Error('No tienes ninguna entrada abierta hoy. Ficha primero la entrada.');
      if (minutos_(hora_(abiertoHoy[5]), hora) < 1) throw new Error('Acabas de fichar la entrada. Espera un minuto para fichar la salida.');
      t.hoja.getRange(abiertoHoy.fila, 7, 1, 2).setValues([["'" + hora, horas_(hora_(abiertoHoy[5]), hora, fecha)]]);
      return { hora };
    }
    if (abiertoHoy) throw new Error('Ya tienes una entrada abierta desde las ' + hora_(abiertoHoy[5]) + '. Ficha la salida.');
    t.hoja.appendRow([nuevoId_('R'), Number(fecha.slice(0, 4)), ses.id, nombre_(ses.id), fecha, "'" + hora, '', '', ORIGEN_REG.movil, '', fecha, '']);
    return { hora };
  },
  /** El conductor apunta cuándo sale de viaje y cuándo vuelve. Vale la hora del servidor. */
  /** Matrículas y últimos km, para la pantalla de salida y de vuelta. */
  viajesDatos(ses) {
    if (conductores_().indexOf(ses.id) < 0) throw new Error('No tienes activado el apartado de viajes.');
    const gas = hojaAlmacen_('Gasoil');
    return { vehiculos: vehiculos_().map(v => Object.assign(v, { km: ultimoKm_(v.mat, gas) })) };
  },
  /**
   * Salida o vuelta de un viaje, con matrícula, km y, si ha repostado, los litros (se restan del depósito en la hoja del almacén).
   * p.rid identifica el envío: si se repite (doble toque o mala cobertura) no se apunta dos veces.
   */
  viaje(ses, p) {
    if (conductores_().indexOf(ses.id) < 0) throw new Error('No tienes activado el apartado de viajes.');
    const yo = tabla_(HOJA.emp).filas.find(f => f[0] === ses.id);
    if (!yo || String(yo[5]).trim() === 'No') throw new Error('Este usuario ya no tiene acceso a la app.');
    const cache = CacheService.getScriptCache(), clave = p.rid ? 'vj:' + ses.id + ':' + String(p.rid).slice(0, 60) : '';
    if (clave && cache.get(clave)) return JSON.parse(cache.get(clave));
    const ahora = new Date(), hora = Utilities.formatDate(ahora, zona_(), 'HH:mm'), h = hojaViajes_();
    const abierto = tabla_(HOJA.via).filas.filter(f => f[2] === ses.id && String(f[5]).trim() === '').pop();
    if (p.tipo === 'quitar') {
      if (!abierto) throw new Error('No tienes ningún viaje abierto.');
      if (!esFecha_(abierto[4]) || ahora.getTime() - abierto[4].getTime() > MIN_QUITAR_VIAJE * 60000) throw new Error('Ya han pasado más de ' + MIN_QUITAR_VIAJE + ' minutos. Pide a la oficina que lo corrija.');
      if (Number(abierto[9]) > 0) quitarRepostaje_(marcaViaje_(abierto[0], 'salida'));
      h.deleteRow(abierto.fila);
      return { hora, borrado: true };
    }
    if (p.tipo !== 'salida' && p.tipo !== 'vuelta') throw new Error('Acción no válida.');
    const salida = p.tipo === 'salida';
    if (salida && abierto) throw new Error('Ya tienes un viaje abierto. Pulsa «He vuelto».');
    if (!salida && !abierto) throw new Error('No tienes ningún viaje abierto.');
    if (p.km == null) throw new Error('La app de tu móvil está sin actualizar. Ciérrala del todo y vuelve a abrirla.');

    // se vuelve con el mismo vehículo con el que se salió; solo se pregunta si el viaje se abrió en el panel, sin matrícula
    const v = !salida && abierto[7] ? { mat: String(abierto[7]) } : vehiculos_().find(x => claveMat_(x.mat) === claveMat_(p.matricula));
    if (!v) throw new Error('Elige la matrícula del vehículo.');
    const km = Number(p.km), litros = p.reposta ? Number(p.litros) : 0;
    if (!(km > 0 && km < 3000000) || Math.floor(km) !== km) throw new Error('Pon los km del vehículo, sin decimales.');
    if (p.reposta && !(litros > 0 && litros <= MAX_LITROS)) throw new Error('Pon los litros repostados (hasta ' + MAX_LITROS + ').');
    const gas = hojaAlmacen_('Gasoil');
    if (!p.confirmado) {
      const dudas = dudasVehiculo_(gas, v.mat, km, litros, ahora, 'pon que no has repostado');
      if (dudas.length) return { confirmar: dudas.join(' ') };
    }

    let id, previo = null;
    if (salida) {
      id = nuevoId_('J');
      h.appendRow([id, Number(hoy_().slice(0, 4)), ses.id, yo[1], ahora, '', ahora, v.mat, km, litros || '', '', '']);
    } else {
      id = abierto[0];
      previo = [abierto[5], abierto[7] || '', abierto[10] || '', abierto[11] || ''];
      h.getRange(abierto.fila, 6).setValue(ahora);
      if (!previo[1]) h.getRange(abierto.fila, 8).setValue(v.mat);
      h.getRange(abierto.fila, 11, 1, 2).setValues([[km, litros || '']]);
    }
    if (litros) {
      try { apuntarRepostaje_(gas, { fecha: ahora, conductor: yo[1], mat: v.mat, km, litros, marca: marcaViaje_(id, p.tipo) }); }
      catch (e) {
        // sin el repostaje no se deja el viaje a medias: se deshace y el conductor lo vuelve a intentar
        const f = tabla_(HOJA.via).filas.find(x => x[0] === id);
        if (f && salida) h.deleteRow(f.fila);
        else if (f) { h.getRange(f.fila, 6).setValue(previo[0]); h.getRange(f.fila, 8).setValue(previo[1]); h.getRange(f.fila, 11, 1, 2).setValues([[previo[2], previo[3]]]); }
        console.warn('Repostaje: ' + e.message);
        throw new Error('No se ha podido apuntar el gasoil y no se ha guardado nada. Vuelve a probar.');
      }
    }
    // La jornada (registro horario) la pasa el Panel de producción a partir de este viaje
    const res = { hora, litros };
    if (clave) cache.put(clave, JSON.stringify(res), 21600);
    return res;
  },
  /** Solo las nóminas de quien ha entrado: nunca se manda nada de otro empleado. */
  /** El trabajador ha abierto una notificación. */
  notifLeer(ses, p) {
    const e = envio_(p.id, ses.id);
    if (!e.f[5]) e.hoja.getRange(e.f.fila, 6).setValue(new Date());
  },
  /** Firma «recibido y leído» con su PIN. Se guarda la huella del texto que ha visto. */
  notifFirmar(ses, p) {
    const e = envio_(p.id, ses.id), a = e.aviso;
    if (e.f[6]) return {};
    if (!a.firma) throw new Error('Esta notificación no hay que firmarla.');
    if (a.retirada) throw new Error('La oficina ha retirado esta notificación.');
    if (huella_(a.titulo, a.texto) !== a.huella || p.huella !== a.huella) throw new Error('El texto no coincide con el que se envió. Cierra la app, ábrela otra vez y, si sigue igual, avisa a la oficina.');
    const cache = CacheService.getScriptCache(), clave = 'f:' + ses.id, fallos = Number(cache.get(clave) || 0);
    if (fallos >= CFG.INTENTOS) throw new Error('Demasiados intentos. Espera 15 minutos y vuelve a probar.');
    const yo = tabla_(HOJA.emp).filas.find(f => f[0] === ses.id);
    if (!yo || String(yo[5]).trim() === 'No') throw new Error('Este usuario ya no tiene acceso a la app.');
    if (String(yo[4]).trim() !== 'Sí') throw new Error('Primero tienes que elegir tu propio PIN.');
    if (!pinOk_(yo[3], String(p.pin || ''))) { cache.put(clave, String(fallos + 1), 900); throw new Error('El PIN no es correcto.'); }
    cache.remove(clave);
    const ahora = new Date();
    e.hoja.getRange(e.f.fila, 6, 1, 4).setValues([[e.f[5] || ahora, ahora, DECLARACION, a.huella]]);
    COLA_PDF_.push(String(e.f[0]));
  },
  /** Repostaje sin viaje (por adelantado). p.quitar deshace el que se acaba de apuntar. */
  repostar(ses, p) {
    if (conductores_().indexOf(ses.id) < 0) throw new Error('No tienes activado el apartado de viajes.');
    const yo = tabla_(HOJA.emp).filas.find(f => f[0] === ses.id);
    if (!yo || String(yo[5]).trim() === 'No') throw new Error('Este usuario ya no tiene acceso a la app.');
    const ahora = new Date(), gas = hojaAlmacen_('Gasoil');
    if (p.quitar) {
      const marca = marcaRepostaje_(ses.id, p.quitar), f = filasGasoil_(gas).find(x => x[8] === marca);
      if (!f) throw new Error('Ese repostaje ya no está apuntado.');
      if (!esFecha_(f[0]) || ahora.getTime() - f[0].getTime() > MIN_QUITAR_VIAJE * 60000) throw new Error('Ya han pasado más de ' + MIN_QUITAR_VIAJE + ' minutos. Pide a la oficina que lo corrija.');
      quitarRepostaje_(marca);
      return {};
    }
    const cache = CacheService.getScriptCache(), clave = p.rid ? 'rp:' + ses.id + ':' + String(p.rid).slice(0, 60) : '';
    if (clave && cache.get(clave)) return JSON.parse(cache.get(clave));
    hojaViajes_();
    if (tabla_(HOJA.via).filas.some(f => f[2] === ses.id && String(f[5]).trim() === '')) throw new Error('Estás de viaje. Apunta el gasoil al pulsar «He vuelto».');
    const v = vehiculos_().find(x => claveMat_(x.mat) === claveMat_(p.matricula));
    if (!v) throw new Error('Elige la matrícula del vehículo.');
    const km = Number(p.km), litros = Number(p.litros);
    if (!(km > 0 && km < 3000000) || Math.floor(km) !== km) throw new Error('Pon los km del vehículo, sin decimales.');
    if (!(litros > 0 && litros <= MAX_LITROS)) throw new Error('Pon los litros repostados (hasta ' + MAX_LITROS + ').');
    if (!p.confirmado) {
      const dudas = dudasVehiculo_(gas, v.mat, km, litros, ahora, 'no lo apuntes otra vez');
      if (dudas.length) return { confirmar: dudas.join(' ') };
    }
    const id = nuevoId_('G'), marca = marcaRepostaje_(ses.id, id);
    try { apuntarRepostaje_(gas, { fecha: ahora, conductor: yo[1], mat: v.mat, km, litros, marca }); }
    catch (e) { console.warn('Repostaje: ' + e.message); try { quitarRepostaje_(marca); } catch (e2) {} throw new Error('No se ha podido apuntar el gasoil. Vuelve a probar.'); }
    const res = { id, litros, mat: v.mat, hora: Utilities.formatDate(ahora, zona_(), 'HH:mm') };
    if (clave) cache.put(clave, JSON.stringify(res), 21600);
    return res;
  },
  nominas(ses) {
    comprobarNominas_();
    const mias = nominasDe_(ses.id), lim = limiteNominas_(), acceso = accesoNominas_(ses.id);
    return { limite: lim, acceso: acceso || null,
      lista: mias.filter(x => acceso || x.mes >= lim).map(x => ({ id: x.id, mes: x.mes, extra: x.extra })),
      anteriores: mias.filter(x => !(x.mes >= lim)).length,
      peticiones: peticionesNominas_().filter(x => x.emp === ses.id).slice(-10).reverse().map(x => ({ id: x.id, texto: x.texto, estado: x.estado, fecha: x.fecha, hasta: x.hasta, nota: x.nota })) };
  },
  verNomina(ses, p) {
    comprobarNominas_();
    const x = nominasDe_(ses.id).find(n => n.id === String(p.id || ''));
    if (!x) throw new Error('No puedes ver esa nómina.');
    if (!(x.mes >= limiteNominas_()) && !accesoNominas_(ses.id)) throw new Error('Esa nómina tiene más de ' + NOMINAS.MESES + ' meses. Pídela al administrador.');
    return pdfNomina_(x);
  },
  pedirNominas(ses, p) {
    const texto = texto_(p.texto, 300);
    if (!texto) throw new Error('Escribe qué nóminas necesitas.');
    if (peticionesNominas_().filter(x => x.emp === ses.id && x.estado === 'pendiente').length >= 3) throw new Error('Ya tienes peticiones sin contestar. Espera a que el administrador las atienda.');
    hojaPeticionesNominas_().appendRow([nuevoId_('N'), Number(hoy_().slice(0, 4)), ses.id, nombre_(ses.id), texto, ESTADO_SNOM.pendiente, hoy_(), '', '', '']);
    avisar_('admin', 'Petición de nóminas', nombreCorto_(ses.id) + ': ' + texto);
  },
  anularAviso(ses, p) {
    const r = buscar_(HOJA.aus, p.id);
    if (r.f[2] !== ses.id || r.f[4] !== TIPO.horas || String(r.f[14]).trim() !== 'Sí' || fecha_(r.f[5]) < hoy_()) throw new Error('No puedes anular ese aviso.');
    r.hoja.deleteRow(r.f.fila);
  }
};

/* ================= Acciones del administrador ================= */

const ADMIN_ = {
  estado() {
    const D = leerTodo_();
    return Object.assign({ hoy: hoy_(), cfg: CFG, registro: leerRegistro_(sumar_(hoy_(), -400)),
      modulos: { nominas: nominasListas_(), viajesAdmin: true, notis: true }, nomPend: peticionesNominas_().filter(x => x.estado === 'pendiente').length }, D);
  },
  /** Notificaciones enviadas y quién las ha leído o firmado. */
  notificaciones() {
    const env = enviadas_(), emp = hoja_(HOJA.emp).getDataRange().getValues(), c = emp[0].map(x => String(x).trim()).indexOf('Producción');
    const todo = PropertiesService.getScriptProperties().getProperties(), con = {};
    Object.keys(todo).forEach(k => { if (k.indexOf('d:') === 0) try { con[JSON.parse(todo[k]).quien] = 1; } catch (e) {} });
    return { lista: avisos_().map(a => Object.assign(a, { envios: env.filter(f => f[1] === a.id).map(f => ({ emp: f[3], nombre: f[4], leida: momento_(f[5]), firmada: momento_(f[6]), pdf: String(f[10] || '') })) })).reverse(),
      produccion: c < 0 ? [] : emp.slice(1).filter(f => /^s[ií]$/i.test(String(f[c]).trim())).map(f => f[0]), conAvisos: Object.keys(con), borradores: borradores_() };
  },
  notifEnviar(ses, p) {
    const cache = CacheService.getScriptCache(), clave = p.rid ? 'nt:' + String(p.rid).slice(0, 60) : '';
    if (clave && cache.get(clave)) return JSON.parse(cache.get(clave));
    const titulo = String(p.titulo || '').trim(), texto = String(p.texto || '').replace(/\r/g, '').trim();
    if (!titulo || titulo.length > 100) throw new Error('Pon un título de hasta 100 letras.');
    if (!texto) throw new Error('Escribe el texto de la notificación.');
    if (/\[COMPLETAR/i.test(titulo + texto)) throw new Error('Al texto le falta algún dato: busca donde pone [COMPLETAR].');
    if (texto.length > 15000) throw new Error('El texto es demasiado largo (máximo 15.000 letras).');
    const ids = {}; (Array.isArray(p.emps) ? p.emps : []).forEach(x => { ids[String(x)] = 1; });
    const gente = tabla_(HOJA.emp).filas.filter(f => ids[f[0]]);
    if (!gente.length) throw new Error('Elige a quién se la envías.');
    if (gente.length !== Object.keys(ids).length || gente.some(f => String(f[5]).trim() === 'No')) throw new Error('Alguna de las personas ya no está en plantilla. Cierra y vuelve a abrir la app.');
    const id = nuevoId_('N'), ahora = new Date(), huella = huella_(titulo, texto), h = hojaNotif_(), he = hojaEnviadas_();
    // primero los destinatarios y al final la notificación: si algo falla a medias, no le aparece a nadie
    he.getRange(he.getLastRow() + 1, 1, gente.length, 11).setValues(gente.map(f => [nuevoId_('E'), id, "'" + titulo, f[0], f[1], '', '', '', '', '', '']));
    h.appendRow([id, ahora, "'" + titulo, "'" + texto, p.firma ? 'Sí' : 'No', huella, '']);
    gente.forEach(f => avisar_(f[0], p.firma ? 'Tienes algo por firmar' : 'Notificación de la empresa', titulo));
    const res = { id, personas: gente.length };
    if (clave) cache.put(clave, JSON.stringify(res), 21600);
    return res;
  },
  /** Guarda en Drive los PDF firmados que falten (de ocho en ocho, para no agotar el tiempo). */
  notifPdfs(ses, p) { return guardarPdfs_(null, 8); },
  notifRecordar(ses, p) {
    const a = avisos_().find(x => x.id === p.id);
    if (!a || a.retirada) throw new Error('Esa notificación ya no está activa.');
    const cache = CacheService.getScriptCache();
    if (cache.get('nr:' + a.id)) throw new Error('Acabas de mandar un recordatorio. Espera 10 minutos.');
    const activos = tabla_(HOJA.emp).filas.filter(f => String(f[5]).trim() !== 'No').map(f => f[0]);
    const faltan = enviadas_().filter(f => f[1] === a.id && !f[a.firma ? 6 : 5] && activos.indexOf(f[3]) >= 0);
    if (!faltan.length) throw new Error('No falta nadie.');
    const h = hojaEnviadas_(), ahora = new Date();
    faltan.forEach(f => { h.getRange(f.fila, 10).setValue(ahora); avisar_(f[3], a.firma ? 'Te falta una firma' : 'Te falta leer una notificación', a.titulo); });
    cache.put('nr:' + a.id, '1', 600);
    return { personas: faltan.length };
  },
  /** Deja de verla quien no la haya firmado. No se borra nada. */
  notifRetirar(ses, p) { const r = buscar_(HOJA.not, p.id); if (!r.f[6]) r.hoja.getRange(r.f.fila, 7).setValue(new Date()); },
  registroAcceso(ses, p) { const r = buscar_(HOJA.emp, p.emp); r.hoja.getRange(r.f.fila, 10).setValue(p.si ? 'Sí' : 'No'); },
  registroGuardar(ses, p) {
    const fecha = fechaValida_(p.fecha), entrada = horaValida_(p.entrada), salida = p.salida ? horaValida_(p.salida) : '';
    const nota = texto_(p.nota);
    if (p.id) {
      const r = buscar_(HOJA.reg, p.id), antes = [hora_(r.f[5]), hora_(r.f[6])];
      const cambio = 'Antes: ' + antes[0] + '–' + (antes[1] || 'sin salida');
      const notaFinal = [String(r.f[9] || ''), cambio, nota].filter(Boolean).join(' · ');
      r.hoja.getRange(r.f.fila, 5, 1, 8).setValues([[fecha, "'" + entrada, salida ? "'" + salida : '', salida ? horas_(entrada, salida, fecha) : '',
        ORIGEN_REG.corregido, notaFinal, r.f[10], hoy_()]]);
    } else {
      hojaRegistro_().appendRow([nuevoId_('R'), Number(fecha.slice(0, 4)), p.emp, nombre_(p.emp), fecha, "'" + entrada, salida ? "'" + salida : '',
        salida ? horas_(entrada, salida, fecha) : '', ORIGEN_REG.admin, nota, hoy_(), '']);
    }
  },
  registroBorrar(ses, p) { borrarFila_(HOJA.reg, p.id); },
  /** Todos los viajes del último año, con las matrículas y lo que queda en el depósito. Si el almacén falla, los viajes se ven igual. */
  viajesAdmin() {
    const desde = sumar_(hoy_(), -400), r = { viajes: [], repostajes: [], vehiculos: [], deposito: null, almacen: true };
    if (SpreadsheetApp.getActive().getSheetByName(HOJA.via)) r.viajes = tabla_(HOJA.via).filas.map(datosViaje_).filter(v => !v.salida || v.salida.slice(0, 10) >= desde);
    try {
      const gas = hojaAlmacen_('Gasoil');
      r.vehiculos = vehiculos_(); r.deposito = Math.round(litrosDeposito_(gas) * 10) / 10;
      r.repostajes = filasGasoil_(gas).filter(sueltoGasoil_).map(datosRepostaje_).filter(x => !x.fecha || x.fecha.slice(0, 10) >= desde);
    } catch (e) { r.almacen = false; }
    return r;
  },
  /** Corrige un viaje (p.id) o añade uno que se olvidó. Los repostajes del depósito se ajustan solos. */
  viajeGuardar(ses, p) {
    const cache = CacheService.getScriptCache(), clave = p.rid ? 'vg:' + String(p.rid).slice(0, 60) : '';
    if (clave && cache.get(clave)) return {};
    const h = hojaViajes_(), filas = tabla_(HOJA.via).filas, f = p.id ? filas.find(x => String(x[0]) === String(p.id)) : null;
    if (p.id && !f) throw new Error('Ese viaje ya no existe. Vuelve a abrir el apartado.');
    const antes = f ? datosViaje_(f) : null;
    if (f && p.firma !== firmaViaje_(antes)) throw new Error('Este viaje ha cambiado mientras lo corregías. Pulsa Cancelar y ábrelo otra vez.');
    const emp = f ? String(f[2]) : String(p.emp || ''), nombre = f ? f[3] : nombre_(emp);
    if (!nombre) throw new Error('Elige el empleado.');

    const salida = fechaHora_(p.salida, 'salida'), vuelta = p.vuelta ? fechaHora_(p.vuelta, 'vuelta') : null, limite = Date.now() + 5 * 60000;
    if (salida.getTime() > limite || (vuelta && vuelta.getTime() > limite)) throw new Error('No puedes poner una hora que todavía no ha llegado.');
    if (vuelta && vuelta.getTime() <= salida.getTime()) throw new Error('La vuelta tiene que ser después de la salida.');
    const ini = momento_(salida), fin = vuelta ? momento_(vuelta) : '9';
    const pisa = filas.map(datosViaje_).find(v => v.emp === emp && (!f || v.id !== antes.id) && v.salida && v.salida < fin && ini < (v.vuelta || '9'));
    if (pisa) throw new Error('Se pisa con otro viaje suyo: salida el ' + fechaCorta_(pisa.salida) + ' a las ' + pisa.salida.slice(11) + (pisa.vuelta ? '.' : ', sin vuelta.'));

    const num = (x, que, max, entero) => { if (x === '' || x == null) return 0; const n = Number(x); if (!(n >= 0 && n <= max) || (entero && Math.floor(n) !== n)) throw new Error('Revisa ' + que + '.'); return n; };
    const km1 = num(p.km1, 'los km de salida', 2999999, true), km2 = num(p.km2, 'los km de vuelta', 2999999, true);
    const l1 = num(p.l1, 'los litros de la salida (hasta ' + MAX_LITROS + ')', MAX_LITROS), l2 = num(p.l2, 'los litros de la vuelta (hasta ' + MAX_LITROS + ')', MAX_LITROS);
    let mat = texto_(p.mat, 20);
    if (mat && !(antes && mat === antes.mat)) { const v = vehiculos_().find(x => claveMat_(x.mat) === claveMat_(mat)); if (!v) throw new Error('Elige una matrícula de la lista.'); mat = v.mat; }
    if (!mat && (km1 || km2 || l1 || l2)) throw new Error('Elige la matrícula del vehículo.');
    if ((l1 && !km1) || (l2 && !km2)) throw new Error('Para apuntar un repostaje hacen falta también los km.');
    if (!vuelta && (km2 || l2)) throw new Error('Has puesto km o litros de la vuelta, pero falta la hora de vuelta.');
    if (km1 && km2 && km2 < km1) throw new Error('Los km de vuelta no pueden ser menos que los de salida.');
    if (!p.confirmado) {
      const dudas = [];
      if (km1 && km2 && km2 - km1 > 5000) dudas.push('Salen ' + miles_(km2 - km1) + ' km en un solo viaje.');
      [l1, l2].forEach(l => { if (l > 200) dudas.push('Has puesto ' + num_(l) + ' litros.'); });
      if (dudas.length) return { confirmar: dudas.join(' ') };
    }

    const id = f ? antes.id : nuevoId_('J'), ahora = { id, emp, nombre, salida: ini, vuelta: vuelta ? fin : '', mat, km1, l1, km2, l2 };
    if (f && firmaViaje_(ahora) === firmaViaje_(antes)) return { igual: true };
    const cambio = cambiosViaje_(antes, ahora), nota = Utilities.formatDate(new Date(), zona_(), 'dd/MM/yyyy') + ' · ' + (f ? 'Antes: ' + cambio : 'Apuntado por el administrador');
    if (String(h.getRange(1, 13).getValue() || '') !== 'Correcciones') h.getRange(1, 13).setValue('Correcciones').setFontWeight('bold');
    // si la hora no se ha tocado se deja la original, con sus segundos
    const fila = [id, Number(ini.slice(0, 4)), emp, nombre, antes && antes.salida === ini ? f[4] : salida, vuelta ? (antes && antes.vuelta === fin ? f[5] : vuelta) : '',
      f ? f[6] : new Date(), mat, km1 || '', l1 || '', km2 || '', l2 || '', [f ? String(f[12] || '') : '', nota].filter(Boolean).join('\n').slice(-3000)];
    const deshacer = ajustarRepostajes_(antes, ahora, { salida, vuelta });
    try { if (f) h.getRange(f.fila, 1, 1, 13).setValues([fila]); else h.appendRow(fila); }
    catch (e) { deshacer(); console.warn('Viaje: ' + e.message); throw new Error('No se ha podido guardar el viaje. Vuelve a probar.'); }
    if (clave) cache.put(clave, '1', 21600);
    return {};
  },
  /** Corrige o borra un repostaje sin viaje (del móvil o de la tablet). Los de un viaje se cambian en el viaje. */
  repostajeGuardar(ses, p) {
    const gas = hojaAlmacen_('Gasoil'), f = filaRepostaje_(gas, p), antes = datosRepostaje_(f);
    let mat = texto_(p.mat, 20);
    if (mat !== antes.mat) { const v = vehiculos_().find(x => claveMat_(x.mat) === claveMat_(mat)); if (!v) throw new Error('Elige una matrícula de la lista.'); mat = v.mat; }
    const km = Number(p.km), litros = Number(p.litros);
    if (!(km > 0 && km < 3000000) || Math.floor(km) !== km) throw new Error('Pon los km del vehículo, sin decimales.');
    if (!(litros > 0 && litros <= MAX_LITROS)) throw new Error('Pon los litros repostados (hasta ' + MAX_LITROS + ').');
    if (litros > 200 && litros !== antes.litros && !p.confirmado) return { confirmar: 'Has puesto ' + num_(litros) + ' litros.' };
    if (mat === antes.mat && km === antes.km && litros === antes.litros) return { igual: true };
    const nota = 'Corregido el ' + Utilities.formatDate(new Date(), zona_(), 'dd/MM/yyyy') + '. Antes: ' + antes.mat + ', ' + miles_(antes.km) + ' km, ' + num_(antes.litros) + ' l';
    try { gas.getRange(f.fila, 4, 1, 3).setValues([[mat, km, litros]]); gas.getRange(f.fila, 9).setValue([String(f[8] || ''), nota].filter(Boolean).join(' · ').slice(-2000)); }
    catch (e) { console.warn('Repostaje: ' + e.message); try { gas.getRange(f.fila, 4, 1, 3).setValues([[f[3], f[4], f[5]]]); } catch (e2) {} throw new Error('No se ha podido cambiar el repostaje. Vuelve a probar.'); }
    return {};
  },
  repostajeBorrar(ses, p) {
    const gas = hojaAlmacen_('Gasoil'), f = filaRepostaje_(gas, p);
    gas.getRange(f.fila, 1, 1, 6).setValues([['', '', '', '', '', '']]);
    gas.getRange(f.fila, 9).setValue('');
  },
  viajeBorrar(ses, p) {
    const r = buscar_(HOJA.via, p.id), antes = datosViaje_(r.f);
    if (p.firma !== firmaViaje_(antes)) throw new Error('Este viaje ha cambiado mientras lo corregías. Pulsa Cancelar y ábrelo otra vez.');
    const deshacer = ajustarRepostajes_(antes, Object.assign({}, antes, { l1: 0, l2: 0 }), {});
    try { r.hoja.deleteRow(r.f.fila); } catch (e) { deshacer(); throw new Error('No se ha podido borrar el viaje. Vuelve a probar.'); }
  },
  aprobar(ses, p) {
    const r = buscar_(HOJA.vac, p.id), D = leerTodo_();
    const v = D.vac.find(x => x.id === String(p.id));
    let trozos = [];
    if (v) {
      // solicitudes antiguas pedidas con fechas del año nuevo: si aún le quedan días del año anterior, se gastan primero esos
      const base = Object.assign({}, v, { estado: 'aprobada' }), anioF = Number(v.desde.slice(0, 4));
      const previos = v.origen === 'empleado' && v.anio === anioF ? quedanAnterior_(D, v.emp, anioF) : 0;
      const pre = previos > 0 ? partirDias_(D, base, previos, anioF - 1, anioF) : [base];
      pre.forEach(t => { trozos = trozos.concat(repartirAnios_(D, t)); });
    }
    const pasan = trozos.filter(t => t.anio > v.anio).reduce((s, t) => s + t.dias, 0);
    const delAnterior = trozos.filter(t => t.anio < v.anio).reduce((s, t) => s + t.dias, 0);
    if (trozos.length <= 1) {
      // sin repartir (o todo pasa al año siguiente): se cambia la misma fila
      if (trozos.length && trozos[0].anio !== v.anio) r.hoja.getRange(r.f.fila, 2).setValue(trozos[0].anio);
      r.hoja.getRange(r.f.fila, 10, 1, 3).setValues([[ESTADO.aprobada, r.f[10], hoy_()]]);
    } else {
      // la solicitud se parte: la primera parte se queda en su fila y el resto va en filas nuevas
      const filas = trozos.map((t, i) => { const f = filaVac_(Object.assign(t, { id: i ? nuevoId_('V') : v.id })); f[10] = r.f[10]; return f; });
      r.hoja.getRange(r.f.fila, 1, 1, filas[0].length).setValues([filas[0]]);
      const h = hoja_(HOJA.vac);
      h.getRange(h.getLastRow() + 1, 1, filas.length - 1, filas[0].length).setValues(filas.slice(1));
    }
    avisar_(r.f[2], 'Vacaciones aprobadas', 'Te han aprobado: ' + periodo_(fecha_(r.f[4]), fecha_(r.f[5]), r.f[6] ? String(r.f[6]).toLowerCase() : null) + textoAdelanto_(pasan, (v ? v.anio : 0) + 1).replace('le quedan', 'te quedaban') +
      (delAnterior ? ' (' + String(delAnterior).replace('.', ',') + (delAnterior === 1 || delAnterior === 0.5 ? ' día se descuenta' : ' días se descuentan') + ' de los que te quedaban de ' + (v.anio - 1) + ')' : ''));
    return { pasan, anio: v ? v.anio + 1 : null, delAnterior, anioAnterior: v ? v.anio - 1 : null };
  },
  rechazar(ses, p) {
    const r = buscar_(HOJA.vac, p.id), motivo = texto_(p.motivo);
    r.hoja.getRange(r.f.fila, 10, 1, 4).setValues([[ESTADO.rechazada, r.f[10], hoy_(), motivo]]);
    avisar_(r.f[2], 'Vacaciones rechazadas', 'No se han aprobado: ' + periodo_(fecha_(r.f[4]), fecha_(r.f[5]), r.f[6] ? String(r.f[6]).toLowerCase() : null) + (motivo ? '. Motivo: ' + motivo : ''));
  },
  registrarAviso(ses, p) { guardarDispositivo_(p.fcm, 'admin'); },
  probarAviso() {
    const n = dispositivos_('admin').length;
    if (!n) throw new Error('Este usuario no tiene ningún móvil con los avisos activados.');
    const res = enviarAhora_('admin', 'Aviso de prueba', 'Si ves esto, los avisos de la app funcionan.');
    if (res.errores.length && !res.enviados) throw new Error('No se ha podido enviar: ' + res.errores[0]);
    return { enviados: res.enviados };
  },
  /** Da el mismo periodo de vacaciones a varios empleados a la vez (puentes, cierres...). */
  vacacionesVarios(ses, p) {
    const D = leerTodo_(), desde = fechaValida_(p.desde), hasta = p.medio ? desde : fechaValida_(p.hasta || p.desde);
    const franja = p.medio ? (p.franja === 'tarde' ? 'tarde' : 'mañana') : null;
    const dias = calcularDias_(desde, hasta, !!p.medio, D.festivos);
    const origen = ['admin', 'dada', 'regalo'].indexOf(p.tipo) >= 0 ? p.tipo : null;
    if (!origen) throw new Error('Elige si se descuenta o es un día regalado.');
    const emps = (p.emps || []).filter(id => D.empleados.some(e => e.id === id && e.activo));
    if (!emps.length) throw new Error('Elige al menos un empleado.');
    const filas = [], saltados = [], adelantados = [], anio = Number(desde.slice(0, 4));
    let creadas = 0;
    emps.forEach(id => {
      if (solapa_(D, id, desde, hasta, franja)) { saltados.push(nombreCorto_(id)); return; }
      const trozos = repartirAnios_(D, { emp: id, desde, hasta, medio: !!p.medio, franja, dias, origen, estado: 'aprobada' });
      trozos.forEach(t => filas.push(filaVac_(Object.assign(t, { id: nuevoId_('V') }))));
      creadas++;
      const pasan = trozos.filter(t => t.anio > anio).reduce((s, t) => s + t.dias, 0);
      if (pasan) adelantados.push(nombreCorto_(id));
      avisar_(id, origen === 'regalo' ? 'Día libre' : 'Te han dado vacaciones',
        (origen === 'regalo' ? 'Libras ' : 'Tienes vacaciones ') + periodo_(desde, hasta, franja) + (origen === 'regalo' ? '. No se descuenta de tus días.' : textoAdelanto_(pasan, anio + 1).replace('le quedan', 'te quedaban') + '.'));
    });
    if (filas.length) { const h = hoja_(HOJA.vac); h.getRange(h.getLastRow() + 1, 1, filas.length, filas[0].length).setValues(filas); }
    return { creadas, saltados, adelantados, anioSiguiente: anio + 1 };
  },
  vacacionesAprobadas(ses, p) {   // días fijos o vacaciones aprobadas antes de la app
    const D = leerTodo_(), desde = fechaValida_(p.desde), hasta = p.medio ? desde : fechaValida_(p.hasta || p.desde);
    const franja = p.medio ? (p.franja === 'tarde' ? 'tarde' : 'mañana') : null;
    const dias = calcularDias_(desde, hasta, !!p.medio, D.festivos);
    const choque = solapa_(D, p.emp, desde, hasta, franja);
    if (choque) throw new Error('Choca con otras vacaciones (' + choque.desde + ' a ' + choque.hasta + ').');
    // Días adelantados: fechas de un año que cuentan como vacaciones del año siguiente
    const anioFechas = Number(desde.slice(0, 4)), anio = Number(p.anio) || anioFechas;
    if (anio !== anioFechas && anio !== anioFechas + 1) throw new Error('Los días solo pueden contar para su año o para el siguiente.');
    const pasan = crearVacRepartida_(D, { id: nuevoId_('V'), anio, emp: p.emp, desde, hasta, medio: !!p.medio, franja, dias,
      origen: p.origen === 'admin' ? 'admin' : 'previa', estado: 'aprobada' });
    return { pasan, anio: anio + 1 };
  },
  quitarVac(ses, p) { borrarFila_(HOJA.vac, p.id); },
  extra(ses, p) {
    const dias = Number(p.dias); if (!(dias > 0)) throw new Error('Indica los días.');
    hoja_(HOJA.ext).appendRow([nuevoId_('X'), Number(p.anio), p.emp, nombre_(p.emp), dias, texto_(p.motivo), hoy_()]);
  },
  quitarExtra(ses, p) { borrarFila_(HOJA.ext, p.id); },
  inicial(ses, p) {
    const r = buscar_(HOJA.emp, p.emp);
    r.hoja.getRange(r.f.fila, 7).setValue(p.dias === '' || p.dias == null ? '' : Number(p.dias));
  },
  nuevoEmp(ses, p) {
    const dni = normDni_(p.dni), t = tabla_(HOJA.emp);
    if (t.filas.some(f => normDni_(f[2]) === dni)) throw new Error('Ya hay un empleado con ese DNI.');
    const n = t.filas.reduce((m, f) => Math.max(m, Number(String(f[0]).replace(/\D/g, '')) || 0), 0) + 1;
    const id = 'E' + String(n).padStart(2, '0');
    t.hoja.appendRow([id, texto_(p.nombre, 120).toUpperCase(), dni, "'" + CFG.PIN_PROV, 'No', 'Sí', '', '', '', 'No']);
    return { id };
  },
  resetPin(ses, p) {
    const r = buscar_(HOJA.emp, p.emp); r.hoja.getRange(r.f.fila, 4, 1, 2).setValues([["'" + CFG.PIN_PROV, 'No']]);
    limpiarSesiones_(PropertiesService.getScriptProperties(), p.emp);   // cierra sus sesiones recordadas
    borrarDispositivosDe_(p.emp);
  },
  salida(ses, p) {
    const fecha = fechaValida_(p.fecha), r = buscar_(HOJA.emp, p.emp);
    limpiarSesiones_(PropertiesService.getScriptProperties(), p.emp);
    borrarDispositivosDe_(p.emp);
    r.hoja.getRange(r.f.fila, 6).setValue('No'); r.hoja.getRange(r.f.fila, 8).setValue(fecha);
    // anula solicitudes pendientes y avisos posteriores a la salida
    const tv = tabla_(HOJA.vac); tv.filas.filter(f => f[2] === p.emp && f[9] === ESTADO.pendiente).map(f => f.fila).sort((a, b) => b - a).forEach(n => tv.hoja.deleteRow(n));
    const ta = tabla_(HOJA.aus); ta.filas.filter(f => f[2] === p.emp && f[4] === TIPO.horas && fecha_(f[5]) > fecha).map(f => f.fila).sort((a, b) => b - a).forEach(n => ta.hoja.deleteRow(n));
  },
  readmitir(ses, p) { const r = buscar_(HOJA.emp, p.emp); r.hoja.getRange(r.f.fila, 6).setValue('Sí'); r.hoja.getRange(r.f.fila, 8).setValue(''); },
  ausencia(ses, p) {
    const t = TIPO[p.tipo] ? p.tipo : null; if (!t) throw new Error('Tipo de registro no válido.');
    const a = { id: nuevoId_('A'), emp: p.emp, tipo: t, desde: fechaValida_(p.desde), hasta: p.hasta ? fechaValida_(p.hasta) : (t === 'baja' ? null : p.desde), motivo: texto_(p.motivo) };
    if (a.hasta && a.hasta < a.desde) throw new Error('La fecha final es anterior a la inicial.');
    if (t === 'retraso') { a.prevista = horaValida_(p.prevista); a.llegada = horaValida_(p.llegada); if (minutos_(a.prevista, a.llegada) <= 0) throw new Error('La hora de llegada tiene que ser posterior a la de entrada.'); }
    if (t === 'horas') { a.salida = horaValida_(p.salida); a.vuelta = horaValida_(p.vuelta); a.hasta = a.desde; a.categoria = p.categoria === 'Otro motivo' ? 'Otro motivo' : 'Cita médica'; a.origen = 'admin'; a.visto = true;
      if (minutos_(a.salida, a.vuelta) <= 0) throw new Error('La hora de vuelta tiene que ser posterior a la de salida.'); }
    crearAus_(a);
  },
  quitarAus(ses, p) { borrarFila_(HOJA.aus, p.id); },
  visto(ses, p) { const r = buscar_(HOJA.aus, p.id); r.hoja.getRange(r.f.fila, 16).setValue('Sí'); },
  cerrarBaja(ses, p) { const r = buscar_(HOJA.aus, p.id); r.hoja.getRange(r.f.fila, 7).setValue(fechaValida_(p.fin)); },
  /** Cambia las fechas (y el motivo) de una baja, permiso o falta ya apuntada. Una baja puede quedar otra vez sin fecha de fin. */
  editarAus(ses, p) {
    const r = buscar_(HOJA.aus, p.id), tipo = TIPO_I[r.f[4]];
    if (['baja', 'permiso', 'falta'].indexOf(tipo) < 0) throw new Error('Este registro no se puede modificar: bórralo y apúntalo de nuevo.');
    const desde = fechaValida_(p.desde);
    const hasta = p.hasta ? fechaValida_(p.hasta) : (tipo === 'baja' ? '' : desde);
    if (hasta && hasta < desde) throw new Error('La fecha final es anterior a la inicial.');
    const motivo = texto_(p.motivo);
    if ((tipo === 'falta' || tipo === 'permiso') && !motivo) throw new Error('Indica el motivo.');
    r.hoja.getRange(r.f.fila, 2).setValue(Number(desde.slice(0, 4)));
    r.hoja.getRange(r.f.fila, 6, 1, 2).setValues([[desde, hasta]]);
    r.hoja.getRange(r.f.fila, 14).setValue(motivo);
  },
  festivo(ses, p) {
    const fecha = fechaValida_(p.fecha), t = tabla_(HOJA.fest);
    if (t.filas.some(f => fecha_(f[0]) === fecha)) throw new Error('Ese día ya es festivo.');
    const n = t.hoja.getLastRow() + 1;
    t.hoja.getRange(n, 1, 1, 4).setValues([[fecha, '=YEAR(A' + n + ')', texto_(p.nombre, 120), p.ambito || 'Empresa']]);
  },
  quitarFestivo(ses, p) {
    const t = tabla_(HOJA.fest), f = t.filas.find(x => fecha_(x[0]) === p.fecha);
    if (f) t.hoja.deleteRow(f.fila);
  },
  nominas(ses, p) {
    comprobarNominas_();
    const lista = nominasAsignadas_(indiceNominas_(!!p.forzar), empleadosNominas_());
    return { limite: limiteNominas_(), actualizado: CacheService.getScriptCache().get('nomhora') || '',
      lista: lista.map(x => ({ id: x.id, mes: x.mes, extra: x.extra, nombre: x.nombre, emp: x.emp, dudoso: x.dudoso })),
      apartados: nombresApartados_(),
      alias: empleadosNominas_().filter(e => e.alias.length).map(e => ({ emp: e.id, alias: e.alias })),
      peticiones: peticionesNominas_().slice(-60).reverse() };
  },
  verNomina(ses, p) {
    comprobarNominas_();
    const x = indiceNominas_(false).find(n => n.id === String(p.id || ''));
    if (!x) throw new Error('No encuentro esa nómina. Pulsa "Buscar nóminas nuevas".');
    return pdfNomina_(x);
  },
  /** Para nóminas que no casan solas (nombre escrito distinto): se apunta en la ficha "Nombre en las nóminas". */
  nominaAsignar(ses, p) {
    const nombre = texto_(p.nombre, 120), r = buscar_(HOJA.emp, p.emp);
    if (!claveNombre_(nombre)) throw new Error('Falta el nombre de la nómina.');
    const alias = String(r.f[10] || '').split('|').map(x => x.trim()).filter(Boolean);
    const quedan = p.quitar ? alias.filter(a => claveNombre_(a) !== claveNombre_(nombre)) : alias.concat(alias.some(a => claveNombre_(a) === claveNombre_(nombre)) ? [] : [nombre]);
    if (!String(r.hoja.getRange(1, 11).getValue() || '').trim()) r.hoja.getRange(1, 11).setValue('Nombre en las nóminas');
    r.hoja.getRange(r.f.fila, 11).setValue(quedan.join(' | '));
  },
  /** Nombres que no entran en la app (ex-empleados, jubilaciones...): sus nóminas no las ve nadie y no se avisa de ellas. */
  nominaApartar(ses, p) {
    const nombre = texto_(p.nombre, 120), k = claveNombre_(nombre);
    if (!k) throw new Error('Falta el nombre.');
    const lista = nombresApartados_().filter(n => claveNombre_(n) !== k);
    if (!p.quitar) lista.push(nombre);
    PropertiesService.getScriptProperties().setProperty('NOM_APARTADOS', JSON.stringify(lista));
  },
  nominaAcceso(ses, p) {
    const r = buscar_(HOJA.snom, p.id), hasta = sumar_(hoy_(), NOMINAS.DIAS_ACCESO);
    r.hoja.getRange(r.f.fila, 6, 1, 5).setValues([[ESTADO_SNOM.acceso, r.f[6], hoy_(), hasta, texto_(p.nota)]]);
    avisar_(r.f[2], 'Nóminas anteriores', 'Ya puedes ver todas tus nóminas en la app hasta el ' + fechaCorta_(hasta) + '.');
  },
  nominaAtendida(ses, p) {
    const r = buscar_(HOJA.snom, p.id), nota = texto_(p.nota);
    r.hoja.getRange(r.f.fila, 6, 1, 5).setValues([[ESTADO_SNOM.atendida, r.f[6], hoy_(), '', nota]]);
    avisar_(r.f[2], 'Tu petición de nóminas', 'El administrador la ha atendido' + (nota ? ': ' + nota : '.'));
  }
};

/* ================= Nóminas ================= */

function carpetaNominas_() { return PropertiesService.getScriptProperties().getProperty('CARPETA_NOMINAS') || NOMINAS.CARPETA; }
/** Se marca al ejecutar "autorizar" con éxito: hasta entonces los empleados no ven el botón. */
function nominasListas_() { return PropertiesService.getScriptProperties().getProperty('NOMINAS_LISTO') === '1'; }
function comprobarNominas_() {
  if (!nominasListas_()) throw new Error('Las nóminas aún no están activadas: en Apps Script elige la función "autorizar" y pulsa Ejecutar.');
}
/** "Gutiérrez Heras, Marcial" y "MARCIAL GUTIERREZ HERAS" dan lo mismo: sin tildes, mayúsculas y palabras ordenadas. */
function claveNombre_(s) {
  return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase()
    .replace(/[^A-Z0-9]+/g, ' ').trim().split(' ').filter(Boolean).sort().join(' ');
}
/** Saca mes, si es extra y el nombre de la persona del nombre del archivo (y de sus carpetas). */
function analizarNomina_(archivo, ruta) {
  const base = String(archivo).replace(/\.pdf$/i, '').trim();
  const i = base.lastIndexOf(' - ');
  const persona = i >= 0 ? base.slice(i + 3).trim() : '';
  const cabeza = i >= 0 ? base.slice(0, i) : base;
  const todo = [cabeza].concat((ruta || []).slice().reverse());
  let mes = '';
  for (const t of todo) { const m = String(t).match(/(20\d{2})[-_ .](0[1-9]|1[0-2])/); if (m) { mes = m[1] + '-' + m[2]; break; } }
  const extra = /extra/i.test(cabeza) || (ruta || []).some(t => /extra/i.test(t));
  return { mes, extra, nombre: persona, clave: claveNombre_(persona) };
}
/** Recorre la carpeta de nóminas (sin abrir los PDF) y guarda la lista un rato. */
function indiceNominas_(forzar) {
  if (!forzar) { const g = cacheLeer_('nomidx'); if (g) return JSON.parse(g); }
  const out = [];
  const visitar = (carpeta, ruta, prof) => {
    const fs = carpeta.searchFiles('trashed = false and mimeType = "application/pdf"');
    while (fs.hasNext()) { const f = fs.next(); out.push(Object.assign({ id: f.getId() }, analizarNomina_(f.getName(), ruta))); }
    if (prof >= 4) return;
    const cs = carpeta.searchFolders('trashed = false');
    while (cs.hasNext()) { const c = cs.next(), n = c.getName(); if (/whatsapp/i.test(n)) continue; visitar(c, ruta.concat(n), prof + 1); }
  };
  visitar(DriveApp.getFolderById(carpetaNominas_()), [], 0);
  out.sort((a, b) => (b.mes + (b.extra ? 'x' : '')).localeCompare(a.mes + (a.extra ? 'x' : '')) || a.nombre.localeCompare(b.nombre));
  cacheGuardar_('nomidx', JSON.stringify(out), NOMINAS.HORAS_CACHE * 3600);
  CacheService.getScriptCache().put('nomhora', Utilities.formatDate(new Date(), zona_(), 'yyyy-MM-dd HH:mm'), NOMINAS.HORAS_CACHE * 3600);
  return out;
}
function empleadosNominas_() {
  return tabla_(HOJA.emp).filas.map(f => ({ id: f[0], nombre: f[1], alias: String(f[10] || '').split('|').map(x => x.trim()).filter(Boolean) }));
}
/** Une cada nómina con su empleado. Si el nombre no casa exacto con UNO solo, la nómina no es de nadie (nadie la ve). */
function nominasAsignadas_(indice, emps) {
  const mapa = {};
  emps.forEach(e => [e.nombre].concat(e.alias).forEach(n => {
    const k = claveNombre_(n); if (!k) return;
    mapa[k] = mapa[k] || []; if (mapa[k].indexOf(e.id) < 0) mapa[k].push(e.id);
  }));
  return indice.map(x => { const ids = (x.clave && mapa[x.clave]) || []; return Object.assign({}, x, { emp: ids.length === 1 ? ids[0] : null, dudoso: ids.length > 1 }); });
}
function nombresApartados_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('NOM_APARTADOS') || '[]'); } catch (e) { return []; } }
function nominasDe_(id) { return nominasAsignadas_(indiceNominas_(false), empleadosNominas_()).filter(x => x.emp === id); }
function limiteNominas_() {
  const h = hoy_(); let y = Number(h.slice(0, 4)), m = Number(h.slice(5, 7)) - NOMINAS.MESES;
  while (m < 1) { m += 12; y--; }
  return y + '-' + String(m).padStart(2, '0');
}
/** Fecha hasta la que el empleado puede ver también las nóminas antiguas (o '' si no). */
function accesoNominas_(id) {
  const hoy = hoy_();
  return peticionesNominas_().filter(x => x.emp === id && x.estado === 'acceso' && x.hasta >= hoy).map(x => x.hasta).sort().pop() || '';
}
/** Abre el PDF (solo después de comprobar de quién es) y lo manda dentro de la respuesta: sin enlaces públicos. */
function pdfNomina_(x) {
  const f = DriveApp.getFileById(x.id);
  if (f.isTrashed() || analizarNomina_(f.getName(), []).clave !== x.clave) {
    cacheBorrar_('nomidx');
    throw new Error('Esa nómina ha cambiado en el Drive. Vuelve a entrar en Nóminas.');
  }
  const bytes = f.getBlob().getBytes();
  if (bytes.length > 15 * 1024 * 1024) throw new Error('El PDF es demasiado grande para verlo en la app.');
  return { mes: x.mes, extra: x.extra, pdf: Utilities.base64Encode(bytes) };
}
function hojaPeticionesNominas_() {
  const ss = SpreadsheetApp.getActive();
  let h = ss.getSheetByName(HOJA.snom);
  if (!h) {
    h = ss.insertSheet(HOJA.snom);
    h.getRange(1, 1, 1, 10).setValues([['ID', 'Año', 'ID empleado', 'Empleado', 'Qué necesita', 'Estado', 'Pedida el', 'Resuelta el', 'Puede verlas hasta', 'Nota del administrador']]).setFontWeight('bold');
    h.setFrozenRows(1);
  }
  return h;
}
function peticionesNominas_() {
  if (!SpreadsheetApp.getActive().getSheetByName(HOJA.snom)) return [];
  return tabla_(HOJA.snom).filas.map(f => ({ id: String(f[0]), emp: f[2], texto: f[4] || '', estado: ESTADO_SNOM_I[f[5]] || 'pendiente',
    fecha: fecha_(f[6]), resuelta: fecha_(f[7]), hasta: fecha_(f[8]), nota: f[9] || '' }));
}
/** Cada hora: avisa a cada empleado cuando aparece una nómina suya nueva. */
function avisarNominasNuevas_() {
  if (!nominasListas_()) return;
  const pr = PropertiesService.getScriptProperties(), previo = pr.getProperty('NOM_ULTIMAS');
  const ult = JSON.parse(previo || '{}'), lim = limiteNominas_(), ahora = {};
  nominasAsignadas_(indiceNominas_(true), empleadosNominas_()).forEach(x => {
    if (!x.emp || !x.mes) return;
    const k = x.mes + (x.extra ? 'x' : '');
    if (!ahora[x.emp] || k > ahora[x.emp]) ahora[x.emp] = k;
  });
  Object.keys(ahora).forEach(e => {
    const k = ahora[e];
    if (previo && (!ult[e] || k > ult[e]) && k.slice(0, 7) >= lim) {
      try { enviarAhora_(e, 'Nómina nueva', 'Ya tienes en la app tu nómina ' + (k.length > 7 ? 'extra de ' : 'de ') + nombreMes_(k.slice(0, 7)) + '.'); } catch (err) { console.warn(err); }
    }
    ult[e] = k;
  });
  pr.setProperty('NOM_ULTIMAS', JSON.stringify(ult));
}
const MESES_LARGOS_ = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
function nombreMes_(m) { return MESES_LARGOS_[Number(m.slice(5, 7)) - 1] + ' ' + m.slice(0, 4); }

/** La caché admite textos de unos 100 KB: los largos se guardan en trozos. */
function cacheGuardar_(clave, texto, seg) {
  const c = CacheService.getScriptCache(), T = 40000, n = Math.max(1, Math.ceil(texto.length / T)), o = {};
  for (let i = 0; i < n; i++) o[clave + ':' + i] = texto.slice(i * T, (i + 1) * T);
  o[clave] = String(n);
  c.putAll(o, seg);
}
function cacheLeer_(clave) {
  const c = CacheService.getScriptCache(), n = Number(c.get(clave) || 0);
  if (!n) return null;
  const ks = []; for (let i = 0; i < n; i++) ks.push(clave + ':' + i);
  const v = c.getAll(ks); let t = '';
  for (const k of ks) { if (v[k] == null) return null; t += v[k]; }
  return t;
}
function cacheBorrar_(clave) { CacheService.getScriptCache().remove(clave); }

/* ================= Registro horario ================= */

/** Devuelve la pestaña del registro horario; si no existe, la crea con sus columnas. */
function hojaRegistro_() {
  const ss = SpreadsheetApp.getActive();
  let h = ss.getSheetByName(HOJA.reg);
  if (!h) {
    h = ss.insertSheet(HOJA.reg);
    h.getRange(1, 1, 1, 12).setValues([['ID', 'Año', 'ID empleado', 'Empleado', 'Fecha', 'Entrada', 'Salida', 'Horas', 'Origen', 'Nota', 'Registrado el', 'Modificado el']]).setFontWeight('bold');
    h.setFrozenRows(1);
  }
  return h;
}
/** Horas entre dos horas "HH:mm" (si la salida es menor, se entiende que es al día siguiente). */
// Desayuno: ese rato no cuenta como horas de trabajo, para nadie. Se aplica a los días desde «desde»; los anteriores se quedan como estaban.
const DESAYUNO = { ini: '10:30', fin: '11:00', desde: '2026-12-01' };
function horas_(entrada, salida, fecha) {
  let m = minutos_(entrada, salida); if (m < 0) m += 1440;
  if (fecha >= DESAYUNO.desde && salida > entrada) {
    const a = entrada > DESAYUNO.ini ? entrada : DESAYUNO.ini, b = salida < DESAYUNO.fin ? salida : DESAYUNO.fin;
    if (b > a) m -= minutos_(a, b);
  }
  return Math.round(m / 60 * 100) / 100;
}
/* ================= Notificaciones a los trabajadores =================
   «Notificaciones»: una fila por texto enviado. «Notificaciones enviadas»: una fila por persona, con la hora de lectura y de firma. */
const DECLARACION = 'He recibido y leído esta información';
function crearHoja_(nombre, cab, fechas) {
  const ss = SpreadsheetApp.getActive();
  let h = ss.getSheetByName(nombre);
  if (!h) {
    h = ss.insertSheet(nombre);
    h.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold');
    fechas.forEach(r => h.getRange(r).setNumberFormat('dd/mm/yyyy hh:mm'));
    h.setFrozenRows(1);
  }
  return h;
}
function hojaNotif_() { return crearHoja_(HOJA.not, ['ID', 'Enviada', 'Título', 'Texto', 'Hay que firmar', 'Huella del texto', 'Retirada'], ['B2:B', 'G2:G']); }
function hojaEnviadas_() { return crearHoja_(HOJA.nen, ['ID', 'ID notificación', 'Título', 'ID empleado', 'Empleado', 'Leída', 'Firmada', 'Qué ha firmado', 'Huella del texto firmado', 'Último recordatorio', 'PDF en Drive'], ['F2:G', 'J2:J']); }
function huella_(titulo, texto) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, titulo + '\n' + texto, Utilities.Charset.UTF_8));
}
function avisos_() {
  if (!SpreadsheetApp.getActive().getSheetByName(HOJA.not)) return [];
  return tabla_(HOJA.not).filas.map(f => ({ id: String(f[0]), enviada: momento_(f[1]), titulo: String(f[2]), texto: String(f[3]), firma: String(f[4]).trim() === 'Sí', huella: String(f[5]), retirada: momento_(f[6]) }));
}
function enviadas_() { return SpreadsheetApp.getActive().getSheetByName(HOJA.nen) ? tabla_(HOJA.nen).filas : []; }
/** Textos preparados en la pestaña «Notificaciones borradores» (Título, Texto). Es opcional. */
function borradores_() {
  const h = SpreadsheetApp.getActive().getSheetByName(HOJA.nbo); if (!h || h.getLastRow() < 2) return [];
  return h.getRange(2, 1, h.getLastRow() - 1, 2).getValues().map(f => ({ titulo: String(f[0]).trim(), texto: String(f[1]).trim() })).filter(b => b.titulo && b.texto);
}
/* ----- PDF firmado de cada trabajador -----
   Permiso drive.file: el código solo puede escribir en los archivos y carpetas que crea él mismo; no puede cambiar nada más del Drive. */
const CARPETA_RRHH = '1t_1ANr2XDl-jb4cjRIwp7CZ6t3JkwQVA', NOMBRE_CARPETA_FIRMAS = 'Notificaciones firmadas';
let COLA_PDF_ = [];
function drive_(url, opciones) {
  const resp = UrlFetchApp.fetch('https://www.googleapis.com/' + url, Object.assign({ muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } }, opciones));
  const c = resp.getResponseCode(); let j = {}; try { j = JSON.parse(resp.getContentText()); } catch (e) {}
  if (c >= 300) { const e = new Error('Drive ' + c + ': ' + ((j.error && j.error.message) || 'sin respuesta')); e.codigo = c; throw e; }
  return j;
}
function carpetaFirmas_() {
  const pr = PropertiesService.getScriptProperties(), id = pr.getProperty('CARPETA_FIRMAS');
  if (id) { try { if (!drive_('drive/v3/files/' + id + '?fields=id,trashed', { method: 'get' }).trashed) return id; } catch (e) { if (e.codigo !== 404) throw e; } }
  const crear = padres => drive_('drive/v3/files?fields=id', { method: 'post', contentType: 'application/json', payload: JSON.stringify(Object.assign({ name: NOMBRE_CARPETA_FIRMAS, mimeType: 'application/vnd.google-apps.folder' }, padres)) }).id;
  let nueva;
  try { nueva = crear({ parents: [CARPETA_RRHH] }); }
  catch (e) { if (e.codigo !== 403 && e.codigo !== 404) throw e; nueva = crear({}); }   // si no deja dentro de RRHH, queda en Mi unidad y se puede mover a mano
  pr.setProperty('CARPETA_FIRMAS', nueva);
  return nueva;
}
function html_(t) { return String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
function pdfFirma_(a, f) {
  const cuando = Utilities.formatDate(f[6], zona_(), 'dd/MM/yyyy HH:mm');
  const html = '<html><head><meta charset="utf-8"><style>body{font-family:Arial,sans-serif;font-size:11pt;line-height:1.45;margin:36pt}h1{font-size:16pt}.f{border:1pt solid #333;padding:12pt;margin-top:24pt;page-break-inside:avoid}.p{font-size:8pt;color:#555}</style></head><body>' +
    '<h1>' + html_(a.titulo) + '</h1>' + a.texto.split('\n').map(l => l.trim() ? '<p style="margin:0 0 6pt">' + html_(l) + '</p>' : '<p style="margin:0 0 6pt">&nbsp;</p>').join('') +
    '<div class="f"><p><b>' + html_(f[7]) + '.</b></p><p>Nombre: <b>' + html_(f[4]) + '</b><br>Firmado el ' + cuando + ' (hora peninsular), con su usuario y su PIN personal, en la app RRHH de Jamones Granadinos.</p>' +
    '<p class="p">Enviado el ' + a.enviada.slice(8, 10) + '/' + a.enviada.slice(5, 7) + '/' + a.enviada.slice(0, 4) + ' ' + a.enviada.slice(11) + ' · Referencia ' + html_(a.id) + ' / ' + html_(f[0]) + '<br>Huella del texto (SHA-256): ' + html_(f[8]) + '</p></div></body></html>';
  return Utilities.newBlob(html, 'text/html', 'firma.html').getAs('application/pdf').getBytes();
}
/** Crea los PDF que falten. «ids»: solo esas firmas; null: todas. */
function guardarPdfs_(ids, max) {
  const faltan = enviadas_().filter(f => f[6] && !f[10] && (!ids || ids.indexOf(String(f[0])) >= 0));
  if (!faltan.length) return { guardados: 0, quedan: 0 };
  const cache = CacheService.getScriptCache(), av = avisos_(), carpeta = carpetaFirmas_(); let n = 0;
  faltan.slice(0, max).forEach(f => {
    const clave = 'pdf:' + f[0]; if (cache.get(clave)) return;   // otro proceso lo está haciendo
    cache.put(clave, '1', 180);
    try {
      const a = av.find(x => x.id === f[1]);
      if (!a || huella_(a.titulo, a.texto) !== f[8]) throw new Error('el texto ya no coincide con el firmado (' + f[0] + ')');
      const nombre = (Utilities.formatDate(f[6], zona_(), 'yyyy-MM-dd') + ' - ' + f[4] + ' - ' + a.titulo).replace(/[\\/:*?"<>|]/g, ' ').slice(0, 150) + '.pdf';
      const q = encodeURIComponent("'" + carpeta + "' in parents and trashed=false and appProperties has { key='firma' and value='" + f[0] + "' }");
      let url = ((drive_('drive/v3/files?fields=files(webViewLink)&q=' + q, { method: 'get' }).files || [])[0] || {}).webViewLink;   // por si se creó y no llegó a apuntarse
      if (!url) {
        const lim = 'x' + Utilities.getUuid();
        const cuerpo = '--' + lim + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + JSON.stringify({ name: nombre, parents: [carpeta], appProperties: { firma: String(f[0]) } }) +
          '\r\n--' + lim + '\r\nContent-Type: application/pdf\r\nContent-Transfer-Encoding: base64\r\n\r\n' + Utilities.base64Encode(pdfFirma_(a, f)) + '\r\n--' + lim + '--';
        url = drive_('upload/drive/v3/files?uploadType=multipart&fields=id,webViewLink', { method: 'post', contentType: 'multipart/related; boundary=' + lim, payload: cuerpo }).webViewLink;
      }
      const e = buscar_(HOJA.nen, f[0]); e.hoja.getRange(e.f.fila, 11).setValue(url); n++;
    } catch (e) { cache.remove(clave); console.warn('PDF no guardado: ' + e.message); }
  });
  return { guardados: n, quedan: faltan.length - n };
}
/** Las de una persona: las firmadas siempre; las demás, mientras la oficina no las retire. */
function notificacionesDe_(id) {
  const mias = enviadas_().filter(f => f[3] === id); if (!mias.length) return [];
  const av = avisos_();
  return mias.map(f => { const a = av.find(x => x.id === f[1]); return a && (f[6] || !a.retirada) ? Object.assign({}, a, { leida: momento_(f[5]), firmada: momento_(f[6]) }) : null; }).filter(Boolean).reverse();
}
/** Comprueba que esa notificación es de esa persona. */
function envio_(idAviso, idEmp) {
  const aviso = avisos_().find(a => a.id === String(idAviso)), f = aviso && enviadas_().find(x => x[1] === aviso.id && x[3] === idEmp);
  if (!f) throw new Error('No encuentro esa notificación.');
  return { aviso, f, hoja: hojaEnviadas_() };
}

/* ================= Viajes de los conductores =================
   Solo para quien tiene «Sí» en la columna «Conductor» de Empleados. El Panel de producción lee esta pestaña. */
function conductores_() {
  const v = hoja_(HOJA.emp).getDataRange().getValues(), c = v[0].map(x => String(x).trim()).indexOf('Conductor');
  return c < 0 ? [] : v.slice(1).filter(f => /^s[ií]$/i.test(String(f[c]).trim())).map(f => f[0]);
}
function hojaViajes_() {
  const ss = SpreadsheetApp.getActive();
  let h = ss.getSheetByName(HOJA.via);
  if (!h) {
    h = ss.insertSheet(HOJA.via);
    h.getRange(1, 1, 1, 7).setValues([['ID', 'Año', 'ID empleado', 'Empleado', 'Salida', 'Vuelta', 'Registrado el']]).setFontWeight('bold');
    h.getRange('E2:G').setNumberFormat('dd/mm/yyyy hh:mm');
    h.setFrozenRows(1);
  }
  // columnas de Viajes y Gasoil, siempre al final: el Panel de producción usa las siete primeras
  if (String(h.getRange(1, 8).getValue() || '') !== 'Matrícula') h.getRange(1, 8, 1, 5).setValues([['Matrícula', 'Km salida', 'Litros repostados al salir', 'Km vuelta', 'Litros repostados al volver']]).setFontWeight('bold');
  return h;
}
/* ----- Gasoil: mismo depósito que la app de almacén (hoja «Stock Almacén Materiales», pestañas Gasoil y Vehículos) ----- */
const HOJA_ALMACEN = '1yUSVJzf4wQvhM6X1JUsMBSICoU66BlCqzsJ1wpQFgRY';
const MAX_LITROS = 600, MIN_QUITAR_VIAJE = 5;
function hojaAlmacen_(nombre) {
  let h = null;
  try { h = SpreadsheetApp.openById(HOJA_ALMACEN).getSheetByName(nombre); } catch (e) { console.warn('Almacén: ' + e.message); }
  if (!h) throw new Error('No se puede abrir la hoja del almacén. Vuelve a probar en un momento.');
  return h;
}
const miles_ = x => String(x).replace(/\B(?=(\d{3})+$)/g, '.');
const claveMat_ = m => String(m || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
const marcaViaje_ = (id, tipo) => 'App RRHH · viaje ' + id + ' · ' + tipo;
const marcaRepostaje_ = (emp, id) => 'App RRHH · repostaje sin viaje ' + emp + '-' + String(id);
/** Repostajes que no son de un viaje de esta app. */
const sueltoGasoil_ = f => f[1] === 'Repostaje' && String(f[8]).indexOf('App RRHH · viaje ') !== 0;
function datosRepostaje_(f) { return { fila: f.fila, fecha: momento_(f[0]), nombre: String(f[2] || ''), mat: String(f[3] || ''), km: Number(f[4]) || 0, litros: Number(f[5]) || 0, movil: String(f[8]).indexOf('App RRHH') === 0 }; }
/** Busca la fila y comprueba que sigue siendo el mismo repostaje que vio el administrador. */
function filaRepostaje_(gas, p) {
  const f = filasGasoil_(gas).filter(sueltoGasoil_).find(x => x.fila === Number(p.fila)), d = f && datosRepostaje_(f);
  if (!f || [d.fecha, d.nombre, d.mat, d.km, d.litros].join('|') !== p.firma) throw new Error('Este repostaje ha cambiado mientras lo corregías. Pulsa Cancelar y ábrelo otra vez.');
  return f;
}
/** Avisos antes de guardar, cuando los km o los litros no cuadran con lo ya apuntado. */
function dudasVehiculo_(gas, mat, km, litros, dia, siEsElMismo) {
  const dudas = [], ult = ultimoKm_(mat, gas);
  if (ult && km < ult) dudas.push('Has puesto ' + miles_(km) + ' km y lo último apuntado de ' + mat + ' son ' + miles_(ult) + ' km.');
  if (ult && km > ult + 5000) dudas.push('Son ' + miles_(km - ult) + ' km más que la última vez (' + miles_(ult) + ').');
  if (litros > 200) dudas.push('Has puesto ' + num_(litros) + ' litros.');
  if (litros && repostajeRepetido_(gas, mat, litros, dia)) dudas.push('Hoy ya hay apuntados ' + num_(litros) + ' litros de ' + mat + '. Si es el mismo repostaje, ' + siEsElMismo + '.');
  return dudas;
}
function vehiculos_() {
  const h = hojaAlmacen_('Vehículos'), n = h.getLastRow() - 1;
  return n < 1 ? [] : h.getRange(2, 1, n, 2).getValues().filter(f => String(f[0]).trim()).map(f => ({ mat: String(f[0]).trim(), nombre: String(f[1] || '').trim() }));
}
/** Filas de Gasoil: las columnas G y H llevan fórmulas hasta abajo, así que solo valen las que tienen Tipo. */
function filasGasoil_(gas) {
  const n = gas.getLastRow() - 1;
  return n < 1 ? [] : gas.getRange(2, 1, n, 9).getValues().map((f, i) => { f.fila = i + 2; return f; }).filter(f => String(f[1]).trim());
}
function ultimoKm_(mat, gas) {
  const k = claveMat_(mat); let m = 0;
  filasGasoil_(gas).forEach(f => { if (claveMat_(f[3]) === k) m = Math.max(m, Number(f[4]) || 0); });
  if (SpreadsheetApp.getActive().getSheetByName(HOJA.via)) tabla_(HOJA.via).filas.forEach(f => { if (claveMat_(f[7]) === k) m = Math.max(m, Number(f[8]) || 0, Number(f[10]) || 0); });
  return m;
}
function repostajeRepetido_(gas, mat, litros, dia) {
  const d = fecha_(dia);
  return filasGasoil_(gas).some(f => f[1] === 'Repostaje' && claveMat_(f[3]) === claveMat_(mat) && Number(f[5]) === litros && fecha_(f[0]) === d);
}
function litrosDeposito_(gas) {
  return filasGasoil_(gas).reduce((t, f) => t + (f[1] === 'Entrada depósito' ? 1 : f[1] === 'Repostaje' ? -1 : 0) * (Number(f[5]) || 0), 0);
}
function apuntarRepostaje_(gas, r) {
  const filas = filasGasoil_(gas);
  if (filas.some(f => f[8] === r.marca)) return;
  const fila = filas.reduce((m, f) => Math.max(m, f.fila), 1) + 1;
  gas.getRange(fila, 1, 1, 6).setValues([[r.fecha, 'Repostaje', r.conductor, r.mat, r.km, r.litros]]);
  gas.getRange(fila, 9).setValue(r.marca);
  SpreadsheetApp.flush();
  // aviso al móvil del administrador al bajar del límite (una vez, justo al cruzarlo)
  const aviso = Number(gas.getRange(2, 12).getValue()) || 250, quedan = litrosDeposito_(gas);
  if (quedan <= aviso && quedan + r.litros > aviso) avisar_('admin', 'Pedir gasoil', 'En el depósito quedan ' + num_(Math.round(quedan * 10) / 10) + ' litros.');
}
function quitarRepostaje_(marca) {
  const gas = hojaAlmacen_('Gasoil'), f = filasGasoil_(gas).find(x => x[8] === marca);
  if (!f) return;
  gas.getRange(f.fila, 1, 1, 6).setValues([['', '', '', '', '', '']]);
  gas.getRange(f.fila, 9).setValue('');
}
/* ----- Correcciones de viajes hechas por el administrador ----- */
function datosViaje_(f) {
  return { id: String(f[0]), emp: String(f[2]), nombre: String(f[3]), salida: momento_(f[4]), vuelta: momento_(f[5]), mat: String(f[7] || ''), km1: Number(f[8]) || 0, l1: Number(f[9]) || 0, km2: Number(f[10]) || 0, l2: Number(f[11]) || 0, nota: String(f[12] || '') };
}
/** Sirve para saber si el viaje ha cambiado (por ejemplo, el conductor pulsa «He vuelto») mientras se corregía. */
function firmaViaje_(v) { return [v.salida, v.vuelta, v.mat, v.km1, v.l1, v.km2, v.l2].join('|'); }
function fechaHora_(s, que) {
  const m = String(s || '').replace('T', ' ').slice(0, 16);
  if (!/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/.test(m)) throw new Error('Pon el día y la hora de ' + que + '.');
  const d = Utilities.parseDate(m, zona_(), 'yyyy-MM-dd HH:mm');
  if (momento_(d) !== m) throw new Error('La hora de ' + que + ' no es válida.');
  return d;
}
function cambiosViaje_(a, b) {
  if (!a) return '';
  const n = { salida: 'salida', vuelta: 'vuelta', mat: 'matrícula', km1: 'km salida', l1: 'litros salida', km2: 'km vuelta', l2: 'litros vuelta' };
  return Object.keys(n).filter(k => a[k] !== b[k]).map(k => n[k] + ' ' + (!a[k] ? 'sin poner' : k === 'salida' || k === 'vuelta' ? a[k].slice(8, 10) + '/' + a[k].slice(5, 7) + '/' + a[k].slice(0, 4) + ' ' + a[k].slice(11) : num_(a[k]))).join(', ');
}
/**
 * Pone, cambia o quita en el depósito los repostajes de un viaje. Solo toca el que ha cambiado.
 * Si algo falla, deja el depósito como estaba; si va bien, devuelve cómo deshacerlo.
 */
function ajustarRepostajes_(a, b, horas) {
  const lados = [['salida', 'km1', 'l1'], ['vuelta', 'km2', 'l2']].filter(([t, km, l]) => {
    const x = v => v && v[l] ? [v[t], v.mat, v[km], v[l]].join('|') : '';
    return x(a) !== x(b);
  });
  if (!lados.length) return () => {};
  const gas = hojaAlmacen_('Gasoil'), hechos = [];
  const deshacer = () => hechos.reverse().forEach(h => { gas.getRange(h.fila, 1, 1, 6).setValues([h.v.slice(0, 6)]); gas.getRange(h.fila, 9).setValue(h.v[8]); });
  try {
    lados.forEach(([t, km, l]) => {
      const marca = marcaViaje_(b.id, t), esta = filasGasoil_(gas).find(x => x[8] === marca);
      if (esta) hechos.push({ fila: esta.fila, v: esta.slice(0, 9) });
      if (!b[l]) { if (esta) quitarRepostaje_(marca); return; }
      if (esta) { gas.getRange(esta.fila, 1, 1, 6).setValues([[horas[t], 'Repostaje', b.nombre, b.mat, b[km], b[l]]]); return; }
      const fila = filasGasoil_(gas).reduce((m, f) => Math.max(m, f.fila), 1) + 1;
      hechos.push({ fila, v: ['', '', '', '', '', '', '', '', ''] });
      apuntarRepostaje_(gas, { fecha: horas[t], conductor: b.nombre, mat: b.mat, km: b[km], litros: b[l], marca });
    });
  } catch (e) {
    console.warn('Repostaje: ' + e.message);
    try { deshacer(); } catch (e2) { console.warn('Deshacer: ' + e2.message); }
    throw new Error('No se ha podido cambiar el gasoil y no se ha guardado nada. Vuelve a probar.');
  }
  return deshacer;
}
function momento_(v) { return esFecha_(v) ? Utilities.formatDate(v, zona_(), "yyyy-MM-dd HH:mm") : String(v || '').trim(); }
function viajesDe_(id) {
  if (!SpreadsheetApp.getActive().getSheetByName(HOJA.via)) return [];
  return tabla_(HOJA.via).filas.filter(f => f[2] === id).map(f => ({ id: String(f[0]), salida: momento_(f[4]), vuelta: momento_(f[5]), mat: String(f[7] || ''), km1: Number(f[8]) || 0, l1: Number(f[9]) || 0, km2: Number(f[10]) || 0, l2: Number(f[11]) || 0 })).slice(-15);
}
function leerRegistro_(desde) {
  hojaRegistro_();
  return tabla_(HOJA.reg).filas.map(f => ({ id: String(f[0]), emp: f[2], fecha: fecha_(f[4]), entrada: hora_(f[5]), salida: hora_(f[6]),
    horas: f[7] === '' ? null : Number(f[7]), origen: ORIGEN_REG_I[f[8]] || 'movil', nota: f[9] || '' }))
    .filter(r => r.fecha >= desde);
}

/* ================= Avisos al móvil ================= */

let COLA_AVISOS_ = [];
const MESES_ = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
function fechaCorta_(s) { return Number(s.slice(8, 10)) + ' ' + MESES_[Number(s.slice(5, 7)) - 1]; }
function periodo_(desde, hasta, franja) {
  if (franja) return 'medio día (' + franja + ') el ' + fechaCorta_(desde);
  return desde === hasta ? 'el ' + fechaCorta_(desde) : 'del ' + fechaCorta_(desde) + ' al ' + fechaCorta_(hasta);
}
function diasTexto_(n) { return String(n).replace('.', ',') + (n === 1 ? ' día' : ' días'); }
function nombreCorto_(id) {
  const n = String(nombre_(id) || id).toLowerCase().replace(/(^|\s)(\S)/g, (m, a, l) => a + l.toUpperCase());
  return n.split(' ').slice(0, 2).join(' ');
}

/** Dispositivos guardados: propiedad 'd:<huella>' = {fcm, quien, fecha}. */
function claveDispositivo_(fcm) {
  return 'd:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, String(fcm)));
}
function guardarDispositivo_(fcm, quien) {
  if (!fcm || String(fcm).length < 20) throw new Error('No se ha podido activar los avisos en este móvil.');
  PropertiesService.getScriptProperties().setProperty(claveDispositivo_(fcm), JSON.stringify({ fcm: String(fcm), quien, fecha: hoy_() }));
}
function quitarDispositivo_(fcm) { if (fcm) PropertiesService.getScriptProperties().deleteProperty(claveDispositivo_(fcm)); }
function dispositivos_(quien) {
  const todo = PropertiesService.getScriptProperties().getProperties(), r = [];
  Object.keys(todo).forEach(k => { if (k.indexOf('d:') !== 0) return; try { const d = JSON.parse(todo[k]); if (d.quien === quien) r.push(d.fcm); } catch (e) {} });
  return r;
}
function borrarDispositivosDe_(quien) {
  const pr = PropertiesService.getScriptProperties(), todo = pr.getProperties();
  Object.keys(todo).forEach(k => { if (k.indexOf('d:') !== 0) return; try { if (JSON.parse(todo[k]).quien === quien) pr.deleteProperty(k); } catch (e) {} });
}

/** Deja el aviso preparado; se envía al acabar la acción. */
function avisar_(quien, titulo, cuerpo) { COLA_AVISOS_.push([quien, titulo, cuerpo]); }
function enviarCola_() {
  const cola = COLA_AVISOS_; COLA_AVISOS_ = [];
  cola.forEach(a => { try { enviarAhora_(a[0], a[1], a[2]); } catch (e) { console.warn('Aviso no enviado: ' + e); } });
}
function enviarAhora_(quien, titulo, cuerpo) {
  const res = { enviados: 0, errores: [] };
  if (!FIREBASE_PROYECTO || FIREBASE_PROYECTO.indexOf('PEGA_AQUI') === 0) { res.errores.push('falta el identificador del proyecto de Firebase en el código'); return res; }
  const tokens = dispositivos_(quien);
  if (!tokens.length) return res;
  const url = 'https://fcm.googleapis.com/v1/projects/' + FIREBASE_PROYECTO + '/messages:send';
  const cab = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'x-goog-user-project': FIREBASE_PROYECTO };
  const peticiones = tokens.map(t => ({
    url, method: 'post', contentType: 'application/json', headers: cab, muteHttpExceptions: true,
    payload: JSON.stringify({ message: { token: t, data: { titulo, cuerpo }, webpush: { headers: { Urgency: 'high', TTL: '86400' } } } })
  }));
  UrlFetchApp.fetchAll(peticiones).forEach((resp, i) => {
    const c = resp.getResponseCode();
    if (c === 200) { res.enviados++; return; }
    const txt = resp.getContentText();
    if (c === 404 || /UNREGISTERED|INVALID_ARGUMENT/.test(txt)) { quitarDispositivo_(tokens[i]); }   // móvil que ya no existe
    let msg = txt; try { msg = JSON.parse(txt).error.message; } catch (e) {}
    res.errores.push(c + ' ' + msg);
  });
  return res;
}

/* ================= Recordatorio diario ================= */

/**
 * Se ejecuta sola cada mañana. Avisa al administrador de las solicitudes que siguen pendientes
 * cuando faltan CFG.DIAS_RECORDATORIO días (o menos) para que empiecen. Cada solicitud se recuerda una sola vez.
 */
function recordatorioDiario() {
  const pr = PropertiesService.getScriptProperties(), hoy = hoy_(), limite = sumar_(hoy, CFG.DIAS_RECORDATORIO);
  const pendientes = leerTodo_().vac.filter(v => v.estado === 'pendiente' && v.desde >= hoy && v.desde <= limite);
  pendientes.forEach(v => {
    const clave = 'r:' + v.id;
    if (pr.getProperty(clave)) return;
    const faltan = Math.round((new Date(v.desde + 'T00:00:00Z') - new Date(hoy + 'T00:00:00Z')) / 86400000);
    const cuando = faltan === 0 ? 'empiezan hoy' : faltan === 1 ? 'empiezan mañana' : 'faltan ' + faltan + ' días';
    const res = enviarAhora_('admin', 'Vacaciones sin decidir: ' + cuando,
      nombreCorto_(v.emp) + ': ' + periodo_(v.desde, v.hasta, v.franja || null) + ' (' + diasTexto_(v.dias) + '). Apruébalas o recházalas en la app.');
    if (res.enviados) pr.setProperty(clave, hoy);
  });
  // limpia marcas de solicitudes antiguas
  Object.keys(pr.getProperties()).forEach(k => { if (k.indexOf('r:') === 0 && pr.getProperty(k) < sumar_(hoy, -60)) pr.deleteProperty(k); });
}

/** Deja programadas las tareas automáticas: revisión diaria de solicitudes y comprobación de actualizaciones cada hora. */
function instalarRecordatorio() {
  ScriptApp.getProjectTriggers().filter(t => ['recordatorioDiario', 'comprobarActualizacion'].indexOf(t.getHandlerFunction()) >= 0).forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('recordatorioDiario').timeBased().everyDays(1).atHour(CFG.HORA_RECORDATORIO).inTimezone('Europe/Madrid').create();
  ScriptApp.newTrigger('comprobarActualizacion').timeBased().everyHours(1).create();
  const msg = 'Tareas activadas: cada día hacia las ' + CFG.HORA_RECORDATORIO + ':00 se revisan las solicitudes pendientes, y cada hora se comprueba si hay una versión nueva del código.';
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { console.log(msg); }
}

/* ================= Actualización automática desde GitHub ================= */

function apiScript_(metodo, ruta, cuerpo) {
  const r = UrlFetchApp.fetch('https://script.googleapis.com/v1/projects/' + ScriptApp.getScriptId() + ruta, {
    method: metodo, contentType: 'application/json', muteHttpExceptions: true,
    // se usa el proyecto de Firebase (que es tuyo) para la cuota de la API de Apps Script
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'x-goog-user-project': FIREBASE_PROYECTO },
    payload: cuerpo ? JSON.stringify(cuerpo) : undefined
  });
  const c = r.getResponseCode(), t = r.getContentText();
  if (c >= 300) {
    let m = t; try { m = JSON.parse(t).error.message; } catch (e) {}
    let pista = '';
    if (/has not been used in project|is disabled|SERVICE_DISABLED/i.test(m)) pista = 'Hay que activar la "Apps Script API" en el proyecto de Firebase: console.cloud.google.com/apis/library/script.googleapis.com?project=' + FIREBASE_PROYECTO + ' — ';
    else if (/User has not enabled the Apps Script API|usersettings/i.test(m)) pista = 'Activa la "API de Google Apps Script" en script.google.com/home/usersettings — ';
    throw new Error(pista + 'Error de Google: ' + m);
  }
  return t ? JSON.parse(t) : {};
}
function descargar_(archivo) {
  const r = UrlFetchApp.fetch(REPO_RAW + encodeURIComponent(archivo) + '?v=' + Date.now(), { muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error('No se ha podido descargar ' + archivo + ' de GitHub (' + r.getResponseCode() + ').');
  return r.getContentText();
}

/** Cada hora: si en GitHub hay otra versión, la instala sin hacer nada a mano. */
function comprobarActualizacion() {
  try { avisarNominasNuevas_(); } catch (e) { console.warn('Nóminas: ' + e.message); }
  try { guardarPdfs_(null, 20); } catch (e) { console.warn('PDF firmados: ' + e.message); }
  let codigo;
  try { codigo = descargar_('Codigo.gs'); } catch (e) { console.warn(e.message); return; }
  const m = codigo.match(/const VERSION_SERVIDOR = '([^']+)'/);
  if (!m || m[1] === VERSION_SERVIDOR) return;
  try {
    const r = aplicarActualizacion_(codigo);
    enviarAhora_('admin', 'App actualizada', 'La hoja tiene el código nuevo (versión ' + m[1] + ').' + (r.permisosNuevos ? ' Hay permisos nuevos: abre Apps Script y ejecuta "autorizar".' : ''));
  } catch (e) {
    console.warn('Actualización fallida: ' + e.message);
    const pr = PropertiesService.getScriptProperties();
    if (pr.getProperty('AVISO_ACTUALIZACION') !== m[1]) {   // avisa una sola vez por versión
      pr.setProperty('AVISO_ACTUALIZACION', m[1]);
      enviarAhora_('admin', 'No se ha podido actualizar la hoja', e.message);
    }
  }
}

/** También desde el menú App RRHH › Actualizar ahora. */
function actualizarAhora() {
  const ui = SpreadsheetApp.getUi();
  try {
    const codigo = descargar_('Codigo.gs'), m = codigo.match(/const VERSION_SERVIDOR = '([^']+)'/);
    if (m && m[1] === VERSION_SERVIDOR) { ui.alert('Ya tienes la última versión (' + VERSION_SERVIDOR + ').'); return; }
    const r = aplicarActualizacion_(codigo);
    ui.alert('Actualizado a la versión ' + (m ? m[1] : '?') + '.' + (r.permisosNuevos ? '\n\nHay permisos nuevos: en Apps Script elige "autorizar" y pulsa Ejecutar.' : ''));
  } catch (e) { ui.alert('No se ha podido actualizar: ' + e.message); }
}

function aplicarActualizacion_(codigo) {
  const manifiesto = descargar_('appsscript.json');
  JSON.parse(manifiesto);   // comprueba que está bien escrito
  const actual = apiScript_('get', '/content');
  const archivos = actual.files || [];
  const js = archivos.find(f => f.type === 'SERVER_JS'), man = archivos.find(f => f.type === 'JSON');
  if (!js || !man) throw new Error('No encuentro los archivos del proyecto.');
  const scopes = t => JSON.stringify((JSON.parse(t).oauthScopes || []).slice().sort());
  const permisosNuevos = scopes(man.source) !== scopes(manifiesto);
  js.source = codigo; man.source = manifiesto;
  apiScript_('put', '/content', { files: archivos });
  // con permisos nuevos no se publica todavía (la app dejaría de funcionar hasta autorizar): lo hace "autorizar"
  if (permisosNuevos) { PropertiesService.getScriptProperties().setProperty('PUBLICAR_PENDIENTE', '1'); return { permisosNuevos, version: null, implementaciones: 0 }; }
  return Object.assign({ permisosNuevos }, publicarVersion_());
}
function publicarVersion_() {
  const v = apiScript_('post', '/versions', { description: 'Actualización automática ' + hoy_() });
  const dep = (apiScript_('get', '/deployments').deployments || []).filter(d =>
    d.deploymentConfig && d.deploymentConfig.versionNumber && (d.entryPoints || []).some(e => e.entryPointType === 'WEB_APP'));
  dep.forEach(d => apiScript_('put', '/deployments/' + d.deploymentId, { deploymentConfig: {
    scriptId: ScriptApp.getScriptId(), versionNumber: v.versionNumber, manifestFileName: 'appsscript',
    description: 'Versión ' + v.versionNumber + ' (automática)' } }));
  return { version: v.versionNumber, implementaciones: dep.length };
}

/** Ejecútala una vez desde el editor (Ejecutar) para dar todos los permisos, también el de enviar avisos. */
function autorizar() {
  ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL);
  UrlFetchApp.fetch('https://www.google.com');
  const pr = PropertiesService.getScriptProperties();
  try {
    const n = indiceNominas_(true).length;
    pr.setProperty('NOMINAS_LISTO', '1');
    avisarNominasNuevas_();   // deja apuntadas las que ya hay, para avisar solo de las nuevas
    console.log('Nóminas: ' + n + ' PDF encontrados en la carpeta.');
  } catch (e) { console.warn('No puedo leer la carpeta de nóminas: ' + e.message); }
  // si una actualización trajo permisos nuevos, ahora que están dados se publica
  if (pr.getProperty('PUBLICAR_PENDIENTE')) {
    try { publicarVersion_(); pr.deleteProperty('PUBLICAR_PENDIENTE'); console.log('Versión nueva publicada.'); } catch (e) { console.warn('No se ha podido publicar: ' + e.message); }
  }
  try { carpetaFirmas_(); console.log('Carpeta de notificaciones firmadas: lista.'); } catch (e) { console.warn('No puedo crear la carpeta de notificaciones firmadas: ' + e.message); }
  console.log('Permisos correctos.');
}

/* ================= Menú en la hoja ================= */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('App RRHH')
    .addItem('Cambiar PIN del administrador', 'cambiarPinAdmin')
    .addItem('Activar tareas automáticas (recordatorio y actualizaciones)', 'instalarRecordatorio')
    .addItem('Actualizar ahora desde GitHub', 'actualizarAhora')
    .addToUi();
}

function cambiarPinAdmin() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('PIN del administrador', 'Escribe el PIN con el que entrarás como administrador (de 4 a 8 cifras). El usuario es "admin".', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const pin = r.getResponseText().trim();
  if (!/^\d{4,8}$/.test(pin)) { ui.alert('El PIN tiene que tener entre 4 y 8 cifras, solo números. No se ha cambiado.'); return; }
  PropertiesService.getScriptProperties().setProperty('ADMIN_PIN', hash_(pin));
  ui.alert('PIN del administrador guardado. Entra en la app con el usuario "admin" y este PIN.');
}

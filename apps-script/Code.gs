/**
 * Viáticos M&A Capital — servidor en Google Apps Script.
 * Los datos viven en este Google Sheet; las fotos de facturas, en una carpeta privada de Drive.
 *
 * Instalación (una sola vez):
 *   1. En el Google Sheet: Extensiones > Apps Script. Borra lo que haya y pega este archivo.
 *   2. Arriba elige la función "configurar" y pulsa Ejecutar. Acepta los permisos.
 *   3. Implementar > Nueva implementación > Aplicación web.
 *        Ejecutar como: Yo.   Quién tiene acceso: Cualquier usuario.
 *   4. Copia la URL que termina en /exec y pégala en config.js.
 *
 * Si cambias este código: Implementar > Gestionar implementaciones > Editar > Versión nueva.
 */

const CATEGORIAS = ['Transporte', 'Hospedaje', 'Alimentación', 'Combustible', 'Taxi y peajes', 'Otros'];
const ESTADOS = ['pendiente', 'aprobado', 'rechazado'];
const ROLES = ['colaborador', 'supervisor', 'admin'];   // de menor a mayor jerarquía
const HOJAS = {
  usuarios: ['id', 'nombre', 'correo', 'sal', 'hash', 'rol', 'activo', 'creado', 'jefe_id', 'debe_cambiar'],
  sesiones: ['token_hash', 'usuario_id', 'expira'],
  viajes:   ['id', 'destino', 'motivo', 'desde', 'hasta', 'presupuesto', 'creado_por', 'creado'],
  gastos:   ['id', 'viaje_id', 'usuario_id', 'fecha', 'categoria', 'comercio', 'monto', 'itbms', 'nota',
             'foto_id', 'mini', 'estado', 'comentario_admin', 'revisado_por', 'revisado_en', 'creado']
};
const DIAS_SESION = 30;
const APP_URL = 'https://viaticos-mya.vercel.app';     // enlace que va en los correos
const REMITENTE = 'Viáticos M&A Capital';
let AVISO = '';                                         // mensaje extra para quien hizo la acción
const MAX_FOTO_B64 = 6000000;   // unos 4 MB de imagen
const MAX_MINI = 30000;

/* ------------------------------------------------------------------ */
/* Configuración inicial                                               */
/* ------------------------------------------------------------------ */

function configurar() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(HOJAS).forEach(function (nombre) {
    let sh = ss.getSheetByName(nombre);
    if (!sh) sh = ss.insertSheet(nombre);
    const cab = HOJAS[nombre];
    sh.getRange(1, 1, sh.getMaxRows(), cab.length).setNumberFormat('@');   // todo como texto
    sh.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('CARPETA_FACTURAS')) {
    const carpeta = DriveApp.createFolder('Viáticos M&A Capital - Facturas');
    props.setProperty('CARPETA_FACTURAS', carpeta.getId());
  }
  Logger.log('Listo. Ahora implementa como aplicación web.');
}

/* ------------------------------------------------------------------ */
/* Entrada web                                                         */
/* ------------------------------------------------------------------ */

function doGet() {
  return salida({ ok: true, app: 'Viáticos M&A Capital' });
}

function doPost(e) {
  let p;
  try { p = JSON.parse(e.postData.contents); } catch (x) { return salida({ ok: false, error: 'Solicitud inválida.' }); }
  AVISO = '';
  const soloLectura = (p.accion === 'datos' || p.accion === 'foto' || p.accion === 'estado');
  const lock = LockService.getScriptLock();
  try {
    if (!soloLectura) lock.waitLock(20000);
    const r = despachar(p || {});
    return salida(Object.assign({ ok: true }, r));
  } catch (err) {
    if (err && err.publico) return salida({ ok: false, error: err.message, codigo: err.codigo || '' });
    console.error(err);
    return salida({ ok: false, error: 'Ocurrió un error en el servidor. Intenta otra vez.' });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function salida(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function fallo(msg, codigo) {
  const e = new Error(msg);
  e.publico = true;
  e.codigo = codigo || '';
  return e;
}

function despachar(p) {
  switch (p.accion) {
    case 'estado':    return { hayUsuarios: leer('usuarios').length > 0 };
    case 'registrar': return registrar(p);
    case 'entrar':    return entrar(p);
    case 'recuperar': return recuperar(p);
  }
  const u = sesion(p.token);
  switch (p.accion) {
    case 'datos':         return { datos: datos(u) };
    case 'salir':         cerrarSesion(p.token); return {};
    case 'cambiarClave':  return cambiarClave(u, p);
    case 'foto':          return foto(u, p);
  }
  if (u.debe_cambiar === '1') throw fallo('Primero cambia tu clave temporal.', 'clave');
  if (u.activo !== '1') throw fallo('Tu cuenta aún no está activa.', 'inactivo');
  switch (p.accion) {
    case 'guardarViaje':  guardarViaje(u, p);  break;
    case 'borrarViaje':   borrarViaje(u, p);   break;
    case 'guardarGasto':  guardarGasto(u, p);  break;
    case 'borrarGasto':   borrarGasto(u, p);   break;
    case 'revisarGasto':  revisarGasto(u, p);  break;
    case 'cambiarPerfil': cambiarPerfil(u, p); break;
    case 'ponerClave':    ponerClave(u, p);    break;
    case 'crearUsuario':  crearUsuario(u, p);  break;
    default: throw fallo('Acción desconocida.');
  }
  return { datos: datos(u), aviso: AVISO };
}

/* ------------------------------------------------------------------ */
/* Hojas                                                               */
/* ------------------------------------------------------------------ */

function hoja(nombre) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nombre);
  if (!sh) throw fallo('Falta ejecutar la función "configurar" en Apps Script.');
  return sh;
}

function leer(nombre) {
  const v = hoja(nombre).getDataRange().getDisplayValues();
  const cab = HOJAS[nombre];
  const out = [];
  for (let i = 1; i < v.length; i++) {
    if (!v[i][0]) continue;
    const o = { _fila: i + 1 };
    for (let j = 0; j < cab.length; j++) o[cab[j]] = v[i][j] === undefined ? '' : v[i][j];
    out.push(o);
  }
  return out;
}

function fila(nombre, obj) {
  return HOJAS[nombre].map(function (c) { return obj[c] === undefined || obj[c] === null ? '' : String(obj[c]); });
}
function agregar(nombre, obj) { hoja(nombre).appendRow(fila(nombre, obj)); }
function actualizar(nombre, obj) { hoja(nombre).getRange(obj._fila, 1, 1, HOJAS[nombre].length).setValues([fila(nombre, obj)]); }
function eliminar(nombre, obj) { hoja(nombre).deleteRow(obj._fila); }

/* ------------------------------------------------------------------ */
/* Correo (sale desde el Gmail de la cuenta dueña de este script)      */
/* ------------------------------------------------------------------ */

function esc(x) {
  return String(x === undefined || x === null ? '' : x).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

// Envía un correo sencillo. Nunca detiene la acción principal: si falla, devuelve false.
function enviarCorreo(para, asunto, lineas) {
  try {
    const lista = (Array.isArray(para) ? para : [para]).filter(function (x) { return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(x || '')); });
    if (!lista.length) return false;
    const html = '<div style="font-family:Arial,Helvetica,sans-serif;font-size:15px;color:#14183d;max-width:520px">' +
      '<div style="background:#14183d;color:#fff;padding:14px 18px;border-radius:10px 10px 0 0;border-bottom:4px solid #1fb3d8"><b>M&amp;A Capital</b> · Viáticos</div>' +
      '<div style="border:1px solid #dde2ea;border-top:0;padding:18px;border-radius:0 0 10px 10px">' +
      lineas.map(function (l) { return '<p style="margin:0 0 12px">' + l + '</p>'; }).join('') +
      '<p style="margin:16px 0 0"><a href="' + APP_URL + '" style="background:#1fb3d8;color:#0b0d20;padding:10px 16px;border-radius:8px;text-decoration:none;font-weight:bold">Abrir Viáticos</a></p>' +
      '</div></div>';
    const plano = lineas.map(function (l) { return l.replace(/<[^>]+>/g, ''); }).join('\n\n') + '\n\n' + APP_URL;
    MailApp.sendEmail({ to: lista.join(','), subject: asunto, body: plano, htmlBody: html, name: REMITENTE });
    return true;
  } catch (err) {
    console.error('No se pudo enviar el correo: ' + err);
    return false;
  }
}

function correosAdmin(usuarios, menosId) {
  return usuarios.filter(function (x) { return x.rol === 'admin' && x.activo === '1' && x.id !== menosId; }).map(function (x) { return x.correo; });
}

function claveAleatoria() {
  const abc = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789';
  const azar = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid(), Utilities.Charset.UTF_8);
  let clave = '';
  for (let i = 0; i < 12; i++) clave += abc.charAt((azar[i] + 256) % abc.length);
  return clave;
}

// Límite simple por hora para acciones públicas (registro, recuperar clave).
function limite(llave, maximo) {
  const cache = CacheService.getScriptCache();
  const n = Number(cache.get(llave) || 0);
  if (n >= maximo) throw fallo('Demasiados intentos. Prueba de nuevo en una hora.');
  cache.put(llave, String(n + 1), 3600);
}

// Ejecuta esta función desde el editor para autorizar el envío de correos y probarlo.
function probarCorreo() {
  const admin = leer('usuarios').filter(function (x) { return x.rol === 'admin' && x.activo === '1'; })[0];
  if (!admin) { Logger.log('Primero crea la cuenta de administrador desde la página.'); return; }
  const ok = enviarCorreo(admin.correo, 'Prueba de correo de Viáticos', ['Hola ' + esc(admin.nombre) + ':', 'Si lees esto, el envío de correos de Viáticos funciona.']);
  Logger.log(ok ? 'Correo de prueba enviado a ' + admin.correo : 'No se pudo enviar. Revisa los permisos.');
}

/* ------------------------------------------------------------------ */
/* Validación                                                          */
/* ------------------------------------------------------------------ */

// Texto libre: recorta y quita caracteres iniciales que Sheets tomaría como fórmula.
function texto(x, max) {
  return String(x === undefined || x === null ? '' : x).replace(/[\r\n\t]+/g, ' ').replace(/^[=+\-@\s]+/, '').trim().slice(0, max);
}
function esFecha(x) { return /^\d{4}-\d{2}-\d{2}$/.test(String(x || '')); }
function dinero(x) { const n = Math.round(Number(x) * 100) / 100; return isFinite(n) ? n : NaN; }
function ahora() { return new Date().toISOString(); }
function esAdmin(u) { return u.activo === '1' && u.rol === 'admin'; }
function esSupervisor(u) { return u.activo === '1' && u.rol === 'supervisor'; }

// Jerarquía: a quién puede ver cada persona.
//   admin       -> a todos
//   supervisor  -> a sí mismo y a quienes lo tienen como jefe directo
//   colaborador -> solo a sí mismo
// Devuelve null si ve a todos; si no, un objeto { idUsuario: true }.
function alcance(u, usuarios) {
  if (esAdmin(u)) return null;
  const ids = {};
  ids[u.id] = true;
  if (esSupervisor(u)) {
    (usuarios || leer('usuarios')).forEach(function (x) { if (x.jefe_id === u.id) ids[x.id] = true; });
  }
  return ids;
}
function puedeVer(u, usuarioId, usuarios) {
  if (u.activo !== '1') return false;
  const a = alcance(u, usuarios);
  return a === null || a[usuarioId] === true;
}

/* ------------------------------------------------------------------ */
/* Claves y sesiones                                                   */
/* ------------------------------------------------------------------ */

function hashClave(clave, sal) {
  let b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, sal + ':' + clave, Utilities.Charset.UTF_8);
  for (let i = 0; i < 600; i++) b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, b);
  return Utilities.base64Encode(b);
}
function hashTexto(t) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, t, Utilities.Charset.UTF_8));
}
function claveValida(c) { return typeof c === 'string' && c.length >= 8 && c.length <= 100; }

function registrar(p) {
  const correo = String(p.correo || '').trim().toLowerCase();
  const nombre = texto(p.nombre, 80);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(correo) || correo.length > 120) throw fallo('Escribe un correo válido.');
  if (!nombre) throw fallo('Escribe tu nombre.');
  if (!claveValida(p.clave)) throw fallo('La clave debe tener al menos 8 caracteres.');
  const usuarios = leer('usuarios');
  if (usuarios.some(function (x) { return x.correo === correo; })) throw fallo('Ese correo ya tiene cuenta. Entra con tu clave o usa "Olvidé mi clave".');
  const primero = usuarios.length === 0;          // la primera cuenta queda como administradora
  if (!primero) {
    limite('registros', 15);
    if (usuarios.filter(function (x) { return x.activo !== '1'; }).length >= 40) throw fallo('Hay muchas solicitudes sin revisar. Avísale al administrador.');
  }
  const sal = Utilities.getUuid();
  const u = { id: Utilities.getUuid(), nombre: nombre, correo: correo, sal: sal, hash: hashClave(p.clave, sal),
              rol: primero ? 'admin' : 'colaborador', activo: primero ? '1' : '0', creado: ahora(), jefe_id: '', debe_cambiar: '' };
  if (!primero) {
    enviarCorreo(correosAdmin(usuarios), 'Nueva solicitud de cuenta en Viáticos',
      ['<b>' + esc(nombre) + '</b> (' + esc(correo) + ') pidió una cuenta.', 'Entra a la pestaña <b>Equipo</b> para activarla y asignarle nivel y jefe directo.']);
    enviarCorreo(correo, 'Recibimos tu solicitud de cuenta',
      ['Hola ' + esc(nombre) + ':', 'Tu cuenta de Viáticos quedó registrada. El administrador debe activarla; te avisaremos por correo cuando esté lista.']);
  }
  agregar('usuarios', u);
  return abrirSesion(u);
}

function entrar(p) {
  const correo = String(p.correo || '').trim().toLowerCase();
  const cache = CacheService.getScriptCache();
  const llave = 'intentos:' + hashTexto(correo);
  const intentos = Number(cache.get(llave) || 0);
  if (intentos >= 8) throw fallo('Demasiados intentos. Espera 10 minutos.');
  const u = leer('usuarios').filter(function (x) { return x.correo === correo; })[0];
  if (!u || typeof p.clave !== 'string' || hashClave(p.clave, u.sal) !== u.hash) {
    cache.put(llave, String(intentos + 1), 600);
    throw fallo('Correo o clave incorrectos.');
  }
  cache.remove(llave);
  return abrirSesion(u);
}

function abrirSesion(u) {
  const token = Utilities.getUuid() + Utilities.getUuid();
  const expira = new Date(Date.now() + DIAS_SESION * 86400000).toISOString();
  const limite = ahora();
  // Limpia sesiones vencidas (de abajo hacia arriba para no mover filas pendientes).
  leer('sesiones').reverse().forEach(function (s) { if (s.expira < limite) eliminar('sesiones', s); });
  agregar('sesiones', { token_hash: hashTexto(token), usuario_id: u.id, expira: expira });
  return { token: token, datos: datos(u) };
}

function sesion(token) {
  if (!token || typeof token !== 'string') throw fallo('Inicia sesión.', 'sesion');
  const th = hashTexto(token);
  const s = leer('sesiones').filter(function (x) { return x.token_hash === th; })[0];
  if (!s || s.expira < ahora()) throw fallo('Tu sesión venció. Entra otra vez.', 'sesion');
  const u = leer('usuarios').filter(function (x) { return x.id === s.usuario_id; })[0];
  if (!u) throw fallo('Tu sesión venció. Entra otra vez.', 'sesion');
  return u;
}

function cerrarSesion(token) {
  const th = hashTexto(String(token || ''));
  leer('sesiones').reverse().forEach(function (s) { if (s.token_hash === th) eliminar('sesiones', s); });
}

function cerrarSesionesDe(usuarioId) {
  leer('sesiones').reverse().forEach(function (s) { if (s.usuario_id === usuarioId) eliminar('sesiones', s); });
}

function cambiarClave(u, p) {
  if (typeof p.actual !== 'string' || hashClave(p.actual, u.sal) !== u.hash) throw fallo('La clave actual no coincide.');
  if (!claveValida(p.nueva)) throw fallo('La clave nueva debe tener al menos 8 caracteres.');
  if (p.nueva === p.actual) throw fallo('La clave nueva debe ser distinta de la actual.');
  u.sal = Utilities.getUuid();
  u.hash = hashClave(p.nueva, u.sal);
  u.debe_cambiar = '';
  actualizar('usuarios', u);
  return { datos: datos(u) };
}

// "Olvidé mi clave": envía una clave temporal al correo de la cuenta.
// Responde siempre igual, exista o no el correo, para no revelar quién tiene cuenta.
function recuperar(p) {
  const correo = String(p.correo || '').trim().toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(correo)) throw fallo('Escribe tu correo.');
  limite('recuperar:' + hashTexto(correo), 3);
  const u = leer('usuarios').filter(function (x) { return x.correo === correo; })[0];
  if (u && u.activo === '1') {
    const clave = claveAleatoria();
    if (enviarCorreo(u.correo, 'Tu clave temporal de Viáticos',
          ['Hola ' + esc(u.nombre) + ':', 'Tu clave temporal es: <b style="font-family:monospace;font-size:17px">' + esc(clave) + '</b>',
           'Al entrar, la app te pedirá crear una clave nueva. Si no pediste este cambio, avísale al administrador.'])) {
      u.sal = Utilities.getUuid();
      u.hash = hashClave(clave, u.sal);
      u.debe_cambiar = '1';
      actualizar('usuarios', u);
      cerrarSesionesDe(u.id);
    }
  }
  return { aviso: 'Si ese correo tiene una cuenta activa, le enviamos una clave temporal.' };
}

// El administrador le pone una clave temporal a otra persona.
function ponerClave(u, p) {
  if (!esAdmin(u)) throw fallo('Solo el administrador puede hacer esto.');
  if (!claveValida(p.clave)) throw fallo('La clave debe tener al menos 8 caracteres.');
  const otro = leer('usuarios').filter(function (x) { return x.id === p.id; })[0];
  if (!otro) throw fallo('No se encontró a esa persona.');
  otro.sal = Utilities.getUuid();
  otro.hash = hashClave(p.clave, otro.sal);
  otro.debe_cambiar = '1';                 // al entrar tendrá que poner su propia clave
  actualizar('usuarios', otro);
  cerrarSesionesDe(otro.id);
}

// RECUPERAR EL ACCESO DEL ADMINISTRADOR
// Si el administrador olvidó su clave: abre este proyecto en Apps Script, elige la función
// "recuperarAcceso" y pulsa Ejecutar. En "Registro de ejecución" verás su correo y una clave
// temporal. Solo quien es dueño de este proyecto puede ejecutarla.
function recuperarAcceso() {
  const usuarios = leer('usuarios');
  const admin = usuarios.filter(function (x) { return x.rol === 'admin' && x.activo === '1'; })[0] || usuarios[0];
  if (!admin) { Logger.log('Todavía no hay usuarios. Crea la primera cuenta desde la página.'); return; }
  const clave = claveAleatoria();
  admin.sal = Utilities.getUuid();
  admin.hash = hashClave(clave, admin.sal);
  admin.rol = 'admin';
  admin.activo = '1';
  admin.debe_cambiar = '1';
  actualizar('usuarios', admin);
  cerrarSesionesDe(admin.id);
  Logger.log('Entra con el correo ' + admin.correo + ' y la clave temporal ' + clave + ' . La página te pedirá cambiarla.');
}

// Valida el jefe directo elegido para una persona. Devuelve su id o ''.
function jefeValido(jefeId, personaId, usuarios) {
  if (!jefeId) return '';
  const jefe = usuarios.filter(function (x) { return x.id === jefeId; })[0];
  if (!jefe || jefe.id === personaId) throw fallo('Elige otro jefe directo.');
  if (jefe.activo !== '1' || jefe.rol === 'colaborador') throw fallo('El jefe directo debe ser un supervisor o administrador activo.');
  return jefe.id;
}

// El administrador da de alta a una persona con una clave temporal.
// La cuenta queda activa y, al entrar por primera vez, se le pide cambiar la clave.
function crearUsuario(u, p) {
  if (!esAdmin(u)) throw fallo('Solo el administrador puede crear usuarios.');
  const correo = String(p.correo || '').trim().toLowerCase();
  const nombre = texto(p.nombre, 80);
  if (!nombre) throw fallo('Escribe el nombre.');
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(correo) || correo.length > 120) throw fallo('Escribe un correo válido.');
  const usuarios = leer('usuarios');
  if (usuarios.some(function (x) { return x.correo === correo; })) throw fallo('Ese correo ya tiene cuenta.');
  const clave = claveAleatoria();
  const id = Utilities.getUuid(), sal = Utilities.getUuid();
  agregar('usuarios', { id: id, nombre: nombre, correo: correo, sal: sal, hash: hashClave(clave, sal),
                        rol: ROLES.indexOf(p.rol) >= 0 ? p.rol : 'colaborador', activo: '1', creado: ahora(),
                        jefe_id: jefeValido(String(p.jefe_id || ''), id, usuarios), debe_cambiar: '1' });
  const ok = enviarCorreo(correo, 'Tu cuenta de Viáticos M&A Capital',
    ['Hola ' + esc(nombre) + ':', esc(u.nombre) + ' te creó una cuenta para registrar tus gastos de viaje.',
     'Usuario: <b>' + esc(correo) + '</b><br>Clave temporal: <b style="font-family:monospace;font-size:17px">' + esc(clave) + '</b>',
     'Al entrar por primera vez, la app te pedirá crear tu propia clave.']);
  AVISO = ok ? 'Usuario creado. Le enviamos un correo a ' + correo + ' con su clave temporal.'
             : 'Usuario creado, pero no se pudo enviar el correo. Usa "Poner clave nueva" para darle acceso.';
}

/* ------------------------------------------------------------------ */
/* Lectura: cada quien recibe solo lo que puede ver                    */
/* ------------------------------------------------------------------ */

function perfilPublico(u) {
  return { id: u.id, nombre: u.nombre, correo: u.correo, rol: ROLES.indexOf(u.rol) < 0 ? 'colaborador' : u.rol,
           activo: u.activo === '1', creado: u.creado, jefe_id: u.jefe_id || '', debe_cambiar: u.debe_cambiar === '1' };
}

function datos(u) {
  const perfil = perfilPublico(u);
  // Cuenta desactivada o con clave temporal: no recibe datos hasta resolverlo.
  if (u.activo !== '1' || u.debe_cambiar === '1') return { perfil: perfil, perfiles: [perfil], viajes: [], gastos: [] };
  const usuarios = leer('usuarios');
  const ve = alcance(u, usuarios);          // null = ve a todos
  const viajes = leer('viajes').map(function (v) {
    return { id: v.id, destino: v.destino, motivo: v.motivo, desde: v.desde, hasta: v.hasta,
             presupuesto: Number(v.presupuesto) || 0, creado_por: v.creado_por, creado: v.creado };
  });
  const gastos = leer('gastos')
    .filter(function (g) { return ve === null || ve[g.usuario_id] === true; })
    .map(function (g) {
      return { id: g.id, viaje_id: g.viaje_id, usuario_id: g.usuario_id, fecha: g.fecha, categoria: g.categoria,
               comercio: g.comercio, monto: Number(g.monto) || 0, itbms: Number(g.itbms) || 0, nota: g.nota,
               tiene_foto: !!g.foto_id, mini: g.mini, estado: g.estado, comentario_admin: g.comentario_admin, creado: g.creado };
    });
  const perfiles = usuarios.filter(function (x) { return ve === null || ve[x.id] === true; }).map(perfilPublico);
  return { perfil: perfil, perfiles: perfiles, viajes: viajes, gastos: gastos };
}

function foto(u, p) {
  const g = leer('gastos').filter(function (x) { return x.id === p.id; })[0];
  if (!g || !g.foto_id) throw fallo('Ese gasto no tiene factura.');
  if (!puedeVer(u, g.usuario_id)) throw fallo('No tienes permiso para ver esta factura.');
  const blob = DriveApp.getFileById(g.foto_id).getBlob();
  return { imagen: 'data:image/jpeg;base64,' + Utilities.base64Encode(blob.getBytes()) };
}

/* ------------------------------------------------------------------ */
/* Viajes                                                              */
/* ------------------------------------------------------------------ */

function guardarViaje(u, p) {
  const v = p.viaje || {};
  const destino = texto(v.destino, 80);
  if (!destino) throw fallo('Escribe el destino.');
  if (!esFecha(v.desde) || !esFecha(v.hasta)) throw fallo('Revisa las fechas del viaje.');
  if (v.hasta < v.desde) throw fallo('La fecha de regreso no puede ser antes de la salida.');
  const pres = dinero(v.presupuesto || 0);
  if (!(pres >= 0)) throw fallo('Revisa el presupuesto.');
  if (v.id) {
    if (!esAdmin(u)) throw fallo('Solo el administrador puede editar viajes.');
    const actual = leer('viajes').filter(function (x) { return x.id === v.id; })[0];
    if (!actual) throw fallo('Ese viaje ya no existe.');
    actual.destino = destino; actual.motivo = texto(v.motivo, 120);
    actual.desde = v.desde; actual.hasta = v.hasta; actual.presupuesto = pres.toFixed(2);
    actualizar('viajes', actual);
  } else {
    agregar('viajes', { id: Utilities.getUuid(), destino: destino, motivo: texto(v.motivo, 120), desde: v.desde, hasta: v.hasta,
                        presupuesto: pres.toFixed(2), creado_por: u.id, creado: ahora() });
  }
}

function borrarViaje(u, p) {
  if (!esAdmin(u)) throw fallo('Solo el administrador puede eliminar viajes.');
  const v = leer('viajes').filter(function (x) { return x.id === p.id; })[0];
  if (!v) return;
  if (leer('gastos').some(function (g) { return g.viaje_id === v.id; })) throw fallo('Ese viaje tiene gastos. Elimina primero los gastos.');
  eliminar('viajes', v);
}

/* ------------------------------------------------------------------ */
/* Gastos                                                              */
/* ------------------------------------------------------------------ */

function guardarGasto(u, p) {
  const g = p.gasto || {};
  if (!leer('viajes').some(function (v) { return v.id === g.viaje_id; })) throw fallo('Elige un viaje.');
  if (!esFecha(g.fecha)) throw fallo('Revisa la fecha del gasto.');
  if (CATEGORIAS.indexOf(g.categoria) < 0) throw fallo('Elige una categoría.');
  const monto = dinero(g.monto), itbms = dinero(g.itbms || 0);
  if (!(monto > 0)) throw fallo('Escribe el monto del gasto.');
  if (!(itbms >= 0)) throw fallo('Revisa el ITBMS.');
  const id = Utilities.getUuid();
  let fotoId = '', mini = '';
  if (p.foto) {
    const b64 = String(p.foto).replace(/^data:image\/jpeg;base64,/, '');
    if (b64.length > MAX_FOTO_B64) throw fallo('La foto pesa demasiado. Toma otra más liviana.');
    let bytes;
    try { bytes = Utilities.base64Decode(b64); } catch (x) { throw fallo('No se pudo leer la foto.'); }
    const carpeta = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('CARPETA_FACTURAS'));
    fotoId = carpeta.createFile(Utilities.newBlob(bytes, 'image/jpeg', id + '.jpg')).getId();
    if (typeof p.mini === 'string' && p.mini.length <= MAX_MINI && /^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(p.mini)) mini = p.mini;
  }
  agregar('gastos', { id: id, viaje_id: g.viaje_id, usuario_id: u.id, fecha: g.fecha, categoria: g.categoria,
                      comercio: texto(g.comercio, 80), monto: monto.toFixed(2), itbms: itbms.toFixed(2), nota: texto(g.nota, 160),
                      foto_id: fotoId, mini: mini, estado: 'pendiente', comentario_admin: '', revisado_por: '', revisado_en: '', creado: ahora() });
  // Aviso a quien debe revisarlo: el jefe directo; si no tiene, los administradores.
  const usuarios = leer('usuarios');
  const jefe = usuarios.filter(function (x) { return x.id === u.jefe_id && x.activo === '1'; })[0];
  const viaje = leer('viajes').filter(function (v) { return v.id === g.viaje_id; })[0];
  enviarCorreo(jefe && jefe.id !== u.id ? jefe.correo : correosAdmin(usuarios, u.id), 'Gasto por revisar: ' + u.nombre + ' · $' + monto.toFixed(2),
    ['<b>' + esc(u.nombre) + '</b> registró un gasto de <b>$' + monto.toFixed(2) + '</b>.',
     esc(g.categoria) + (texto(g.comercio, 80) ? ' · ' + esc(texto(g.comercio, 80)) : '') + ' · ' + esc(g.fecha) + (viaje ? ' · Viaje: ' + esc(viaje.destino) : ''),
     fotoId ? 'Incluye la foto de la factura.' : 'No adjuntó factura.']);
}

function borrarGasto(u, p) {
  const g = leer('gastos').filter(function (x) { return x.id === p.id; })[0];
  if (!g) return;
  const propio = g.usuario_id === u.id && g.estado === 'pendiente';
  if (!(esAdmin(u) || propio)) throw fallo('Solo puedes eliminar tus gastos pendientes.');
  if (g.foto_id) { try { DriveApp.getFileById(g.foto_id).setTrashed(true); } catch (x) {} }
  eliminar('gastos', g);
}

function revisarGasto(u, p) {
  if (ESTADOS.indexOf(p.estado) < 0) throw fallo('Estado inválido.');
  const g = leer('gastos').filter(function (x) { return x.id === p.id; })[0];
  if (!g) throw fallo('Ese gasto ya no existe.');
  // El administrador revisa cualquiera; el supervisor, solo los de su equipo y nunca los propios.
  const deSuEquipo = esSupervisor(u) && g.usuario_id !== u.id && puedeVer(u, g.usuario_id);
  if (!(esAdmin(u) || deSuEquipo)) throw fallo('Solo puedes aprobar o rechazar gastos de tu equipo.');
  g.estado = p.estado;
  g.comentario_admin = p.estado === 'rechazado' ? texto(p.comentario, 200) : '';
  g.revisado_por = u.id;
  g.revisado_en = ahora();
  actualizar('gastos', g);
  const dueno = leer('usuarios').filter(function (x) { return x.id === g.usuario_id; })[0];
  if (dueno && dueno.id !== u.id && p.estado !== 'pendiente') {
    enviarCorreo(dueno.correo, 'Tu gasto de $' + g.monto + ' fue ' + p.estado,
      ['Hola ' + esc(dueno.nombre) + ':', esc(u.nombre) + ' marcó como <b>' + p.estado + '</b> tu gasto de <b>$' + esc(g.monto) + '</b> (' + esc(g.categoria) + (g.comercio ? ' · ' + esc(g.comercio) : '') + ', ' + esc(g.fecha) + ').']
        .concat(g.comentario_admin ? ['Motivo: ' + esc(g.comentario_admin)] : []));
  }
}

/* ------------------------------------------------------------------ */
/* Equipo                                                              */
/* ------------------------------------------------------------------ */

function cambiarPerfil(u, p) {
  if (!esAdmin(u)) throw fallo('Solo el administrador puede hacer esto.');
  if (p.id === u.id) throw fallo('No puedes cambiar tu propia cuenta desde aquí.');
  const otro = leer('usuarios').filter(function (x) { return x.id === p.id; })[0];
  if (!otro) throw fallo('No se encontró a esa persona.');
  const todos = leer('usuarios');
  const estabaActivo = otro.activo === '1';
  if (typeof p.activo === 'boolean') otro.activo = p.activo ? '1' : '0';
  if (ROLES.indexOf(p.rol) >= 0) otro.rol = p.rol;
  if (typeof p.jefe_id === 'string') otro.jefe_id = jefeValido(p.jefe_id, otro.id, todos);
  actualizar('usuarios', otro);
  if (!estabaActivo && otro.activo === '1') {
    enviarCorreo(otro.correo, 'Tu cuenta de Viáticos ya está activa', ['Hola ' + esc(otro.nombre) + ':', 'Ya puedes entrar con tu correo y tu clave para registrar tus gastos de viaje.']);
  }
  // Si deja de ser supervisor o se desactiva, su equipo queda sin jefe directo.
  if (otro.rol === 'colaborador' || otro.activo !== '1') {
    todos.forEach(function (x) { if (x.jefe_id === otro.id && x.id !== otro.id) { x.jefe_id = ''; actualizar('usuarios', x); } });
  }
  if (otro.activo !== '1') cerrarSesionesDe(otro.id);
}

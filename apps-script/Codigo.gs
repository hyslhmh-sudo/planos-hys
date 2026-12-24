/**
 * Circuitos sobre planos HyS · servicio de datos (Apps Script)
 * Servicio de Higiene y Seguridad Laboral · 19-12-2026 · protecciones de datos 24-12-2026
 *
 * PROTECCIONES (24-12-2026, pedido de Belén):
 *   - Respaldo automático: antes del primer cambio de cada día se guarda una copia completa de la planilla
 *     en la carpeta «RESPALDOS» (dentro de «CIRCUITOS SOBRE PLANOS HyS (privado)»). También: ejecutar «respaldarAhora».
 *   - Registro de cambios: cada cambio queda anotado en la pestaña «registro» de la planilla (fecha, origen, qué renglón,
 *     qué campos, qué decía y qué dice). Para volver atrás un renglón: ejecutar «restaurarUltimo» (ver abajo).
 *   - No pisar datos: la página manda lo que leyó antes (base). Si la planilla cambió mientras tanto, se combinan campo por campo:
 *     queda lo nuevo de la planilla y lo nuevo de la página. Un borrado no se hace si el renglón cambió después de leerlo.
 *   - Nada va a la papelera: al instalar archivos, el anterior se renombra «anterior-…»; la importación solo suma lo que falta.
 *
 * Guarda los datos en la planilla «DATOS · Circuitos sobre planos HyS»
 * y los planos, fotos e imágenes en la carpeta «ARCHIVOS» de Drive.
 * La página (GitHub Pages) solo trae el programa: los datos quedan privados acá.
 *
 * Cómo se usa (una sola vez):
 *   1) Pegar este archivo completo en el editor de Apps Script y guardar.
 *   2) Ejecutar «configurarClave» (menú de funciones) y anotar la clave que muestra el registro.
 *   3) Subir los .zip de la exportación a la carpeta «CIRCUITOS SOBRE PLANOS HyS (privado)».
 *   4) Ejecutar «instalarExportacion» (si se corta por tiempo, ejecutarla de nuevo: sigue donde quedó).
 *   5) Implementar › Nueva implementación › Aplicación web · Ejecutar como: yo · Quién tiene acceso: cualquier usuario.
 *      Copiar la URL que termina en /exec y pegarla en la página junto con la clave.
 */

const ID_PLANILLA = '1_GPvgh0zfiZsCkv-ds5n8N0ZGV_t788fa6HYb36TVKw';
const ID_CARPETA_PRINCIPAL = '1NQzifDk47UDUjknzsSELw_y3kds3Ug5i';
const ID_CARPETA_ARCHIVOS = '1eF7hqY0WZaJQejWmXU6wGGNilqu-17YI';
const COLECCIONES = ['planos', 'circuitos', 'marcas', 'capas', 'ajustes'];
const ENCABEZADO = ['id', 'plano', 'tipo', 'nombre', 'archivo de trabajo', 'modificado', 'datos (JSON)'];
const TROZO = 45000; // límite seguro de caracteres por celda
const ENC_REGISTRO = ['fecha', 'origen', 'colección', 'id', 'acción', 'campos', 'antes (JSON)', 'después (JSON)'];
const ZONA = 'America/Argentina/Buenos_Aires';

/* ---------------- web ---------------- */
function doGet(e) { return responder((e && e.parameter) || {}); }
function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (x) {}
  return responder(p);
}

function responder(p) {
  try {
    if (p.accion === 'ping' && !p.clave) return salida({ ok: true, servicio: 'Circuitos sobre planos HyS' });
    if (!claveOk(p.clave)) return salida({ ok: false, error: 'Clave incorrecta' });
    switch (p.accion) {
      case 'ping': return salida({ ok: true });
      case 'cargar': return salida({ ok: true, datos: cargarTodo() });
      case 'guardar': return salida(Object.assign({ ok: true }, guardarDoc(p.col, p.id, p.doc, p.base, p.origen)));
      case 'archivo': return salida(leerArchivo(p.nombre));
      case 'subir': return salida({ ok: true, nombre: subirArchivo(p.nombre, p.tipo, p.base64) });
    }
    return salida({ ok: false, error: 'Acción desconocida' });
  } catch (err) {
    return salida({ ok: false, error: String(err && err.message || err) });
  }
}

function salida(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- clave ---------------- */
function configurarClave() {
  const clave = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  PropertiesService.getScriptProperties().setProperty('CLAVE', clave);
  Logger.log('Clave de acceso (copiala en la página): ' + clave);
}
function claveOk(c) {
  const k = PropertiesService.getScriptProperties().getProperty('CLAVE');
  return !!k && c === k;
}

/* ---------------- planilla ---------------- */
function hoja(col) {
  const ss = SpreadsheetApp.openById(ID_PLANILLA);
  let h = ss.getSheetByName(col);
  if (!h) {
    h = ss.insertSheet(col);
    h.getRange(1, 1, 1, ENCABEZADO.length).setValues([ENCABEZADO]).setFontWeight('bold').setBackground('#0D313F').setFontColor('#FFFFFF');
    h.setFrozenRows(1);
  }
  const hoja1 = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (hoja1 && ss.getSheets().length > 1 && hoja1.getLastRow() === 0) ss.deleteSheet(hoja1);
  return h;
}

function filaDe(doc, col, id) {
  const json = JSON.stringify(doc);
  const trozos = [];
  for (let i = 0; i < json.length; i += TROZO) trozos.push(json.slice(i, i + TROZO));
  const nombre = doc.nombre || doc.n || '';
  return [id, doc.pid || '', doc.tipo || doc.tema || '', String(nombre).slice(0, 200), doc.cap || '', new Date()].concat(trozos.length ? trozos : ['']);
}

function cargarTodo() {
  const out = {};
  COLECCIONES.forEach(function (col) {
    out[col] = {};
    const h = hoja(col);
    const n = h.getLastRow();
    if (n < 2) return;
    const ancho = h.getLastColumn();
    const v = h.getRange(2, 1, n - 1, ancho).getValues();
    v.forEach(function (fila) {
      const id = String(fila[0] || '');
      if (!id) return;
      const json = fila.slice(6).join('');
      if (!json) return;
      try { out[col][id] = JSON.parse(json); } catch (e) {}
    });
  });
  return out;
}

/* lee el JSON actual de un renglón (o null) */
function leerFila(h, fila) {
  if (!fila) return null;
  const ancho = h.getLastColumn();
  const v = h.getRange(fila, 1, 1, ancho).getValues()[0];
  const json = v.slice(6).join('');
  if (!json) return null;
  try { return JSON.parse(json); } catch (e) { return null; }
}

/* combinación de tres versiones, igual que en la página: b = lo que la página leyó, l = lo que manda la página, v = lo que hay en la planilla */
function jsn(o) { return o === undefined ? undefined : JSON.stringify(o); }
function esObj(o) { return !!o && typeof o === 'object' && !Array.isArray(o); }
function fusion3(b, l, v) {
  const o = {};
  const claves = {};
  Object.keys(v).forEach(function (k) { claves[k] = 1; });
  Object.keys(l).forEach(function (k) { claves[k] = 1; });
  Object.keys(claves).forEach(function (k) {
    const B = jsn(b[k]), L = jsn(l[k]), V = jsn(v[k]);
    let x;
    if (L === B) x = v[k];
    else if (V === B || L === V) x = l[k];
    else if (k === 'mod') x = Math.max(+l[k] || 0, +v[k] || 0);
    else if (k === 'fotos') {
      const bs = b[k] || [], ls = l[k] || [], vs = v[k] || [];
      x = vs.filter(function (q) { return ls.indexOf(q) >= 0 || bs.indexOf(q) < 0; })
        .concat(ls.filter(function (q) { return vs.indexOf(q) < 0 && bs.indexOf(q) < 0; }));
    }
    else if (esObj(l[k]) && esObj(v[k])) x = fusion3(esObj(b[k]) ? b[k] : {}, l[k], v[k]);
    else x = l[k];
    if (x !== undefined) o[k] = x;
  });
  return o;
}

function guardarDoc(col, id, doc, base, origen) {
  if (COLECCIONES.indexOf(col) < 0 || !id) throw new Error('Datos inválidos');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    respaldoDelDia();
    const h = hoja(col);
    const n = h.getLastRow();
    let fila = 0;
    if (n >= 2) {
      const f = h.getRange(2, 1, n - 1, 1).createTextFinder(String(id)).matchEntireCell(true).findNext();
      if (f) fila = f.getRow();
    }
    const actual = leerFila(h, fila);
    const quien = origen || 'página';
    if (doc === null || doc === undefined) {
      if (!fila) return {};
      // no borrar si el renglón cambió después de que la página lo leyó
      if (base && actual && jsn(actual) !== base) {
        anotar(quien, col, id, 'borrado rechazado (el renglón había cambiado)', '', actual, actual);
        return { doc: actual };
      }
      anotar(quien, col, id, 'baja', Object.keys(actual || {}).join(', '), actual, null);
      h.deleteRow(fila);
      return {};
    }
    let final = doc;
    if (actual && base && jsn(actual) !== base) {
      try { final = fusion3(JSON.parse(base), doc, actual); } catch (e) { final = doc; }
    }
    if (actual && jsn(actual) === jsn(final)) return { doc: final };
    const valores = filaDe(final, col, id);
    if (!fila) fila = n + 1;
    if (fila > h.getMaxRows()) h.insertRowsAfter(h.getMaxRows(), 500); // la hoja llena no deja agregar filas nuevas
    const ancho = Math.max(h.getLastColumn(), valores.length);
    const completa = valores.concat(new Array(ancho - valores.length).fill(''));
    h.getRange(fila, 1, 1, ancho).setValues([completa]);
    // registro: solo los campos que cambiaron
    const a = actual || {}, campos = [], antes = {}, despues = {};
    const todas = {};
    Object.keys(a).forEach(function (k) { todas[k] = 1; });
    Object.keys(final).forEach(function (k) { todas[k] = 1; });
    Object.keys(todas).forEach(function (k) {
      if (jsn(a[k]) !== jsn(final[k])) { campos.push(k); if (k in a) antes[k] = a[k]; if (k in final) despues[k] = final[k]; }
    });
    anotar(quien, col, id, actual ? 'cambio' : 'alta', campos.join(', '), actual ? antes : null, despues);
    return { doc: final };
  } finally {
    lock.releaseLock();
  }
}

/* ---------------- registro de cambios ---------------- */
function hojaRegistro() {
  const ss = SpreadsheetApp.openById(ID_PLANILLA);
  let h = ss.getSheetByName('registro');
  if (!h) {
    h = ss.insertSheet('registro');
    h.getRange(1, 1, 1, ENC_REGISTRO.length).setValues([ENC_REGISTRO]).setFontWeight('bold').setBackground('#0D313F').setFontColor('#FFFFFF');
    h.setFrozenRows(1);
  }
  return h;
}
function anotar(origen, col, id, accion, campos, antes, despues) {
  try {
    const corta = function (o) { const t = o === null || o === undefined ? '' : JSON.stringify(o); return t.length > TROZO ? t.slice(0, TROZO) + '…(cortado)' : t; };
    hojaRegistro().appendRow([new Date(), origen, col, id, accion, String(campos || '').slice(0, 500), corta(antes), corta(despues)]);
  } catch (e) { /* el registro nunca frena un guardado */ }
}

/** Vuelve un renglón a como estaba antes de su último cambio registrado.
 *  Uso: cambiar las dos líneas de abajo (colección e id) y ejecutar «restaurarUltimo». Queda anotado en el registro. */
function restaurarUltimo() {
  const COL = 'planos';      // planos, circuitos, marcas, capas o ajustes
  const ID = 'escribir-el-id';
  const h = hojaRegistro();
  const n = h.getLastRow();
  if (n < 2) { Logger.log('El registro está vacío.'); return; }
  const v = h.getRange(2, 1, n - 1, ENC_REGISTRO.length).getValues();
  for (let i = v.length - 1; i >= 0; i--) {
    if (v[i][2] !== COL || String(v[i][3]) !== ID) continue;
    const acc = String(v[i][4]);
    if (acc.indexOf('rechazado') >= 0 || acc.indexOf('restaurado') >= 0) continue;
    const hs = hoja(COL), nn = hs.getLastRow();
    let fila = 0;
    if (nn >= 2) { const f = hs.getRange(2, 1, nn - 1, 1).createTextFinder(ID).matchEntireCell(true).findNext(); if (f) fila = f.getRow(); }
    const actual = leerFila(hs, fila) || {};
    let previo;
    if (acc === 'baja') previo = JSON.parse(v[i][6]);
    else if (acc === 'alta') { Logger.log('El último cambio fue el alta: no hay versión anterior.'); return; }
    else {
      previo = JSON.parse(JSON.stringify(actual));
      const antes = v[i][6] ? JSON.parse(v[i][6]) : {};
      String(v[i][5]).split(', ').forEach(function (k) { if (!k) return; if (k in antes) previo[k] = antes[k]; else delete previo[k]; });
    }
    respaldoDelDia();
    const valores = filaDe(previo, COL, ID);
    if (!fila) fila = nn + 1;
    const ancho = Math.max(hs.getLastColumn(), valores.length);
    hs.getRange(fila, 1, 1, ancho).setValues([valores.concat(new Array(ancho - valores.length).fill(''))]);
    anotar('restaurarUltimo', COL, ID, 'restaurado (deshace el cambio del ' + Utilities.formatDate(new Date(v[i][0]), ZONA, 'dd/MM/yyyy HH:mm') + ')', v[i][5], actual, previo);
    Logger.log('Listo: ' + COL + ' / ' + ID + ' volvió a como estaba antes del cambio del ' + Utilities.formatDate(new Date(v[i][0]), ZONA, 'dd/MM/yyyy HH:mm') + '. En la página, tocá «Actualizar».');
    return;
  }
  Logger.log('No hay cambios registrados para ' + COL + ' / ' + ID + '.');
}

/* ---------------- respaldos ---------------- */
function carpetaRespaldos() {
  const princ = DriveApp.getFolderById(ID_CARPETA_PRINCIPAL);
  const it = princ.getFoldersByName('RESPALDOS');
  return it.hasNext() ? it.next() : princ.createFolder('RESPALDOS');
}
function respaldarAhora() {
  const nombre = 'DATOS · respaldo ' + Utilities.formatDate(new Date(), ZONA, 'yyyy-MM-dd HH.mm');
  const copia = DriveApp.getFileById(ID_PLANILLA).makeCopy(nombre, carpetaRespaldos());
  PropertiesService.getScriptProperties().setProperty('RESPALDO_DIA', Utilities.formatDate(new Date(), ZONA, 'yyyy-MM-dd'));
  Logger.log('Respaldo hecho: ' + nombre + ' · ' + copia.getUrl());
  return copia.getUrl();
}
/* antes del primer cambio de cada día */
function respaldoDelDia() {
  const hoy = Utilities.formatDate(new Date(), ZONA, 'yyyy-MM-dd');
  if (PropertiesService.getScriptProperties().getProperty('RESPALDO_DIA') === hoy) return;
  try { respaldarAhora(); } catch (e) { /* si no se pudo, se intenta en el próximo cambio */ }
}

/* ---------------- archivos ---------------- */
function carpetaArchivos() { return DriveApp.getFolderById(ID_CARPETA_ARCHIVOS); }

function leerArchivo(nombre) {
  if (!nombre) return { ok: false, error: 'Falta el nombre' };
  let f = null;
  if (nombre.indexOf('drive:') === 0) f = DriveApp.getFileById(nombre.slice(6));
  else {
    const it = carpetaArchivos().getFilesByName(nombre);
    if (it.hasNext()) f = it.next();
  }
  if (!f) return { ok: false, error: 'No está el archivo ' + nombre };
  const b = f.getBlob();
  return { ok: true, tipo: b.getContentType(), base64: Utilities.base64Encode(b.getBytes()) };
}

function subirArchivo(nombre, tipo, base64) {
  if (!base64) throw new Error('Archivo vacío');
  const limpio = String(nombre || 'archivo').replace(/[^\w.\-]/g, '_');
  const nom = 'subidos/' + Utilities.formatDate(new Date(), 'America/Argentina/Buenos_Aires', 'yyyyMMdd-HHmmss') + '-' + limpio;
  const blob = Utilities.newBlob(Utilities.base64Decode(base64), tipo || 'application/octet-stream', nom);
  carpetaArchivos().createFile(blob);
  return nom;
}

/* ---------------- instalación desde la exportación ---------------- */
function instalarExportacion() {
  const inicio = Date.now();
  const props = PropertiesService.getScriptProperties();
  const hechos = JSON.parse(props.getProperty('ZIP_HECHOS') || '[]');
  const destino = carpetaArchivos();
  const zips = [];
  const it = DriveApp.getFolderById(ID_CARPETA_PRINCIPAL).getFiles();
  while (it.hasNext()) {
    const f = it.next();
    if (/exportacion parte \d+ de \d+\.zip$/i.test(f.getName())) zips.push(f);
  }
  if (!zips.length) { Logger.log('No encontré los .zip de la exportación en la carpeta principal.'); return; }
  zips.sort(function (a, b) { return a.getName() < b.getName() ? -1 : 1; });
  for (let i = 0; i < zips.length; i++) {
    const z = zips[i];
    if (hechos.indexOf(z.getId()) >= 0) continue;
    if (Date.now() - inicio > 4.5 * 60 * 1000) { Logger.log('Se cortó por tiempo: ejecutá «instalarExportacion» de nuevo.'); return; }
    const blobs = Utilities.unzip(z.getBlob());
    blobs.forEach(function (b) {
      const nom = b.getName();
      if (!nom || /\/$/.test(nom)) return;
      if (nom === 'datos.json') { importarDatos(b.getDataAsString('UTF-8')); return; }
      const previo = destino.getFilesByName(nom);
      const marca = Utilities.formatDate(new Date(), ZONA, 'yyyyMMdd-HHmmss');
      while (previo.hasNext()) { const f = previo.next(); f.setName('anterior-' + marca + '-' + nom.replace(/\//g, '_')); } // nada a la papelera
      destino.createFile(b.setName(nom));
    });
    hechos.push(z.getId());
    props.setProperty('ZIP_HECHOS', JSON.stringify(hechos));
    Logger.log('Instalado: ' + z.getName() + ' (' + blobs.length + ' archivos)');
  }
  Logger.log('Instalación completa.');
}

function importarDatos(txt) {
  // Desde el 24-12-2026 la importación nunca borra ni pisa: solo suma los renglones que no están en la planilla.
  respaldoDelDia();
  const d = JSON.parse(txt);
  COLECCIONES.forEach(function (col) {
    const h = hoja(col);
    const existentes = {};
    if (h.getLastRow() > 1) h.getRange(2, 1, h.getLastRow() - 1, 1).getValues().forEach(function (f) { existentes[String(f[0])] = 1; });
    const docs = d[col] || {};
    const filas = Object.keys(docs).filter(function (id) { return !existentes[id]; }).map(function (id) { return filaDe(docs[id], col, id); });
    if (!filas.length) return;
    const ancho = filas.reduce(function (m, f) { return Math.max(m, f.length); }, ENCABEZADO.length);
    const rect = filas.map(function (f) { return f.concat(new Array(ancho - f.length).fill('')); });
    const desde = h.getLastRow() + 1;
    if (desde + rect.length - 1 > h.getMaxRows()) h.insertRowsAfter(h.getMaxRows(), rect.length + 100);
    h.getRange(desde, 1, rect.length, ancho).setValues(rect);
    filas.forEach(function (f) { anotar('importación', col, f[0], 'alta', '', null, null); });
  });
  Logger.log('Importación: se sumaron solo los renglones que faltaban (no se borró ni se pisó nada).');
}

/** Vuelve a instalar todos los .zip desde cero (por si hizo falta repetir). */
function reiniciarInstalacion() {
  PropertiesService.getScriptProperties().deleteProperty('ZIP_HECHOS');
  Logger.log('Listo: la próxima «instalarExportacion» procesa todos los .zip otra vez.');
}

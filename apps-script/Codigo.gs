/**
 * Circuitos sobre planos HyS · servicio de datos (Apps Script)
 * Servicio de Higiene y Seguridad Laboral · versión 0 (19-12-2026)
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
      case 'guardar': guardarDoc(p.col, p.id, p.doc); return salida({ ok: true });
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

function guardarDoc(col, id, doc) {
  if (COLECCIONES.indexOf(col) < 0 || !id) throw new Error('Datos inválidos');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const h = hoja(col);
    const n = h.getLastRow();
    let fila = 0;
    if (n >= 2) {
      const f = h.getRange(2, 1, n - 1, 1).createTextFinder(String(id)).matchEntireCell(true).findNext();
      if (f) fila = f.getRow();
    }
    if (doc === null || doc === undefined) {
      if (fila) h.deleteRow(fila);
      return;
    }
    const valores = filaDe(doc, col, id);
    if (!fila) fila = n + 1;
    if (fila > h.getMaxRows()) h.insertRowsAfter(h.getMaxRows(), 500); // la hoja llena no deja agregar filas nuevas
    const ancho = Math.max(h.getLastColumn(), valores.length);
    const completa = valores.concat(new Array(ancho - valores.length).fill(''));
    h.getRange(fila, 1, 1, ancho).setValues([completa]);
  } finally {
    lock.releaseLock();
  }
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
      while (previo.hasNext()) previo.next().setTrashed(true);
      destino.createFile(b.setName(nom));
    });
    hechos.push(z.getId());
    props.setProperty('ZIP_HECHOS', JSON.stringify(hechos));
    Logger.log('Instalado: ' + z.getName() + ' (' + blobs.length + ' archivos)');
  }
  Logger.log('Instalación completa.');
}

function importarDatos(txt) {
  const d = JSON.parse(txt);
  COLECCIONES.forEach(function (col) {
    const h = hoja(col);
    if (h.getLastRow() > 1) h.getRange(2, 1, h.getLastRow() - 1, h.getLastColumn()).clearContent();
    const docs = d[col] || {};
    const filas = Object.keys(docs).map(function (id) { return filaDe(docs[id], col, id); });
    if (!filas.length) return;
    const ancho = filas.reduce(function (m, f) { return Math.max(m, f.length); }, ENCABEZADO.length);
    const rect = filas.map(function (f) { return f.concat(new Array(ancho - f.length).fill('')); });
    h.getRange(2, 1, rect.length, ancho).setValues(rect);
  });
  Logger.log('Datos importados a la planilla.');
}

/** Vuelve a instalar todos los .zip desde cero (por si hizo falta repetir). */
function reiniciarInstalacion() {
  PropertiesService.getScriptProperties().deleteProperty('ZIP_HECHOS');
  Logger.log('Listo: la próxima «instalarExportacion» procesa todos los .zip otra vez.');
}

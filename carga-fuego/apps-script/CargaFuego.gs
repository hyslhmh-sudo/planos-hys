/**
 * CARGA DE FUEGO · Sistema HyS
 * Servicio de Higiene y Seguridad Laboral · HZT / HMH
 *
 * Script de la planilla «CARGA DE FUEGO · Sistema HyS».
 * Lo usa la herramienta del celular «Carga de fuego HyS» para leer los locales y el catálogo,
 * guardar las fichas de relevamiento (con hasta 5 fotos por local) y recalcular los resultados.
 *
 * Marco: Ley 19.587; Dto. 351/79, cap. 18 y Anexo VII (carga de fuego); Res. SRT 905/2015.
 * Fórmula: Qf = Σ (kg × poder calorífico) / (m² × 4400), en kg de madera equivalente por m².
 *
 * Instalación (una sola vez):
 *  1. Abrir la planilla › Extensiones › Apps Script, pegar este archivo completo y guardar.
 *  2. Ejecutar la función configurarClave (menú de arriba) y copiar la clave que aparece en el registro.
 *  3. Implementar › Nueva implementación › Aplicación web · Ejecutar como: yo · Acceso: cualquier persona.
 *  4. Copiar la URL de la aplicación web y pegarla, con la clave, en «Conexión» de la herramienta.
 */

const CARPETA_FOTOS = '1_B3jMsbir97XAUuMVS_Epq3CrD_HniF5'; // Drive › PLAN DE INCENDIO… › CARGA DE FUEGO · fotos de relevamiento
const KCAL_MADERA = 4400;
const TZ = 'America/Argentina/Buenos_Aires';

/* ---------------- menú de la planilla ---------------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Carga de fuego')
    .addItem('Recalcular tipos y sectores', 'recalcular')
    .addItem('Rearmar el anexo de carga de fuego por sector', 'rearmarAnexoDesdeMenu')
    .addItem('Ayuda', 'mostrarAyuda')
    .addToUi();
}
function mostrarAyuda() {
  SpreadsheetApp.getActive().getSheetByName('AYUDA').activate();
}

/* ---------------- web ---------------- */
function doGet(e) { return responder((e && e.parameter) || {}); }
function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) { p = (e && e.parameter) || {}; }
  return responder(p);
}
function responder(p) {
  try {
    if (p.accion === 'ping' && !p.clave) return salida({ ok: true, servicio: 'Carga de fuego HyS' });
    if (!claveOk(p.clave)) return salida({ ok: false, error: 'Clave incorrecta' });
    switch (p.accion) {
      case 'ping': return salida({ ok: true });
      case 'cargar': return salida({ ok: true, datos: cargar() });
      case 'foto': return salida({ ok: true, foto: guardarFoto(p) });
      case 'guardar': return salida({ ok: true, resultado: guardarFicha(p.ficha) });
      case 'recalcular': return salida({ ok: true, resultado: recalcular() });
      case 'anexo': return salida({ ok: true, anexo: armarAnexo() });
      case 'planosLote': return salida({ ok: true, escritos: planosLote(p.col, p.docs) });
    }
    return salida({ ok: false, error: 'Acción desconocida' });
  } catch (err) {
    return salida({ ok: false, error: String((err && err.message) || err) });
  }
}
function salida(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- clave ---------------- */
function configurarClave() {
  const clave = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  PropertiesService.getScriptProperties().setProperty('CLAVE', clave);
  Logger.log('Clave de acceso (copiala en la herramienta, en «Conexión»): ' + clave);
}
function claveOk(c) {
  const k = PropertiesService.getScriptProperties().getProperty('CLAVE');
  return !!k && c === k;
}

/* ---------------- utilidades de hojas ---------------- */
function hoja(nombre) {
  const h = SpreadsheetApp.getActive().getSheetByName(nombre);
  if (!h) throw new Error('Falta la hoja ' + nombre);
  return h;
}
function norm(s) {
  return String(s || '').toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim();
}
/** Devuelve {enc, filas, col(nombre)} buscando las columnas por el texto del encabezado. */
function tabla(nombre) {
  const h = hoja(nombre);
  const v = h.getDataRange().getValues();
  const enc = (v[0] || []).map(norm);
  const col = (txt) => { const t = norm(txt); const i = enc.findIndex(x => x.indexOf(t) === 0); return i; };
  return { h, enc, filas: v.slice(1), col };
}
// marca de tiempo de una ficha (todas las filas de una misma ficha llevan la misma fecha y hora)
function marca(x) { return x instanceof Date ? x.getTime() : String(x || ''); }
function ultimaFicha(filas) {
  const u = {};
  filas.forEach(r => { if (!r[2]) return; const k = r[1] + '|' + r[2], m = marca(r[0]); if (u[k] == null || m > u[k]) u[k] = m; });
  return u;
}
function num(x) {
  if (typeof x === 'number') return x;
  const s = String(x || '').replace(/\./g, '').replace(',', '.');
  const n = parseFloat(s);
  return isNaN(n) ? null : n;
}

/* ---------------- cargar datos para la herramienta ---------------- */
function cargar() {
  const L = tabla('LOCALES');
  const cP = 0, cC = L.col('CODIGO'), cM = L.col('M2'), cS = L.col('SECTOR'), cSv = L.col('SERVICIO'),
    cN = L.col('NOMBRE EN EL PLANO'), cD = L.col('ROTULO'), cT = L.col('TIPO'), cR = L.col('RELEVAR (MODELO');
  const locales = L.filas.filter(r => r[cC]).map(r => ({
    planta: String(r[cP]), cod: String(r[cC]), m2: num(r[cM]), sector: String(r[cS] || 's/d'),
    servicio: String(r[cSv] || 's/d'), nombre: String(r[cN] || ''), dwg: String(r[cD] || ''),
    tipo: String(r[cT] || 's/d'), relevar: cR >= 0 ? String(r[cR] || 'No') : 'No'
  }));
  // carga de fuego de cada local, con el mismo orden que usa el cálculo de sectores
  const cK = L.col('CARGA KG/M2'), cEst = L.col('CARGA ESTIMADA CON EL MOBILIARIO'), cRef = L.col('CARGA DE REFERENCIA'), cFRef = L.col('FUENTE DE LA REFERENCIA');
  const T = tabla('TIPOS'), cUs = T.col('CARGA QUE SE USA'), cRT = T.col('REFERENCIA (KG'), cFT = T.col('FUENTE DE LA REFERENCIA');
  const usar = {}, refT = {};
  T.filas.forEach(r => {
    const u = cUs >= 0 ? num(r[cUs]) : null; if (u != null) usar[r[0]] = u;
    const t = cRT >= 0 ? num(r[cRT]) : null; if (t != null) refT[r[0]] = { v: t, f: cFT >= 0 ? String(r[cFT] || '') : '' };
  });
  const filasL = L.filas.filter(r => r[cC]);
  locales.forEach((l, i) => {
    const r = filasL[i];
    const med = cK >= 0 ? num(r[cK]) : null, est = cEst >= 0 ? num(r[cEst]) : null, ref = cRef >= 0 ? num(r[cRef]) : null;
    let v = null, o = '';
    if (med != null) { v = med; o = 'Medida en la recorrida (ficha del celular)'; }
    else if (est != null) { v = est; o = 'Estimada con el mobiliario cargado para este local'; }
    else if (usar[l.tipo] != null) { v = usar[l.tipo]; o = 'Promedio medido de los locales del mismo tipo'; }
    else if (refT[l.tipo]) { v = refT[l.tipo].v; o = 'Valor del tipo de local: ' + (refT[l.tipo].f || 'hoja TIPOS'); }
    else if (ref != null) { v = ref; o = cFRef >= 0 ? String(r[cFRef] || 'Tabla de referencia') : 'Tabla de referencia'; }
    l.carga = v == null ? null : Math.round(v * 100) / 100;
    l.origen = o;
  });
  // lo cargado en cada local: recorridas (MUESTRAS) y estimación (MOBILIARIO POR LOCAL)
  const fecha = x => x instanceof Date ? Utilities.formatDate(x, TZ, 'dd/MM/yyyy') : String(x || 's/d');
  const detalle = {};
  const sumar = (k, o) => (detalle[k] = detalle[k] || []).push(o);
  const MU = SpreadsheetApp.getActive().getSheetByName('MUESTRAS');
  const vMU = MU && MU.getLastRow() > 1 ? MU.getRange(2, 1, MU.getLastRow() - 1, 10).getValues() : [];
  const ultimaMU = ultimaFicha(vMU);
  vMU.forEach(r => {
    if (!r[2]) return;
    const kc = num(r[7]);
    const vigente = marca(r[0]) === ultimaMU[r[1] + '|' + r[2]];
    sumar(r[1] + '|' + r[2], { fecha: fecha(r[0]), origen: vigente ? 'Recorrida' : 'Recorrida anterior (reemplazada, no se usa)', objeto: String(r[4]), cant: num(r[5]), kg: kc == null ? null : Math.round(kc / KCAL_MADERA * 100) / 100, quien: String(r[8] || ''), obs: String(r[9] || '') });
  });
  const MB = SpreadsheetApp.getActive().getSheetByName('MOBILIARIO POR LOCAL');
  if (MB && MB.getLastRow() > 3) MB.getRange(4, 1, MB.getLastRow() - 3, 9).getValues().forEach(r => {
    if (!r[1]) return;
    const kg = num(r[7]);
    sumar(r[0] + '|' + r[1], { fecha: fecha(r[8]), origen: 'Estimación', objeto: String(r[3]), cant: num(r[4]), unidad: num(r[5]), kg: kg == null ? null : Math.round(kg * 100) / 100, fuente: String(r[6] || ''), uso: String(r[2] || '') });
  });
  const K = tabla('CATALOGO');
  const catalogo = K.filas.filter(r => r[0]).map(r => ({
    objeto: String(r[0]), material: String(r[1] || ''), kg: num(r[2]), pci: num(r[3]), como: String(r[4] || ''),
    grupo: String(r[5] || ''), ficha: !r[6] || norm(r[6]) === 'SI'
  }));
  const F = SpreadsheetApp.getActive().getSheetByName('FICHAS');
  const hechos = {};
  if (F && F.getLastRow() > 1) {
    F.getRange(2, 1, F.getLastRow() - 1, 4).getValues().forEach(r => { if (r[2]) hechos[r[1] + '|' + r[2]] = Utilities.formatDate(new Date(r[0]), TZ, 'dd/MM/yyyy'); });
  }
  return { locales, catalogo, hechos, detalle };
}

/* ---------------- fotos ---------------- */
function guardarFoto(p) {
  const carpeta = DriveApp.getFolderById(CARPETA_FOTOS);
  const nombre = String(p.nombre || 'foto.jpg').replace(/[^\wáéíóúñÁÉÍÓÚÑ .-]/g, '');
  const blob = Utilities.newBlob(Utilities.base64Decode(p.base64), p.tipo || 'image/jpeg', nombre);
  const f = carpeta.createFile(blob);
  return { id: f.getId(), url: f.getUrl(), nombre };
}

/* ---------------- ficha ---------------- */
function hojaFichas() {
  const ss = SpreadsheetApp.getActive();
  let F = ss.getSheetByName('FICHAS');
  if (!F) {
    F = ss.insertSheet('FICHAS', ss.getSheets().length);
    F.appendRow(['FECHA', 'PLANTA', 'CODIGO DEL LOCAL', 'TIPO', 'COINCIDE CON EL PLANO', 'SIN ACCESO', 'FOTOS', 'RELEVARON', 'CARGA DEL LOCAL (KG MADERA/M2)', 'DATOS COMPLETOS', 'OBSERVACIONES', 'ID']);
    F.setFrozenRows(1);
  }
  return F;
}
function guardarFicha(fi) {
  if (!fi || !fi.cod || !fi.planta) throw new Error('Falta la planta o el número de local');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ahora = new Date();
    const F = hojaFichas();
    // si la misma ficha ya llegó (reintento sin conexión), no se duplica
    if (fi.id && F.getLastRow() > 1) {
      const ids = F.getRange(2, 12, F.getLastRow() - 1, 1).getValues().map(r => r[0]);
      if (ids.indexOf(fi.id) >= 0) return { repetida: true };
    }
    const cat = {}; cargar().catalogo.forEach(c => cat[c.objeto] = c);
    const M = hoja('MUESTRAS');
    let kcal = 0, completo = true;
    const filas = [];
    (fi.items || []).forEach(it => {
      const cant = num(it.cantidad); if (!cant) return;
      const c = cat[it.objeto] || {};
      const kgU = it.kg != null && it.kg !== '' ? num(it.kg) : c.kg;
      const kg = kgU != null ? cant * kgU : null;
      // objeto que no está en el catálogo (otro o pasado de la estimación): los kilos se toman como madera equivalente
      const pci = c.pci != null ? c.pci : (it.pci != null && it.pci !== '' ? num(it.pci) : (kgU != null ? KCAL_MADERA : null));
      const kc = kg != null && pci != null ? kg * pci : null;
      if (kc == null && !(c.kg === 0)) completo = false;
      if (kc != null) kcal += kc;
      filas.push([ahora, fi.planta, fi.cod, fi.tipo || '', it.objeto + (it.desc ? ' · ' + it.desc : ''), cant,
        kg == null ? 's/d' : kg, kc == null ? 's/d' : kc, fi.relevaron || '', it.obs || '']);
    });
    if (filas.length) M.getRange(M.getLastRow() + 1, 1, filas.length, filas[0].length).setValues(filas);
    let loc = cargar().locales.find(l => l.planta === fi.planta && l.cod === fi.cod);
    if (!loc && fi.nuevo) {
      // local que no estaba en la lista: se agrega a LOCALES para que entre en el cálculo
      const L = hoja('LOCALES');
      const enc = L.getRange(1, 1, 1, L.getLastColumn()).getValues()[0].map(norm);
      const fila = enc.map(h => h === 'PLANTA' ? fi.planta : h === 'CODIGO' ? fi.cod : h === 'M2' ? (fi.nuevo.m2 || 's/d') : h === 'SECTOR' ? 's/d' :
        h === 'SERVICIO' ? (fi.nuevo.servicio || 's/d') : h === 'TIPO' ? (fi.tipo || 's/d') : h.indexOf('DE DONDE') === 0 ? 'agregado desde la ficha del celular: revisar' :
        h.indexOf('RELEVAR (MODELO') === 0 ? 'Agregado' : h.indexOf('RELEVAR UNO') === 0 ? 'No' : '');
      L.appendRow(fila);
      loc = { planta: fi.planta, cod: fi.cod, m2: fi.nuevo.m2, tipo: fi.tipo };
    }
    loc = loc || {};
    // corrección de tipo o nombre hecha en la recorrida
    if (loc.cod && ((fi.tipo && fi.tipo !== loc.tipo) || (fi.nombreLocal && fi.nombreLocal !== (loc.nombre || loc.dwg)))) {
      const L2 = tabla('LOCALES'); const cC = L2.col('CODIGO'), cT = L2.col('TIPO'), cN = L2.col('NOMBRE EN EL PLANO'), cO = L2.col('DE DONDE SALE');
      const i = L2.filas.findIndex(r => String(r[0]) === fi.planta && String(r[cC]) === fi.cod);
      if (i >= 0) {
        if (fi.tipo && fi.tipo !== loc.tipo) { L2.h.getRange(i + 2, cT + 1).setValue(fi.tipo); if (cO >= 0) L2.h.getRange(i + 2, cO + 1).setValue('corregido en la recorrida (' + (fi.relevaron || '') + ')'); loc.tipo = fi.tipo; }
        if (fi.nombreLocal && fi.nombreLocal !== (loc.nombre || loc.dwg) && cN >= 0) L2.h.getRange(i + 2, cN + 1).setValue(fi.nombreLocal);
      }
    }
    const q = !fi.sinAcceso && loc.m2 && completo ? kcal / (loc.m2 * KCAL_MADERA) : null; // sin acceso: no hay carga medida
    F.appendRow([ahora, fi.planta, fi.cod, fi.tipo || loc.tipo || '', fi.coincide || 's/d', fi.sinAcceso ? 'Sí' : 'No',
      (fi.fotos || []).map(f => f.url).join('\n'), fi.relevaron || '', q == null ? 's/d' : Math.round(q * 100) / 100,
      completo ? 'Sí' : 'No (falta kg o poder calorífico en el catálogo)', fi.obs || '', fi.id || '']);
    recalcular();
    return { carga: q, completo };
  } finally { lock.releaseLock(); }
}

/* ---------------- recálculo por tipo y por sector ---------------- */
function recalcular() {
  const d = cargar();
  const cat = {}; d.catalogo.forEach(c => cat[norm(c.objeto)] = c);
  // carga por local relevado: se recalcula desde MUESTRAS (así toma los kg y poderes caloríficos que se completen después)
  const M = tabla('MUESTRAS');
  const porLocal = {};
  // vale solo la ficha más reciente de cada local: las anteriores quedan como historial en MUESTRAS
  const ultima = ultimaFicha(M.filas);
  M.filas.forEach(r => {
    if (!r[2]) return;
    const k = r[1] + '|' + r[2];
    if (marca(r[0]) !== ultima[k]) return;
    const obj = norm(String(r[4]).split(' · ')[0]);
    const c = cat[obj] || {};
    const cant = num(r[5]) || 0;
    let kg = num(r[6]); if (kg == null && c.kg != null) kg = cant * c.kg;
    const pci = c.pci;
    const o = porLocal[k] || (porLocal[k] = { kcal: 0, completo: true });
    const kcGuardado = num(r[7]); // lo calculado al guardar la ficha (objetos fuera del catálogo o pasados de la estimación)
    if (kg != null && pci != null) o.kcal += kg * pci;
    else if (kcGuardado != null) o.kcal += kcGuardado;
    else if (!(c.kg === 0)) o.completo = false;
  });
  const locs = d.locales;
  const q = {};
  locs.forEach(l => { const o = porLocal[l.planta + '|' + l.cod]; if (o && o.completo && l.m2) q[l.planta + '|' + l.cod] = o.kcal / (l.m2 * KCAL_MADERA); });
  // LOCALES: carga medida
  const L = tabla('LOCALES'); const cQ = L.col('CARGA KG/M2');
  if (cQ >= 0) {
    const vals = L.filas.map(r => { const v = q[r[0] + '|' + r[L.col('CODIGO')]]; return [v == null ? (porLocal[r[0] + '|' + r[L.col('CODIGO')]] ? 's/d' : '') : Math.round(v * 100) / 100]; });
    if (vals.length) L.h.getRange(2, cQ + 1, vals.length, 1).setValues(vals);
  }
  // TIPOS: promedio de los locales modelo de cada tipo
  const T = tabla('TIPOS');
  const cMu = T.col('MUESTRAS'), cMe = T.col('CARGA MEDIDA'), cUs = T.col('CARGA QUE SE USA');
  const porTipo = {};
  locs.forEach(l => { const v = q[l.planta + '|' + l.cod]; if (v != null) (porTipo[l.tipo] = porTipo[l.tipo] || []).push(v); });
  const usar = {};
  const tv = T.filas.map(r => {
    const a = porTipo[r[0]] || [];
    const m = a.length ? a.reduce((x, y) => x + y, 0) / a.length : null;
    if (m != null) usar[r[0]] = m;
    return [a.length, m == null ? 's/d' : Math.round(m * 100) / 100];
  });
  if (tv.length) {
    T.h.getRange(2, cMu + 1, tv.length, 1).setValues(tv.map(x => [x[0]]));
    T.h.getRange(2, cMe + 1, tv.length, 1).setValues(tv.map(x => [x[1]]));
    T.h.getRange(2, cUs + 1, tv.length, 1).setValues(tv.map(x => [x[1]]));
  }
  // referencia bibliográfica (tabla de Rosato): por tipo (hoja TIPOS) y por local (columna de LOCALES)
  const cRefT = T.col('REFERENCIA (KG'), refTipo = {};
  if (cRefT >= 0) T.filas.forEach(r => { const v = num(r[cRefT]); if (v != null) refTipo[r[0]] = v; });
  const cRefL = L.col('CARGA DE REFERENCIA'), refLoc = {};
  if (cRefL >= 0) L.filas.forEach(r => { const v = num(r[cRefL]); if (v != null) refLoc[r[0] + '|' + r[L.col('CODIGO')]] = v; });
  // estimación con el mobiliario de ese local (hoja MOBILIARIO POR LOCAL)
  const cEst = L.col('CARGA ESTIMADA CON EL MOBILIARIO'), estLoc = {};
  if (cEst >= 0) L.filas.forEach(r => { const v = num(r[cEst]); if (v != null) estLoc[r[0] + '|' + r[L.col('CODIGO')]] = v; });
  // SECTORES: Σ(carga × m²) / Σ m², con la carga de cada local en el mismo orden que la herramienta
  // (medida › estimación del local › promedio del tipo › valor del tipo › tabla de referencia)
  const S = hoja('SECTORES');
  const dR = cargar();
  const filas = sectoresConExigencias(resumenSectores(dR.locales), S, dR.detalle).map(s => [s.planta, s.sector, s.m2, s.n, s.sd, s.q == null ? 's/d' : s.q, s.riesgo, s.como, s.riesgoTxt, s.vent, s.F, s.potA + ' · ' + s.potB]);
  S.getRange(1, 9, 1, 4).setValues([['RIESGO (TABLA 2.1 DEL ANEXO VII: R3 MUY COMBUSTIBLE O R4 COMBUSTIBLE) · se puede cambiar', 'VENTILACIÓN (NATURAL O MECÁNICA) · se puede cambiar', 'RESISTENCIA AL FUEGO EXIGIBLE (CUADRO 2.2.1 O 2.2.2)', 'POTENCIAL EXTINTOR MÍNIMO (PUNTOS 4.1 Y 4.2)']]);
  if (S.getLastRow() > 1) S.getRange(2, 1, S.getLastRow() - 1, 12).clearContent();
  if (filas.length) S.getRange(2, 1, filas.length, 12).setValues(filas);
  return { sectores: filas.length };
}

/* exigencias del Anexo VII del Dto. 351/79 según carga de fuego, riesgo y ventilación */
const F_NAT = { 2: ['F60', 'F90', 'F120', 'F180', 'F180'], 3: ['F30', 'F60', 'F90', 'F120', 'F180'], 4: ['F30', 'F30', 'F60', 'F90', 'F120'], 5: ['—', 'F30', 'F30', 'F60', 'F90'] }; // cuadro 2.2.1
const F_MEC = { 2: ['NP', 'NP', 'NP', 'NP', 'NP'], 3: ['F60', 'F90', 'F120', 'F180', 'NP'], 4: ['F60', 'F60', 'F90', 'F120', 'F180'], 5: ['F30', 'F60', 'F60', 'F90', 'F120'] }; // cuadro 2.2.2
const POT_A = { 2: ['—', '—', '—', '—'], 3: ['1 A', '2 A', '3 A', '6 A'], 4: ['1 A', '1 A', '2 A', '4 A'], 5: ['1 A', '1 A', '1 A', '3 A'] }; // punto 4.1
const POT_B = { 2: ['6 B', '8 B', '10 B', '20 B'], 3: ['4 B', '6 B', '8 B', '10 B'], 4: ['—', '—', '—', '—'], 5: ['—', '—', '—', '—'] }; // punto 4.2
const NOM_RIESGO = { 2: 'R2 · Inflamable', 3: 'R3 · Muy combustible', 4: 'R4 · Combustible', 5: 'R5 · Poco combustible' };
function rango(q) { return q <= 15 ? 0 : q <= 30 ? 1 : q <= 60 ? 2 : q <= 100 ? 3 : 4; }
/** Suma a cada sector el riesgo y la ventilación (columnas que se pueden cambiar en SECTORES) y lo que exige el Anexo VII. */
const LIQ_LOCAL = /cocina|grupo[s]? electr|electr[oó]geno|laboratorio|farmacia|caldera|combustible|gasoil|aceite/i;
const LIQ_OBJ = /gasoil|aceite|alcohol|combustible|inflamable|solvente|xilol|formol/i;
function hayLiquidos(s, det) {
  return s.locales.some(l => LIQ_LOCAL.test((l.nombre || '') + ' ' + (l.servicio || '') + ' ' + (l.tipo || '')) ||
    (det && (det[l.planta + '|' + l.cod] || []).some(x => LIQ_OBJ.test(String(x.objeto)))));
}
function sectoresConExigencias(secs, S, det) {
  const prev = {};
  if (S && S.getLastRow() > 1) S.getRange(2, 1, S.getLastRow() - 1, 10).getValues().forEach(r => { if (r[1]) prev[r[0] + '|' + r[1]] = [r[8], r[9]]; });
  return secs.map(s => {
    const p = prev[s.planta + '|' + s.sector] || [];
    const m = String(p[0] || '').match(/R\s*([2-5])/i);
    const r = m ? +m[1] : 3;
    const vent = /mec/i.test(String(p[1] || '')) ? 'Mecánica' : 'Natural';
    s.riesgoN = r; s.riesgoTxt = NOM_RIESGO[r]; s.vent = vent;
    if (s.sector === 's/d') { s.F = 'No corresponde (no es sector de incendio)'; s.potA = '—'; s.potB = '—'; return s; }
    if (s.q == null) { s.F = 's/d'; s.potA = 's/d'; s.potB = 's/d'; return s; }
    const k = rango(s.q);
    s.liq = hayLiquidos(s, det);
    s.F = (vent === 'Mecánica' ? F_MEC : F_NAT)[r][k];
    s.potA = k === 4 ? 'Se determina en cada caso' : POT_A[r][k];
    s.potB = !s.liq ? 'sin clase B' : k === 4 ? 'Se determina en cada caso' : (POT_B[r][k] === '—' ? 'sin clase B' : POT_B[r][k]);
    return s;
  });
}

/* origen corto de la carga de un local, para el cálculo por sector y el anexo */
function origenCorto(o) {
  o = String(o || '');
  if (o.indexOf('Medida') === 0) return 'Recorrida';
  if (o.indexOf('Estimada') === 0) return 'Estimación del local';
  if (o.indexOf('Promedio') === 0) return 'Promedio del tipo';
  if (o.indexOf('Valor del tipo') === 0) return 'Valor del tipo de local';
  return o ? 'Tabla de referencia' : 's/d';
}
const ORDEN_ORIGEN = ['Recorrida', 'Estimación del local', 'Promedio del tipo', 'Valor del tipo de local', 'Tabla de referencia'];
function riesgoDe(q) { return q == null ? 's/d' : q <= 15 ? 'Bajo' : q <= 60 ? 'Medio' : 'Alto'; }
function ordenSector(a) {
  const m = String(a).match(/^Sector ([A-Z])(\d*)$/);
  return m ? '0' + m[1] + (m[2] || '0') : (a === 's/d' ? '9' : '5' + a);
}
/** Agrupa los locales por planta y sector de incendio. */
function resumenSectores(locs) {
  const sec = {};
  locs.forEach(l => {
    const k = l.planta + '|' + l.sector;
    const s = sec[k] || (sec[k] = { planta: l.planta, sector: l.sector, m2: 0, n: 0, sd: 0, kg: 0, m2c: 0, por: {}, locales: [] });
    s.n++; if (l.tipo === 's/d') s.sd++;
    s.locales.push(l);
    if (!l.m2) return;
    s.m2 += l.m2;
    const oc = origenCorto(l.origen);
    if (l.carga != null) { s.kg += l.carga * l.m2; s.m2c += l.m2; s.por[oc] = (s.por[oc] || 0) + l.m2; }
  });
  return Object.keys(sec).map(k => sec[k]).sort((a, b) => (a.planta === b.planta ? 0 : a.planta === 'PB' ? -1 : 1) || (ordenSector(a.sector) < ordenSector(b.sector) ? -1 : 1)).map(s => {
    s.q = s.m2c ? Math.round(s.kg / s.m2c * 100) / 100 : null;
    s.riesgo = riesgoDe(s.q);
    s.m2 = Math.round(s.m2 * 100) / 100;
    s.kg = Math.round(s.kg);
    const partes = ORDEN_ORIGEN.filter(o => s.por[o]).map(o => o + ' ' + Math.round(100 * s.por[o] / (s.m2 || 1)) + ' %');
    const sinDato = s.m2 ? Math.round(100 * (s.m2 - s.m2c) / s.m2) : 0;
    if (sinDato > 0) partes.push('sin dato ' + sinDato + ' %');
    s.como = (partes.join(' · ') || 's/d') + ' (de la superficie)';
    const corto = { 'Recorrida': 'relevamiento', 'Estimación del local': 'estimación', 'Promedio del tipo': 'relevamiento (promedio del tipo)', 'Valor del tipo de local': 'tipo de local', 'Tabla de referencia': 'tabulado' };
    s.comoCorto = ORDEN_ORIGEN.filter(o => s.por[o]).map(o => corto[o] + ' ' + Math.round(100 * s.por[o] / (s.m2 || 1)) + ' %').concat(sinDato > 0 ? ['sin dato ' + sinDato + ' %'] : []).join(' · ') || 's/d';
    return s;
  });
}


/* ---------------- anexo: carga de fuego por sector de incendio ---------------- */
// Los sectores salen de los planos «Sectores de incendio · Planta baja / Planta alta» de la herramienta Planos HyS
// (capas mxsecihmhpb01 y mxsecihmhpa01 de la planilla de datos de los planos) y de la columna SECTOR de LOCALES.
const PLANOS_DATOS = '1_GPvgh0zfiZsCkv-ds5n8N0ZGV_t788fa6HYb36TVKw';
const CAPAS_SECTORES = { PB: 'mxsecihmhpb01', PA: 'mxsecihmhpa01' };
const NOMBRE_ANEXO = 'Anexo · Estudio de carga de fuego · HMH';
const AZUL = '#0D313F', CELESTE = '#5894A7', GRIS = '#3F4A50', FONDO = '#E6EFF2', LETRA = 'Plus Jakarta Sans';
const PLANOS_SECTORES = { PB: '1rFooanIB0F_cSXZylDngWs0FwYmRC0Rv', PA: '1dL7eVdjBBNMHu45cHbjaQp2GXd20_PXx' }; // imágenes en Drive (carpeta del anexo)
const LOGO_HYSL = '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';

function rearmarAnexoDesdeMenu() {
  const r = armarAnexo();
  SpreadsheetApp.getUi().alert('Anexo rearmado', 'Quedó al día en el mismo documento:\n' + r.url, SpreadsheetApp.getUi().ButtonSet.OK);
}

/** Lee los nombres de los sectores dibujados en los planos de sectores de incendio. */
function sectoresDelPlano() {
  const out = { PB: {}, PA: {} };
  try {
    const h = SpreadsheetApp.openById(PLANOS_DATOS).getSheetByName('capas');
    const v = h.getDataRange().getValues();
    const enc = v[0].map(norm), cId = enc.indexOf('ID'), cJ = enc.findIndex(x => x.indexOf('DATOS') === 0);
    v.slice(1).forEach(r => {
      const pl = Object.keys(CAPAS_SECTORES).find(k => CAPAS_SECTORES[k] === r[cId]);
      if (!pl) return;
      const d = JSON.parse(r[cJ] || '{}');
      (d.sombs || []).forEach(x => {
        const m = String(x.n || '').split(' · ');
        out[pl][m[0]] = m.slice(1).join(' · ');
      });
    });
  } catch (e) { /* si no se puede leer el plano, el anexo sale igual con los sectores de LOCALES */ }
  return out;
}

function armarAnexo() {
  recalcular();
  const d = cargar();
  const secs = resumenSectores(d.locales);
  const desc = sectoresDelPlano();
  const ahora = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm');
  const nPlanta = { PB: 'Planta baja', PA: 'Planta alta' };
  const miles = t => t.replace(/\B(?=(\d{3})+(?!\d))/g, '.');
  const n2 = x => { if (x == null) return 's/d'; const f = Number(x).toFixed(2).split('.'); return miles(f[0]) + ',' + f[1]; };
  const n0 = x => x == null ? 's/d' : miles(String(Math.round(x)));
  const nomSec = s => s === 's/d' ? 'Fuera de los sectores del plano' : s;

  // documento: siempre el mismo (así el enlace no cambia); se vacía y se vuelve a armar
  const props = PropertiesService.getScriptProperties();
  let doc = null;
  const id = props.getProperty('ANEXO_DOC');
  if (id) { try { doc = DocumentApp.openById(id); } catch (e) { doc = null; } }
  if (!doc) {
    doc = DocumentApp.create(NOMBRE_ANEXO);
    try {
      const f = DriveApp.getFileById(doc.getId());
      const padre = DriveApp.getFileById(SpreadsheetApp.getActive().getId()).getParents();
      if (padre.hasNext()) f.moveTo(padre.next());
    } catch (e) { }
    props.setProperty('ANEXO_DOC', doc.getId());
  }
  const body = doc.getBody();
  body.clear();
  body.setPageWidth(595.3).setPageHeight(841.9).setMarginTop(56).setMarginBottom(56).setMarginLeft(62).setMarginRight(56);
  const base = {}; base[DocumentApp.Attribute.FONT_FAMILY] = LETRA; base[DocumentApp.Attribute.FONT_SIZE] = 10; base[DocumentApp.Attribute.FOREGROUND_COLOR] = GRIS;
  body.setAttributes(base);

  // pie con el logo de HySL (se pone una sola vez; si se agregan números de página, quedan)
  let pie = doc.getFooter() || doc.addFooter();
  if (!pie.getText().trim() && pie.getImages().length === 0) {
    const pp = pie.getParagraphs()[0] || pie.appendParagraph('');
    const img = pp.appendInlineImage(Utilities.newBlob(Utilities.base64Decode(LOGO_HYSL), 'image/png', 'hysl.png'));
    const w = 300; img.setWidth(w).setHeight(Math.round(w * 82 / 1000));
    pp.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
  }
  let cab = doc.getHeader() || doc.addHeader();
  cab.clear();
  const c1 = cab.getParagraphs()[0] || cab.appendParagraph('');
  c1.setText('Hospital María Humphreys · Servicio de Higiene y Seguridad Laboral');
  c1.setAlignment(DocumentApp.HorizontalAlignment.RIGHT);
  c1.editAsText().setFontFamily(LETRA).setFontSize(8).setForegroundColor(CELESTE);

  const parr = (t, o) => {
    o = o || {};
    const p = body.appendParagraph(t);
    p.setLineSpacing(o.ls || 1.5).setSpacingAfter(o.after == null ? 6 : o.after).setSpacingBefore(o.before || 0);
    p.setAlignment(o.al || DocumentApp.HorizontalAlignment.JUSTIFY);
    const tx = p.editAsText(); tx.setFontFamily(LETRA).setFontSize(o.tam || 10).setForegroundColor(o.color || GRIS).setBold(!!o.neg);
    return p;
  };
  const titulo = (t, nivel) => {
    const p = parr(t, { tam: nivel === 1 ? 13 : 11, color: nivel === 1 ? AZUL : CELESTE, neg: true, before: nivel === 1 ? 14 : 10, after: 4, ls: 1.15, al: DocumentApp.HorizontalAlignment.LEFT });
    p.setHeading(nivel === 1 ? DocumentApp.ParagraphHeading.HEADING1 : DocumentApp.ParagraphHeading.HEADING2);
    p.editAsText().setFontFamily(LETRA).setFontSize(nivel === 1 ? 13 : 11).setForegroundColor(nivel === 1 ? AZUL : CELESTE).setBold(true);
    return p;
  };
  const tabla = (enc, filas, anchos, total) => {
    const t = body.appendTable([enc].concat(filas));
    t.setBorderColor('#B8CCD4').setBorderWidth(0.5);
    // estilo de toda la tabla de una vez (rápido); solo encabezado y total se tocan celda por celda
    const at = {};
    at[DocumentApp.Attribute.FONT_FAMILY] = LETRA; at[DocumentApp.Attribute.FONT_SIZE] = 8; at[DocumentApp.Attribute.FOREGROUND_COLOR] = GRIS;
    at[DocumentApp.Attribute.LINE_SPACING] = 1; at[DocumentApp.Attribute.SPACING_AFTER] = 0; at[DocumentApp.Attribute.SPACING_BEFORE] = 0;
    at[DocumentApp.Attribute.PADDING_TOP] = 2; at[DocumentApp.Attribute.PADDING_BOTTOM] = 2;
    t.setAttributes(at);
    if (anchos) anchos.forEach((w, j) => t.setColumnWidth(j, w));
    const marcar = (i, fondo, blanco) => {
      const row = t.getRow(i);
      for (let j = 0; j < row.getNumCells(); j++) {
        const c = row.getCell(j); c.setBackgroundColor(fondo);
        c.editAsText().setBold(true).setForegroundColor(blanco ? '#FFFFFF' : AZUL);
      }
    };
    marcar(0, AZUL, true);
    if (total) marcar(t.getNumRows() - 1, FONDO, false);
    body.appendParagraph('').setSpacingAfter(2);
    return t;
  };

  const secsAll = sectoresConExigencias(secs, hoja('SECTORES'), d.detalle);
  const secsX = secsAll.filter(s => s.sector !== 's/d');
  const fuera = secsAll.filter(s => s.sector === 's/d');
  const izq = DocumentApp.HorizontalAlignment.LEFT;
  const tablaSimple = (filas, anchos) => { const t = tabla(filas[0], filas.slice(1), anchos, false); return t; };

  // portada del estudio
  parr('Plan de Autoprotección · Anexo', { tam: 9, color: CELESTE, neg: true, after: 2, al: izq, ls: 1.15 });
  const t0 = parr('Estudio de carga de fuego', { tam: 18, color: AZUL, neg: true, after: 2, al: izq, ls: 1.15 });
  t0.setHeading(DocumentApp.ParagraphHeading.TITLE); t0.editAsText().setFontFamily(LETRA).setFontSize(18).setForegroundColor(AZUL).setBold(true);
  parr('Decreto 351/79 · Capítulo 18 · Protección contra incendios', { tam: 11, color: CELESTE, after: 8, al: izq, ls: 1.15 });

  titulo('1. Introducción', 1);
  parr('El presente estudio determina la carga de fuego de cada sector de incendio del Hospital María Humphreys y, a partir de ella y del riesgo de los materiales, la resistencia al fuego exigible a los elementos estructurales y el potencial extintor mínimo de los matafuegos.');
  titulo('Datos del establecimiento', 2);
  tablaSimple([['Dato', ''], ['Establecimiento', 'Hospital María Humphreys (HMH)'], ['Localidad', 'Trelew, Chubut'], ['Actividad', 'Atención de la salud con internación'], ['Plantas estudiadas', 'Planta baja y planta alta'], ['Metodología aplicada', 'Ley 19.587, Decreto 351/79, capítulo 18 y Anexo VII'], ['Fecha', ahora.slice(0, 10)]], [140, 332]);

  titulo('2. Definiciones', 1);
  [['Carga de fuego', 'Peso en madera por unidad de superficie (kg/m²) capaz de desarrollar una cantidad de calor equivalente a la de los materiales contenidos en el sector de incendio. Como patrón de referencia se considera madera con poder calorífico inferior de 18,41 MJ/kg, equivalente a 4.400 kcal/kg (Anexo VII, punto 1.2).'],
   ['Sector de incendio', 'Local o conjunto de locales delimitados por muros y entrepisos de resistencia al fuego acorde con el riesgo y la carga de fuego que contiene, comunicado con un medio de escape (punto 1.11).'],
   ['Resistencia al fuego', 'Tiempo, en minutos, durante el cual un elemento de construcción ensayado conserva su capacidad resistente o funcional en un ensayo de incendio (punto 1.10). Se expresa como F30, F60, F90, etc.'],
   ['Muro cortafuego', 'Muro construido con materiales de resistencia al fuego similares a la exigida al sector de incendio que divide (punto 1.7).'],
   ['Clases de fuego', 'A: combustibles sólidos (madera, papel, telas, gomas, plásticos). B: líquidos inflamables, grasas, pinturas, ceras y gases. C: materiales, instalaciones o equipos sometidos a la acción de la corriente eléctrica. D: metales combustibles.'],
   ['Clasificación de los materiales según su combustión', 'Riesgo 1 explosivo; Riesgo 2 inflamable; Riesgo 3 muy combustible (madera, papel, tejidos de algodón y otros); Riesgo 4 combustible (determinados plásticos, cueros, lanas, maderas y tejidos tratados con retardadores); Riesgo 5 poco combustible; Riesgo 6 incombustible; Riesgo 7 refractario.']
  ].forEach(x => { const p = parr(x[0] + ': ' + x[1]); p.editAsText().setBold(0, x[0].length, true); });

  titulo('3. Carga de fuego', 1);
  parr('La carga de fuego de cada sector es la cantidad de calor por unidad de superficie que produciría la combustión total de los materiales combustibles que contiene, expresada en kilogramos de madera equivalente: Qf = Σ (masa × poder calorífico) / (superficie × 4.400 kcal/kg). Se aplicaron tres métodos: relevamiento en el lugar, estimación con el inventario de mobiliario del HMH (Benedetti) y valores tabulados por tipo de local (Rosato); en los dos últimos los valores ya están expresados en kilogramos de madera equivalente. Se consideró el contenido habitual de cada local. La superficie de cada sector es la suma de las superficies útiles de sus locales, medidas sobre los planos conforme a obra. Para la Tabla 2.1, el hospital se encuadra por asimilación en la actividad «Residencial · Administrativo» (internación, atención y oficinas), que admite los riesgos R3 y R4; se adoptó R3 (muy combustible) porque predominan madera, papel y textiles. El potencial extintor clase B se indica solo en los sectores con líquidos inflamables (cocina, grupos electrógenos, laboratorio, farmacia). El edificio cuenta con climatización central por conductos (planos de conductos termomecánicos conforme a obra), por lo que la resistencia al fuego se determina con el cuadro 2.2.2 (ventilación mecánica), salvo en el edificio de gases medicinales.');
  parr('Relevamiento realizado entre octubre y diciembre de 2026 por el Servicio de Higiene y Seguridad Laboral.');

  titulo('4. Tablas del Anexo VII', 1);
  parr('Tabla 2.1 · Riesgo según la actividad predominante', { neg: true, color: AZUL, after: 2, ls: 1.15, al: izq });
  tablaSimple([['Actividad predominante', 'R1', 'R2', 'R3', 'R4', 'R5', 'R6', 'R7'], ['Residencial · Administrativo', 'NP', 'NP', 'R3', 'R4', '—', '—', '—'], ['Comercial · Industrial · Depósito', 'R1', 'R2', 'R3', 'R4', 'R5', 'R6', 'R7'], ['Espectáculos · Cultura', 'NP', 'NP', 'R3', 'R4', '—', '—', '—']], [150, 46, 46, 46, 46, 46, 46, 46]);
  parr('Cuadro 2.2.1 · Resistencia al fuego de los elementos estructurales (ventilación natural)', { neg: true, color: AZUL, after: 2, ls: 1.15, al: izq });
  const rangos = ['Hasta 15 kg/m²', '16 a 30 kg/m²', '31 a 60 kg/m²', '61 a 100 kg/m²', 'Más de 100 kg/m²'];
  tablaSimple([['Carga de fuego', 'R1', 'R2', 'R3', 'R4', 'R5']].concat(rangos.map((r, k) => [r, '—', F_NAT[2][k], F_NAT[3][k], F_NAT[4][k], F_NAT[5][k]])), [152, 64, 64, 64, 64, 64]);
  parr('Cuadro 2.2.2 · Resistencia al fuego de los elementos estructurales (ventilación mecánica)', { neg: true, color: AZUL, after: 2, ls: 1.15, al: izq });
  tablaSimple([['Carga de fuego', 'R1', 'R2', 'R3', 'R4', 'R5']].concat(rangos.map((r, k) => [r, '—', F_MEC[2][k], F_MEC[3][k], F_MEC[4][k], F_MEC[5][k]])), [152, 64, 64, 64, 64, 64]);
  parr('Punto 4.1 · Potencial extintor mínimo para fuegos clase A', { neg: true, color: AZUL, after: 2, ls: 1.15, al: izq });
  tablaSimple([['Carga de fuego', 'R1 Explosivo', 'R2 Inflamable', 'R3 Muy combustible', 'R4 Combustible', 'R5 Poco combustible']].concat(rangos.slice(0, 4).map((r, k) => [r, '—', '—', POT_A[3][k], POT_A[4][k], POT_A[5][k]])).concat([['Más de 100 kg/m²', 'Se determina en cada caso', '', '', '', '']]), [112, 72, 72, 72, 72, 72]);
  parr('Punto 4.2 · Potencial extintor mínimo para fuegos clase B', { neg: true, color: AZUL, after: 2, ls: 1.15, al: izq });
  tablaSimple([['Carga de fuego', 'R1 Explosivo', 'R2 Inflamable', 'R3 Muy combustible', 'R4 Combustible', 'R5 Poco combustible']].concat(rangos.slice(0, 4).map((r, k) => [r, '—', POT_B[2][k], POT_B[3][k], '—', '—'])).concat([['Más de 100 kg/m²', 'Se determina en cada caso', '', '', '', '']]), [112, 72, 72, 72, 72, 72]);

  titulo('5. Planos de sectores de incendio', 1);
  ['PB', 'PA'].forEach(pl => {
    try {
      const blob = DriveApp.getFileById(PLANOS_SECTORES[pl]).getBlob();
      const p = body.appendParagraph(''); p.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
      const im = p.appendInlineImage(blob); const w = 440, r = im.getHeight() / im.getWidth();
      im.setWidth(w).setHeight(Math.round(w * r));
    } catch (e) { parr('Plano de sectores de ' + nPlanta[pl].toLowerCase() + ': s/d'); }
  });

  parr('Observación sobre la compartimentación', { neg: true, color: AZUL, before: 8, after: 2, ls: 1.15, al: izq });
  parr('En la recorrida del Servicio de Higiene y Seguridad Laboral se verificó que solo los sectores B y B1 y las cajas de escalera están compartimentados. En los sectores A, C, D y E los pasos entre bloques tienen puertas comunes, no resistentes al fuego, o no tienen puerta, y se observa ingreso de humo. Mientras esta situación se mantenga, esos bloques no funcionan como sectores de incendio independientes en los términos del punto 1.11 del Anexo VII: ante un incendio se comportan como un único espacio junto con los locales con los que se comunican.');
  parr('Para que cada bloque funcione como sector de incendio, sus muros, puertas y cierres deben alcanzar la resistencia al fuego indicada para ese sector en este estudio, con puertas de cierre automático y juntas y pasos de instalaciones sellados.');

  // materiales de cada sector, agrupados por objeto o material
  // materiales de cada sector, agrupados por tipo de material (como en el estudio modelo)
  const CLASES = [
    ['Líquidos combustibles (gasoil, aceite, alcohol)', 10000, /gasoil|aceite|alcohol|combustible|solvente/i],
    ['Plásticos, equipos y artefactos', 10000, /pl[aá]stic|bomba|monitor|respirador|computad|impresora|equipo|televisor|\btv\b|contenedor|cesto|bolsa|envase|bid[oó]n|carro|incubadora|heladera|microondas|electr|teclado|cuna|balde|ecógrafo|tomógrafo|cable/i],
    ['Espumas y tapizados (colchones, sillones)', 6000, /colch|sill[oó]n|asiento|tapiz|almohad|tándem|t[aá]ndem/i],
    ['Papel y cartón', 4000, /papel|resma|cart[oó]n|archiv|carpeta|caja|libro|bibliorato/i],
    ['Textiles (ropa de cama, cortinas, trapos)', 4000, /ropa|s[aá]bana|toalla|frazada|cortina|trapo|mopa|textil|cubrecama|pañal|gasa|uniforme/i],
    ['Alimentos secos', 4000, /alimento|harina|az[uú]car|lata|paquete|fideo|arroz|yerba/i],
    ['Madera y aglomerados (muebles de MDF y melamina)', 4400, /./]
  ];
  const claseDe = n => CLASES.find(c => c[2].test(n));
  const materiales = s => {
    const g = {};
    const sumar = (k, pci, kgMadera) => { const o = g[k] || (g[k] = { k, pci, kg: 0 }); o.kg += kgMadera || 0; };
    s.locales.forEach(l => {
      if (!l.m2 || l.carga == null) return;
      const oc = origenCorto(l.origen), det = d.detalle[l.planta + '|' + l.cod] || [];
      const usar = oc === 'Recorrida' ? det.filter(x => x.origen === 'Recorrida') : oc === 'Estimación del local' ? det.filter(x => x.origen === 'Estimación') : [];
      if (usar.length) usar.forEach(x => { const c = claseDe(String(x.objeto)); sumar(c[0], c[1], x.kg); });
      else sumar('Contenido habitual según tipo de local (mixto, valores tabulados)', null, l.carga * l.m2);
    });
    return Object.keys(g).map(k => g[k]).sort((a, b) => b.kg - a.kg);
  };

  titulo('6. Carga de fuego por local y por sector', 1);
  ['PB', 'PA'].forEach(pl => {
    const delPl = secsX.filter(s => s.planta === pl);
    if (!delPl.length) return;
    titulo(nPlanta[pl], 2);
    delPl.forEach(s => {
      parr(nomSec(s.sector) + (desc[pl] && desc[pl][s.sector] ? ' · ' + desc[pl][s.sector] : ''), { neg: true, color: AZUL, before: 8, after: 2, ls: 1.15, al: izq });
      parr('Superficie del sector (suma de locales): ' + n2(s.m2) + ' m² · Métodos (% de la superficie): ' + s.comoCorto, { tam: 9, after: 4, al: izq, ls: 1.15 });
      const filas = s.locales.filter(l => l.m2).slice().sort((a, b) => (b.carga || 0) * b.m2 - (a.carga || 0) * a.m2).map(l => [
        l.cod, l.nombre || l.servicio || 's/d', n2(l.m2), l.carga != null ? n0(l.carga * l.m2 * KCAL_MADERA) : 's/d', l.carga != null ? n0(l.carga * l.m2) : 's/d', n2(l.carga)]);
      filas.push(['Total calorías', '', '', n0(s.kg * KCAL_MADERA), '', '']);
      filas.push(['Kilos de madera equivalente', '', '', n0(s.kg), '', '']);
      filas.push(['Carga de fuego del sector (kg madera/m²)', '', '', n2(s.q), '', '']);
      filas.push(['Riesgo del sector', '', '', s.riesgoTxt, '', '']);
      const t = tabla(['Local', 'Descripción', 'm²', 'Calorías (kcal)', 'Madera eq. (kg)', 'Qf (kg/m²)'], filas, [36, 190, 44, 76, 62, 64], false);
      for (let i = t.getNumRows() - 4; i < t.getNumRows(); i++) { const row = t.getRow(i); for (let c = 0; c < row.getNumCells(); c++) { row.getCell(c).setBackgroundColor(FONDO); row.getCell(c).editAsText().setBold(true).setForegroundColor(AZUL); } }
      tabla(['Sector de incendio', 'Carga de fuego (kg/m²)', 'Riesgo', 'Resistencia al fuego', 'Potencial extintor'], [[nomSec(s.sector), n2(s.q), s.riesgoTxt, s.F + (s.vent === 'Mecánica' ? ' (ventilación mecánica)' : ' (ventilación natural)'), s.potA + ' · ' + s.potB]], [110, 70, 96, 110, 86], false);
    });
  });

  titulo('7. Resumen por sector', 1);
  const filasR = secsX.map(s => [nPlanta[s.planta] || s.planta, nomSec(s.sector), n2(s.m2), n0(s.kg), n2(s.q), s.riesgoTxt, s.F, s.potA + ' · ' + s.potB]);
  tabla(['Planta', 'Sector de incendio', 'Superficie (m²)', 'Madera eq. (kg)', 'Qf (kg/m²)', 'Riesgo', 'Resistencia al fuego', 'Potencial extintor mínimo'], filasR, [46, 80, 52, 54, 44, 66, 58, 72]);
  const fueraL = [].concat.apply([], fuera.map(s => s.locales));
  if (fueraL.length) {
    parr('Locales no incluidos en un sector de incendio', { neg: true, color: AZUL, before: 8, after: 2, ls: 1.15, al: izq });
    parr('Los siguientes locales quedan fuera de los sectores dibujados en los planos (circulaciones generales, ascensores y áreas exteriores). No constituyen sectores de incendio y no se les asigna resistencia al fuego ni potencial extintor propios: ' + fueraL.map(l => nPlanta[l.planta] + ' ' + l.cod + ' (' + (l.nombre || l.servicio || 's/d') + (l.m2 ? ', ' + n2(l.m2) + ' m²' : ', superficie s/d') + ')').join('; ') + '.', { tam: 9 });
  }

  // firma
  const fz = parr('Belén Pellegrini', { neg: true, color: AZUL, before: 36, after: 0, ls: 1.15, al: DocumentApp.HorizontalAlignment.RIGHT });
  parr('Licenciada en Higiene, Seguridad y Medio Ambiente del Trabajo · MP LCOHSECH0383', { tam: 9, after: 0, ls: 1.15, al: DocumentApp.HorizontalAlignment.RIGHT });
  parr('Servicio de Higiene y Seguridad Laboral · HZT / HMH', { tam: 9, after: 0, ls: 1.15, al: DocumentApp.HorizontalAlignment.RIGHT });

  doc.setName(NOMBRE_ANEXO);
  doc.saveAndClose();
  return { url: 'https://docs.google.com/document/d/' + doc.getId() + '/edit', fecha: ahora, sectores: secs.length };
}


/* Totales de cada sector: el valor va en la 4.ª columna. Después de rearmar el anexo, se unen las celdas (columnas 1-3 y 4-6) desde la API de Docs, como pidió Belén el 20/12/2026. */


/* Carga en lote de elementos en la planilla de la herramienta de planos (mismo formato que su guardado) */
function planosLote(col, docs) {
  if (['marcas', 'capas'].indexOf(col) < 0 || !Array.isArray(docs)) throw new Error('Datos inválidos');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const h = SpreadsheetApp.openById(PLANOS_DATOS).getSheetByName(col);
    const n = h.getLastRow();
    const ids = n >= 2 ? h.getRange(2, 1, n - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
    const pos = {};
    ids.forEach(function (id, i) { if (id) pos[id] = i + 2; });
    const nuevas = [];
    docs.forEach(function (doc) {
      const fila = [doc.id, doc.pid || '', doc.tipo || doc.tema || '', String(doc.nombre || doc.n || '').slice(0, 200), doc.cap || '', new Date(), JSON.stringify(doc)];
      if (pos[doc.id]) h.getRange(pos[doc.id], 1, 1, 7).setValues([fila]);
      else nuevas.push(fila);
    });
    if (nuevas.length) h.getRange(h.getLastRow() + 1, 1, nuevas.length, 7).setValues(nuevas);
    return docs.length;
  } finally {
    lock.releaseLock();
  }
}

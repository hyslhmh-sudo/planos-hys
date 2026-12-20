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
    const q = loc.m2 && completo ? kcal / (loc.m2 * KCAL_MADERA) : null;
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
  // SECTORES: Σ(carga × m²) / Σ m². Orden: carga medida del local › estimación con el mobiliario del local › promedio medido de su tipo › referencia del tipo › referencia de la tabla
  const sec = {};
  locs.forEach(l => {
    const k = l.planta + '|' + l.sector, kl = l.planta + '|' + l.cod;
    const s = sec[k] || (sec[k] = { planta: l.planta, sector: l.sector, m2: 0, m2c: 0, m2e: 0, carga: 0, n: 0, sd: 0 });
    s.n++; if (l.tipo === 's/d') s.sd++;
    if (!l.m2) return;
    s.m2 += l.m2;
    let v = q[kl];
    if (v == null && estLoc[kl] == null) v = usar[l.tipo];
    if (v != null) { s.carga += v * l.m2; s.m2c += l.m2; return; }
    v = estLoc[kl] != null ? estLoc[kl] : refTipo[l.tipo] != null ? refTipo[l.tipo] : refLoc[kl];
    if (v != null) { s.carga += v * l.m2; s.m2e += l.m2; }
  });
  const S = hoja('SECTORES');
  const filas = Object.keys(sec).sort().map(k => {
    const s = sec[k];
    const con = s.m2c + s.m2e;
    const qs = con ? s.carga / con : null;
    const med = s.m2 ? Math.round(100 * s.m2c / s.m2) : 0, est = s.m2 ? Math.round(100 * s.m2e / s.m2) : 0;
    const riesgo = qs == null ? 's/d' : qs <= 15 ? 'Bajo' : qs <= 60 ? 'Medio' : 'Alto';
    const txt = med >= 100 ? 'Completo, todo medido'
      : 'Medido ' + med + ' % de la superficie · estimado con la tabla ' + est + ' %' + (med + est < 100 ? ' · sin dato ' + (100 - med - est) + ' %' : '');
    return [s.planta, s.sector, Math.round(s.m2 * 100) / 100, s.n, s.sd, qs == null ? 's/d' : Math.round(qs * 100) / 100, riesgo, txt];
  });
  if (S.getLastRow() > 1) S.getRange(2, 1, S.getLastRow() - 1, 8).clearContent();
  if (filas.length) S.getRange(2, 1, filas.length, 8).setValues(filas);
  return { sectores: filas.length };
}

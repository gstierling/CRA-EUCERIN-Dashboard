/**
 * EUCERIN en CicloRecreoVía — backend del dashboard
 * Versión: 2026-12-19.1  (debe coincidir con BACKEND_ESPERADO en index.html)
 *
 * Instalación:
 * 1) Crea una planilla nueva de Google Sheets → Extensiones → Apps Script.
 * 2) Borra todo y pega este archivo completo. Guarda (Ctrl+S).
 * 3) Implementar → Nueva implementación → Aplicación web
 *    · Ejecutar como: Yo
 *    · Quién tiene acceso: Cualquier persona
 * 4) Copia la URL que termina en /exec y pásala para insertarla en index.html.
 * Las hojas (Registros, Inicio, Termino, Encuesta, Metas) se crean solas.
 */

const VERSION = '2026-12-19.1';
const TZ = 'America/Santiago';

const HOJA_REGISTROS = 'Registros';
const HOJA_INICIO = 'Inicio';
const HOJA_TERMINO = 'Termino';
const HOJA_ENCUESTA = 'Encuesta';
const HOJA_METAS = 'Metas';

const COLS_REGISTROS = ['ID', 'Fecha', 'Opción', 'Timestamp', 'Hora', 'Recibido'];
const COLS_INICIO = ['Fecha', 'ubicacion', 'llegoKids', 'llegoBody', 'llegoFacial', 'llegoMerch', 'promotora1', 'promotora2', 'Actualizado'];
const COLS_TERMINO = ['Fecha', 'sobraKids', 'sobraBody', 'sobraFacial', 'sobraMerch', 'comentario', 'Actualizado'];
const COLS_ENCUESTA = ['Fecha', 'Hora', 'p1', 'p2', 'p3', 'p4'];
const COLS_METAS = ['Fecha', 'Meta', 'Actualizado'];

// Encabezados visibles en la planilla (fila 1). Las claves internas quedan en el orden de arriba.
const TITULOS = {
  ubicacion: 'Ubicación',
  llegoKids: 'Llegó Kids', llegoBody: 'Llegó Body', llegoFacial: 'Llegó Facial', llegoMerch: 'Llegó Merchandising',
  promotora1: 'Promotora 1', promotora2: 'Promotora 2',
  sobraKids: 'Sobró Kids', sobraBody: 'Sobró Body', sobraFacial: 'Sobró Facial', sobraMerch: 'Sobró Merchandising',
  comentario: 'Comentarios',
  p1: '¿Conocías los protectores solares de Eucerin?',
  p2: '¿Has usado alguno de sus protectores solares?',
  p3: 'Lo más importante al elegir un protector solar',
  p4: '¿Qué tan dispuesto estarías a probar un protector solar Eucerin?'
};

const OPCIONES_VALIDAS = ['Kids', 'Body', 'Facial', 'Juego'];

/* ================= UTILIDADES ================= */
function hoja_(nombre, cols){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(nombre);
  if(!sh){
    sh = ss.insertSheet(nombre);
    sh.getRange(1, 1, 1, cols.length).setValues([cols.map(c => TITULOS[c] || c)]).setFontWeight('bold');
    sh.setFrozenRows(1);
    // Columna de fecha como texto plano para que no se convierta a Date
    const colFecha = cols.indexOf('Fecha') + 1;
    sh.getRange(1, colFecha, sh.getMaxRows(), 1).setNumberFormat('@');
    if(nombre === HOJA_REGISTROS) sh.getRange(1, 1, sh.getMaxRows(), 1).setNumberFormat('@');
  }
  return sh;
}

function fechaTexto_(v){
  if(v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return String(v || '').trim();
}

function filas_(sh){
  const n = sh.getLastRow();
  if(n < 2) return [];
  return sh.getRange(2, 1, n - 1, sh.getLastColumn()).getValues();
}

function salida_(obj, callback){
  const json = JSON.stringify(obj);
  if(callback){
    return ContentService.createTextOutput(callback + '(' + json + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function fechaValida_(f){ return /^\d{4}-\d{2}-\d{2}$/.test(String(f || '')); }

/* ================= LECTURAS (GET, JSONP) ================= */
function doGet(e){
  const p = (e && e.parameter) || {};
  const cb = p.callback ? String(p.callback).replace(/[^\w$.]/g, '') : '';
  try {
    if(p.action === 'getFechas') return salida_({ ok: true, version: VERSION, fechas: getFechas_() }, cb);
    if(p.action === 'getData'){
      if(!fechaValida_(p.fecha)) return salida_({ error: 'Fecha inválida' }, cb);
      return salida_(getData_(p.fecha), cb);
    }
    return salida_({ ok: true, version: VERSION }, cb);
  } catch(err){
    return salida_({ error: String(err && err.message || err) }, cb);
  }
}

function getFechas_(){
  const set = {};
  [[HOJA_REGISTROS, COLS_REGISTROS], [HOJA_INICIO, COLS_INICIO], [HOJA_TERMINO, COLS_TERMINO], [HOJA_ENCUESTA, COLS_ENCUESTA]].forEach(([nombre, cols]) => {
    const idx = cols.indexOf('Fecha');
    filas_(hoja_(nombre, cols)).forEach(r => { const f = fechaTexto_(r[idx]); if(fechaValida_(f)) set[f] = true; });
  });
  return Object.keys(set).sort().reverse();
}

function registroComoObjeto_(sh, cols, fecha){
  const fila = filas_(sh).find(r => fechaTexto_(r[0]) === fecha);
  if(!fila) return null;
  const obj = {};
  cols.forEach((c, i) => { if(c !== 'Fecha' && c !== 'Actualizado') obj[c] = fila[i] === '' ? null : fila[i]; });
  return obj;
}

function getData_(fecha){
  const opciones = { kids: 0, body: 0, facial: 0, juego: 0 };
  const tramos = [0, 0, 0, 0, 0];
  filas_(hoja_(HOJA_REGISTROS, COLS_REGISTROS)).forEach(r => {
    if(fechaTexto_(r[1]) !== fecha) return;
    const op = String(r[2]);
    const k = op.toLowerCase();
    if(!opciones.hasOwnProperty(k)) return;
    opciones[k]++;
    if(k !== 'juego'){
      const ts = Number(r[3]);
      if(ts){
        const h = Number(Utilities.formatDate(new Date(ts), TZ, 'H'));
        const idx = h - 9;
        if(idx >= 0 && idx < 5) tramos[idx]++;
      }
    }
  });

  const encuesta = filas_(hoja_(HOJA_ENCUESTA, COLS_ENCUESTA))
    .filter(r => fechaTexto_(r[0]) === fecha)
    .map(r => ({ p1: r[2], p2: r[3], p3: r[4], p4: r[5] }));

  const filaMeta = filas_(hoja_(HOJA_METAS, COLS_METAS)).find(r => fechaTexto_(r[0]) === fecha);

  return {
    ok: true,
    version: VERSION,
    fecha: fecha,
    meta: filaMeta && Number(filaMeta[1]) > 0 ? Number(filaMeta[1]) : null,
    opciones: opciones,
    tramos: tramos,
    inicio: registroComoObjeto_(hoja_(HOJA_INICIO, COLS_INICIO), COLS_INICIO, fecha),
    termino: registroComoObjeto_(hoja_(HOJA_TERMINO, COLS_TERMINO), COLS_TERMINO, fecha),
    encuesta: encuesta
  };
}

/* ================= ESCRITURAS (POST text/plain) ================= */
function doPost(e){
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = JSON.parse(e.postData.contents || '{}');
    if(!fechaValida_(d.fecha)) return salida_({ ok: false, error: 'Fecha inválida' });

    if(d.action === 'submitOpcion') return salida_(submitOpcion_(d));
    if(d.action === 'submitInicio') return salida_(upsert_(HOJA_INICIO, COLS_INICIO, d));
    if(d.action === 'submitTermino') return salida_(upsert_(HOJA_TERMINO, COLS_TERMINO, d));
    if(d.action === 'submitEncuesta') return salida_(submitEncuesta_(d));
    if(d.action === 'submitMeta') return salida_(submitMeta_(d));
    return salida_({ ok: false, error: 'Acción desconocida' });
  } catch(err){
    return salida_({ ok: false, error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch(x){}
  }
}

function submitOpcion_(d){
  if(OPCIONES_VALIDAS.indexOf(d.opcion) < 0) return { ok: false, error: 'Opción inválida' };
  if(!d.id) return { ok: false, error: 'Falta ID' };
  const sh = hoja_(HOJA_REGISTROS, COLS_REGISTROS);
  // Si el ID ya existe (reintento), no se cuenta dos veces
  if(sh.getLastRow() > 1){
    const ya = sh.getRange(2, 1, sh.getLastRow() - 1, 1).createTextFinder(String(d.id)).matchEntireCell(true).findNext();
    if(ya) return { ok: true, duplicado: true };
  }
  const ts = Number(d.ts) || Date.now();
  sh.appendRow([String(d.id), d.fecha, d.opcion, ts, Utilities.formatDate(new Date(ts), TZ, 'HH:mm:ss'), new Date()]);
  return { ok: true };
}

function upsert_(nombre, cols, d){
  const sh = hoja_(nombre, cols);
  const datos = filas_(sh);
  let idx = datos.findIndex(r => fechaTexto_(r[0]) === d.fecha);
  let fila;
  if(idx < 0){
    fila = cols.map(c => c === 'Fecha' ? d.fecha : '');
    sh.appendRow(fila);
    idx = sh.getLastRow() - 2;
  } else {
    fila = datos[idx];
  }
  cols.forEach((c, i) => {
    if(c === 'Fecha' || c === 'Actualizado') return;
    const v = d[c];
    const vacio = fila[i] === '' || fila[i] === null;
    // Solo se completan campos vacíos: no se sobrescribe lo ya registrado
    if(v !== undefined && v !== null && String(v).trim() !== '' && vacio){
      fila[i] = (c === 'ubicacion' || c === 'comentario' || c.indexOf('promotora') === 0) ? String(v).trim() : Number(v);
    }
  });
  fila[cols.indexOf('Actualizado')] = new Date();
  sh.getRange(idx + 2, 1, 1, cols.length).setValues([fila]);
  return { ok: true };
}

function submitEncuesta_(d){
  if(!d.p1 || !d.p2 || !d.p3 || !d.p4) return { ok: false, error: 'Faltan respuestas' };
  hoja_(HOJA_ENCUESTA, COLS_ENCUESTA).appendRow([d.fecha, Utilities.formatDate(new Date(), TZ, 'HH:mm:ss'), d.p1, d.p2, d.p3, d.p4]);
  return { ok: true };
}

// La meta de la jornada sí se puede corregir: se sobrescribe la de esa fecha
function submitMeta_(d){
  const meta = Math.round(Number(d.meta));
  if(!(meta > 0)) return { ok: false, error: 'Meta inválida' };
  const sh = hoja_(HOJA_METAS, COLS_METAS);
  const datos = filas_(sh);
  const idx = datos.findIndex(r => fechaTexto_(r[0]) === d.fecha);
  if(idx < 0) sh.appendRow([d.fecha, meta, new Date()]);
  else sh.getRange(idx + 2, 2, 1, 2).setValues([[meta, new Date()]]);
  return { ok: true };
}

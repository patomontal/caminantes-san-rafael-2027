/**
 * Sincroniza la planilla "Caminantes San Rafael 2027 – Actividades" con el
 * documento de planificación (CAMINANTES - PLANIFICACIÓN SAN RAFAEL.docx).
 *
 * Cada 15 minutos mira si el documento cambió. Si cambió:
 *  - Fichas de actividades (tablas que empiezan con "Nombre"): actualiza en la
 *    pestaña "Actividades" responsable, duración, objetivos, materiales, costo,
 *    desarrollo, recupero, riesgo, áreas, puntos de la Ley y anexos. Si la
 *    actividad no está en la planilla y la ficha tiene contenido, la agrega.
 *  - Cronograma (tabla que empieza con "Hora"): actualiza día y hora de las
 *    actividades que reconoce.
 *  - Menú (tabla que empieza con "Menú"): actualiza la pestaña "Menú".
 * Nunca borra filas ni pisa un dato de la planilla con una celda vacía del
 * documento. Columnas que el documento no tiene (Tipo, Notas, etc.) no se tocan.
 *
 * Instalación: ver sync/LEEME.md.
 */

const DOC_ID = '1P8d-56h2J3ZoJKBbuMEhate0U0EusImk';
const SHEET_ID = '1naWns07iB4nrAgr9DMt_LixHIq8APd_iaWK01E1WI78';
const DAYS = ['Vie 8', 'Sáb 9', 'Dom 10', 'Lun 11', 'Mar 12', 'Mié 13', 'Jue 14', 'Vie 15', 'Sáb 16', 'Dom 17'];
const MINUTOS = 15;

/** Ejecutar una vez a mano: crea el disparador y hace la primera sincronización. */
function instalar() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'sincronizar')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sincronizar').timeBased().everyMinutes(MINUTOS).create();
  sincronizar(true);
}

/** Fuerza una sincronización aunque el documento no haya cambiado. */
function sincronizarAhora() { sincronizar(true); }

function sincronizar(forzar) {
  const props = PropertiesService.getScriptProperties();
  const meta = Drive.Files.get(DOC_ID, { fields: 'modifiedTime,mimeType', supportsAllDrives: true });
  if (forzar !== true && props.getProperty('ultimaModificacion') === meta.modifiedTime) return;

  const tablas = leerTablasDelDoc(meta.mimeType);
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const log = [];
  aplicarActividades(ss.getSheetByName('Actividades'), tablas, log);
  const menu = tablas.find(t => primera(t) === 'menu');
  if (menu) aplicarMenu(ss.getSheetByName('Menú'), menu, log);

  props.setProperty('ultimaModificacion', meta.modifiedTime);
  console.log(log.length ? log.join('\n') : 'Sin cambios.');
}

/* ---------- Leer el documento ---------- */

/** Devuelve todas las tablas del documento como matrices de texto. */
function leerTablasDelDoc(mimeType) {
  let id = DOC_ID, temporal = null;
  if (mimeType !== MimeType.GOOGLE_DOCS) {
    // Es un .docx: se hace una copia temporal convertida a Google Docs para poder leerla.
    temporal = Drive.Files.copy({ name: 'tmp-sync-planificacion', mimeType: MimeType.GOOGLE_DOCS }, DOC_ID,
      { supportsAllDrives: true }).id;
    id = temporal;
  }
  try {
    return DocumentApp.openById(id).getBody().getTables().map(t => {
      const filas = [];
      for (let r = 0; r < t.getNumRows(); r++) {
        const fila = t.getRow(r), celdas = [];
        for (let c = 0; c < fila.getNumCells(); c++) celdas.push(limpiar(fila.getCell(c).getText()));
        filas.push(celdas);
      }
      return filas;
    });
  } finally {
    if (temporal) Drive.Files.remove(temporal);
  }
}

/* ---------- Actividades ---------- */

function aplicarActividades(hoja, tablas, log) {
  const datos = hoja.getDataRange().getDisplayValues();
  const cab = datos[0], filas = datos.slice(1);
  const col = n => cab.indexOf(n);
  const antes = JSON.stringify(filas);

  // Fichas
  tablas.filter(t => primera(t) === 'nombre').forEach(t => {
    const f = leerFicha(t);
    if (!f.Actividad) return;
    let fila = buscar(filas, col, f.Actividad, f.alias);
    const tieneContenido = f.Objetivos || f.Desarrollo;
    if (!fila) {
      if (!tieneContenido) return;            // ficha vacía: no crear fila
      fila = cab.map(() => '');
      fila[col('ID')] = siguienteId(filas, col('ID'));
      fila[col('Actividad')] = f.Actividad;
      fila[col('Día')] = 'A confirmar';
      filas.push(fila);
      log.push('Nueva actividad: ' + f.Actividad);
    }
    ['Responsable', 'Duración', 'Objetivos', 'Materiales', 'Costo', 'Desarrollo', 'Recupero', 'Riesgo',
      'Detalle de riesgo', 'Áreas de desarrollo', 'Puntos de la Ley', 'Anexos'].forEach(k => {
      if (f[k] && col(k) >= 0) fila[col(k)] = f[k];
    });
    const e = col('Estado');
    if (fila[e] !== 'No requiere ficha') {
      const completa = ['Objetivos', 'Desarrollo', 'Recupero'].every(k => fila[col(k)]) &&
        Boolean(fila[col('Riesgo')] || fila[col('Detalle de riesgo')]);
      fila[e] = completa ? 'Completa' : 'Pendiente';
    }
  });

  // Cronograma: día y hora
  const crono = tablas.find(t => primera(t) === 'hora');
  if (crono) {
    const dias = crono[0].map(diaCanonico);
    crono.slice(1).forEach(r => {
      const hora = (r[0].match(/\d{1,2}:\d{2}/) || [])[0];
      if (!hora) return;
      r.forEach((txt, c) => {
        if (c === 0 || !dias[c] || !/^act\b|^actividad\b/i.test(sinAcentos(txt))) return;
        const fila = buscar(filas, col, txt, []);
        if (fila) { fila[col('Día')] = dias[c]; fila[col('Hora')] = hora.padStart(5, '0'); }
      });
    });
  }

  if (JSON.stringify(filas) === antes) return;
  hoja.getRange(2, 1, filas.length, cab.length).setValues(filas.map(r => cab.map((_, i) => r[i] == null ? '' : r[i])));
  log.push('Actividades actualizadas.');
}

/** Lee una tabla de ficha (etiqueta en la primera columna). */
function leerFicha(t) {
  const f = { alias: [] };
  t.forEach(r => {
    const et = sinAcentos(r[0]).toLowerCase(), resto = r.slice(1).filter(x => x);
    const v = resto[0] || '';
    if (et.startsWith('nombre')) {
      const paren = (v.match(/\(([^)]+)\)/) || [])[1];
      if (paren) f.alias.push(paren);
      f.Actividad = nombreLimpio(v);
    } else if (et.startsWith('lugar')) {
      const i = r.findIndex(x => /^duraci/i.test(sinAcentos(x)));
      if (i >= 0 && r[i + 1]) f['Duración'] = r[i + 1];
    } else if (et.startsWith('responsable')) f.Responsable = v;
    else if (et.startsWith('objetivo')) f.Objetivos = v;
    else if (et.startsWith('area')) f['Áreas de desarrollo'] = resto.join('\n');
    else if (et.startsWith('punto')) f['Puntos de la Ley'] = v;
    else if (et.startsWith('materiales')) {
      const costo = r.find(x => /^costo\s*:/i.test(x));
      f.Materiales = resto.filter(x => !/^costo\s*:/i.test(x)).join('\n');
      if (costo) f.Costo = costo.replace(/^costo\s*:\s*/i, '');
    } else if (et.startsWith('desarrollo')) f.Desarrollo = v;
    else if (et.startsWith('recupero')) f.Recupero = v;
    else if (et.startsWith('analisis')) {
      const nivel = (sinAcentos(v).match(/\b(bajo|medio|alto)\b/i) || [])[1];
      if (nivel) f.Riesgo = nivel[0].toUpperCase() + nivel.slice(1).toLowerCase();
      f['Detalle de riesgo'] = v;
    } else if (et.startsWith('anexo')) f.Anexos = v;
  });
  return f;
}

/* ---------- Menú ---------- */

function aplicarMenu(hoja, t, log) {
  if (!hoja) return;
  const datos = hoja.getDataRange().getDisplayValues();
  const cab = datos[0], filas = datos.slice(1), antes = JSON.stringify(filas);
  const dias = t[0].map(diaCanonico);
  const comidas = { desayuno: 'Desayuno', almuerzo: 'Almuerzo', merienda: 'Merienda', cena: 'Cena', observ: 'Observaciones' };
  t.slice(1).forEach(r => {
    const k = Object.keys(comidas).find(x => sinAcentos(r[0]).toLowerCase().startsWith(x));
    if (!k) return;
    const c = cab.indexOf(comidas[k]);
    r.forEach((v, i) => {
      if (i === 0 || !dias[i] || !v) return;
      let fila = filas.find(f => diaCanonico(f[0]) === dias[i]);
      if (!fila) { fila = cab.map(() => ''); fila[0] = dias[i]; filas.push(fila); }
      fila[c] = v;
    });
  });
  if (JSON.stringify(filas) === antes) return;
  hoja.getRange(2, 1, filas.length, cab.length).setValues(filas);
  log.push('Menú actualizado.');
}

/* ---------- Coincidencias ---------- */

const VACIAS = ['de', 'la', 'el', 'los', 'las', 'y', 'a', 'por', 'en', 'del', 'al', 'un', 'una', 'con', 'act', 'actividad', 'n'];

function tokens(s) {
  return sinAcentos(String(s)).toLowerCase().replace(/\([^)]*\)/g, ' ').replace(/[^a-z0-9ñ ]+/g, ' ')
    .split(/\s+/).filter(w => w && !/^\d+$/.test(w) && VACIAS.indexOf(w) < 0)
    .map(w => w.replace(/s$/, ''));
}
function parecido(a, b) {
  const A = tokens(a), B = tokens(b);
  if (!A.length || !B.length) return 0;
  const comun = A.filter(w => B.indexOf(w) >= 0).length;
  return comun / Math.max(A.length, B.length);
}

/** Busca la fila de la planilla que corresponde a un nombre. Usa también los alias «…» de las Notas. */
function buscar(filas, col, nombre, alias) {
  const paren = (String(nombre).match(/\(([^)]+)\)/) || [])[1];
  const extra = (alias || []).concat(paren ? [paren] : []).map(x => sinAcentos(x).toLowerCase());
  let mejor = null, mejorPuntaje = 0;
  filas.forEach(f => {
    const notas = f[col('Notas')] || '';
    const nombres = [f[col('Actividad')]].concat((notas.match(/«([^»]+)»/g) || []).map(x => x.slice(1, -1)));
    let p = Math.max.apply(null, nombres.map(n => parecido(nombre, n)));
    const texto = sinAcentos((f[col('Responsable')] || '') + ' ' + notas).toLowerCase();
    if (p > 0 && extra.some(x => texto.indexOf(x) >= 0)) p += 0.01;   // desempate: (Amma), (Facu)…
    if (p > mejorPuntaje) { mejor = f; mejorPuntaje = p; }
  });
  return mejorPuntaje >= 0.6 ? mejor : null;
}

/* ---------- Utilidades ---------- */

function primera(t) { return t.length && t[0].length ? sinAcentos(t[0][0]).toLowerCase().replace(/[^a-z]/g, '') : ''; }
function limpiar(s) { return String(s || '').replace(/\r/g, '').replace(/[ \t]+\n/g, '\n').trim(); }
function sinAcentos(s) { return String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, ''); }
function nombreLimpio(s) {
  return s.replace(/\([^)]*\)/g, '')
    .replace(/^\s*actividad\s*(n\s*[°º]?)?\s*\d*\s*[:.\-]?\s*/i, '')
    .replace(/[“”"«»]/g, '').replace(/[.\s]+$/, '').trim();
}
function diaCanonico(s) {
  const n = (String(s).match(/\b(\d{1,2})\b/) || [])[1];
  return n ? (DAYS.find(d => d.endsWith(' ' + n)) || '') : '';
}
function siguienteId(filas, c) {
  const max = filas.reduce((m, f) => Math.max(m, Number(String(f[c]).replace(/\D/g, '')) || 0), 0);
  return 'A' + String(max + 1).padStart(2, '0');
}

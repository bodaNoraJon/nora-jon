// Web de la boda de Nora y Jon.
// Guarda cada confirmación en la pestaña "Respuestas", recalcula la pestaña "Resumen"
// y manda un correo de aviso con los totales del momento.

// A quién avisar. Si lo dejas vacío, se avisa a la cuenta dueña de la hoja.
// Para varias personas, separa con comas: 'nora@ejemplo.com,jon@ejemplo.com'
const AVISAR_A = '';

const SHEET_NAME = 'Respuestas';
const SUMMARY_NAME = 'Resumen';
const HEADERS = ['Fecha', 'Nombre', 'Asistencia', 'Su menú', 'Con', 'Acompañantes', 'Total personas',
                 'Adultos', 'Niños', 'Menú normal', 'Menú vegetariano', 'Menú infantil', 'Alergias', 'Mensaje'];
const COL = Object.fromEntries(HEADERS.map((h, i) => [h, i]));

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);

    // Campo trampa: si viene relleno, es un bot
    if (d.web) return ok();

    const n = v => Math.min(Math.max(Math.round(Number(v) || 0), 0), 20);
    const si = d.asistencia === 'Sí';
    const f = {
      nombre: clean(d.nombre),
      asistencia: si ? 'Sí' : 'No',
      su_menu: si ? clean(d.su_menu) : '',
      con: si ? clean(d.con) : '',
      acompanantes: si ? clean(d.acompanantes) : '',
      total: si ? n(d.total) : 0,
      adultos: si ? n(d.adultos) : 0,
      ninos: si ? n(d.ninos) : 0,
      normal: si ? n(d.normal) : 0,
      vegetariano: si ? n(d.vegetariano) : 0,
      infantil: si ? n(d.infantil) : 0,
      alergias: si ? clean(d.alergias) : '',
      mensaje: si ? '' : clean(d.mensaje)
    };

    const sh = hojaRespuestas();
    sh.appendRow([new Date(), f.nombre, f.asistencia, f.su_menu, f.con, f.acompanantes, f.total,
                  f.adultos, f.ninos, f.normal, f.vegetariano, f.infantil, f.alergias, f.mensaje]);

    const r = actualizarResumen();
    avisar(f, r);
    return ok();
  } finally {
    lock.releaseLock();
  }
}

// Menú "Boda" en la hoja, para recalcular el resumen a mano (por ejemplo, después de borrar una fila)
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Boda')
    .addItem('Actualizar resumen', 'actualizarResumen')
    .addToUi();
}

function hojaRespuestas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  }
  return sh;
}

// Calcula los totales. Si alguien responde dos veces con el mismo nombre, cuenta solo la última.
function calcular() {
  const sh = hojaRespuestas();
  const filas = sh.getLastRow() > 1
    ? sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.length).getValues()
    : [];
  const ultima = new Map();
  filas.forEach(r => { if (String(r[COL['Nombre']]).trim()) ultima.set(clave(r[COL['Nombre']]), r); });
  const R = [...ultima.values()];
  const vienen = R.filter(r => r[COL['Asistencia']] === 'Sí');
  const suma = h => vienen.reduce((a, r) => a + (Number(r[COL[h]]) || 0), 0);
  return {
    respuestas: R.length,
    si: vienen.length,
    no: R.length - vienen.length,
    personas: suma('Total personas'),
    adultos: suma('Adultos'),
    ninos: suma('Niños'),
    normal: suma('Menú normal'),
    vegetariano: suma('Menú vegetariano'),
    infantil: suma('Menú infantil'),
    alergias: vienen.filter(r => String(r[COL['Alergias']]).trim()).map(r => [r[COL['Nombre']], r[COL['Alergias']]]),
    mensajes: R.filter(r => r[COL['Asistencia']] === 'No' && String(r[COL['Mensaje']]).trim()).map(r => [r[COL['Nombre']], r[COL['Mensaje']]]),
    duplicadas: filas.length - R.length
  };
}

function actualizarResumen() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SUMMARY_NAME) || ss.insertSheet(SUMMARY_NAME, 0);

  // "Invitaciones enviadas" se rellena a mano en B2: se conserva al recalcular
  const inv = sh.getLastRow() >= 2 ? sh.getRange('B2').getValue() : '';
  const r = calcular();
  r.invitaciones = Number(inv) || 0;

  const filas = [
    ['Resumen de la boda', ''],
    ['Invitaciones enviadas (rellenar a mano)', inv === '' ? '' : inv],
    ['Respuestas recibidas', r.respuestas],
    ['Pendientes de responder', r.invitaciones ? Math.max(r.invitaciones - r.respuestas, 0) : '—'],
    ['Respuestas "sí"', r.si],
    ['Respuestas "no"', r.no],
    ['', ''],
    ['Personas que vienen', r.personas],
    ['Adultos', r.adultos],
    ['Niños', r.ninos],
    ['', ''],
    ['Menú normal', r.normal],
    ['Menú vegetariano', r.vegetariano],
    ['Menú infantil', r.infantil],
    ['', ''],
    ['Alergias e intolerancias', '']
  ];
  // clean() otra vez: al leer la hoja se pierde la protección contra fórmulas
  r.alergias.forEach(([nom, txt]) => filas.push([clean(nom), clean(txt)]));
  if (!r.alergias.length) filas.push(['(ninguna)', '']);
  filas.push(['', ''], ['Mensajes de quien no viene', '']);
  r.mensajes.forEach(([nom, txt]) => filas.push([clean(nom), clean(txt)]));
  if (!r.mensajes.length) filas.push(['(ninguno)', '']);
  filas.push(['', ''], ['Actualizado', new Date()]);
  if (r.duplicadas) filas.push(['Respuestas repetidas ignoradas', r.duplicadas]);

  sh.clearContents();
  sh.getRange(1, 1, filas.length, 2).setValues(filas);
  sh.getRange('A1').setFontWeight('bold').setFontSize(14);
  sh.getRange(1, 1, filas.length, 1).setFontWeight('bold');
  sh.getRange('B2').setBackground('#fff4c2');
  sh.setColumnWidth(1, 280);
  sh.setColumnWidth(2, 320);
  return r;
}

function avisar(f, r) {
  const to = AVISAR_A || Session.getEffectiveUser().getEmail();
  if (!to) return;
  const nombre = f.nombre.replace(/^'/, '');
  const si = f.asistencia === 'Sí';
  const asunto = si
    ? `Boda: ${nombre} viene (${f.total} ${f.total === 1 ? 'persona' : 'personas'})`
    : `Boda: ${nombre} no puede venir`;
  const L = [`Nombre: ${nombre}`, `Asistencia: ${f.asistencia}`];
  if (si) {
    L.push(`Su menú: ${f.su_menu}`, `Viene: ${f.con}`);
    if (f.acompanantes) L.push(`Acompañantes: ${f.acompanantes}`);
    L.push(`Total: ${f.total} (normal ${f.normal}, vegetariano ${f.vegetariano}, infantil ${f.infantil})`);
    if (f.alergias) L.push(`Alergias: ${f.alergias}`);
  } else if (f.mensaje) {
    L.push(`Mensaje: ${f.mensaje}`);
  }
  L.push('', 'Totales hasta ahora',
    `Respuestas: ${r.respuestas}${r.invitaciones ? ` de ${r.invitaciones} invitaciones` : ''} (sí ${r.si}, no ${r.no})`,
    `Personas: ${r.personas} (adultos ${r.adultos}, niños ${r.ninos})`,
    `Menús: normal ${r.normal}, vegetariano ${r.vegetariano}, infantil ${r.infantil}`,
    '', `Hoja con todo: ${SpreadsheetApp.getActiveSpreadsheet().getUrl()}`);
  try {
    MailApp.sendEmail(to, asunto, L.join('\n'));
  } catch (err) {
    // Si falla el correo (p. ej. cupo diario agotado), la fila ya está guardada
    console.error(err);
  }
}

// Nombre normalizado para detectar respuestas repetidas: sin tildes, mayúsculas ni espacios de más
function clave(v) {
  return String(v).replace(/^'/, '').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .toLowerCase().replace(/\s+/g, ' ').trim();
}

// Recorta el texto y evita que algo como "=..." se interprete como fórmula
function clean(v) {
  const s = String(v == null ? '' : v).slice(0, 500);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function ok() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true }))
    .setMimeType(ContentService.MimeType.JSON);
}

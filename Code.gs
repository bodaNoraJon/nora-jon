// Web de la boda de Nora y Jon.
// Guarda cada confirmación en la pestaña "Respuestas", recalcula la pestaña "Resumen"
// y manda un correo de aviso con los totales del momento.

// A quién avisar. Si lo dejas vacío, se avisa a la cuenta dueña de la hoja.
// Para varias personas, separa con comas: 'nora@ejemplo.com,jon@ejemplo.com'
const AVISAR_A = '';

const SHEET_NAME = 'Respuestas';
const SUMMARY_NAME = 'Resumen';
const GUESTS_NAME = 'Invitados';
const MENUS = {normal: 'Normal', vegetariano: 'Vegetariano', infantil: 'Infantil', embarazada: 'Embarazada'};
const HEADERS = ['Fecha', 'Nombre', 'Asistencia', 'Autobús a la iglesia', 'Origen autobús', 'Su menú', 'Con',
                 'Acompañantes', 'Total personas', 'Adultos', 'Niños', 'Menú normal', 'Menú vegetariano',
                 'Menú infantil', 'Menú embarazada', 'Alergias', 'Mensaje', 'Recordatorio', 'Correo electrónico', 'Idioma', 'Nombre de pila', 'Recordatorio enviado'];
const ORIGENES = ['Bilbao', 'Amorebieta'];
const COL = Object.fromEntries(HEADERS.map((h, i) => [h, i]));

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let token = '', guardado = false;
  try {
    const d = JSON.parse(e.postData.contents);
    token = String(d.recibo || '');
    if (!/^[a-f0-9]{32}$/.test(token)) throw new Error('Recibo inválido: actualiza la invitación');

    // Campo trampa: si viene relleno, es un bot
    if (d.web) return ok();

    if (!['Sí','No'].includes(d.asistencia)) throw new Error('Asistencia inválida');
    const si = d.asistencia === 'Sí';
    const principal = validarNombre(d.nombre_partes);
    const acompanantes = si ? d.acompanantes_detalle : [];
    if (!Array.isArray(acompanantes) || acompanantes.length > 19) throw new Error('Acompañantes inválidos');
    if (si && !['Solo/a','Acompañado/a'].includes(d.con)) throw new Error('Grupo inválido');
    if (si && ((d.con === 'Solo/a') !== (acompanantes.length === 0))) throw new Error('Grupo incoherente');
    if (si && !['Sí','No'].includes(d.autobus_iglesia)) throw new Error('Autobús inválido');
    const bus = si && d.autobus_iglesia === 'Sí';
    if (bus && !ORIGENES.includes(d.origen_autobus)) throw new Error('Origen inválido');
    const personas = si ? [{nombre: principal.completo, menu: validarMenu(d.su_menu)},
      ...acompanantes.map(p => ({nombre: validarNombre(p).completo, menu: validarMenu(p.menu)}))] : [];
    if (new Set(personas.map(p => clave(p.nombre))).size !== personas.length) throw new Error('Nombre repetido en el grupo');
    const cnt = m => personas.filter(p => p.menu === m).length;
    const recordatorio = si && d.recordatorio === true;
    const correo = recordatorio ? String(d.correo || '').trim() : '';
    if (recordatorio && !correoValido(correo)) throw new Error('Correo inválido');
    const f = {
      nombre: clean(principal.completo),
      asistencia: si ? 'Sí' : 'No',
      autobus: si ? (bus ? 'Sí' : 'No') : '',
      origen: bus ? d.origen_autobus : '',
      su_menu: si ? d.su_menu : '',
      con: si ? d.con : '',
      acompanantes: si ? clean(personas.slice(1).map(p => p.nombre + ' (' + p.menu + ')').join(', '), 6500) : '',
      total: personas.length,
      adultos: personas.length - cnt('infantil'),
      ninos: cnt('infantil'),
      normal: cnt('normal'),
      vegetariano: cnt('vegetariano'),
      infantil: cnt('infantil'),
      embarazada: cnt('embarazada'),
      alergias: si ? clean(d.alergias) : '',
      mensaje: si ? '' : clean(d.mensaje),
      recordatorio: recordatorio ? 'Sí' : 'No',
      correo: clean(correo),
      idioma: d.idioma === 'eu' ? 'eu' : 'es',
      nombrePila: clean(principal.nombre)
    };

    const sh = hojaRespuestas();
    sh.appendRow([new Date(), f.nombre, f.asistencia, f.autobus, f.origen, f.su_menu, f.con, f.acompanantes,
                  f.total, f.adultos, f.ninos, f.normal, f.vegetariano, f.infantil, f.embarazada,
                  f.alergias, f.mensaje, f.recordatorio, f.correo, f.idioma, f.nombrePila, '']);

    guardado = true;
    CacheService.getScriptCache().put('rsvp:'+token, 'ok', 600);
    // Guardar primero: un fallo de resumen o aviso no invalida una respuesta ya registrada.
    try { const r = actualizarResumen(); avisar(f,r); } catch (err) { console.error(err); }
    return ok();
  } catch (err) {
    if (!guardado && /^[a-f0-9]{32}$/.test(token)) {
      try { CacheService.getScriptCache().put('rsvp:'+token, 'error', 600); } catch (ignored) {}
    }
    console.error(err);
    return ContentService.createTextOutput(JSON.stringify({ok:false})).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

// Menú "Boda" en la hoja: recalcular a mano (por ejemplo, después de borrar una fila) o empezar de cero
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Boda')
    .addItem('Actualizar resumen', 'actualizarResumen')
    .addItem('Activar recordatorio del 5 de marzo', 'activarRecordatorio')
    .addItem('Vista previa del correo (castellano)', 'vistaPreviaES')
    .addItem('Vista previa del correo (euskera)', 'vistaPreviaEU')
    .addItem('Enviar prueba a mi correo (castellano)', 'pruebaCorreoES')
    .addItem('Enviar prueba a mi correo (euskera)', 'pruebaCorreoEU')
    .addSeparator()
    .addItem('Borrar todas las respuestas', 'borrarTodo')
    .addToUi();
}

// Deja la hoja a cero: borra las respuestas, la lista de invitados y el resumen. Pide confirmación.
function borrarTodo() {
  const ui = SpreadsheetApp.getUi();
  const ok = ui.alert('Borrar todas las respuestas',
    'Se borrarán todas las respuestas, la lista de invitados y el resumen. No se puede deshacer. ¿Seguir?',
    ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  const ss = libroBoda();
  const sh = hojaRespuestas();
  if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
  [GUESTS_NAME, SUMMARY_NAME].forEach(n => { const s = ss.getSheetByName(n); if (s) s.clearContents(); });
  actualizarResumen();
}

function hojaRespuestas() {
  const ss = libroBoda();
  const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sh.getMaxColumns() < HEADERS.length) sh.insertColumnsAfter(sh.getMaxColumns(), HEADERS.length - sh.getMaxColumns());
  if (sh.getLastRow() === 0) sh.appendRow(HEADERS);
  const cab = sh.getRange(1, 1, 1, HEADERS.length).getValues()[0];
  const antiguas = HEADERS.length - 5;
  if (cab.slice(0, antiguas).join('|') !== HEADERS.slice(0, antiguas).join('|')) {
    throw new Error('Cabeceras originales distintas. Revisa Respuestas antes de migrar; no se ha sobrescrito ningún dato.');
  }
  for (let i = antiguas; i < HEADERS.length; i++) {
    if (cab[i] && cab[i] !== HEADERS[i]) throw new Error('Columna adicional ya ocupada: ' + cab[i]);
    if (!cab[i] && sh.getLastRow() > 1 && sh.getRange(2, i+1, sh.getLastRow()-1, 1).getValues().some(r=>r[0] !== '')) {
      throw new Error('Columna adicional con datos sin cabecera; no se ha sobrescrito.');
    }
  }
  sh.getRange(1, antiguas+1, 1, 5).setValues([HEADERS.slice(antiguas)]);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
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
  // Plazas de autobús: cuenta a todo el grupo de quien pide autobús
  const bus = o => vienen.filter(r => r[COL['Autobús a la iglesia']] === 'Sí' && r[COL['Origen autobús']] === o)
                         .reduce((a, r) => a + (Number(r[COL['Total personas']]) || 0), 0);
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
    embarazada: suma('Menú embarazada'),
    busBilbao: bus('Bilbao'),
    busAmorebieta: bus('Amorebieta'),
    alergias: vienen.filter(r => String(r[COL['Alergias']]).trim()).map(r => [r[COL['Nombre']], r[COL['Alergias']]]),
    mensajes: R.filter(r => r[COL['Asistencia']] === 'No' && String(r[COL['Mensaje']]).trim()).map(r => [r[COL['Nombre']], r[COL['Mensaje']]]),
    duplicadas: filas.length - R.length,
    recordatorios: vienen.filter(r => r[COL['Recordatorio']] === 'Sí' && correoValido(r[COL['Correo electrónico']])).length,
    antiguas: R.filter(r => !r[COL['Nombre de pila']]).map(r=>r[COL['Nombre']]),
    vienen: vienen
  };
}

function actualizarResumen() {
  const ss = libroBoda();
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
    ['Menú embarazada', r.embarazada],
    ['', ''],
    ['Autobús a la iglesia (personas)', ''],
    ['Desde Bilbao', r.busBilbao],
    ['Desde Amorebieta', r.busAmorebieta],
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
  filas.push(['Recordatorios solicitados', r.recordatorios]);
  // Las inscripciones anteriores pueden tener un solo apellido: no inferimos identidades.
  if (r.antiguas.length) {
    filas.push(['', ''], ['Respuestas antiguas: revisar nombre y apellidos', r.antiguas.length]);
    r.antiguas.forEach(n => filas.push([clean(n), 'Comprobar si coincide con otra respuesta']));
  }
  const grupos = new Map();
  r.vienen.forEach(row => {
    const titular = row[COL['Nombre']];
    const personas = [titular, ...String(row[COL['Acompañantes']] || '').split(', ').filter(Boolean)];
    // Quitar el menú con la expresión completa.
    personas.forEach(n => { const k = clave(String(n).replace(/ \((normal|vegetariano|infantil|embarazada)\)$/, '')); if (!grupos.has(k)) grupos.set(k, []); grupos.get(k).push(titular); });
  });
  const revisar = [...grupos].filter(([,g])=>g.length>1);
  if (revisar.length) {
    filas.push(['',''], ['Coincidencias entre grupos (revisar a mano)', revisar.length]);
    revisar.forEach(([n,g])=>filas.push([clean(n),clean(g.join(' / '))]));
  }

  sh.clearContents();
  sh.getRange(1, 1, filas.length, 2).setValues(filas);
  sh.getRange('A1').setFontWeight('bold').setFontSize(14);
  sh.getRange(1, 1, filas.length, 1).setFontWeight('bold');
  sh.getRange('B2').setBackground('#fff4c2');
  sh.setColumnWidth(1, 280);
  sh.setColumnWidth(2, 320);
  actualizarInvitados(r.vienen);
  return r;
}

// Pestaña "Invitados": una persona por fila, con su menú, quién la ha apuntado y el autobús
function actualizarInvitados(vienen) {
  const ss = libroBoda();
  const sh = ss.getSheetByName(GUESTS_NAME) || ss.insertSheet(GUESTS_NAME, 1);
  const cab = ['Nombre', 'Menú', 'Viene con / apuntado por', 'Autobús a la iglesia', 'Alergias (de su grupo)'];
  const filas = [cab];
  vienen.forEach(r => {
    const quien = String(r[COL['Nombre']]);
    const busTxt = r[COL['Autobús a la iglesia']] === 'Sí' ? 'Sí, desde ' + r[COL['Origen autobús']] : 'No';
    const alergias = String(r[COL['Alergias']] || '');
    filas.push([quien, MENUS[r[COL['Su menú']]] || r[COL['Su menú']], '(ha respondido)', busTxt, alergias]);
    // Acompañantes guardados como "Mikel (normal), Uxue (infantil)"
    String(r[COL['Acompañantes']] || '').split(', ').filter(s => s.trim()).forEach(s => {
      const m = s.match(/^(.*) \((normal|vegetariano|infantil|embarazada)\)$/);
      filas.push([m ? m[1] : s, m ? MENUS[m[2]] : '', quien, busTxt, alergias]);
    });
  });
  if (filas.length === 1) filas.push(['(todavía nadie)', '', '', '', '']);
  sh.clearContents();
  // clean(): al leer la hoja se pierde la protección contra fórmulas
  sh.getRange(1, 1, filas.length, cab.length).setValues(filas.map((f, i) => i ? f.map(v => clean(v)) : f));

  // Nombres repetidos en rojo: conserva el aviso visual de la versión anterior.
  // Se aplica a personas de grupos distintos; no se elimina ninguna persona automáticamente.
  const claves = filas.map((f, i) => i && f[0] !== '(todavía nadie)' ? clave(f[0]) : '');
  const veces = new Map();
  claves.forEach(k => { if (k) veces.set(k, (veces.get(k) || 0) + 1); });
  const rep = claves.map(k => !!k && veces.get(k) > 1);
  sh.getRange(1, 1, sh.getMaxRows(), cab.length).setBackground(null).setFontColor(null);
  sh.getRange(1, 1, filas.length, cab.length)
    .setBackgrounds(rep.map(r => Array(cab.length).fill(r ? '#f6c9c4' : null)))
    .setFontColors(rep.map(r => Array(cab.length).fill(r ? '#9c1c14' : null)));
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, cab.length).setFontWeight('bold');
  [220, 120, 220, 190, 260].forEach((w, i) => sh.setColumnWidth(i + 1, w));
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
    L.push(`Autobús a la iglesia: ${f.autobus === 'Sí' ? 'Sí, desde ' + f.origen : 'No'}`);
    L.push(`Su menú: ${f.su_menu}`, `Viene: ${f.con}`);
    if (f.acompanantes) L.push(`Acompañantes: ${f.acompanantes}`);
    L.push(`Total: ${f.total} (normal ${f.normal}, vegetariano ${f.vegetariano}, infantil ${f.infantil}, embarazada ${f.embarazada})`);
    if (f.recordatorio === 'Sí') L.push('Recordatorio solicitado (' + f.idioma + ')');
    if (f.alergias) L.push(`Alergias: ${f.alergias}`);
  } else if (f.mensaje) {
    L.push(`Mensaje: ${f.mensaje}`);
  }
  L.push('', 'Totales hasta ahora',
    `Respuestas: ${r.respuestas}${r.invitaciones ? ` de ${r.invitaciones} invitaciones` : ''} (sí ${r.si}, no ${r.no})`,
    `Personas: ${r.personas} (adultos ${r.adultos}, niños ${r.ninos})`,
    `Menús: normal ${r.normal}, vegetariano ${r.vegetariano}, infantil ${r.infantil}, embarazada ${r.embarazada}`,
    `Autobús a la iglesia: ${r.busBilbao} desde Bilbao, ${r.busAmorebieta} desde Amorebieta`,
    '', `Hoja con todo: ${libroBoda().getUrl()}`);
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
function clean(v, limite = 500) {
  const s = String(v == null ? '' : v).slice(0, limite);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function ok() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true }))
    .setMimeType(ContentService.MimeType.JSON);
}

// ---------------- NUEVAS VALIDACIONES Y RECORDATORIOS ----------------
function validarNombre(p) {
  if (!p || typeof p !== 'object') throw new Error('Faltan nombre y dos apellidos');
  const normalizar = v => String(v || '').normalize('NFC').trim().replace(/\s+/g,' ');
  const valores = ['nombre','apellido1','apellido2'].map(k => normalizar(p[k]));
  if (valores.some(v => v.length > 100 || !/\p{L}/u.test(v) || !/^[\p{L}\p{M} .’'\-]+$/u.test(v))) throw new Error('Nombre o apellidos inválidos');
  return {nombre:valores[0], completo:valores.join(' ')};
}
function validarMenu(m) {
  if (!Object.prototype.hasOwnProperty.call(MENUS,m)) throw new Error('Menú inválido');
  return m;
}
function correoValido(v) {
  const s = String(v || '').replace(/^'/,'').trim();
  return s.length <= 254 && /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(s);
}
const BODA_TZ = 'Europe/Madrid';
const DIA_RECORDATORIO = '2027-03-05';
const WEB_BODA = 'https://bodanorajon.github.io/nora-jon/';
const ALBUM_BODA = 'https://photos.app.goo.gl/h1vuRc8H9Rjq7PgA6';
const MAPA_IGLESIA = 'https://www.google.com/maps/search/?api=1&query=Parroquia%20de%20Santa%20Mar%C3%ADa%20de%20Getxo%2C%20Andra%20Mari%2C%20Maidagan%2C%20Getxo%2C%20Bizkaia%2C%20Espa%C3%B1a';
const MAPA_TORRE = 'https://www.google.com/maps/search/?api=1&query=Torre%20Loizaga%2C%20Barrio%20Concejuelo%2C%20Galdames%2C%20Bizkaia%2C%20Espa%C3%B1a';

function libroBoda() {
  const activo = SpreadsheetApp.getActiveSpreadsheet();
  if (activo) return activo;
  const id = PropertiesService.getScriptProperties().getProperty('BODA_SHEET_ID');
  if (!id) throw new Error('Abre la hoja y ejecuta activarRecordatorio primero');
  return SpreadsheetApp.openById(id);
}
function activarRecordatorio() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Ejecuta esta función desde el proyecto vinculado a la hoja de boda');
  const fecha = new Date('2027-03-05T10:00:00+01:00');
  if (Date.now() >= fecha.getTime()) throw new Error('La fecha programada ya ha pasado');
  hojaRespuestas(); // migración no destructiva, antes de crear el disparador
  PropertiesService.getScriptProperties().setProperty('BODA_SHEET_ID', ss.getId());
  // Autoriza MailApp, y muestra el cupo disponible en este momento.
  const cuota = MailApp.getRemainingDailyQuota();
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='enviarRecordatorios').forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('enviarRecordatorios').timeBased().at(fecha).create();
  console.log('Recordatorio activado para el 5/3/2027 aproximadamente a las 10:00 (Madrid). Cuota actual: ' + cuota);
}
function enviarRecordatorios() {
  if (Utilities.formatDate(new Date(), BODA_TZ, 'yyyy-MM-dd') !== DIA_RECORDATORIO) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = hojaRespuestas();
    const rows = sh.getLastRow()>1 ? sh.getRange(2,1,sh.getLastRow()-1,HEADERS.length).getValues() : [];
    const ultima = new Map(), enviados = new Set();
    rows.forEach((r,i)=>{
      const key = clave(r[COL['Nombre']]);
      if (!key) return;
      ultima.set(key,{r,fila:i+2});
      if (r[COL['Recordatorio enviado']]) enviados.add(key);
    });
    let cuota = MailApp.getRemainingDailyQuota(), pendientes = 0;
    const inicio = Date.now();
    for (const [k,{r,fila}] of ultima) {
      if (enviados.has(k) || r[COL['Asistencia']] !== 'Sí' || r[COL['Recordatorio']] !== 'Sí' || !correoValido(r[COL['Correo electrónico']])) continue;
      if (cuota <= 0 || Date.now()-inicio > 240000) { pendientes++; continue; }
      const correo = String(r[COL['Correo electrónico']]).replace(/^'/,'').trim();
      const email = construirCorreo(r[COL['Idioma']], r[COL['Nombre de pila']] || r[COL['Nombre']], r[COL['Autobús a la iglesia']] === 'Sí' ? r[COL['Origen autobús']] : '');
      try {
        MailApp.sendEmail({to:correo, subject:email.subject, body:email.body, htmlBody:email.html, name:'Nora & Jon'});
        cuota--;
      } catch (e) {
        pendientes++;
        console.error('Fallo al enviar recordatorio en fila '+fila+': '+e.message);
        continue;
      }
      // Tras enviar, anotar la fecha. Si falla el guardado, detener: no reenviar a ciegas.
      sh.getRange(fila, COL['Recordatorio enviado']+1).setValue(new Date());
      SpreadsheetApp.flush();
      enviados.add(k);
    }
    console.log('Recordatorios pendientes: '+pendientes+'; cuota restante: '+cuota);
    // Solo reintentar el mismo día; no se programa ningún correo después de la boda.
    if (pendientes && cuota>0 && Utilities.formatDate(new Date(),BODA_TZ,'HH')<'23') {
      ScriptApp.newTrigger('enviarRecordatorios').timeBased().after(30*60*1000).create();
    }
  } finally { lock.releaseLock(); }
}
function escapeHtml(v) {
  return String(v == null ? '' : v).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
}
function construirCorreo(idioma, nombre, origen) {
  const eu = idioma === 'eu';
  const n = String(nombre || '').replace(/^'/,'').trim();
  const t = eu ? {
    subject:'Bihar ezkonduko gara! · Nora eta Jon', pareja:'Nora eta Jon', titulo:'Bihar da eguna!',
    saludo:'Kaixo, '+n+'!', intro:'Irrikitan gagoz bihar zugaz egun berezi hau ospatzeko. Hona hemen oroigarri txiki bat, ezer ahaztu ez daizun.',
    fecha:'2027ko martxoaren 6a, zapatua', ceremonia:'Zeremonia · 13:00', iglesia:'Andra Mari Eliza', fiesta:'Ospakizuna',
    ida:'Elizara heltzeko autobusa', bus:o=>'Zure taldearentzat autobusa eskatu dozu '+(o==='Bilbao'?'Bilbotik':'Amorebietatik')+'. Irteerako ordua eta lekua Nora edo Jonegaz baieztatu.',
    vuelta:'Itzulerako autobusak', horas:'23:00 eta 01:00', mapa:'Google Maps', web:'Gonbidapena ikusi',
    fotos:'Ez ahaztu argazkiak ateratzea!', fotosTxt:'Egun horretan ateratzen dozuezan argazkiak hemen partekatu ahal izango dozuez!', album:'Argazkien albuma',
    cierre:'Eskerrik asko egun berezi hau gurekin partekatzeagatik.', despedida:'Bihar arte!', pie:'Oroigarri hau eskatu zendualako jaso dozu.'
  } : {
    subject:'¡Mañana nos casamos! · Nora y Jon', pareja:'Nora y Jon', titulo:'¡Mañana es el gran día!',
    saludo:'¡Hola, '+n+'!', intro:'Por fin ha llegado el momento. ¡Estamos deseando celebrarlo contigo! Te dejamos un pequeño recordatorio para que no se te escape nada.',
    fecha:'Sábado, 6 de marzo de 2027', ceremonia:'Ceremonia · 13:00', iglesia:'Iglesia de Andra Mari Eliza', fiesta:'Celebración',
    ida:'Autobús a la iglesia', bus:o=>'Has solicitado autobús para tu grupo desde '+o+'. Confirma la hora y el punto de salida con Nora o Jon.',
    vuelta:'Autobuses de vuelta', horas:'23:00 y 01:00', mapa:'Google Maps', web:'Consultar la invitación',
    fotos:'¡No te olvides de hacer muchas fotos!', fotosTxt:'Nos encantará recordar este día también a través de tus ojos.', album:'Álbum de fotos de la boda',
    cierre:'Gracias por formar parte de un día tan especial para nosotros.', despedida:'¡Hasta mañana!', pie:'Recibes este mensaje porque solicitaste el recordatorio.'
  };
  const h = escapeHtml;
  const link = (url,txt)=>'<a href="'+h(url)+'" style="color:#713447;text-decoration:underline">'+h(txt)+'</a>';
  const boton = (url,txt)=>'<table role="presentation" cellspacing="0" cellpadding="0" align="center" style="margin:18px auto"><tr><td bgcolor="#713447" style="border-radius:5px"><a href="'+h(url)+'" style="display:inline-block;padding:12px 24px;color:#fff;text-decoration:none;font-size:17px">'+h(txt)+'</a></td></tr></table>';
  const bloque = (titulo,contenido)=>'<tr><td style="padding:15px 8px;text-align:center;border-bottom:1px solid #ded5c7"><strong style="color:#713447;font-size:20px;font-weight:normal">'+h(titulo)+'</strong><div style="margin-top:5px">'+contenido+'</div></td></tr>';
  const bus = ORIGENES.includes(origen);
  const html = '<!doctype html><html lang="'+(eu?'eu':'es')+'"><body style="margin:0;padding:0;background:#eee8dd;font-family:Georgia,serif;color:#302d28;font-size:16px;line-height:1.55"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" bgcolor="#eee8dd"><tr><td align="center" style="padding:18px 8px"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" bgcolor="#faf7f0" style="max-width:560px;border:1px solid #ded5c7"><tr><td style="padding:30px 22px;text-align:center">'+
    '<div style="color:#879576;font-size:24px;letter-spacing:7px">❧　❧</div><div style="color:#713447;font-size:39px;font-style:italic;line-height:1.12">'+h(t.pareja)+'</div><p style="color:#746c60;letter-spacing:3px;font-size:13px">06 · 03 · 2027</p><div style="height:1px;background:#ded5c7;margin:24px 0"></div>'+
    '<h1 style="font-size:29px;font-weight:normal;font-style:italic;color:#713447;margin:0 0 15px">'+h(t.titulo)+'</h1><p>'+h(t.saludo)+'</p><p>'+h(t.intro)+'</p><p style="color:#746c60;font-style:italic">'+h(t.fecha)+'</p>'+
    '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="border:1px solid #ded5c7">'+bloque(t.ceremonia,h(t.iglesia)+'<br>'+link(MAPA_IGLESIA,t.mapa))+bloque(t.fiesta,'Torre Loizaga<br>'+link(MAPA_TORRE,t.mapa))+(bus?bloque(t.ida,h(t.bus(origen))):'')+bloque(t.vuelta,h(t.horas))+'</table>'+
    '<a href="'+h(WEB_BODA)+'"><img src="'+h(WEB_BODA+'planning.png')+'" width="480" alt="'+h(t.iglesia+' – Torre Loizaga')+'" style="display:block;width:100%;max-width:480px;height:auto;margin:20px auto 0;border:0"></a>'+
    boton(WEB_BODA,t.web)+'<div style="height:1px;background:#ded5c7;margin:24px 0"></div><h2 style="font-weight:normal;color:#713447;font-size:23px">'+h(t.fotos)+'</h2><p>'+h(t.fotosTxt)+'</p>'+boton(ALBUM_BODA,t.album)+'<p style="font-style:italic">'+h(t.cierre)+'</p><p style="font-size:24px;color:#713447;font-style:italic">'+h(t.despedida)+'<br>'+h(t.pareja)+'</p><p style="color:#746c60;font-size:12px">'+h(t.pie)+'</p></td></tr></table></td></tr></table></body></html>';
  const body = [t.saludo,t.intro,t.fecha,t.ceremonia,t.iglesia,MAPA_IGLESIA,t.fiesta,'Torre Loizaga',MAPA_TORRE,bus?t.bus(origen):'',t.vuelta+': '+t.horas,t.web+': '+WEB_BODA,t.fotosTxt,ALBUM_BODA,t.cierre,t.despedida,t.pareja,t.pie].filter(Boolean).join('\n\n');
  return {subject:t.subject,body,html};
}
function vistaPreviaES() { mostrarVistaPrevia('es'); }
function vistaPreviaEU() { mostrarVistaPrevia('eu'); }
function mostrarVistaPrevia(idioma) {
  const correo = construirCorreo(idioma, 'Ane', 'Bilbao');
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(correo.html).setWidth(590).setHeight(700), correo.subject);
}

// Recibo (solo estado, nunca nombre, correo ni otros datos de invitados).
// Callback fijo y token aleatorio de 128 bits; GET no modifica la hoja.
function doGet(e) {
  const token = String(e && e.parameter && e.parameter.recibo || '');
  const estado = /^[a-f0-9]{32}$/.test(token) ? CacheService.getScriptCache().get('rsvp:'+token) : null;
  return ContentService.createTextOutput('window.__bodaReceipt && window.__bodaReceipt('+JSON.stringify({token:token.slice(0,32),estado:estado || 'pendiente'})+');').setMimeType(ContentService.MimeType.JAVASCRIPT);
}
function pruebaCorreoES() { enviarPrueba('es'); }
function pruebaCorreoEU() { enviarPrueba('eu'); }
function enviarPrueba(idioma) {
  const to = Session.getEffectiveUser().getEmail();
  if (!to) throw new Error('No se puede determinar el correo de tu cuenta');
  const email = construirCorreo(idioma,'Ane','Bilbao');
  MailApp.sendEmail({to,subject:'[PRUEBA] '+email.subject,body:email.body,htmlBody:email.html,name:'Nora & Jon'});
}

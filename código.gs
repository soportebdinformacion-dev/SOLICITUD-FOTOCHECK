/* API de Solicitud de Fotocheck. Pegar en el Apps Script del archivo SOLICITUD FOTOCHECK.
   Antes de implementar: Configuración del proyecto > Propiedades de la secuencia de comandos > CLAVE = (tu clave) */
const CAB = {
  personal: ['FECHA','DNI','APELLIDOS Y NOMBRE','CELULAR','MOTIVO','MODALIDAD','PLACA','RUTA'],
  placas: ['placa','ruta'],
  registros: ['FECHA','DNI','APELLIDOS Y NOMBRE','CELULAR','MOTIVO','MODALIDAD','PLACA','RUTA','ID']
};

function doPost(e) {
  try {
    const p = JSON.parse(e.postData.contents);
    const clave = PropertiesService.getScriptProperties().getProperty('CLAVE');
    if (!clave || p.clave !== clave) return json({ok:false, error:'CLAVE'});
    if (p.accion === 'datos') return json({ok:true, personal:leerPersonal(), placas:leerPlacas()});
    if (p.accion === 'guardar') return json(guardar(p.item));
    return json({ok:false, error:'Acción no válida'});
  } catch (err) {
    return json({ok:false, error:String(err.message || err)});
  }
}
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function hoja(nombre) {
  const ss = SpreadsheetApp.getActive();
  const h = ss.getSheetByName(nombre) || ss.insertSheet(nombre);
  if (h.getLastRow() === 0) h.appendRow(CAB[nombre]);
  return h;
}
function filas(nombre) { return hoja(nombre).getDataRange().getDisplayValues().slice(1); }
function dni(v) { const s = String(v).trim(); return /^\d{1,7}$/.test(s) ? s.padStart(8,'0') : s; }
function leerPersonal() {
  return filas('personal').filter(f => f[1]).map(f => ({dni:dni(f[1]), nombre:f[2], celular:f[3]}));
}
function leerPlacas() {
  return filas('placas').filter(f => f[0]).map(f => ({placa:f[0].trim(), ruta:f[1].trim()}));
}
function limpiar(v) { return String(v || '').trim().replace(/^[=+\-@]+/, ''); } // evita fórmulas inyectadas
function agregar(h, valores) {
  const r = h.getRange(h.getLastRow() + 1, 1, 1, valores.length);
  r.setNumberFormat('@'); // conserva los ceros del DNI
  r.setValues([valores]);
}

function guardar(it) {
  const d = it.datos, num = dni(limpiar(d.dni)), nombre = limpiar(d.nombre).toUpperCase(), cel = limpiar(d.celular);
  if (!/^\d{8,12}$/.test(num) || !nombre || !/^9\d{8}$/.test(cel)) return {ok:false, error:'Datos incompletos o no válidos'};
  if (it.tipo === 'solicitud' && (!['DETERIORO','PÉRDIDA'].includes(d.motivo) ||
      !['BATALLÓN','MÓDULO','IDA Y VUELTA','PACKING'].includes(d.modalidad))) return {ok:false, error:'Motivo o modalidad no válidos'};
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const fecha = Utilities.formatDate(new Date(it.fecha), 'America/Lima', 'dd/MM/yyyy HH:mm:ss');
    if (it.tipo === 'persona') {
      if (!leerPersonal().some(x => x.dni === num)) agregar(hoja('personal'), [fecha, num, nombre, cel, '', '', '', '']);
    } else {
      const h = hoja('registros');
      const repetido = h.getRange(1, 9, h.getLastRow(), 1).createTextFinder(it.id).matchEntireCell(true).findNext();
      if (!repetido) agregar(h, [fecha, num, nombre, cel, d.motivo, d.modalidad, limpiar(d.placa), limpiar(d.ruta), it.id]);
    }
    SpreadsheetApp.flush();
    return {ok:true};
  } finally { lock.releaseLock(); }
}

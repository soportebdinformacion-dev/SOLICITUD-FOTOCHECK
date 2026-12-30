// API de Fotocheck (solicitud + seguimiento). Un solo archivo para el Google Sheets SOLICITUD FOTOCHECK
// 1. CONFIGURACIÓN  2. UTILIDADES  3. ENTRADA  4. SOLICITUD  5. SEGUIMIENTO

// ===== 1. CONFIGURACIÓN =====
const MOTIVOS=['DETERIORO','PERDIDA'];
const MODALIDADES=['BATALLÓN','MÓDULO','IDA Y VUELTA','PACKING'];
const ESTADOS=['PENDIENTE','IMPRESO EN GESTION HUMANA','RECLAMAR EN VIGILANCIA'];
const COLS=['FECHA','DNI','APELLIDOS Y NOMBRE','CELULAR','MOTIVO','MODALIDAD','PLACA','RUTA'];
const ADMIN='ADMINISTRADOR_01';
const ADMIN_HASH='b0959bc4d9bd38f68c8336b1bac869bdb2988f854151486f51a84ae97744af0e'; // SHA-256 de la contraseña

function configurar(){ // se puede ejecutar más de una vez
  const ss=SpreadsheetApp.getActive();
  [['personal',COLS],['placas',['placa','ruta']],['registros',COLS.concat('ID','ESTADO')],['motivos',['motivo']]].forEach(([n,h])=>{
    const s=ss.getSheetByName(n)||ss.insertSheet(n);
    if(!s.getLastRow())s.appendRow(h);
  });
  const m=hoja('motivos');
  if(m.getLastRow()<2)MOTIVOS.forEach(x=>m.appendRow([x]));
  encabezados();
}

// ===== 2. UTILIDADES =====
const json=o=>ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const hoja=n=>SpreadsheetApp.getActive().getSheetByName(n);
// Acepta "APELLIDOS Y NOMBRE" o "APELLIDOS Y NOMBRES"
const titulo=x=>x.replace(/\(.*?\)/g,'').trim().toUpperCase().replace(/^APELLIDOS Y NOMBRES$/,'APELLIDOS Y NOMBRE');
function filas(n){
  if(!hoja(n))throw new Error('Falta la hoja '+n);
  const v=hoja(n).getDataRange().getDisplayValues(),h=v.shift().map(titulo);
  return v.map(f=>Object.fromEntries(h.map((k,i)=>[k,f[i].trim()])));
}
const dni8=v=>v?String(v).padStart(8,'0'):'';
const seguro=v=>{v=String(v||'').trim().slice(0,120);return /^[=+\-@]/.test(v)?"'"+v:v};

const listaMotivos=()=>{const l=hoja('motivos')?filas('motivos').map(f=>f.MOTIVO).filter(String):[];return l.length?l:MOTIVOS};
const listaPlacas=()=>filas('placas').filter(f=>f.PLACA).map(f=>({placa:f.PLACA,ruta:f.RUTA}));
const sha=t=>Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,t,Utilities.Charset.UTF_8).map(b=>('0'+(b&255).toString(16)).slice(-2)).join('');

// ===== 3. ENTRADA =====
function doGet(){return json({ok:true,data:'API Fotocheck activa - versión 7'})}

function doPost(e){
  try{
    const p=JSON.parse(e.postData.contents);
    if(p.accion==='maestros')return json({ok:true,data:maestros()});
    if(p.accion==='estado')return json({ok:true,data:{sincronizado:filas('registros').some(f=>f.ID===p.id)}});
    if(p.accion==='persona'||p.accion==='solicitud')return json(guardar(p));
    return json(seguimiento(p)||{ok:false,error:'Operación no permitida'});
  }catch(err){console.error(err);return json({ok:false,error:'Error en el script: '+err.message})}
}

// ===== 4. SOLICITUD =====
function maestros(){
  return {personal:filas('personal').filter(f=>f.DNI).map(f=>({dni:dni8(f.DNI),nombre:f['APELLIDOS Y NOMBRE'],celular:f.CELULAR,modalidad:f.MODALIDAD,placa:f.PLACA,ruta:f.RUTA})),
    placas:listaPlacas(),motivos:listaMotivos()};
}

function guardar(p){
  let lock;
  try{
    const d=p.datos||{},fecha=new Date(p.creado);
    if(!/^\d{8}$/.test(d.dni)||!String(d.nombre||'').trim()||!/^9\d{8}$/.test(d.celular)||!/^[\w-]{36}$/.test(p.id)||isNaN(fecha))
      return {ok:false,error:'Datos no válidos'};
    lock=LockService.getScriptLock();
    if(!lock.tryLock(20000)){lock=null;return {ok:false,codigo:'OCUPADO',error:'Servidor ocupado'}}
    const per=filas('personal'),i=per.findIndex(f=>dni8(f.DNI)===d.dni);
    if(p.accion==='persona'&&i>=0&&per[i]['APELLIDOS Y NOMBRE'].toUpperCase()!==d.nombre)
      return {ok:false,error:'DNI ya registrado con otro nombre'};
    if(p.accion==='solicitud'){
      const reg=filas('registros');
      if(reg.some(f=>f.ID===p.id))return {ok:true}; // reintento
      const dia=Utilities.formatDate(fecha,Session.getScriptTimeZone(),'dd/MM/yyyy');
      if(reg.some(f=>dni8(f.DNI)===d.dni&&f.MOTIVO===d.motivo&&f.FECHA.indexOf(dia)===0))
        return {ok:false,error:'Ya existe una solicitud de hoy con ese motivo'};
      if(listaMotivos().indexOf(d.motivo)<0)return {ok:false,error:'Motivo no válido'};
      if(MODALIDADES.indexOf(d.modalidad)<0)return {ok:false,error:'Modalidad no válida'};
      if((d.modalidad==='IDA Y VUELTA'||d.placa||d.ruta)&&!filas('placas').some(f=>f.PLACA===d.placa&&f.RUTA===d.ruta))
        return {ok:false,error:'Placa y ruta no coinciden'};
    }
    const valor={'FECHA':fecha,'DNI':d.dni,'APELLIDOS Y NOMBRE':seguro(d.nombre),'CELULAR':d.celular,'MOTIVO':seguro(d.motivo),'MODALIDAD':seguro(d.modalidad),'PLACA':seguro(d.placa),'RUTA':seguro(d.ruta),'ID':p.id};
    const escribir=(n,fila)=>{ // fila 0 = nueva
      const s=hoja(n),h=s.getRange(1,1,1,s.getLastColumn()).getDisplayValues()[0].map(titulo);
      const r=fila||s.getLastRow()+1;
      h.forEach((k,c)=>{
        if(!(k in valor)||(p.accion==='persona'&&['MOTIVO','MODALIDAD','PLACA','RUTA'].indexOf(k)>=0))return;
        s.getRange(r,c+1).setNumberFormat(k==='FECHA'?'dd/MM/yyyy HH:mm':'@').setValue(valor[k]);
      });
    };
    if(p.accion==='solicitud'){encabezados();valor.ESTADO='PENDIENTE'}
    escribir('personal',i<0?0:i+2);
    if(p.accion==='solicitud')escribir('registros',0);
    return {ok:true};
  }finally{if(lock)lock.releaseLock()}
}

// ===== 5. SEGUIMIENTO =====
function encabezados(){ // agrega ID y ESTADO si faltan
  const s=hoja('registros');
  const h=s.getRange(1,1,1,s.getLastColumn()).getDisplayValues()[0].map(titulo);
  ['ID','ESTADO'].forEach(c=>{if(h.indexOf(c)<0){h.push(c);s.getRange(1,h.length).setValue(c)}});
  return h;
}
const registro=f=>({id:f.ID,fecha:f.FECHA,dni:dni8(f.DNI),nombre:f['APELLIDOS Y NOMBRE'],motivo:f.MOTIVO,modalidad:f.MODALIDAD,placa:f.PLACA,ruta:f.RUTA,estado:f.ESTADO||'PENDIENTE'});

function seguimiento(p){
  if(p.accion==='consultar'){ // público: solo DNI, sin celular
    if(!/^\d{8}$/.test(p.dni))return {ok:false,error:'Ingrese un DNI de 8 dígitos'};
    return {ok:true,data:filas('registros').filter(f=>dni8(f.DNI)===p.dni).map(registro)};
  }
  const cache=CacheService.getScriptCache();
  if(p.accion==='ingresar'){
    const fallos=Number(cache.get('fallos')||0);
    if(fallos>=5)return {ok:false,error:'Demasiados intentos. Espere 15 minutos'};
    if(p.usuario!==ADMIN||sha(String(p.password))!==ADMIN_HASH){cache.put('fallos',String(fallos+1),900);return {ok:false,error:'Usuario o contraseña incorrectos'}}
    const token=Utilities.getUuid();cache.put('t_'+token,'1',21600);
    return {ok:true,token};
  }
  if(['listar','editar','eliminar'].indexOf(p.accion)<0)return null;
  if(!p.token||!cache.get('t_'+p.token))return {ok:false,codigo:'SESION',error:'Sesión vencida. Ingrese nuevamente'};
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(20000))return {ok:false,error:'Servidor ocupado, reintente'};
  try{
    const h=encabezados(),s=hoja('registros');
    let todo=filas('registros');
    if(p.accion==='listar'){
      todo.forEach((f,i)=>{if(!f.ID&&f.DNI){f.ID=Utilities.getUuid();s.getRange(i+2,h.indexOf('ID')+1).setValue(f.ID)}});
      return {ok:true,data:todo.map((f,i)=>Object.assign(registro(f),{celular:f.CELULAR})).filter(r=>r.id),
        placas:listaPlacas(),motivos:listaMotivos()};
    }
    const i=todo.findIndex(f=>p.id&&f.ID===p.id);
    if(i<0)return {ok:false,error:'El registro ya no existe'};
    if(p.accion==='eliminar'){s.deleteRow(i+2);return {ok:true}}
    const d=p.datos||{};
    if(ESTADOS.indexOf(d.estado)<0)return {ok:false,error:'Estado no válido'};
    const nuevos={'APELLIDOS Y NOMBRE':d.nombre,'CELULAR':d.celular,'MOTIVO':d.motivo,'MODALIDAD':d.modalidad,'PLACA':d.placa,'RUTA':d.ruta,'ESTADO':d.estado};
    h.forEach((k,c)=>{if(k in nuevos&&nuevos[k]!==undefined)s.getRange(i+2,c+1).setNumberFormat('@').setValue(seguro(nuevos[k]))});
    return {ok:true};
  }finally{lock.releaseLock()}
}

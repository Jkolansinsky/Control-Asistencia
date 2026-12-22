// ============ ASISTENCIA v11 — Apps Script (sin fotos en Sheets) ============
// Implementar como: Aplicación web · Ejecutar como: Yo · Acceso: Cualquier persona
const CFG={
  CLIENT_SS:'1j7zP0IJbuajaC5PeNQZj0eUgn4eicTFaUaaB0SoGW10',
  LIC_SS:'1nuPsNgAQUmybYhPdX5Sq8r1m1VXWghG1Zbt8rRaWcdc',
  HORARIOS:['Hora Entrada','Salida Comida','Entrada Comida','Hora Salida'],
  MARCAS_EXTRA:['Entrada Tiempo Extra','Salida Tiempo Extra'],
  RADIO_M:200, ACC_MAX:150, BLOQUEAR_FUERA:false, RECIENTES:1500, TOKEN_H:24, TURNO_H:16, FACE_APPROVAL_UMBRAL:0.5 // TURNO_H: horas máximas que dura un turno abierto
};
const TURNOS_HEADERS=['ID','DIA','ENTRADA','SALIDA_COMIDA','ENTRADA_COMIDA','SALIDA','TOLERANCIA_MIN','ACTUALIZADO','ACTUALIZADO_POR','COMIDA_CUENTA','COMIDA_MINUTOS'];
const HORARIO_SEMANAL_SHEET='Horario semanal';
const HORARIO_SEMANAL_HEADERS_ANTERIORES=['ID','ACTIVAR HORARIO','LUNES','MARTES','MIERCOLES','JUEVES','VIERNES','SABADO','DOMINGO','ENTRADA','SALIDA','COMIDA_MINUTOS','TOLERANCIA_MIN','COMIDA_CUENTA'];
const HORARIO_SEMANAL_HEADERS=['ID','ACTIVAR HORARIO','LUNES_A','MARTES_A','MIERCOLES_A','JUEVES_A','VIERNES_A','SABADO_A','DOMINGO_A','LUNES_B','MARTES_B','MIERCOLES_B','JUEVES_B','VIERNES_B','SABADO_B','DOMINGO_B','ENTRADA','SALIDA','COMIDA_MINUTOS','TOLERANCIA_MIN','COMIDA_CUENTA','INICIO_SEMANA_A'];
const HORARIOS_EMPLEADO_HEADERS=['EMPLEADO_ID','ENTRADA','SALIDA','VIGENTE_DESDE','ACTUALIZADO','ACTUALIZADO_POR'];
const TURNOS_EMPLEADO_HEADERS=['EMPLEADO_ID','VIGENTE_DESDE','HORARIO_SEMANAL_JSON','ACTUALIZADO','ACTUALIZADO_POR'];
const DIAS_TURNO=['LUNES','MARTES','MIERCOLES','JUEVES','VIERNES','SABADO','DOMINGO'];
const RETARDO_TOLERANCIA_MIN=10;
const REV_HEADERS=['ID_REVISION','TIPO','CREADO','EMPLEADO_ID','SUCURSAL','FECHA','HORA','MARCA','ESTADO','MOTIVO','OP_ID','DATOS_JSON','SOLICITADO_POR','REVISADO_POR','REVISADO','NOTA_REVISION'];
const LIMPIEZA_HEADERS=['ID','FECHA','HORA','EMPLEADO_ID','EMPLEADO','SUCURSAL','AREAS','OTRA_AREA','COMENTARIOS','FOTO1','FOTO2','FOTO3','FOTO4','FOTO5','FOTO6','FOTO7','FOTO8','FOTO9','FOTO10','CANTIDAD_FOTOS','RECIBIDO'];
const LIMPIEZA_CARPETAS_HEADERS=['SUCURSAL','FOLDER_ID','FOLDER_NAME','ACTUALIZADO','ACTUALIZADO_POR'];
class ApiError extends Error{constructor(c,m,x){super(m);this.code=c;this.extra=x||{};}}
const ss_=()=>SpreadsheetApp.openById(CFG.CLIENT_SS), tz_=()=>Session.getScriptTimeZone();
const out_=o=>ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const hh_=v=>v instanceof Date?Utilities.formatDate(v,tz_(),'HH:mm:ss'):String(v||'');
const horaLimpieza_=v=>{
  if(v instanceof Date)return Utilities.formatDate(v,tz_(),'HH:mm:ss');
  if(typeof v==='number'&&isFinite(v)&&v>=0&&v<1){
    const total=Math.round(v*1440),h=Math.floor(total/60),m=total%60;
    return ('0'+h).slice(-2)+':'+('0'+m).slice(-2)+':00';
  }
  const s=String(v||'').trim();
  const m=s.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?/);
  if(m)return ('0'+m[1]).slice(-2)+':'+m[2]+':'+(m[3]||'00');
  return s;
};

function doGet(){return out_({ok:true,app:'asistencia',v:'11'});}
function doPost(e){
  try{
    const r=JSON.parse(e.postData.contents), a=r.action;
    if(a==='activar') return out_(Object.assign({ok:true},activar_(r)));
    // Reportes para gerentes/administradores desde su celular: se autentican con usuario y contraseña (sin licencia de dispositivo)
    if(a==='reporteLogin') return out_(Object.assign({ok:true},reporteLogin_(r)));
    if(a==='reportePdf') return out_(Object.assign({ok:true},reportePdf_(r,tok_(r.token,'rep'))));
    if(a==='estadoSistema') return out_(Object.assign({ok:true},estadoSistema_(tok_(r.token,'rep'))));
    if(a==='limpiezaList') return out_(Object.assign({ok:true},limpiezaList_(r,tok_(r.token,'rep'))));
    if(a==='limpiezaPdf') return out_(Object.assign({ok:true},limpiezaPdf_(r,tok_(r.token,'rep'))));
    if(a==='limpiezaCarpetasListar') return out_(Object.assign({ok:true},limpiezaCarpetasListar_(tok_(r.token,'rep'))));
    if(a==='limpiezaCarpetaGuardar') return out_(Object.assign({ok:true},limpiezaCarpetaGuardar_(r,tok_(r.token,'rep'))));
    if(a==='revisionesList') return out_(Object.assign({ok:true},revisionesList_(tok_(r.token,'rep'))));
    if(a==='auditoriaSeguimiento') return out_(Object.assign({ok:true},auditoriaSeguimiento_(tok_(r.token,'rep'))));
    if(a==='revisionesDecidir') return out_(Object.assign({ok:true},revisionesDecidir_(r,tok_(r.token,'rep'))));
    if(a==='horariosEmpleadoListar') return out_(Object.assign({ok:true},horariosEmpleadoListar_(tok_(r.token,'rep'))));
    if(a==='horariosMensualesListar') return out_(Object.assign({ok:true},horariosMensualesListar_(r,tok_(r.token,'rep'))));
    if(a==='horariosMensualesImportar') return out_(Object.assign({ok:true},horariosMensualesImportar_(r,tok_(r.token,'rep'))));
    if(a==='horariosPlantillasImportar') return out_(Object.assign({ok:true},horariosPlantillasImportar_(r,tok_(r.token,'rep'))));
    if(a==='horarioEmpleadoGuardar') return out_(Object.assign({ok:true},horarioEmpleadoGuardar_(r,tok_(r.token,'rep'))));
    if(a==='horarioSemanalGuardar') return out_(Object.assign({ok:true},horarioSemanalGuardar_(r,tok_(r.token,'rep'))));
    if(a==='horariosSemanalesImportar') return out_(Object.assign({ok:true},horariosSemanalesImportar_(r,tok_(r.token,'rep'))));
    const lic=tok_(r.token,'dev'); let res;
    switch(a){
      case 'bootstrap': res=bootstrap_(r); break;
      case 'registrar': res=registrar_(r,lic); break;
      case 'solicitarJustificacion': res=solicitarJustificacion_(r,lic); break;
      case 'marcasAjusteFecha': res=marcasAjusteFecha_(r); break;
      case 'solicitarAjusteAsistencia': res=solicitarAjusteAsistencia_(r); break;
      case 'guardarEvidenciaLimpieza': res=guardarEvidenciaLimpieza_(r,lic); break;
      case 'adminLogin': res=adminLogin_(r,lic); break;
      case 'guardarEmpleado': {
        const ad=tok_(r.adminToken,'adm'); if(ad.lic!==lic.lic) throw new ApiError('AUTH','Sesión no válida');
        res=guardar_(r,ad.u); break; }
      case 'leerHorario': case 'guardarHorario': {
        const ad=tok_(r.adminToken,'adm'); if(ad.lic!==lic.lic) throw new ApiError('AUTH','Sesión no válida');
        res=a==='leerHorario'?leerHorario_(r):guardarHorario_(r,ad.u); break; }
      case 'estadoImportacionHorarios': {
        const ad=tok_(r.adminToken,'adm'); if(ad.lic!==lic.lic) throw new ApiError('AUTH','Sesión no válida');
        res=estadoImportacionHorarios_(r); break; }
      default: throw new ApiError('BAD','Acción no válida');
    }
    return out_(Object.assign({ok:true},res));
  }catch(err){
    if(err instanceof ApiError) return out_(Object.assign({ok:false,code:err.code,msg:err.message},err.extra));
    console.error(err); return out_({ok:false,code:'SERVER',msg:'Error interno'});
  }
}

// ---------- Tokens firmados (HMAC) ----------
function sec_(){const p=PropertiesService.getScriptProperties();let s=p.getProperty('SECRET');if(!s){s=Utilities.getUuid()+Utilities.getUuid();p.setProperty('SECRET',s);}return s;}
const sig_=b=>Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(b,sec_()));
function mk_(p){const b=Utilities.base64EncodeWebSafe(JSON.stringify(p));return b+'.'+sig_(b);}
function tok_(t,tipo){
  const [b,s]=String(t||'').split('.');
  if(!b||!s||sig_(b)!==s) throw new ApiError('AUTH','Sesión no válida');
  const p=JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(b)).getDataAsString());
  if(p.t!==tipo) throw new ApiError('AUTH','Sesión no válida');
  if(p.exp<Date.now()) throw new ApiError('AUTH_EXPIRED','Sesión expirada');
  return p;
}

// ---------- Licencia: vencimiento + dispositivo (UUID se enlaza en el primer uso) ----------
function activar_(r){
  const id=String(r.idLicencia||'').trim().toUpperCase(), dev=String(r.deviceId||'').trim();
  if(!id||dev.length<16) throw new ApiError('BAD','Faltan datos');
  const lock=LockService.getScriptLock(); lock.waitLock(15000);
  try{
    const sh=SpreadsheetApp.openById(CFG.LIC_SS).getSheetByName('Licencias'), d=sh.getDataRange().getValues();
    for(let i=1;i<d.length;i++){
      if(String(d[i][0]).trim().toUpperCase()!==id) continue;
      if(String(d[i][5]).trim()!=='Activa') throw new ApiError('LIC','Licencia inactiva.');
      const ex=d[i][4], hoy=new Date(); hoy.setHours(0,0,0,0);
      if(ex instanceof Date && ex<hoy) throw new ApiError('LIC','Licencia vencida.');
      const bound=String(d[i][6]||'').trim();
      if(!bound) sh.getRange(i+1,7).setNumberFormat('@').setValue(dev);
      else if(bound!==dev) throw new ApiError('LIC','Dispositivo no autorizado.');
      const exp=Date.now()+CFG.TOKEN_H*36e5;
      return {token:mk_({t:'dev',lic:id,exp}),exp,cliente:d[i][1],dias:ex instanceof Date?Math.ceil((ex-hoy)/864e5):null};
    }
    throw new ApiError('LIC','Licencia no encontrada.');
  }finally{lock.releaseLock();}
}

// ---------- Datos (versionados + caché) ----------
const ver_=()=>PropertiesService.getScriptProperties().getProperty('VER')||'0';
function bump_(){PropertiesService.getScriptProperties().setProperty('VER',String(Date.now()));const c=CacheService.getScriptCache();c.remove('EMP');c.remove('SUC');}
function onEdit(e){
  const sh=e.range.getSheet(),n=sh.getName();
  if(n===HORARIO_SEMANAL_SHEET){
    const first=Math.max(2,e.range.getRow()),last=e.range.getLastRow();let error='';
    for(let row=first;row<=last;row++){
      const values=sh.getRange(row,1,1,HORARIO_SEMANAL_HEADERS.length).getValues()[0];
      error=validarFilaHorarioSemanal_(values,sh,row);
      if(error)break;
    }
    if(error)SpreadsheetApp.getActiveSpreadsheet().toast(error,'Horario semanal',8);
  }else if(n==='BD'||n==='Sucursales')bump_();
}
function bootstrap_(r){
  const v=ver_(); if(r.version&&r.version===v) return {unchanged:true,version:v};
  return {version:v,sucursales:sucursales_(),empleados:empleadosConRostro_()};
}
function hojaTurnos_(){
  const ss=ss_(); let sh=ss.getSheetByName('Turnos');
  if(!sh){sh=ss.insertSheet('Turnos');sh.getRange(1,1,1,TURNOS_HEADERS.length).setValues([TURNOS_HEADERS]);sh.setFrozenRows(1);return sh;}
  if(sh.getMaxColumns()<TURNOS_HEADERS.length)sh.insertColumnsAfter(sh.getMaxColumns(),TURNOS_HEADERS.length-sh.getMaxColumns());
  const header=sh.getRange(1,1,1,TURNOS_HEADERS.length).getValues()[0];
  if(TURNOS_HEADERS.some((x,i)=>String(header[i]||'')!==x)){sh.getRange(1,1,1,TURNOS_HEADERS.length).setValues([TURNOS_HEADERS]);sh.setFrozenRows(1);}
  return sh;
}
function horaTxt_(v){
  if(v instanceof Date) return Utilities.formatDate(v,tz_(),'HH:mm');
  if(typeof v==='number'&&isFinite(v)){
    const minutos=v>=0&&v<1?Math.round(v*1440):Number.isInteger(v)&&v>=0&&v<24?v*60:null;
    if(minutos!=null){const normal=((minutos%1440)+1440)%1440;return ('0'+Math.floor(normal/60)).slice(-2)+':'+('0'+normal%60).slice(-2);}
  }
  const s=String(v||'').trim(); return /^\d{1,2}:\d{2}$/.test(s)?('0'+s).slice(-5):s;
}
function lunesSemanaA_(fecha){
  const ymd=Utilities.formatDate(fecha,tz_(),'yyyy-MM-dd').split('-').map(Number);
  const dia=+Utilities.formatDate(fecha,tz_(),'u');
  const lunes=new Date(Date.UTC(ymd[0],ymd[1]-1,ymd[2]-(dia-1))).toISOString().slice(0,10);
  return Utilities.parseDate(lunes,tz_(),'yyyy-MM-dd');
}
function semanaHorarioA_(fecha,inicioSemanaA){
  const actual=Utilities.formatDate(fecha,tz_(),'yyyy-MM-dd').split('-').map(Number);
  const inicio=Utilities.formatDate(inicioSemanaA,tz_(),'yyyy-MM-dd').split('-').map(Number);
  const diferencia=(Date.UTC(actual[0],actual[1]-1,actual[2])-Date.UTC(inicio[0],inicio[1]-1,inicio[2]))/86400000;
  const indice=Math.floor(diferencia/7);
  return ((indice%2)+2)%2===0;
}
function hojaHorarioSemanal_(){
  const ss=ss_();let sh=ss.getSheetByName(HORARIO_SEMANAL_SHEET);
  if(!sh)sh=ss.insertSheet(HORARIO_SEMANAL_SHEET);
  let configurar=false;
  if(sh.getLastRow()===0){
    sh.getRange(1,1,1,HORARIO_SEMANAL_HEADERS.length).setValues([HORARIO_SEMANAL_HEADERS]);
    configurar=true;
  }else{
    const header=sh.getRange(1,1,1,HORARIO_SEMANAL_HEADERS_ANTERIORES.length).getValues()[0];
    if(HORARIO_SEMANAL_HEADERS_ANTERIORES.every((value,i)=>String(header[i]||'')===value)){
      const last=sh.getLastRow(),oldRows=last>=2?sh.getRange(2,1,last-1,HORARIO_SEMANAL_HEADERS_ANTERIORES.length).getValues():[];
      const anchor=lunesSemanaA_(new Date());
      const migrated=oldRows.map(row=>{
        const days=row.slice(2,9);
        return [row[0],row[1]].concat(days,days,row.slice(9,14),[anchor]);
      });
      if(sh.getMaxColumns()<HORARIO_SEMANAL_HEADERS.length)sh.insertColumnsAfter(sh.getMaxColumns(),HORARIO_SEMANAL_HEADERS.length-sh.getMaxColumns());
      sh.getRange(1,1,1,HORARIO_SEMANAL_HEADERS.length).setValues([HORARIO_SEMANAL_HEADERS]);
      if(migrated.length)sh.getRange(2,1,migrated.length,HORARIO_SEMANAL_HEADERS.length).setValues(migrated);
      configurar=true;
    }else{
      const current=sh.getRange(1,1,1,HORARIO_SEMANAL_HEADERS.length).getValues()[0];
      if(HORARIO_SEMANAL_HEADERS.some((value,i)=>String(current[i]||'')!==value)){
        throw new Error('La pestaña "'+HORARIO_SEMANAL_SHEET+'" ya existe con encabezados diferentes. Revisa sus encabezados antes de continuar.');
      }
    }
  }
  if(configurar){
    sh.setFrozenRows(1);
    sh.getRange(1,1,1,HORARIO_SEMANAL_HEADERS.length).setFontWeight('bold').setBackground('#374151').setFontColor('#ffffff');
    const dayNotes=Array.from({length:14},(_,i)=>'Marca si trabaja este día de la semana '+(i<7?'A':'B')+'. La entrada, salida y comida se comparten entre los días marcados.');
    sh.getRange(1,1,1,HORARIO_SEMANAL_HEADERS.length).setNotes([[
      'ID del empleado (debe coincidir con la hoja BD).',
      'Activa esta fila para usar este horario en lugar de los datos antiguos de Turnos.',
      ...dayNotes,
      'Hora de entrada (HH:mm), compartida entre los días seleccionados.',
      'Hora de salida (HH:mm), compartida entre los días seleccionados.',
      'Duración de comida en minutos; deja vacío si no aplica. Si se indica, debe ser al menos 30.',
      'Tolerancia en minutos (0 a 240); vacío equivale a 15.',
      'Marca si la comida cuenta como parte de la jornada.',
      'Lunes que inicia la semana A. La semana siguiente es B y se alternan.'
    ]]);
    const rows=Math.max(1,sh.getMaxRows()-1),checkbox=SpreadsheetApp.newDataValidation().requireCheckbox().build();
    sh.getRange(2,2,rows,15).setDataValidation(checkbox);
    sh.getRange(2,21,rows,1).setDataValidation(checkbox);
    sh.getRange(2,22,rows,1).setDataValidation(SpreadsheetApp.newDataValidation().requireDate().build());
    sh.getRange(2,1,rows,1).setNumberFormat('@');
    sh.getRange(2,17,rows,2).setNumberFormat('hh:mm');
    sh.getRange(2,19,rows,2).setNumberFormat('0');
    sh.getRange(2,22,rows,1).setNumberFormat('dd/MM/yyyy');
    sh.setColumnWidth(1,130);sh.setColumnWidth(2,140);sh.setColumnWidths(3,14,115);
    sh.setColumnWidths(17,2,105);sh.setColumnWidths(19,2,145);
    sh.setColumnWidth(21,190);sh.setColumnWidth(22,155);
  }
  return sh;
}
function filaNuevaHorarioSemanal_(id){
  return [id,false].concat(new Array(14).fill(false),['','','',15,false,lunesSemanaA_(new Date())]);
}
function asegurarFilaHorarioSemanal_(id,sh){
  sh=sh||hojaHorarioSemanal_();
  const last=sh.getLastRow(),ids=last>=2?sh.getRange(2,1,last-1,1).getValues():[];
  if(ids.some(row=>String(row[0]||'').trim().toUpperCase()===id))return;
  sh.getRange(last+1,1,1,HORARIO_SEMANAL_HEADERS.length).setValues([filaNuevaHorarioSemanal_(id)]);
}
function sincronizarEmpleadosHorarioSemanal_(){
  const sh=hojaHorarioSemanal_(),bd=ss_().getSheetByName('BD'),count=bd.getLastRow()-1;
  if(count<1)return;
  const known=sh.getLastRow()>=2?sh.getRange(2,1,sh.getLastRow()-1,1).getValues().reduce((out,row)=>{
    const id=String(row[0]||'').trim().toUpperCase();if(id)out[id]=true;return out;
  },{}):{};
  const ids=bd.getRange(2,1,count,1).getDisplayValues().map(row=>String(row[0]||'').trim().toUpperCase()).filter(id=>id&&!known[id]);
  if(ids.length)sh.getRange(sh.getLastRow()+1,1,ids.length,HORARIO_SEMANAL_HEADERS.length).setValues(ids.map(filaNuevaHorarioSemanal_));
}
function validarFilaHorarioSemanal_(row,sh,rowNumber,actualizarNota){
  const id=String(row[0]||'').trim().toUpperCase();
  let error=!id&&row[1]===true?'Captura el ID del empleado en la columna A.':'';
  if(!id&&!error){if(sh)sh.getRange(rowNumber,1).clearNote().setBackground(null);return '';}
  if(!error&&!/^[A-Z0-9]{3,12}$/.test(id))error='ID inválido: usa de 3 a 12 letras o números.';
  if(!error&&!empMap_()[id])error='No existe un empleado con este ID en la hoja BD.';
  if(!error&&row.slice(1,16).some(value=>value!==true&&value!==false&&value!==''))error='Usa las casillas para activar el horario y seleccionar los días.';
  if(!error&&row[20]!==true&&row[20]!==false&&row[20]!=='')error='Usa la casilla para indicar si la comida cuenta como jornada.';
  if(!error&&sh){
    const ids=sh.getRange(2,1,Math.max(1,sh.getLastRow()-1),1).getDisplayValues();
    if(ids.filter(value=>String(value[0]||'').trim().toUpperCase()===id).length>1)error='ID duplicado en la pestaña de horarios.';
  }
  if(!error&&row[1]===true){
    const days=row.slice(2,16);
    if(!days.some(value=>value===true))error='Selecciona al menos un día entre las semanas A y B.';
    const start=minutosHora_(horaTxt_(row[16])),endValue=minutosHora_(horaTxt_(row[17]));
    if(!error&&(start==null||endValue==null||start===endValue))error='Captura una entrada y salida válidas para los días seleccionados.';
    const meal=row[18]===''||row[18]==null?null:Number(row[18]);
    if(!error&&meal!=null&&(!Number.isInteger(meal)||meal<30))error='La duración de comida debe ser un número entero de al menos 30 minutos.';
    if(!error&&meal!=null){
      const end=endValue<=start?endValue+1440:endValue;
      if(meal>=end-start)error='La comida debe durar menos que el turno.';
    }
    const tolerance=row[19]===''||row[19]==null?15:Number(row[19]);
    if(!error&&(!Number.isInteger(tolerance)||tolerance<0||tolerance>240))error='La tolerancia debe ser un número entero entre 0 y 240 minutos.';
    const anchor=row[21] instanceof Date&&!isNaN(row[21].getTime())?row[21]:null;
    if(!error&&(!anchor||+Utilities.formatDate(anchor,tz_(),'u')!==1))error='INICIO_SEMANA_A debe ser una fecha válida que caiga en lunes.';
  }
  if(sh){
    const cell=sh.getRange(rowNumber,1);
    if(error)cell.setNote(error).setBackground('#fce8e6');
    else if(actualizarNota!==false)cell.clearNote().setBackground(null);
  }
  return error;
}
function leerHorario_(r){
  const id=String(r.id||'').trim().toUpperCase();
  if(!/^[A-Z0-9]{3,12}$/.test(id)) throw new ApiError('BAD','ID inválido.');
  const sh=hojaTurnos_(), last=sh.getLastRow(), out=Array.from({length:7},(_,i)=>({dia:i+1,activo:false,entrada:'',salidaComida:'',entradaComida:'',salida:'',tolerancia:15}));
  if(last>=2) sh.getRange(2,1,last-1,TURNOS_HEADERS.length).getValues().forEach(x=>{
    if(String(x[0]).trim().toUpperCase()!==id) return;
    const d=+x[1]; if(d<1||d>7) return;
    out[d-1]={dia:d,activo:true,entrada:horaTxt_(x[2]),salidaComida:horaTxt_(x[3]),entradaComida:horaTxt_(x[4]),salida:horaTxt_(x[5]),tolerancia:+x[6]||0,comidaCuenta:x[9]===true,breakMinutes:x[10]||''};
  });
  return {id,horarios:out};
}
function guardarHorario_(r,usuario){
  const id=String(r.id||'').trim().toUpperCase(), hs=r.horarios;
  if(!/^[A-Z0-9]{3,12}$/.test(id)||!Array.isArray(hs)||hs.length!==7) throw new ApiError('BAD','Horario incompleto.');
  if(!empMap_()[id]) throw new ApiError('NO_EMP','El empleado no existe.');
  const rows=[], hm=s=>{const m=String(s||'').match(/^([01]\d|2[0-3]):([0-5]\d)$/);return m?+m[1]*60 + +m[2]:null;};
  hs.forEach((h,i)=>{
    if(!h.activo) return;
    const en=hm(h.entrada), sa=hm(h.salida), so=hm(h.salidaComida), ei=hm(h.entradaComida), tol=Number(h.tolerancia);
    const breakMinutes=h.breakMinutes==null||h.breakMinutes===''?null:Number(h.breakMinutes);
    if(en==null||sa==null||!Number.isInteger(tol)||tol<0||tol>240) throw new ApiError('BAD','Revisa entrada, salida y tolerancia (0-240 min) del día '+(i+1)+'.');
    if(breakMinutes!=null&&(!Number.isInteger(breakMinutes)||breakMinutes<30)) throw new ApiError('BAD','La comida debe ser de al menos 30 minutos el día '+(i+1)+'.');
    if(en===sa) throw new ApiError('BAD','La entrada y salida no pueden ser iguales.');
    const end=sa<=en?sa+1440:sa;
    if(breakMinutes!=null&&(h.salidaComida||h.entradaComida)) throw new ApiError('BAD','Captura la duración de comida o las horas exactas, no ambas, el día '+(i+1)+'.');
    if(breakMinutes!=null&&breakMinutes>=end-en) throw new ApiError('BAD','La comida debe durar menos que el turno del día '+(i+1)+'.');
    if((h.salidaComida||h.entradaComida)&&(so==null||ei==null||so===ei)) throw new ApiError('BAD','Captura ambas horas de comida del día '+(i+1)+'.');
    if(so!=null){
      let a=so<=en?so+1440:so, b=ei<=en?ei+1440:ei;
      if(b<=a) b+=1440;
      if(a<=en||b>=end) throw new ApiError('BAD','El descanso debe quedar dentro del turno del día '+(i+1)+'.');
    }
    rows.push([id,i+1,h.entrada,h.salidaComida||'',h.entradaComida||'',h.salida,tol,new Date(),usuario,h.comidaCuenta===true,breakMinutes||'']);
  });
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const sh=hojaTurnos_(), last=sh.getLastRow();
    const existing=last>=2?sh.getRange(2,1,last-1,TURNOS_HEADERS.length).getValues():[];
    const previous=existing.filter(x=>String(x[0]).trim().toUpperCase()===id),keep=existing.filter(x=>String(x[0]).trim().toUpperCase()!==id);
    if(last>1) sh.getRange(2,1,last-1,TURNOS_HEADERS.length).clearContent();
    if(keep.length) sh.getRange(2,1,keep.length,TURNOS_HEADERS.length).setValues(keep);
    if(rows.length) sh.getRange(keep.length+2,1,rows.length,TURNOS_HEADERS.length).setValues(rows);
    audit_(usuario,'GUARDAR_HORARIO',id,'',JSON.stringify({antes:previous,despues:rows}));
    return {id,dias:rows.length,advertencias:advertenciasHorario_(rows)};
  }finally{lock.releaseLock();}
}
function advertenciasHorario_(rows){
  const year=new Date().getFullYear(),maxSemanal=year>=2030?40:year===2029?42:year===2028?44:year===2027?46:48,total={minutos:0},avisos=[];
  rows.forEach(r=>{
    const start=minutosHora_(r[2]),end0=minutosHora_(r[5]);if(start==null||end0==null)return;
    const end=end0<=start?end0+1440:end0,elapsed=end-start;
    let breakMinutes=0,bs=minutosHora_(r[3]),be=minutosHora_(r[4]);
    if(bs!=null&&be!=null){if(bs<=start)bs+=1440;if(be<=start)be+=1440;if(be<=bs)be+=1440;breakMinutes=be-bs;}
    else breakMinutes=Number(r[10])||0;
    const work=elapsed-(r[9]===true?0:breakMinutes);total.minutos+=work;
    let night=0;for(let m=start;m<end;m++){const t=m%1440;if(t>=1200||t<360)night++;}
    const dailyLimit=night>=210?420:night?450:480;
    if(work>dailyLimit)avisos.push('Día '+r[1]+': '+Math.round((work-dailyLimit)/60*10)/10+' h sobre el máximo diario de referencia.');
  });
  if(total.minutos>maxSemanal*60)avisos.push('La jornada semanal configurada supera '+maxSemanal+' h para '+year+'.');
  return avisos;
}
function horarioDia_(id,fecha){
  const mensual=horarioMensualDia_(id,fecha);
  if(mensual.activo)return mensual.horario;
  const d=+Utilities.formatDate(fecha,tz_(),'u'), semanal=hojaHorarioSemanal_(), lastSemanal=semanal.getLastRow();
  if(lastSemanal>=2){
    const data=semanal.getRange(2,1,lastSemanal-1,HORARIO_SEMANAL_HEADERS.length).getValues();
    const matches=[];data.forEach((row,i)=>{if(String(row[0]||'').trim().toUpperCase()===id)matches.push({row,index:i+2});});
    if(matches.length>1&&matches.some(x=>x.row[1]===true)){
      matches.forEach(x=>{if(x.row[1]===true)validarFilaHorarioSemanal_(x.row,semanal,x.index,false);});
      console.error('ID duplicado en la pestaña "'+HORARIO_SEMANAL_SHEET+'": '+id);
      return null;
    }
    if(matches.length===1&&matches[0].row[1]===true){
      const entry=matches[0],row=entry.row,error=validarFilaHorarioSemanal_(row,semanal,entry.index,false);
      if(error){console.error('Horario semanal inválido para '+id+': '+error);return null;}
      const semanaA=semanaHorarioA_(fecha,row[21]),indiceDia=(semanaA?1:8)+d;
      if(row[indiceDia]!==true)return null;
      return {entrada:horaTxt_(row[16]),salidaComida:'',entradaComida:'',salida:horaTxt_(row[17]),
        tolerancia:row[19]===''||row[19]==null?15:+row[19],comidaCuenta:row[20]===true,breakMinutes:row[18]||''};
    }
  }
  const sh=hojaTurnos_(), last=sh.getLastRow();
  if(last<2) return null;
  const row=sh.getRange(2,1,last-1,TURNOS_HEADERS.length).getValues().find(x=>String(x[0]).trim().toUpperCase()===id&&+x[1]===d);
  return row?{entrada:horaTxt_(row[2]),salidaComida:horaTxt_(row[3]),entradaComida:horaTxt_(row[4]),salida:horaTxt_(row[5]),tolerancia:+row[6]||0,comidaCuenta:row[9]===true,breakMinutes:row[10]||''}:null;
}
function hojaRevisiones_(){
  const ss=ss_();let sh=ss.getSheetByName('Revisiones');
  if(!sh){sh=ss.insertSheet('Revisiones');sh.getRange(1,1,1,REV_HEADERS.length).setValues([REV_HEADERS]);sh.setFrozenRows(1);}
  return sh;
}
function hojaAuditoria_(){
  const ss=ss_();let sh=ss.getSheetByName('Auditoria');
  if(!sh){sh=ss.insertSheet('Auditoria');sh.getRange(1,1,1,6).setValues([['FECHA','USUARIO','ACCION','EMPLEADO_ID','OP_ID','DETALLE']]);sh.setFrozenRows(1);}
  return sh;
}
function audit_(usuario,accion,id,opId,detalle){
  hojaAuditoria_().appendRow([new Date(),usuario||'sistema',accion,id||'',opId||'',String(detalle||'').slice(0,2000)]);
}
function hojaLimpieza_(){
  const ss=ss_();let sh=ss.getSheetByName('EvidenciasLimpieza');
  if(!sh){
    sh=ss.insertSheet('EvidenciasLimpieza');
    sh.getRange(1,1,1,LIMPIEZA_HEADERS.length).setValues([LIMPIEZA_HEADERS]);
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@');
    sh.getRange('B:B').setNumberFormat('yyyy-mm-dd');
    sh.getRange('C:C').setNumberFormat('@');
    sh.getRange('J:M').setNumberFormat('@');
  }else{
    const header=sh.getRange(1,1,1,LIMPIEZA_HEADERS.length).getDisplayValues()[0];
    if(LIMPIEZA_HEADERS.some((x,i)=>String(header[i]||'')!==x))
      throw new Error('La hoja EvidenciasLimpieza existe pero sus encabezados no coinciden.');
    sh.getRange('C:C').setNumberFormat('@');
  }
  return sh;
}
function hojaLimpiezaCarpetas_(){
  const ss=ss_();let sh=ss.getSheetByName('ConfigLimpieza');
  if(!sh){
    sh=ss.insertSheet('ConfigLimpieza');
    sh.getRange(1,1,1,LIMPIEZA_CARPETAS_HEADERS.length).setValues([LIMPIEZA_CARPETAS_HEADERS]);
    sh.setFrozenRows(1);
    sh.getRange('A:C').setNumberFormat('@');
  }else{
    const header=sh.getRange(1,1,1,LIMPIEZA_CARPETAS_HEADERS.length).getDisplayValues()[0];
    if(LIMPIEZA_CARPETAS_HEADERS.some((x,i)=>String(header[i]||'')!==x))
      throw new Error('La hoja ConfigLimpieza existe pero sus encabezados no coinciden.');
  }
  return sh;
}
function limpiezaCarpetasListar_(p){
  if(p.rol!=='admin')throw new ApiError('AUTH_ADMIN','Solo administradores pueden configurar carpetas.');
  const sh=hojaLimpiezaCarpetas_(),last=sh.getLastRow(),config={};
  if(last>=2)sh.getRange(2,1,last-1,LIMPIEZA_CARPETAS_HEADERS.length).getDisplayValues().forEach(row=>{
    const suc=String(row[0]||'').trim();
    if(suc)config[suc.toUpperCase()]={folderId:String(row[1]||''),folderName:String(row[2]||'')};
  });
  return {sucursales:sucursales_().map(x=>({
    nombre:x.nombre,folderId:(config[x.nombre.toUpperCase()]||{}).folderId||'',
    folderName:(config[x.nombre.toUpperCase()]||{}).folderName||''
  }))};
}
function limpiezaCarpetaGuardar_(r,p){
  if(p.rol!=='admin')throw new ApiError('AUTH_ADMIN','Solo administradores pueden configurar carpetas.');
  const sucursal=String(r.sucursal||'').trim(),folderId=String(r.folderId||'').trim();
  if(!sucursal||!sucursales_().some(x=>x.nombre.toUpperCase()===sucursal.toUpperCase()))
    throw new ApiError('BAD','Selecciona una sucursal válida.');
  if(!/^[A-Za-z0-9_-]{10,}$/.test(folderId))
    throw new ApiError('BAD','El ID de carpeta no tiene un formato válido.');
  let folder;
  try{folder=DriveApp.getFolderById(folderId);folder.getName();}
  catch(e){throw new ApiError('DRIVE','No se puede acceder a esa carpeta. Verifica el ID y comparte la carpeta con la cuenta que ejecuta Apps Script.');}
  const sh=hojaLimpiezaCarpetas_(),last=sh.getLastRow(),rows=last>=2?
    sh.getRange(2,1,last-1,LIMPIEZA_CARPETAS_HEADERS.length).getDisplayValues():[];
  const index=rows.findIndex(row=>String(row[0]||'').trim().toUpperCase()===sucursal.toUpperCase());
  const row=[sucursal,folderId,folder.getName(),new Date(),p.u||''];
  if(index>=0)sh.getRange(index+2,1,1,row.length).setValues([row]);
  else sh.appendRow(row);
  audit_(p.u,'CONFIGURAR_CARPETA_LIMPIEZA','',folderId,sucursal+' → '+folder.getName());
  return {sucursal,folderId,folderName:folder.getName()};
}
function carpetaFotosLimpieza_(sucursal,fecha){
  const suc=String(sucursal||'').trim(),sh=hojaLimpiezaCarpetas_(),last=sh.getLastRow();
  if(last<2)throw new ApiError('CONFIG','Falta configurar la carpeta de Drive para la sucursal '+suc+'.');
  const row=sh.getRange(2,1,last-1,LIMPIEZA_CARPETAS_HEADERS.length).getDisplayValues()
    .find(x=>String(x[0]||'').trim().toUpperCase()===suc.toUpperCase());
  const folderId=row&&String(row[1]||'').trim();
  if(!folderId)throw new ApiError('CONFIG','Falta configurar la carpeta de Drive para la sucursal '+suc+'. Contacta al administrador.');
  let carpetaSuc;
  try{carpetaSuc=DriveApp.getFolderById(folderId);}
  catch(e){throw new ApiError('DRIVE','No se puede acceder a la carpeta configurada para '+suc+'. Contacta al administrador.');}
  const foundFecha=carpetaSuc.getFoldersByName(fecha),carpetaFecha=foundFecha.hasNext()?foundFecha.next():carpetaSuc.createFolder(fecha);
  return carpetaFecha;
}
function guardarEvidenciaLimpieza_(r,lic){
  const id=String(r.empleadoId||'').trim().toUpperCase();
  const emp=empMap_()[id];
  if(!emp||!emp.a) throw new ApiError('NO_EMP','El empleado no existe o está dado de baja.');
  const areas=Array.isArray(r.areas)?r.areas.map(x=>String(x||'').trim()).filter(Boolean):[];
  if(!areas.length) throw new ApiError('BAD','Selecciona al menos un área de limpieza.');
  const otra=String(r.otraArea||'').trim();
  if(areas.indexOf('Otra area')>=0&&!otra) throw new ApiError('BAD','Escribe el nombre del área personalizada.');
  const fotos=Array.isArray(r.fotos)?r.fotos:[];
  if(fotos.length<3) throw new ApiError('BAD','Se requieren mínimo 3 fotografías.');
  if(fotos.length>10) throw new ApiError('BAD','Máximo 10 fotografías.');
  const ahora=new Date(),fecha=fk_(ahora),hora=Utilities.formatDate(ahora,tz_(),'HH:mm:ss');
  const sucursal=String(emp.s||r.sucursal||'').trim();
  const opId=String(r.opId||Utilities.getUuid()).trim(),lock=LockService.getScriptLock();
  lock.waitLock(20000);
  try{
    const sh=hojaLimpieza_(),last=sh.getLastRow();
    if(last>=2&&sh.getRange(2,1,last-1,1).getDisplayValues().some(x=>String(x[0])===opId))
      return {id:opId,duplicado:true};
    const carpeta=carpetaFotosLimpieza_(sucursal,fecha),urls=[];
    fotos.forEach((foto,i)=>{
      const data=String(foto.data||'').replace(/^data:image\/[^;]+;base64,/,'');
      if(!data) throw new ApiError('BAD','Una fotografía no contiene datos válidos.');
      const blob=Utilities.newBlob(Utilities.base64Decode(data),'image/jpeg',(id+'_'+fecha+'_'+hora.replace(/:/g,'')+'_'+(i+1)+'.jpg').replace(/\s/g,'_'));
      const file=carpeta.createFile(blob);file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
      urls.push(file.getUrl());
    });
    while(urls.length<10)urls.push('');
    sh.appendRow([opId,fecha,hora,id,String(emp.n||''),sucursal,areas.join(' | '),otra,String(r.comentarios||'').slice(0,2000)].concat(urls).concat([fotos.length,ahora]));
    audit_(String(lic.lic||'empleado'),'ENVIAR_EVIDENCIA_LIMPIEZA',id,opId,JSON.stringify({sucursal,areas,otra,cantidadFotos:fotos.length}));
    return {id:opId,fecha,hora,cantidadFotos:fotos.length,urls};
  }finally{lock.releaseLock();}
}
function limpiezaList_(r,p){
  if(p.rol!=='admin'&&p.rol!=='gerente') throw new ApiError('AUTH_ADMIN','Sin permiso para consultar evidencias.');
  const sh=hojaLimpieza_(),last=sh.getLastRow();
  if(last<2)return {evidencias:[]};
  const rows=sh.getRange(2,1,last-1,LIMPIEZA_HEADERS.length).getValues(),out=[];
  const desde=String(r.desde||''),hasta=String(r.hasta||''),sucursal=String(r.sucursal||'TODAS').trim().toUpperCase();
  const empleado=String(r.empleadoId||'').trim().toUpperCase();
  rows.forEach(v=>{
    const suc=String(v[5]||'').trim();
    if(p.rol==='gerente'&&suc.toUpperCase()!==String(p.suc||'').toUpperCase())return;
    if(sucursal!=='TODAS'&&suc.toUpperCase()!==sucursal)return;
    if(empleado&&String(v[3]).trim().toUpperCase()!==empleado)return;
    let fecha='';
    if(v[1] instanceof Date) fecha=fk_(v[1]);
    else {
      fecha=String(v[1]||'').trim();
      const matchFecha=fecha.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})/);
      if(matchFecha)fecha=matchFecha[1]+'-'+('0'+matchFecha[2]).slice(-2)+'-'+('0'+matchFecha[3]).slice(-2);
    }
    if(desde&&fecha<desde)return;if(hasta&&fecha>hasta)return;
    out.push({id:String(v[0]),fecha,hora:horaLimpieza_(v[2]),empleadoId:String(v[3]),empleado:String(v[4]),sucursal:suc,
      areas:String(v[6]),otraArea:String(v[7]),comentarios:String(v[8]),
      fotos:[v[9],v[10],v[11],v[12],v[13],v[14],v[15],v[16],v[17],v[18]].map(x=>String(x||'')).filter(Boolean),
      cantidadFotos:+v[19]||0,recibido:hh_(v[20])});
  });
  return {evidencias:out.reverse()};
}
function limpiezaPdf_(r,p){
  const c=CacheService.getScriptCache(),kl='PDF-LIMP:'+p.u;
  if(c.get(kl)) throw new ApiError('WAIT','Espera unos segundos antes de generar otro reporte.');
  c.put(kl,'1',20);
  const iso=/^\d{4}-\d{2}-\d{2}$/;
  if(!iso.test(String(r.desde||''))||!iso.test(String(r.hasta||''))) throw new ApiError('BAD','Fechas inválidas');
  if(r.desde>r.hasta) throw new ApiError('BAD','La fecha inicial no puede ser posterior a la final.');
  const sucursal=p.rol==='gerente'?p.suc:(String(r.sucursal||'TODAS').trim()||'TODAS');
  const res=limpiezaList_(Object.assign({},r,{sucursal}),p),evidencias=res.evidencias||[];
  if(!evidencias.length) throw new ApiError('EMPTY','No hay evidencias en el rango seleccionado.');
  const tmp=SpreadsheetApp.create('tmp-limpieza-'+Date.now());
  try{
    const sh=tmp.getSheets()[0];sh.setName('Evidencias');
    sh.getRange('A1').setValue('Reporte de evidencia de limpieza').setFontSize(16).setFontWeight('bold');
    sh.getRange('A2').setValue('Periodo: '+r.desde+' a '+r.hasta+' | Sucursal: '+sucursal).setFontWeight('bold');
    const headers=['Fecha','Hora','Empleado','ID','Sucursal','Áreas','Otra área','Comentarios','Fotos'];
    sh.getRange(4,1,1,headers.length).setValues([headers]).setBackground('#374151').setFontColor('#ffffff').setFontWeight('bold');
    sh.getRange('A:A').setNumberFormat('@');
    sh.getRange('B:B').setNumberFormat('@');
    sh.getRange('C:C').setNumberFormat('@');
    evidencias.forEach((x,i)=>{
      const links=x.fotos.map((url,n)=>'Foto '+(n+1)+' - '+url).join('\n');
      const row=[x.fecha,x.hora,x.empleado,x.empleadoId,x.sucursal,x.areas,x.otraArea,x.comentarios,links];
      sh.getRange(5+i,1,1,row.length).setValues([row]);
      sh.getRange(5+i,9).setWrap(true);
    });
    sh.setFrozenRows(4);sh.setColumnWidth(1,90);sh.setColumnWidth(2,70);sh.setColumnWidths(3,3,130);
    sh.setColumnWidth(6,220);sh.setColumnWidth(8,220);sh.setColumnWidth(9,300);
    SpreadsheetApp.flush();
    const url='https://docs.google.com/spreadsheets/d/'+tmp.getId()+'/export?format=pdf&size=letter&portrait=true&fitw=true&gridlines=false&sheetnames=false&printtitle=false&pagenumbers=true&top_margin=0.3&bottom_margin=0.3&left_margin=0.3&right_margin=0.3';
    const resp=UrlFetchApp.fetch(url,{headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()},muteHttpExceptions:true});
    if(resp.getResponseCode()!==200) throw new ApiError('PDF','No se pudo generar el PDF.');
    return {pdf:Utilities.base64Encode(resp.getBlob().getBytes()),nombre:'Limpieza_'+sucursal.replace(/\W+/g,'')+'_'+r.desde+'_a_'+r.hasta+'.pdf'};
  }finally{try{DriveApp.getFileById(tmp.getId()).setTrashed(true);}catch(e){}}
}
function nuevaRevision_(x){
  const id=Utilities.getUuid(),sh=hojaRevisiones_();
  sh.appendRow([id,x.tipo,new Date(),x.id||'',x.sucursal||'',x.fecha||'',x.hora||'',x.marca||'','PENDIENTE',x.motivo||'',x.opId||'',JSON.stringify(x.datos||{}),x.solicitadoPor||'sistema','','','']);
  return id;
}
function revisionExiste_(tipo,opId){
  const sh=hojaRevisiones_(),last=sh.getLastRow();
  return last>=2&&sh.getRange(2,2,last-1,10).getValues().some(x=>String(x[0])===tipo&&String(x[9])===opId);
}
function filaRevision_(id){
  const sh=hojaRevisiones_(),last=sh.getLastRow();if(last<2)return null;
  const vals=sh.getRange(2,1,last-1,REV_HEADERS.length).getValues();
  for(let i=0;i<vals.length;i++) if(String(vals[i][0])===id)return {sh,row:i+2,v:vals[i]};
  return null;
}
function sucPermitida_(p,id){
  const emp=empMap_()[id];
  if(!emp) throw new ApiError('NO_EMP','El empleado no existe.');
  if(p.rol==='gerente'&&String(emp.s).toUpperCase()!==String(p.suc).toUpperCase()) throw new ApiError('AUTH_ADMIN','Sin permiso para esta sucursal.');
  return emp;
}
function revisionesList_(p){
  const sh=hojaRevisiones_(),last=sh.getLastRow();if(last<2)return {revisiones:[]};
  const rows=sh.getRange(2,1,last-1,REV_HEADERS.length).getValues(),out=[];
  rows.forEach(v=>{
    if(String(v[8])!=='PENDIENTE')return;
    if(p.rol==='gerente'&&String(v[4]).toUpperCase()!==String(p.suc).toUpperCase())return;
    let datos={};try{datos=JSON.parse(String(v[11]||'{}'));}catch(e){}
    const fecha=v[5] instanceof Date?Utilities.formatDate(v[5],tz_(),'yyyy-MM-dd'):String(v[5]||'');
    const hora=v[6] instanceof Date?Utilities.formatDate(v[6],tz_(),'HH:mm:ss'):String(v[6]||'');
    out.push({id:String(v[0]),tipo:String(v[1]),creado:hh_(v[2]),empleado:String(v[3]),sucursal:String(v[4]),fecha,hora,marca:String(v[7]),motivo:String(v[9]),opId:String(v[10]),solicitadoPor:String(v[12]||''),datos});
  });
  return {revisiones:out.slice(-200).reverse()};
}
function auditoriaSeguimiento_(p){
  if(p.rol!=='admin'&&p.rol!=='gerente')throw new ApiError('AUTH_ADMIN','Sin permiso para consultar el seguimiento.');
  const sh=hojaRevisiones_(),last=sh.getLastRow();
  if(last<2)return {revisiones:[],total:0,limite:500};
  const rows=sh.getRange(2,1,last-1,REV_HEADERS.length).getValues(),out=[],hoy=fk_(new Date());
  rows.forEach(v=>{
    const sucursal=String(v[4]||'').trim();
    if(p.rol==='gerente'&&sucursal.toUpperCase()!==String(p.suc||'').trim().toUpperCase())return;
    const estado=String(v[8]||'PENDIENTE');
    if(['APROBADA','RECHAZADA','REVISADA'].indexOf(estado)>=0&&fk_(v[14])!==hoy)return;
    out.push({
      id:String(v[0]||''),tipo:String(v[1]||''),creado:v[2] instanceof Date?Utilities.formatDate(v[2],tz_(),'dd/MM/yyyy HH:mm'):String(v[2]||''),
      empleado:String(v[3]||''),sucursal,fecha:v[5] instanceof Date?fk_(v[5]):String(v[5]||''),
      hora:v[6] instanceof Date?Utilities.formatDate(v[6],tz_(),'HH:mm:ss'):String(v[6]||''),
      marca:String(v[7]||''),estado,motivo:String(v[9]||''),
      solicitadoPor:String(v[12]||''),revisadoPor:String(v[13]||''),
      revisado:v[14] instanceof Date?Utilities.formatDate(v[14],tz_(),'dd/MM/yyyy HH:mm'):String(v[14]||''),
      notaRevision:String(v[15]||'')
    });
  });
  return {revisiones:out.slice(-500).reverse(),total:out.length,limite:500};
}
function estadoSistema_(p){
  const sh=ss_().getSheetByName('Revisiones'),last=sh?sh.getLastRow():0;let pendientes=0;
  if(last>=2)sh.getRange(2,1,last-1,REV_HEADERS.length).getValues().forEach(x=>{
    if(String(x[8])==='PENDIENTE'&&(p.rol!=='gerente'||String(x[4]).toUpperCase()===String(p.suc).toUpperCase()))pendientes++;
  });
  const reg=ss_().getSheetByName('Registros'),lastReg=reg.getLastRow(),ultima=lastReg>=2?reg.getRange(lastReg,18).getValue():'';
  return {pendientes,ultimaMarca:ultima instanceof Date?Utilities.formatDate(ultima,tz_(),'dd/MM/yyyy HH:mm'):'Sin marcas',
    ultimoRespaldo:PropertiesService.getScriptProperties().getProperty('BACKUP_AT')||'Pendiente de configurar',
    estadoRespaldo:PropertiesService.getScriptProperties().getProperty('BACKUP_STATUS')||'Sin ejecutar',
    ultimoArchivo:PropertiesService.getScriptProperties().getProperty('ARCH_ULTIMO')||'Sin archivar aún'};
}
function marcasAjusteFecha_(r){
  const id=String(r.id||'').trim().toUpperCase(),fecha=String(r.fecha||'');
  if(!/^[A-Z0-9]{3,12}$/.test(id)||!fechaISOValida_(fecha))throw new ApiError('BAD','Selecciona una fecha válida.');
  const emp=empMap_()[id];
  if(!emp||!emp.a)throw new ApiError('NO_EMP','El empleado no existe o está dado de baja.');
  if(fecha>fk_(new Date()))throw new ApiError('BAD','La fecha no puede ser futura.');
  const marcas=leerRegistros_(fecha,fecha).filter(x=>
    String(x[0]).trim().toUpperCase()===id&&fk_(x[6])===fecha&&String(x[12]||'')
  ).map(x=>({
    opId:String(x[12]),marca:String(x[3]||''),
    hora:x[1] instanceof Date?Utilities.formatDate(x[1],tz_(),'HH:mm'):String(x[7]||'').slice(0,5)
  })).sort((a,b)=>a.hora.localeCompare(b.hora));
  return {marcas};
}
function solicitarAjusteAsistencia_(r){
  const id=String(r.id||'').trim().toUpperCase(),accion=String(r.accion||''),
    fecha=String(r.fecha||''),hora=String(r.hora||''),marca=String(r.marca||''),
    motivo=String(r.motivo||'').trim(),requestId=String(r.requestId||'').trim();
  if(!/^[A-Z0-9]{3,12}$/.test(id)||!fechaISOValida_(fecha)||!motivo||motivo.length>1000)
    throw new ApiError('BAD','Captura una fecha válida y explica el ajuste en hasta 1000 caracteres.');
  if(accion!=='AGREGAR'&&accion!=='REEMPLAZAR')throw new ApiError('BAD','Tipo de ajuste inválido.');
  if(!/^([01]\d|2[0-3]):[0-5]\d$/.test(hora)||CFG.HORARIOS.concat(CFG.MARCAS_EXTRA).indexOf(marca)<0)
    throw new ApiError('BAD','Captura una hora y tipo de marca válidos.');
  if(!/^[A-Za-z0-9-]{8,64}$/.test(requestId))throw new ApiError('BAD','No se pudo identificar la solicitud. Intenta de nuevo.');
  if(fecha>fk_(new Date())||Utilities.parseDate(fecha+' '+hora,tz_(),'yyyy-MM-dd HH:mm')>new Date())
    throw new ApiError('BAD','El ajuste no puede ser de una fecha u hora futura.');
  const emp=empMap_()[id];
  if(!emp||!emp.a)throw new ApiError('NO_EMP','El empleado no existe o está dado de baja.');
  if(revisionExiste_('AJUSTE_ASISTENCIA',requestId))return {id:requestId,repetida:true};

  const datos={accion,id,fecha,hora,marca,requestId,solicitadoPor:emp.n};
  if(accion==='REEMPLAZAR'){
    const opId=String(r.opIdOriginal||'').trim(),fechaOriginal=String(r.fechaOriginal||'');
    if(!opId||!fechaISOValida_(fechaOriginal))throw new ApiError('BAD','Selecciona la marca original que quieres reemplazar.');
    if(fechaOriginal>fk_(new Date()))throw new ApiError('BAD','La fecha original no puede ser futura.');
    if(opsAnuladas_()[opId])throw new ApiError('BAD','Esa marca ya fue reemplazada y no se puede volver a solicitar.');
    const original=buscarRegistroOp_(opId,fechaOriginal);
    if(!original||String(original.data[0]).trim().toUpperCase()!==id||
      fk_(original.data[6])!==fechaOriginal||!CFG.HORARIOS.concat(CFG.MARCAS_EXTRA).includes(String(original.data[3])))
      throw new ApiError('BAD','No se encontró esa marca original para el empleado y la fecha elegidos.');
    if(ajustePendienteParaMarca_(opId))throw new ApiError('BAD','Ya hay un ajuste pendiente para esa marca.');
    datos.opId=opId;datos.fechaOriginal=fechaOriginal;datos.marcaOriginal=String(original.data[3]);
  }
  const rev=nuevaRevision_({tipo:'AJUSTE_ASISTENCIA',id,sucursal:emp.s,fecha,hora,marca,
    motivo,opId:requestId,datos,solicitadoPor:id});
  audit_(emp.n,'SOLICITAR_AJUSTE_ASISTENCIA',id,requestId,JSON.stringify({revision:rev,accion}));
  return {id:rev};
}
function ajustePendienteParaMarca_(opId){
  const sh=ss_().getSheetByName('Revisiones'),last=sh?sh.getLastRow():0;
  if(last<2)return false;
  return sh.getRange(2,1,last-1,REV_HEADERS.length).getValues().some(x=>{
    if((String(x[1])!=='AJUSTE_ASISTENCIA'&&String(x[1])!=='CORRECCION')||String(x[8])!=='PENDIENTE')return false;
    try{return String(JSON.parse(String(x[11]||'{}')).opId||'')===opId;}catch(e){return false;}
  });
}
function buscarRegistroOp_(opId,fecha){
  if(!opId)return null;
  const mes=String(fecha||'').slice(0,7),year=+String(fecha||'').slice(0,4);
  const find=sh=>{
    if(!sh||sh.getLastRow()<2)return null;
    const n=sh.getLastRow()-1,ids=sh.getRange(2,13,n,1).getValues(),i=ids.findIndex(x=>String(x[0])===opId);
    return i<0?null:{sheet:sh,row:i+2,data:sh.getRange(i+2,1,1,20).getValues()[0]};
  };
  const current=find(ss_().getSheetByName('Registros'));if(current)return current;
  if(!/^\d{4}-\d{2}$/.test(mes))return null;
  const arch=archivoAnio_(year,false);return arch?find(arch.getSheetByName(mes)):null;
}
function opsAnuladas_(){
  const sh=ss_().getSheetByName('Revisiones'),last=sh?sh.getLastRow():0,out={};
  if(last<2)return out;
  sh.getRange(2,1,last-1,REV_HEADERS.length).getValues().forEach(x=>{
    if((String(x[1])!=='CORRECCION'&&String(x[1])!=='AJUSTE_ASISTENCIA')||String(x[8])!=='APROBADA')return;
    try{const d=JSON.parse(String(x[11]||'{}'));if((d.accion==='ANULAR'||d.accion==='REEMPLAZAR')&&d.opId)out[String(d.opId)]=true;}catch(e){}
  });
  return out;
}
function extraAprobadaPorEmpleado_(k0,k1){
  const sh=ss_().getSheetByName('Revisiones'),last=sh?sh.getLastRow():0,out={};
  if(last<2)return out;
  const anuladas=opsAnuladas_();
  sh.getRange(2,1,last-1,REV_HEADERS.length).getValues().forEach(x=>{
    const tipo=String(x[1]);
    if((tipo!=='EXTRA'&&tipo!=='EXTRA_REGISTRADA')||String(x[8])!=='APROBADA'||anuladas[String(x[10])])return;
    const fecha=x[5] instanceof Date?Utilities.formatDate(x[5],tz_(),'yyyy-MM-dd'):String(x[5]||'');if(fecha<k0||fecha>k1)return;
    try{
      const d=JSON.parse(String(x[11]||'{}')),id=String(x[3]||'').toUpperCase();
      if(anuladas[String(d.entradaOp||'')]||anuladas[String(d.salidaOp||'')])return;
      const minutos=tipo==='EXTRA_REGISTRADA'?Number(d.segundos||0)/60:Number(d.minutosAprobados)||0;
      out[id]=(out[id]||0)+minutos;
    }catch(e){}
  });
  return out;
}
function extraRegistradaPorJornada_(k0,k1){
  const sh=ss_().getSheetByName('Revisiones'),last=sh?sh.getLastRow():0,out={};
  if(last<2)return out;
  const anuladas=opsAnuladas_();
  sh.getRange(2,1,last-1,REV_HEADERS.length).getValues().forEach(x=>{
    if(String(x[1])!=='EXTRA_REGISTRADA')return;
    const fecha=x[5] instanceof Date?Utilities.formatDate(x[5],tz_(),'yyyy-MM-dd'):String(x[5]||'');
    if(fecha<k0||fecha>k1)return;
    const id=String(x[3]||'').trim().toUpperCase();
    try{
      const d=JSON.parse(String(x[11]||'{}'));
      if(anuladas[String(d.entradaOp||'')]||anuladas[String(d.salidaOp||'')])return;
      if(!out[id])out[id]={};
      out[id][fecha]=(out[id][fecha]||0)+(Number(d.segundos)||0);
    }catch(e){}
  });
  return out;
}
function justificacionesPorJornada_(k0,k1){
  const sh=ss_().getSheetByName('Revisiones'),last=sh?sh.getLastRow():0,out={};
  if(last<2)return out;
  sh.getRange(2,1,last-1,REV_HEADERS.length).getValues().forEach(x=>{
    if(String(x[1])!=='JUSTIFICACION')return;
    const fecha=x[5] instanceof Date?Utilities.formatDate(x[5],tz_(),'yyyy-MM-dd'):String(x[5]||'');
    if(fecha<k0||fecha>k1)return;
    const id=String(x[3]||'').trim().toUpperCase(),estado=String(x[8]||'PENDIENTE');
    if(!out[id])out[id]={};
    if(!out[id][fecha])out[id][fecha]=[];
    out[id][fecha].push('JUSTIFICACIÓN '+estado+': '+String(x[9]||''));
  });
  return out;
}
function insertarMarcaAprobada_(d,usuario,origen,nota){
  const id=String(d.id||'').trim().toUpperCase(),mark=String(d.horario||'');
  if(!empMap_()[id]||CFG.HORARIOS.concat(CFG.MARCAS_EXTRA).indexOf(mark)<0)throw new ApiError('BAD','No se puede aprobar una marca sin empleado y tipo válidos.');
  const t=d.fecha&&d.hora?Utilities.parseDate(d.fecha+' '+d.hora,tz_(),'yyyy-MM-dd HH:mm'):new Date(d.ts);
  if(isNaN(t.getTime()))throw new ApiError('BAD','La fecha/hora de la marca no es válida.');
  const emp=empMap_()[id],fecha=fk_(t),hora=Utilities.formatDate(t,tz_(),'HH:mm:ss');
  const op=String(d.opId||('REV-'+Utilities.getUuid()));
  if(buscarRegistroOp_(op,fecha))return;
  const tieneGps=d.lat!=null&&isFinite(+d.lat)&&d.lng!=null&&isFinite(+d.lng),lat=+d.lat,lng=+d.lng,acc=Math.round(+d.acc||0);
  let sg='',dist='',est='SIN_GPS';
  if(tieneGps){
    let b=null,bd=Infinity;sucursales_().forEach(s=>{const x=hav_(lat,lng,s.lat,s.lng);if(x<bd){bd=x;b=s;}});
    if(b){dist=Math.round(bd);if(bd<=b.radio){sg=b.nombre;est=acc>CFG.ACC_MAX?'GPS_IMPRECISO':'OK';}else est='FUERA_DE_RANGO';}
  }
  const sh=ss_().getSheetByName('Registros'),last=sh.getLastRow();
  if(sh.getMaxColumns()<20)sh.insertColumnsAfter(sh.getMaxColumns(),20-sh.getMaxColumns());
  const f=[id,t,sg||emp.s,mark,tieneGps?lat.toFixed(6)+', '+lng.toFixed(6):'Sin GPS',emp.n,Utilities.parseDate(fecha,tz_(),'yyyy-MM-dd'),hora,sg,dist,acc||'',est,op,'',origen,+d.confianza||0,emp.s,new Date(),Utilities.parseDate(fecha,tz_(),'yyyy-MM-dd'),nota||''];
  sh.getRange(last+1,1,1,20).setNumberFormats([['@','dd/MM/yyyy HH:mm:ss','@','@','@','@','dd/MM/yyyy','@','@','0','0','@','@','@','@','0.000','@','dd/MM/yyyy HH:mm:ss','dd/MM/yyyy','@']]).setValues([f]);
  audit_(usuario,origen.toUpperCase(),id,op,nota||'');
  if(CFG.MARCAS_EXTRA.indexOf(mark)>=0)crearRevisionExtraDesdeRegistros_(id,fecha);
}
function crearRevisionExtraDesdeRegistros_(id,fecha){
  const base=Utilities.parseDate(fecha,tz_(),'yyyy-MM-dd'),desde=fk_(new Date(base.getTime()-864e5));
  const hasta=fk_(new Date(base.getTime()+864e5)),eventos=leerRegistros_(desde,hasta)
    .filter(x=>String(x[0]).trim().toUpperCase()===id)
    .map(x=>({h:String(x[3]),t:ts_(x),op:String(x[12])}))
    .filter(x=>x.t&&x.t>=base.getTime()-864e5&&x.t<=base.getTime()+2*864e5)
    .sort((a,b)=>a.t-b.t);
  eventos.filter(x=>x.h==='Salida Tiempo Extra').forEach(salida=>{
    if(revisionExiste_('EXTRA_REGISTRADA',salida.op))return;
    const anteriores=eventos.filter(x=>x.t<salida.t);
    const entradaExtra=anteriores.slice().reverse().find(x=>x.h==='Entrada Tiempo Extra');
    if(!entradaExtra||anteriores.some(x=>x.h==='Salida Tiempo Extra'&&x.t>entradaExtra.t))return;
    const salidaNormal=anteriores.slice().reverse().find(x=>x.h==='Hora Salida');
    if(!salidaNormal||entradaExtra.t<salidaNormal.t)return;
    const entrada=anteriores.slice().reverse().find(x=>x.h==='Hora Entrada'&&x.t<salidaNormal.t);
    if(!entrada)return;
    const segundos=Math.max(0,Math.floor((salida.t-entradaExtra.t)/1000));
    const duracion=('0'+Math.floor(segundos/3600)).slice(-2)+':'+('0'+Math.floor(segundos%3600/60)).slice(-2);
    nuevaRevision_({tipo:'EXTRA_REGISTRADA',id,sucursal:empMap_()[id].s,fecha:fk_(new Date(entrada.t)),
      hora:Utilities.formatDate(new Date(salida.t),tz_(),'HH:mm:ss'),marca:'Salida Tiempo Extra',opId:salida.op,
      motivo:'Tiempo extra registrado: '+duracion+'. Pendiente de autorización de RH/Admin.',
      datos:{segundos,entradaTs:entradaExtra.t,salidaTs:salida.t,entradaOp:entradaExtra.op,salidaOp:salida.op}});
  });
}
function aplicarCorreccion_(rev,p,datos){
  const accion=datos.accion,id=String(datos.id||rev.v[3]||'').toUpperCase();
  if(accion==='ANULAR'||accion==='REEMPLAZAR'){
    if(opsAnuladas_()[String(datos.opId)])throw new ApiError('BAD','La marca original ya fue anulada o reemplazada.');
    const original=buscarRegistroOp_(datos.opId,datos.fechaOriginal||datos.fecha);
    if(!original||String(original.data[0]).trim().toUpperCase()!==id)throw new ApiError('BAD','No se encontró la marca original para corregir.');
    datos.marcaOriginal=String(original.data[3]);datos.fechaOriginal=fk_(original.data[6]);
  }
  if(accion==='AGREGAR'||accion==='REEMPLAZAR'){
    const nuevoAjuste=String(rev.v[1])==='AJUSTE_ASISTENCIA';
    const opId=(nuevoAjuste?'AJUSTE-':'CORR-')+rev.v[0];
    insertarMarcaAprobada_({id,horario:datos.marca,fecha:datos.fecha,hora:datos.hora,opId},p.u,
      nuevoAjuste?'ajuste_aprobado':'correccion_aprobada',(nuevoAjuste?'Ajuste':'Corrección')+' aprobado: '+rev.v[0]);
  }
}
function revisionesDecidir_(r,p){
  if(p.rol!=='admin'&&p.rol!=='gerente')throw new ApiError('AUTH_ADMIN','Sin permiso para revisar.');
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
  const rev=filaRevision_(String(r.id||''));if(!rev||String(rev.v[8])!=='PENDIENTE')throw new ApiError('BAD','La revisión ya no está pendiente.');
  if(p.rol==='gerente'&&String(rev.v[4]).toUpperCase()!==String(p.suc).toUpperCase())throw new ApiError('AUTH_ADMIN','Sin permiso para esta sucursal.');
  const tipo=String(rev.v[1]),decision=String(r.decision||'');
  const solicitante=String(rev.v[12]||'').trim().toLowerCase();
  if((tipo==='CORRECCION'||tipo==='AJUSTE_ASISTENCIA')&&solicitante===String(p.u||'').trim().toLowerCase())
    throw new ApiError('AUTH_ADMIN','La solicitud debe revisarla otra persona autorizada.');
  if(tipo==='CORRECCION'||tipo==='AJUSTE_ASISTENCIA'){
    const eid=String(p.eid||'').trim().toUpperCase();
    if(!eid)throw new ApiError('AUTH_ADMIN','Vincula tu cuenta administrativa con tu ID en admin!I antes de resolver ajustes.');
    if(eid===String(rev.v[3]||'').trim().toUpperCase())
      throw new ApiError('AUTH_ADMIN','No puedes resolver un ajuste correspondiente a tu propio ID de empleado.');
    revalidarAprobador_(r,p);
  }
  if(tipo==='SECUENCIA'||tipo==='INCIDENCIA'){
    if(decision!=='REVISADO'&&decision!=='RECHAZAR')throw new ApiError('BAD','Decisión inválida.');
  }else if(decision!=='APROBAR'&&decision!=='RECHAZAR')throw new ApiError('BAD','Decisión inválida.');
  let datos={};try{datos=JSON.parse(String(rev.v[11]||'{}'));}catch(e){throw new ApiError('BAD','Datos de revisión inválidos.');}
  if(decision==='APROBAR'){
    if(tipo==='OFFLINE')insertarMarcaAprobada_(datos,p.u,'offline_revisado','Aprobada revisión '+rev.v[0]);
    if(tipo==='CORRECCION'||tipo==='AJUSTE_ASISTENCIA')aplicarCorreccion_(rev,p,datos);
    if(tipo==='EXTRA'){
      const max=Number(datos.minutosCandidatos)||0,mins=Number(r.minutosAprobados==null?max:r.minutosAprobados);
      if(!Number.isInteger(mins)||mins<1||mins>max)throw new ApiError('BAD','Los minutos autorizados deben estar entre 1 y '+max+'.');
      datos.minutosAprobados=mins;datos.autorizadaPor=p.u;
    }
    if(tipo==='EXTRA_REGISTRADA')datos.autorizadaPor=p.u;
  }
  const estado=tipo==='SECUENCIA'||tipo==='INCIDENCIA'?'REVISADA':decision==='APROBAR'?'APROBADA':'RECHAZADA';
  rev.sh.getRange(rev.row,9,1,8).setValues([[estado,rev.v[9],rev.v[10],JSON.stringify(datos),rev.v[12],p.u,new Date(),String(r.nota||'').slice(0,500)]]);
  audit_(p.u,'REVISION_'+estado,String(rev.v[3]),String(rev.v[10]),tipo+' '+rev.v[0]+' '+String(r.nota||''));
  return {id:String(rev.v[0]),estado};
  }finally{lock.releaseLock();}
}
function sucursales_(){
  const c=CacheService.getScriptCache(), h=c.get('SUC'); if(h) return JSON.parse(h);
  const d=ss_().getSheetByName('Sucursales').getDataRange().getValues(), o=[];
  for(let i=1;i<d.length;i++){
    const n=String(d[i][0]||'').trim(); if(!n) continue;
    const m=String(d[i][1]||'').match(/-?\d+(?:\.\d+)?/g);
    if(m&&m.length>=2) o.push({nombre:n,lat:+m[0],lng:+m[1],radio:+d[i][4]||CFG.RADIO_M});
  }
  try{c.put('SUC',JSON.stringify(o),600);}catch(e){}
  return o;
}
function empleadosConRostro_(){
  const sh=ss_().getSheetByName('BD'), n=sh.getLastRow()-1; if(n<1) return [];
  const b=sh.getRange(2,1,n,7).getValues(), dd=sh.getRange(2,9,n,1).getValues(), o=[]; // no lee la col. H (fotos)
  b.forEach((x,i)=>{const id=String(x[0]).trim().toUpperCase(), d=String(dd[i][0]||'');
    if(id&&d&&String(x[5]).trim().toLowerCase()==='alta') o.push({id,nombre:String(x[4]).trim(),sucursal:String(x[1]).trim(),d});});
  return o;
}
function empMap_(){
  const c=CacheService.getScriptCache(), h=c.get('EMP'); if(h) return JSON.parse(h);
  const sh=ss_().getSheetByName('BD'), n=sh.getLastRow()-1, m={};
  if(n>0) sh.getRange(2,1,n,7).getValues().forEach(x=>{const id=String(x[0]).trim().toUpperCase(); if(id) m[id]={n:String(x[4]).trim(),s:String(x[1]).trim(),a:String(x[5]).trim().toLowerCase()==='alta',p:String(x[6]||'').trim()};});
  try{c.put('EMP',JSON.stringify(m),600);}catch(e){}
  return m;
}
function hav_(a,b,c,d){const R=6371000,r=Math.PI/180,x=(c-a)*r,y=(d-b)*r,h=Math.sin(x/2)**2+Math.cos(a*r)*Math.cos(c*r)*Math.sin(y/2)**2;return 2*R*Math.asin(Math.sqrt(h));}
function ts_(x){ // marca de tiempo de una fila de Registros
  if(x[1] instanceof Date) return x[1].getTime();
  try{return Utilities.parseDate(fk_(x[6])+' '+hh_(x[7]),tz_(),'yyyy-MM-dd HH:mm:ss').getTime();}catch(e){return 0;}
}
function fk_(v){
  if(v instanceof Date) return Utilities.formatDate(v,tz_(),'yyyy-MM-dd');
  const s=String(v||'').trim(), m=s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  return m?m[3]+'-'+('0'+m[2]).slice(-2)+'-'+('0'+m[1]).slice(-2):s.slice(0,10);
}
function fechaISOValida_(s){
  const m=String(s||'').match(/^(\d{4})-(\d{2})-(\d{2})$/);if(!m)return false;
  const d=new Date(Date.UTC(+m[1],+m[2]-1,+m[3]));
  return d.getUTCFullYear()===+m[1]&&d.getUTCMonth()+1===+m[2]&&d.getUTCDate()===+m[3];
}
function solicitarJustificacion_(r,lic){
  const id=String(r.id||'').trim().toUpperCase(),fecha=String(r.fecha||''),motivo=String(r.motivo||'').trim();
  const marca=String(r.marca||''),opId=String(r.opId||'');
  if(!/^[A-Z0-9]{3,12}$/.test(id)||!fechaISOValida_(fecha)||!motivo||motivo.length>1000||opId.length<8)
    throw new ApiError('BAD','Captura una fecha válida y una justificación de hasta 1000 caracteres.');
  if(marca&&CFG.HORARIOS.concat(CFG.MARCAS_EXTRA).indexOf(marca)<0)
    throw new ApiError('BAD','El tipo de marca no es válido.');
  const hoy=fk_(new Date());
  if(fecha>hoy)throw new ApiError('BAD','La justificación no puede ser de una fecha futura.');
  const emp=empMap_()[id];
  if(!emp||!emp.a)throw new ApiError('NO_EMP','El empleado no existe o está dado de baja.');
  if(revisionExiste_('JUSTIFICACION',opId))return {id:opId,repetida:true};
  const revision=nuevaRevision_({tipo:'JUSTIFICACION',id,sucursal:emp.s,fecha,marca,
    motivo,opId,datos:{id,fecha,marca,motivo,solicitadoPor:emp.n,licencia:lic.lic},solicitadoPor:emp.n});
  audit_(emp.n,'SOLICITAR_JUSTIFICACION',id,opId,'Revision '+revision);
  return {id:revision};
}

// ---------- Registrar (idempotente, con candado, sucursal calculada en servidor) ----------
function datosMarca_(r){
  return {id:String(r.id||'').trim().toUpperCase(),opId:String(r.opId||''),horario:String(r.horario||''),
    ts:String(r.ts||''),lat:r.lat==null?null:+r.lat,lng:r.lng==null?null:+r.lng,acc:+r.acc||0,
    confianza:+r.confianza||0,origen:String(r.origen||'')};
}
function operacionExiste_(op){
  if(!op)return false;
  const sh=ss_().getSheetByName('Registros'),last=sh.getLastRow(),st=Math.max(2,last-CFG.RECIENTES+1);
  if(last>=2&&sh.getRange(st,13,last-st+1,1).getValues().some(x=>String(x[0])===op))return true;
  const rev=hojaRevisiones_(),lr=rev.getLastRow();
  return lr>=2&&rev.getRange(2,11,lr-1,1).getValues().some(x=>String(x[0])===op);
}
function encolarOffline_(r,emp,motivo){
  const d=datosMarca_(r),t=new Date(d.ts),valid=!isNaN(t.getTime());
  const rev=nuevaRevision_({tipo:'OFFLINE',id:d.id,sucursal:emp?emp.s:'',fecha:valid?fk_(t):'',hora:valid?Utilities.formatDate(t,tz_(),'HH:mm:ss'):'',
    marca:d.horario,motivo,opId:d.opId,datos:d});
  return {queuedForReview:true,reviewId:rev,msg:'Marca conservada para revisión de RH.'};
}
function minutosHora_(s){const m=String(s||'').match(/^([01]\d|2[0-3]):([0-5]\d)$/);return m?+m[1]*60 + +m[2]:null;}
function registrar_(r,lic){
  const id=String(r.id||'').trim().toUpperCase(), hor=String(r.horario||''), op=String(r.opId||'');
  if(!id||op.length<8||CFG.HORARIOS.concat(CFG.MARCAS_EXTRA).indexOf(hor)<0) throw new ApiError('BAD','Datos incompletos');
  const ahora=new Date(); let cuando=ahora, origen='online',offlineProblem='';
  if(r.origen==='diferido'){
    const t=new Date(r.ts);
    origen='diferido';
    if(isNaN(t.getTime())||t>ahora||ahora-t>=6048e5)offlineProblem='Hora offline inválida o fuera del límite de 7 días.';
    else cuando=t;
  }
  const tieneGps=r.lat!=null&&isFinite(+r.lat)&&isFinite(+r.lng), lat=+r.lat, lng=+r.lng, acc=Math.round(+r.acc||0);
  let sg='', dist='', est='SIN_GPS';
  if(tieneGps){
    let b=null,bd=Infinity;
    sucursales_().forEach(s=>{const d=hav_(lat,lng,s.lat,s.lng); if(d<bd){bd=d;b=s;}});
    if(b){dist=Math.round(bd); if(bd<=b.radio){sg=b.nombre; est=acc>CFG.ACC_MAX?'GPS_IMPRECISO':'OK';} else est='FUERA_DE_RANGO';}
  }
  if(CFG.BLOQUEAR_FUERA&&(est==='SIN_GPS'||est==='FUERA_DE_RANGO')){
    if(r.origen==='diferido')offlineProblem='Ubicación fuera de la regla configurada; requiere revisión.';
    else throw new ApiError('GPS','Ubicación no válida para registrar.');
  }
  const fecha=fk_(cuando), hora=Utilities.formatDate(cuando,tz_(),'HH:mm:ss');
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try{
    if(operacionExiste_(op))return {repetido:true,hora};
    const emp=empMap_()[id];
    if(!emp){
      if(origen==='diferido')return encolarOffline_(r,null,'Empleado no encontrado al sincronizar.');
      throw new ApiError('NO_EMP','El ID '+id+' no existe.');
    }
    if(!emp.a){
      if(origen==='diferido')return encolarOffline_(r,emp,'Empleado dado de baja antes de sincronizar.');
      throw new ApiError('BAJA','Empleado dado de baja.');
    }
    if(offlineProblem)return encolarOffline_(r,emp,offlineProblem);
    const sh=ss_().getSheetByName('Registros');
    if(sh.getMaxColumns()<20) sh.insertColumnsAfter(sh.getMaxColumns(),20-sh.getMaxColumns());
    const last=sh.getLastRow(), st=Math.max(2,last-CFG.RECIENTES+1);
    const rows=last>=2?sh.getRange(st,1,last-st+1,20).getValues():[];
    const anuladas=opsAnuladas_();
    const T=cuando.getTime(), mine=[]; let rep=false;
    rows.forEach(x=>{
      if(anuladas[String(x[12])])return;
      if(String(x[12])===op) rep=true;
      if(String(x[0]).trim().toUpperCase()===id){
        const t=ts_(x); if(t&&t<=T&&T-t<CFG.TURNO_H*36e5) mine.push({t,h:String(x[3]),hr:hh_(x[7]),op:String(x[12])});
      }
    });
    mine.sort((p,q)=>p.t-q.t);
    let inicioCiclo=0;mine.forEach((m,i)=>{if(m.h==='Salida Tiempo Extra')inicioCiclo=i+1;});
    const ciclo=mine.slice(inicioCiclo);
    if(rep) return {repetido:true,nombre:emp.n,hoy:ciclo.map(m=>m.h),hora};
    let entradaIdx=-1,salidaIdx=-1,entradaExtraIdx=-1,salidaExtraIdx=-1;
    ciclo.forEach((m,i)=>{
      if(m.h==='Hora Entrada')entradaIdx=i;
      if(m.h==='Hora Salida')salidaIdx=i;
      if(m.h==='Entrada Tiempo Extra')entradaExtraIdx=i;
      if(m.h==='Salida Tiempo Extra')salidaExtraIdx=i;
    });
    const marcaExtra=CFG.MARCAS_EXTRA.indexOf(hor)>=0,notas=[];
    let jornada=fecha,marcaExtraInicio=null,revisionExtra='';
    if(hor==='Hora Entrada'){
      if(entradaIdx>=0&&salidaIdx<entradaIdx)throw new ApiError('YA_REGISTRADO','Ya tienes una jornada abierta.');
    }else if(hor==='Hora Salida'){
      if(entradaIdx<0||salidaIdx>entradaIdx)throw new ApiError('BAD','Registra primero la entrada de la jornada.');
    }else if(hor==='Salida Comida'||hor==='Entrada Comida'){
      if(entradaIdx<0||salidaIdx>entradaIdx)throw new ApiError('BAD','Registra primero la entrada de la jornada.');
    }else if(hor==='Entrada Tiempo Extra'){
      if(salidaIdx<0||salidaIdx<entradaIdx)throw new ApiError('BAD','Registra primero la salida normal del día.');
      if(entradaExtraIdx>=0)throw new ApiError('YA_REGISTRADO','Ya registraste la entrada de tiempo extra.');
      if(ciclo.slice(salidaIdx+1).length)throw new ApiError('BAD','El tiempo extra debe iniciar después de la salida normal.');
    }else if(hor==='Salida Tiempo Extra'){
      if(entradaExtraIdx<0||entradaExtraIdx<salidaIdx||salidaExtraIdx>entradaExtraIdx)
        throw new ApiError('BAD','Registra primero la entrada de tiempo extra.');
      marcaExtraInicio=ciclo[entradaExtraIdx];
    }
    const entradaJornada=entradaIdx>=0?ciclo[entradaIdx]:null;
    if(hor!=='Hora Entrada'&&entradaJornada)jornada=fk_(new Date(entradaJornada.t));
    const marcasJornada=entradaJornada?ciclo.slice(entradaIdx).filter(m=>CFG.HORARIOS.indexOf(m.h)>=0):[];
    if(CFG.HORARIOS.indexOf(hor)>0&&marcasJornada.some(m=>m.h===hor))
      throw new ApiError('YA_REGISTRADO','Ya registraste "'+hor+'" en esta jornada.');
    const prev=marcasJornada.map(m=>m.h),expected=CFG.HORARIOS[prev.length];
    if(!marcaExtra&&hor!=='Hora Entrada'&&expected&&expected!==hor)notas.push('ORDEN_ESPERADO:'+expected);
    const nota=notas.join('; ');
    const notaRegistro=nota;
    const sr=sg||emp.s;
    const f=[id,cuando,sr,hor,tieneGps?lat.toFixed(6)+', '+lng.toFixed(6):'Sin GPS',emp.n,Utilities.parseDate(fecha,tz_(),'yyyy-MM-dd'),hora,sg,dist,acc||'',est,op,lic.lic,origen,+r.confianza||'',emp.s,ahora,Utilities.parseDate(jornada,tz_(),'yyyy-MM-dd'),notaRegistro];
    sh.getRange(last+1,1,1,20)
      .setNumberFormats([['@','dd/MM/yyyy HH:mm:ss','@','@','@','@','dd/MM/yyyy','@','@','0','0','@','@','@','@','0.000','@','dd/MM/yyyy HH:mm:ss','dd/MM/yyyy','@']])
      .setValues([f]);
    if(notas.length)nuevaRevision_({tipo:'INCIDENCIA',id,sucursal:emp.s,fecha,hora,marca:hor,motivo:nota,opId:op,datos:datosMarca_(r)});
    if(hor==='Salida Tiempo Extra'&&marcaExtraInicio){
      const segundos=Math.max(0,Math.floor((T-marcaExtraInicio.t)/1000));
      const duracion=('0'+Math.floor(segundos/3600)).slice(-2)+':'+('0'+Math.floor(segundos%3600/60)).slice(-2);
      revisionExtra=nuevaRevision_({tipo:'EXTRA_REGISTRADA',id,sucursal:emp.s,fecha:jornada,hora,marca:hor,opId:op,
        motivo:'Tiempo extra registrado: '+duracion+'. Pendiente de autorización de RH/Admin.',
        datos:{segundos,entradaTs:marcaExtraInicio.t,salidaTs:T,entradaOp:marcaExtraInicio.op,salidaOp:op}});
    }
    SpreadsheetApp.flush();
    const hoy=hor==='Salida Tiempo Extra'?[]:(hor==='Hora Entrada'?[hor]:marcasJornada.map(m=>m.h).concat(hor));
    return {nombre:emp.n,sucursal:sr,estatus:est,hora,hoy,extraPendiente:!!revisionExtra};
  }finally{lock.releaseLock();}
}

// ---------- Admin: contraseñas con hash + límite de intentos ----------
function hash_(salt,p){let h=salt+':'+p;for(let i=0;i<1500;i++)h=Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,h));return h;}
function loginUsuario_(r){ // valida usuario y clave (hash); devuelve {usuario,rol,suc}
  const u=String(r.usuario||'').trim().toLowerCase(), p=String(r.password||'');
  const c=CacheService.getScriptCache(), k='RL:'+u, n=+(c.get(k)||0);
  if(n>=5) throw new ApiError('LOCK','Demasiados intentos. Espera 15 minutos.');
  const sh=ss_().getSheetByName('admin'), d=sh.getDataRange().getValues();
  for(let i=1;i<d.length;i++){
    if(String(d[i][0]).trim().toLowerCase()!==u||String(d[i][3]).trim().toLowerCase()!=='activo') continue;
    let ok=false;
    if(d[i][4]) ok=hash_(String(d[i][5]),p)===String(d[i][4]);
    else if(p&&String(d[i][1]).trim()===p){ok=true;const s=Utilities.getUuid(); sh.getRange(i+1,2).setValue(''); sh.getRange(i+1,5,1,2).setValues([[hash_(s,p),s]]);} // migra clave en texto plano a hash
    if(ok){c.remove(k);return {usuario:String(d[i][0]).trim(),rol:String(d[i][6]||'admin').trim().toLowerCase(),
      suc:String(d[i][7]||'').trim(),empleadoId:String(d[i][8]||'').trim().toUpperCase()};}
  }
  c.put(k,String(n+1),900); throw new ApiError('AUTH_ADMIN','Usuario o contraseña incorrectos.');
}
function adminLogin_(r,lic){
  const x=loginUsuario_(r);
  if(x.rol!=='admin') throw new ApiError('AUTH_ADMIN','Este usuario no tiene permiso de administración.');
  return {adminToken:mk_({t:'adm',u:x.usuario,lic:lic.lic,exp:Date.now()+18e5}),usuario:x.usuario};
}
function reporteLogin_(r){
  const x=loginUsuario_(r);
  if(x.rol!=='admin'&&x.rol!=='gerente') throw new ApiError('AUTH_ADMIN','Usuario sin permiso para reportes.');
  if(x.rol==='gerente'&&!x.suc) throw new ApiError('AUTH_ADMIN','Usuario sin sucursal asignada.');
  return {token:mk_({t:'rep',u:x.usuario,rol:x.rol,suc:x.suc,eid:x.empleadoId,exp:Date.now()+8*36e5}),
    usuario:x.usuario,rol:x.rol,empleadoId:x.empleadoId,
    sucursales:x.rol==='admin'?['TODAS'].concat(sucursales_().map(s=>s.nombre)):[x.suc]};
}
function hojaHorariosEmpleados_(){
  const ss=ss_();let sh=ss.getSheetByName('HorariosEmpleados');
  if(!sh){
    sh=ss.insertSheet('HorariosEmpleados');
    sh.getRange(1,1,1,HORARIOS_EMPLEADO_HEADERS.length).setValues([HORARIOS_EMPLEADO_HEADERS]);
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@');sh.getRange('B:C').setNumberFormat('@');
    sh.getRange('D:D').setNumberFormat('yyyy-mm-dd');sh.getRange('E:E').setNumberFormat('dd/MM/yyyy HH:mm:ss');
  }else{
    const header=sh.getRange(1,1,1,HORARIOS_EMPLEADO_HEADERS.length).getDisplayValues()[0];
    if(HORARIOS_EMPLEADO_HEADERS.some((x,i)=>String(header[i]||'')!==x))
      throw new Error('La hoja HorariosEmpleados existe pero sus encabezados no coinciden.');
  }
  return sh;
}
function horarioEmpleadoValidar_(entrada,salida,vigenteDesde){
  const en=String(entrada||'').trim(),sa=String(salida||'').trim(),desde=String(vigenteDesde||'').trim();
  if(!/^([01]\d|2[0-3]):[0-5]\d$/.test(en)||!/^([01]\d|2[0-3]):[0-5]\d$/.test(sa)||en===sa)
    throw new ApiError('BAD','Captura una hora de entrada y salida válida; ambas deben ser distintas.');
  if(!fechaISOValida_(desde))throw new ApiError('BAD','Selecciona una fecha de vigencia válida.');
  return {entrada:en,salida:sa,vigenteDesde:desde};
}
function guardarHorarioEmpleadoFila_(id,horario,usuario){
  const sh=hojaHorariosEmpleados_(),last=sh.getLastRow(),rows=last>1?
    sh.getRange(2,1,last-1,HORARIOS_EMPLEADO_HEADERS.length).getValues():[];
  const index=rows.findIndex(x=>String(x[0]||'').trim().toUpperCase()===id&&fk_(x[3])===horario.vigenteDesde);
  const row=[id,horario.entrada,horario.salida,Utilities.parseDate(horario.vigenteDesde,tz_(),'yyyy-MM-dd'),new Date(),usuario];
  if(index>=0)sh.getRange(index+2,1,1,row.length).setValues([row]);
  else sh.appendRow(row);
  audit_(usuario,'GUARDAR_HORARIO_EMPLEADO',id,'',JSON.stringify(horario));
}
function horariosEmpleadosPorEmpleado_(){
  const ss=ss_(),sh=ss.getSheetByName('HorariosEmpleados'),out={};
  if(sh&&sh.getLastRow()>=2){
    const rows=sh.getRange(2,1,sh.getLastRow()-1,HORARIOS_EMPLEADO_HEADERS.length).getValues();
    rows.forEach((row,i)=>{
      const id=String(row[0]||'').trim().toUpperCase(),desde=fk_(row[3]);
      const entrada=horaTxt_(row[1]),salida=horaTxt_(row[2]);
      if(!id||!fechaISOValida_(desde)||!/^([01]\d|2[0-3]):[0-5]\d$/.test(entrada)||
        !/^([01]\d|2[0-3]):[0-5]\d$/.test(salida)||entrada===salida)
        throw new Error('Horario inválido en HorariosEmpleados, fila '+(i+2)+'.');
      if(!out[id])out[id]=[];
      out[id].push({entrada,salida,vigenteDesde:desde});
    });
    Object.keys(out).forEach(id=>out[id].sort((a,b)=>a.vigenteDesde.localeCompare(b.vigenteDesde)));
  }
  out.semanales=horariosSemanalesPorEmpleado_();
  out.mensuales=horariosMensualesPorEmpleado_();
  return out;
}
function horarioEmpleadoEn_(horarios,id,fecha){
  const fechaIso=String(fecha||'').trim();
  if(fechaISOValida_(fechaIso)){
    const mensual=horarios.mensuales;
    if(mensual){
      const periodo=fechaIso.slice(0,7),parts=fechaIso.split('-').map(Number);
      const date=new Date(Date.UTC(parts[0],parts[1]-1,parts[2]));
      const periodos=[periodo];
      if(date.getUTCDay()===6)periodos.push(fechaUTCHorario_(new Date(date.getTime()+864e5)).slice(0,7));
      const turnos=mensual.dias[String(id||'').trim().toUpperCase()]||{};
      let periodoActivo='';
      for(let i=0;i<periodos.length;i++){
        const candidato=periodos[i];
        if(!Object.prototype.hasOwnProperty.call(mensual.periodos,candidato))continue;
        if(!periodoActivo)periodoActivo=candidato;
        const turno=turnos[fechaIso];
        if(turno&&turno.periodo===candidato)
          return {entrada:turno.entrada,salida:turno.salida,vigenteDesde:turno.vigenteDesde};
      }
      if(periodoActivo)return {descanso:true,vigenteDesde:periodoActivo+'-01'};
    }else{
      const actual=horarioMensualDia_(id,Utilities.parseDate(fechaIso,tz_(),'yyyy-MM-dd'));
      if(actual.activo)return actual.horario?
        Object.assign({vigenteDesde:fechaIso.slice(0,7)+'-01'},actual.horario):
        {descanso:true,vigenteDesde:fechaIso.slice(0,7)+'-01'};
    }
  }
  const semanal=horarios.semanales&&horarios.semanales[String(id||'').trim().toUpperCase()]||[];
  let actualSemanal=null;
  semanal.forEach(x=>{if(x.vigenteDesde<=fecha)actualSemanal=x;});
  if(actualSemanal){
    const dia=+Utilities.formatDate(Utilities.parseDate(fecha,tz_(),'yyyy-MM-dd'),tz_(),'u')-1;
    const turno=actualSemanal.dias[dia];
    return turno.entrada?{entrada:turno.entrada,salida:turno.salida,vigenteDesde:actualSemanal.vigenteDesde}:
      {descanso:true,vigenteDesde:actualSemanal.vigenteDesde};
  }
  const historial=horarios[String(id||'').trim().toUpperCase()]||[];
  let actual=null;
  historial.forEach(x=>{if(x.vigenteDesde<=fecha)actual=x;});
  return actual;
}
function horariosEmpleadoListar_(p){
  if(p.rol!=='admin'&&p.rol!=='gerente')throw new ApiError('AUTH_ADMIN','Sin permiso para administrar horarios.');
  const bd=empMap_(),historial=horariosEmpleadosPorEmpleado_(),out=[];
  Object.keys(bd).forEach(id=>{
    const emp=bd[id];
    if(!emp.a||(p.rol==='gerente'&&String(emp.s).trim().toUpperCase()!==String(p.suc||'').trim().toUpperCase()))return;
    const semanal=historial.semanales[id]||[],horario=semanal.length?semanal[semanal.length-1]:null;
    const antiguo=horario?null:horarioEmpleadoEn_(historial,id,fk_(new Date()));
    out.push({id,nombre:emp.n,sucursal:emp.s,puesto:emp.p||'',
      dias:horario?horario.dias:null,entrada:antiguo?antiguo.entrada:'',salida:antiguo?antiguo.salida:'',
      vigenteDesde:horario?horario.vigenteDesde:antiguo?antiguo.vigenteDesde:'',legacy:!horario&&!!antiguo});
  });
  out.sort((a,b)=>a.sucursal.localeCompare(b.sucursal)||a.nombre.localeCompare(b.nombre));
  return {empleados:out};
}
function horarioEmpleadoGuardar_(r,p){
  if(p.rol!=='admin'&&p.rol!=='gerente')throw new ApiError('AUTH_ADMIN','Sin permiso para editar horarios.');
  const id=String(r.id||'').trim().toUpperCase(),emp=empMap_()[id];
  if(!emp||!emp.a)throw new ApiError('NO_EMP','El empleado no existe o está dado de baja.');
  if(p.rol==='gerente'&&String(emp.s).trim().toUpperCase()!==String(p.suc||'').trim().toUpperCase())
    throw new ApiError('AUTH_ADMIN','Sin permiso para editar empleados de otra sucursal.');
  const horario=horarioEmpleadoValidar_(r.entrada,r.salida,r.vigenteDesde);
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    guardarHorarioEmpleadoFila_(id,horario,p.u);
    return {id,entrada:horario.entrada,salida:horario.salida,vigenteDesde:horario.vigenteDesde};
  }finally{lock.releaseLock();}
}
function hojaTurnosEmpleados_(){
  const ss=ss_();let sh=ss.getSheetByName('TurnosEmpleados');
  if(!sh){
    sh=ss.insertSheet('TurnosEmpleados');
    sh.getRange(1,1,1,TURNOS_EMPLEADO_HEADERS.length).setValues([TURNOS_EMPLEADO_HEADERS]);
    sh.setFrozenRows(1);sh.getRange('A:A').setNumberFormat('@');sh.getRange('B:B').setNumberFormat('yyyy-mm-dd');
  }else{
    const header=sh.getRange(1,1,1,TURNOS_EMPLEADO_HEADERS.length).getDisplayValues()[0];
    if(TURNOS_EMPLEADO_HEADERS.some((x,i)=>String(header[i]||'')!==x))
      throw new Error('La hoja TurnosEmpleados existe pero sus encabezados no coinciden.');
  }
  return sh;
}
function horarioSemanalValidar_(dias){
  if(!Array.isArray(dias)||dias.length!==7)throw new ApiError('BAD','El horario debe incluir los siete días de la semana.');
  return dias.map((dia,i)=>{
    const entrada=horaLimpieza_(dia&&dia.entrada),salida=horaLimpieza_(dia&&dia.salida);
    if(!entrada&&!salida)return {entrada:'',salida:''};
    if(!/^([01]\d|2[0-3]):[0-5]\d(?::[0-5]\d)?$/.test(entrada)||!/^([01]\d|2[0-3]):[0-5]\d(?::[0-5]\d)?$/.test(salida))
      throw new ApiError('BAD','Captura entrada y salida válidas para '+DIAS_TURNO[i]+', o deja ambas vacías para marcar descanso.');
    const en=entrada.slice(0,5),sa=salida.slice(0,5);
    if(en===sa)throw new ApiError('BAD','La entrada y salida de '+DIAS_TURNO[i]+' no pueden ser iguales.');
    return {entrada:en,salida:sa};
  });
}
function horariosSemanalesPorEmpleado_(){
  const sh=ss_().getSheetByName('TurnosEmpleados'),out={};
  if(!sh||sh.getLastRow()<2)return out;
  const rows=sh.getRange(2,1,sh.getLastRow()-1,TURNOS_EMPLEADO_HEADERS.length).getValues();
  rows.forEach((row,i)=>{
    const id=String(row[0]||'').trim().toUpperCase(),vigenteDesde=fk_(row[1]);
    let dias;
    try{dias=JSON.parse(String(row[2]||''));}catch(e){throw new Error('Horario semanal inválido en TurnosEmpleados, fila '+(i+2)+'.');}
    if(!id||!fechaISOValida_(vigenteDesde)||!Array.isArray(dias)||dias.length!==7)
      throw new Error('Horario semanal inválido en TurnosEmpleados, fila '+(i+2)+'.');
    dias=horarioSemanalValidar_(dias);
    if(!out[id])out[id]=[];
    out[id].push({vigenteDesde,dias});
  });
  Object.keys(out).forEach(id=>out[id].sort((a,b)=>a.vigenteDesde.localeCompare(b.vigenteDesde)));
  return out;
}
function horarioSemanalGuardar_(r,p){
  if(p.rol!=='admin'&&p.rol!=='gerente')throw new ApiError('AUTH_ADMIN','Sin permiso para administrar horarios.');
  const id=String(r.id||'').trim().toUpperCase(),emp=empMap_()[id],vigenteDesde=String(r.vigenteDesde||'').trim();
  if(!emp||!emp.a)throw new ApiError('NO_EMP','El empleado no existe o está dado de baja.');
  if(p.rol==='gerente'&&String(emp.s).trim().toUpperCase()!==String(p.suc||'').trim().toUpperCase())
    throw new ApiError('AUTH_ADMIN','Sin permiso para editar empleados de otra sucursal.');
  if(!fechaISOValida_(vigenteDesde))throw new ApiError('BAD','Selecciona una fecha de vigencia válida.');
  const dias=horarioSemanalValidar_(r.dias);
  if(!dias.some(x=>x.entrada))throw new ApiError('BAD','Asigna al menos un día laborable.');
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const sh=hojaTurnosEmpleados_(),last=sh.getLastRow(),rows=last>1?
      sh.getRange(2,1,last-1,TURNOS_EMPLEADO_HEADERS.length).getValues():[];
    const index=rows.findIndex(x=>String(x[0]||'').trim().toUpperCase()===id&&fk_(x[1])===vigenteDesde);
    const row=[id,Utilities.parseDate(vigenteDesde,tz_(),'yyyy-MM-dd'),JSON.stringify(dias),new Date(),p.u];
    if(index>=0)sh.getRange(index+2,1,1,row.length).setValues([row]);else sh.appendRow(row);
    audit_(p.u,'GUARDAR_HORARIO_SEMANAL',id,'',JSON.stringify({vigenteDesde,dias}));
    return {id,vigenteDesde,dias};
  }finally{lock.releaseLock();}
}
function normalizarEncabezadoHorario_(v){
  return String(v||'').replace(/^\uFEFF/,'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').trim().toUpperCase().replace(/[^A-Z0-9]+/g,'_').replace(/^_|_$/g,'');
}
function fechaHorarioImportada_(value,defaultDate){
  if(value instanceof Date)return fk_(value);
  const text=String(value||'').trim();
  if(!text)return defaultDate;
  if(fechaISOValida_(text))return text;
  const m=text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  return m?m[3]+'-'+('0'+m[2]).slice(-2)+'-'+('0'+m[1]).slice(-2):'';
}
function filasHorarioImportadas_(r){
  if(r.spreadsheetId){
    const match=String(r.spreadsheetId).match(/[-\w]{20,}/);
    if(!match)throw new ApiError('BAD','La URL o el ID de Google Sheets no es válido.');
    const book=SpreadsheetApp.openById(match[0]),sheet=book.getSheets()[0];
    if(!sheet)throw new ApiError('BAD','La hoja de cálculo no contiene pestañas.');
    return sheet.getDataRange().getValues();
  }
  const name=String(r.fileName||'').trim(),encoded=String(r.fileBase64||'');
  if(!name||!encoded)throw new ApiError('BAD','Selecciona un archivo CSV, TSV o Excel .xlsx.');
  if(encoded.length>6000000)throw new ApiError('BAD','El archivo supera el límite de 4.5 MB.');
  let bytes;
  try{bytes=Utilities.base64Decode(encoded);}catch(e){throw new ApiError('BAD','No se pudo leer el archivo enviado.');}
  if(/\.xlsx$/i.test(name)){
    let file=null;
    try{
      file=DriveApp.createFile(Utilities.newBlob(bytes,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',name));
      const book=leerLibroHorario_(file),sheet=book.hojas[0];
      return sheet?sheet.valores:[];
    }finally{if(file)file.setTrashed(true);}
  }
  if(!/\.(csv|tsv)$/i.test(name))throw new ApiError('BAD','Usa un archivo .xlsx, .csv o .tsv.');
  const text=Utilities.newBlob(bytes).getDataAsString('UTF-8');
  return Utilities.parseCsv(text,/\.tsv$/i.test(name)?'\t':',');
}
function horariosSemanalesImportar_(r,p){
  if(p.rol!=='admin'&&p.rol!=='gerente')throw new ApiError('AUTH_ADMIN','Sin permiso para importar horarios.');
  const values=filasHorarioImportadas_(r);
  if(values.length<2)throw new ApiError('BAD','El archivo no contiene filas de horarios.');
  if(values.length>1001)throw new ApiError('BAD','La importación admite hasta 1000 filas por archivo.');
  const headers=values[0].map(normalizarEncabezadoHorario_),indexes={};
  headers.forEach((x,i)=>{if(x)indexes[x]=i;});
  if(indexes.ID_EMPLEADO==null&&indexes.ID==null)throw new ApiError('BAD','Falta la columna ID_EMPLEADO.');
  const idIndex=indexes.ID_EMPLEADO==null?indexes.ID:indexes.ID_EMPLEADO;
  const dateIndex=indexes.FECHA_VIGENCIA;
  const dayIndexes=DIAS_TURNO.map(day=>[indexes[day+'_ENTRADA'],indexes[day+'_SALIDA']]);
  if(dayIndexes.some(pair=>pair[0]==null||pair[1]==null))
    throw new ApiError('BAD','Faltan columnas de entrada/salida de uno o más días; descarga el formato desde Administración.');
  const defaultDate=fechaHorarioImportada_(r.vigenteDesde,'');
  const bd=empMap_(),seen={},items=[];
  for(let i=1;i<values.length;i++){
    const row=values[i];
    if(!row.some(x=>String(x==null?'':x).trim()))continue;
    const id=String(row[idIndex]||'').trim().toUpperCase();
    const vigenteDesde=fechaHorarioImportada_(dateIndex==null?'':row[dateIndex],defaultDate);
    if(!/^[A-Z0-9]{3,12}$/.test(id))throw new ApiError('BAD','ID de empleado inválido en fila '+(i+1)+'.');
    if(!fechaISOValida_(vigenteDesde))throw new ApiError('BAD','Fecha de vigencia inválida en fila '+(i+1)+'.');
    const emp=bd[id];
    if(!emp||!emp.a)throw new ApiError('NO_EMP','El empleado '+id+' no existe o está dado de baja (fila '+(i+1)+').');
    if(p.rol==='gerente'&&String(emp.s).trim().toUpperCase()!==String(p.suc||'').trim().toUpperCase())
      throw new ApiError('AUTH_ADMIN','El empleado '+id+' no pertenece a tu sucursal (fila '+(i+1)+').');
    const key=id+'|'+vigenteDesde;
    if(seen[key])throw new ApiError('BAD','ID duplicado para la misma vigencia en fila '+(i+1)+'.');
    seen[key]=true;
    const dias=horarioSemanalValidar_(dayIndexes.map(pair=>({entrada:horaLimpieza_(row[pair[0]]),salida:horaLimpieza_(row[pair[1]])})));
    if(!dias.some(x=>x.entrada))throw new ApiError('BAD','El empleado '+id+' no tiene días laborables (fila '+(i+1)+').');
    items.push({id,vigenteDesde,dias});
  }
  if(!items.length)throw new ApiError('BAD','No se encontraron horarios para importar.');
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const sh=hojaTurnosEmpleados_(),last=sh.getLastRow(),rows=last>1?
      sh.getRange(2,1,last-1,TURNOS_EMPLEADO_HEADERS.length).getValues():[];
    const nuevas=[],indices={};
    rows.forEach((row,index)=>{indices[String(row[0]||'').trim().toUpperCase()+'|'+fk_(row[1])]=index;});
    items.forEach(item=>{
      const record=[item.id,Utilities.parseDate(item.vigenteDesde,tz_(),'yyyy-MM-dd'),JSON.stringify(item.dias),new Date(),p.u];
      const index=indices[item.id+'|'+item.vigenteDesde];
      if(index==null){indices[item.id+'|'+item.vigenteDesde]=rows.length+nuevas.length;nuevas.push(record);}
      else if(index<rows.length)rows[index]=record;
      else nuevas[index-rows.length]=record;
    });
    if(rows.length)sh.getRange(2,1,rows.length,TURNOS_EMPLEADO_HEADERS.length).setValues(rows);
    if(nuevas.length)sh.getRange(rows.length+2,1,nuevas.length,TURNOS_EMPLEADO_HEADERS.length).setValues(nuevas);
    audit_(p.u,'IMPORTAR_HORARIOS_SEMANALES','', '',JSON.stringify({cantidad:items.length,desde:items.map(x=>x.vigenteDesde).sort()[0]}));
    return {importados:items.length};
  }finally{lock.releaseLock();}
}
function prepararVinculoCuentasAdmin(){
  const sh=ss_().getSheetByName('admin');
  if(!sh)throw new Error('No existe la pestaña admin.');
  const header=String(sh.getRange(1,9).getValue()||'').trim();
  if(header&&header!=='EMPLEADO_ID')throw new Error('La columna I de admin ya tiene otro encabezado.');
  sh.getRange(1,9).setValue('EMPLEADO_ID').setFontWeight('bold');
  sh.getRange(2,9,Math.max(1,sh.getMaxRows()-1),1).setNumberFormat('@');
  Logger.log('Columna admin!I lista. Vincula cada cuenta administrativa con el ID correspondiente de BD!A.');
}
function descriptorFacialEmpleado_(id){
  const sh=ss_().getSheetByName('BD'),last=sh.getLastRow();
  if(last<2)throw new ApiError('AUTH_FACE','No hay descriptores faciales registrados.');
  const row=sh.getRange(2,1,last-1,9).getValues().find(x=>String(x[0]).trim().toUpperCase()===id);
  if(!row||String(row[5]).trim().toLowerCase()!=='alta')throw new ApiError('AUTH_FACE','La cuenta no tiene un empleado activo vinculado.');
  let descriptors;
  try{descriptors=JSON.parse(String(row[8]||''));}catch(e){throw new ApiError('AUTH_FACE','No se pudo leer el descriptor facial del empleado vinculado.');}
  if(!Array.isArray(descriptors)||!descriptors.length||
    descriptors.some(d=>!Array.isArray(d)||d.length!==128||d.some(v=>typeof v!=='number'||!isFinite(v))))
    throw new ApiError('AUTH_FACE','El empleado vinculado no tiene un descriptor facial válido.');
  return descriptors;
}
function revalidarAprobador_(r,p){
  const password=String(r.password||'');
  if(!password)throw new ApiError('AUTH_ADMIN','Vuelve a escribir tu contraseña para resolver esta solicitud.');
  const user=loginUsuario_({usuario:p.u,password});
  const eid=String(user.empleadoId||'').trim().toUpperCase();
  if(user.rol!==p.rol||!eid||eid!==String(p.eid||'').trim().toUpperCase())
    throw new ApiError('AUTH_ADMIN','La cuenta ya no coincide con la sesión o no está vinculada en admin!I.');
  const emp=empMap_()[eid];
  if(!emp||!emp.a)throw new ApiError('AUTH_ADMIN','La cuenta debe estar vinculada a un empleado activo.');
  const face=r.descriptor;
  if(!Array.isArray(face)||face.length!==128||face.some(v=>typeof v!=='number'||!isFinite(v)))
    throw new ApiError('AUTH_FACE','No se recibió una verificación facial válida.');
  const refs=descriptorFacialEmpleado_(eid);
  let best=Infinity;
  refs.forEach(ref=>{
    let sum=0;for(let i=0;i<128;i++){const d=Number(face[i])-Number(ref[i]);sum+=d*d;}
    best=Math.min(best,Math.sqrt(sum));
  });
  if(best>CFG.FACE_APPROVAL_UMBRAL)throw new ApiError('AUTH_FACE','El rostro no coincide con el empleado vinculado a esta cuenta.');
}
// PDF idéntico a la hoja: se dibuja en un archivo temporal (no choca con otros usuarios), se exporta y se elimina
function reportePdf_(r,p){
  const c=CacheService.getScriptCache(), kl='PDF:'+p.u;
  if(c.get(kl)) throw new ApiError('WAIT','Espera unos segundos antes de generar otro reporte.');
  c.put(kl,'1',20);
  const iso=/^\d{4}-\d{2}-\d{2}$/; if(!iso.test(String(r.ini))||!iso.test(String(r.fin))) throw new ApiError('BAD','Fechas inválidas');
  const admin=p.rol==='admin', sucSel=admin?String(r.sucursal||'TODAS').trim():p.suc; // el gerente SIEMPRE queda limitado a su sucursal
  const modo=admin&&r.modo===MODOS[1]?MODOS[1]:MODOS[0];
  const tmp=SpreadsheetApp.create('tmp-reporte-'+Date.now());
  try{
    const sh=tmp.getSheets()[0]; sh.setName('Reporte');
    const res=dibujarReporte_(sh,{k0:r.ini,k1:r.fin,sucSel,modo,pdf:true});
    if(!res.ok) throw new ApiError('EMPTY',res.msg.replace('⚠️ ',''));
    SpreadsheetApp.flush();
    const url='https://docs.google.com/spreadsheets/d/'+tmp.getId()+'/export?format=pdf&size=letter&portrait=false&fitw=true&gridlines=false&sheetnames=false&printtitle=false&pagenumbers=true&top_margin=0.3&bottom_margin=0.3&left_margin=0.3&right_margin=0.3';
    let resp, n=0; // reintenta si Google responde con límite de uso o error temporal
    do{ resp=UrlFetchApp.fetch(url,{headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()},muteHttpExceptions:true}); if(resp.getResponseCode()===200) break; Utilities.sleep(1500*(++n)); }while(n<3);
    if(resp.getResponseCode()!==200) throw new Error('Google respondió '+resp.getResponseCode()+' al exportar');
    return {pdf:Utilities.base64Encode(resp.getBlob().getBytes()),nombre:'Asistencia_'+sucSel.replace(/\W+/g,'')+'_'+r.ini+'_a_'+r.fin+'.pdf'};
  }catch(e){
    if(e instanceof ApiError) throw e;
    console.error(e); throw new ApiError('PDF','No se pudo generar el PDF: '+e.message); // muestra la causa real en la página
  }finally{try{DriveApp.getFileById(tmp.getId()).setTrashed(true);}catch(e){}}
}
// Ejecutar desde el editor para crear un gerente (cambia los valores y borra la clave del código después)
function crearGerente(){
  const U='gerente.tamulte', CLAVE='CAMBIA_ESTA_CLAVE', SUC='TAMULTE', EMPLEADO_ID='CAMBIA_ID_EMPLEADO';
  if(CLAVE.length<8||CLAVE==='CAMBIA_ESTA_CLAVE') throw new Error('Pon una clave de al menos 8 caracteres');
  if(EMPLEADO_ID==='CAMBIA_ID_EMPLEADO')throw new Error('Pon el ID del empleado vinculado a esta cuenta.');
  descriptorFacialEmpleado_(EMPLEADO_ID.toUpperCase());
  const s=Utilities.getUuid();
  ss_().getSheetByName('admin').appendRow([U,'',new Date(),'activo',hash_(s,CLAVE),s,'gerente',SUC,EMPLEADO_ID.toUpperCase()]);
  Logger.log('Gerente creado: '+U+' → '+SUC);
}

// ---------- Admin: alta/edición (solo descriptor facial, nunca foto) ----------
function guardar_(r,usuario){
  const id=String(r.id||'').trim().toUpperCase();
  if(!/^[A-Z0-9]{3,12}$/.test(id)) throw new ApiError('BAD','ID inválido (3-12 letras o números).');
  const horarioSolicitado=String(r.horarioEntrada||'').trim()||String(r.horarioSalida||'').trim();
  const horario=horarioSolicitado?horarioEmpleadoValidar_(r.horarioEntrada,r.horarioSalida,r.horarioVigenteDesde):null;
  let ds=null;
  if(r.descriptors){
    if(r.consent!==true) throw new ApiError('BAD','Falta confirmar el consentimiento expreso por escrito del empleado.');
    if(!Array.isArray(r.descriptors)||!r.descriptors.length||r.descriptors.length>5||r.descriptors.some(a=>!Array.isArray(a)||a.length!==128||a.some(x=>!isFinite(x)))) throw new ApiError('BAD','Descriptor inválido');
    ds=JSON.stringify(r.descriptors.map(a=>a.map(x=>Math.round(x*1e4)/1e4)));
  }
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try{
    const sh=ss_().getSheetByName('BD'), n=sh.getLastRow()-1, ids=n>0?sh.getRange(2,1,n,1).getValues():[];
    let row=0; ids.forEach((x,i)=>{if(String(x[0]).trim().toUpperCase()===id) row=i+2;});
    const now=Utilities.formatDate(new Date(),tz_(),'dd/MM/yyyy HH:mm:ss');
    if(!row&&(!r.nombre||!r.sucursal||!ds||!horario))
      throw new ApiError('BAD','Para un empleado nuevo captura nombre, sucursal, rostro y horario de entrada/salida.');
    if(horario)hojaHorariosEmpleados_();
    if(!row){
      row=sh.getLastRow()+1; sh.getRange(row,1,1,3).setNumberFormat('@').setValues([[id,r.sucursal,now]]);
    }
    const before={sucursal:String(sh.getRange(row,2).getValue()||''),nombre:String(sh.getRange(row,5).getValue()||''),status:String(sh.getRange(row,6).getValue()||''),puesto:String(sh.getRange(row,7).getValue()||'')};
    const set=(c,v)=>sh.getRange(row,c).setValue(v);
    if(r.sucursal) set(2,r.sucursal); if(r.nombre) set(5,r.nombre); if(r.status) set(6,r.status); if(r.puesto) set(7,r.puesto);
    if(horario)guardarHorarioEmpleadoFila_(id,horario,usuario);
    if(ds){set(9,ds); set(8,''); set(10,now); set(11,now);} // set(11)=fecha del consentimiento; borra la foto antigua
    if(String(r.status||'').toLowerCase()==='baja') set(9,''); // al dar de baja se elimina el dato biométrico
    audit_(usuario,'GUARDAR_EMPLEADO',id,'',JSON.stringify({antes:before,despues:{sucursal:r.sucursal||before.sucursal,nombre:r.nombre||before.nombre,status:r.status||before.status,puesto:r.puesto||before.puesto}}));
    bump_(); return {id};
  }finally{lock.releaseLock();}
}
// ---------- Ejecutar UNA vez desde el editor ----------
function configuracionInicial(){
  const ss=ss_(), reg=ss.getSheetByName('Registros');
  if(reg.getMaxColumns()<20) reg.insertColumnsAfter(reg.getMaxColumns(),20-reg.getMaxColumns());
  reg.getRange(1,1,1,20).setValues([['ID','FECHAS','SUCURSAL','HORARIO','COORDENADAS','EMPLEADO','FECHA','HORA','SUCURSAL GPS','DIST (m)','PRECISION (m)','ESTATUS GPS','ID OPERACION','DISPOSITIVO','ORIGEN','CONFIANZA','SUCURSAL ASIGNADA','RECIBIDO','JORNADA','NOTA']]);
  reg.getRange('A2:A').setNumberFormat('@');
  ss.getSheetByName('BD').getRange(1,9,1,3).setValues([['descriptor','actualizado','consentimiento']]);
  ss.getSheetByName('admin').getRange(1,5,1,5).setValues([['Hash','Salt','Rol','Sucursal','EMPLEADO_ID']]);
  hojaRevisiones_();hojaAuditoria_();hojaLimpieza_();
  instalarDisparadores(); if(!ss.getSheetByName('Reporte')) prepararReporte();
  bump_(); Logger.log('Listo. Ahora implementa la web app.');
}
function prepararHorarioSemanal(){
  sincronizarEmpleadosHorarioSemanal_();
  Logger.log('Pestaña "'+HORARIO_SEMANAL_SHEET+'" lista y sincronizada con los empleados de BD.');
}
function carpetaRespaldos_(){
  const file=DriveApp.getFileById(CFG.CLIENT_SS),parents=file.getParents(),parent=parents.hasNext()?parents.next():DriveApp.getRootFolder();
  const name='Respaldos_Control_Asistencia',found=parent.getFoldersByName(name);
  return found.hasNext()?found.next():parent.createFolder(name);
}
function actualizarMonitoreo_(estado,detalle){
  const ss=ss_();let sh=ss.getSheetByName('Monitoreo');
  if(!sh){sh=ss.insertSheet('Monitoreo');sh.setFrozenRows(1);}
  const rev=ss.getSheetByName('Revisiones'),lr=rev?rev.getLastRow():0;
  let pendientes=0;if(lr>=2)rev.getRange(2,9,lr-1,1).getValues().forEach(x=>{if(String(x[0])==='PENDIENTE')pendientes++;});
  const reg=ss.getSheetByName('Registros'),rr=reg.getLastRow(),ultima=rr>=2?reg.getRange(rr,18).getValue():'';
  const data=[['Indicador','Valor'],['Último respaldo',PropertiesService.getScriptProperties().getProperty('BACKUP_AT')||'Pendiente'],
    ['Estado del respaldo',estado||PropertiesService.getScriptProperties().getProperty('BACKUP_STATUS')||'Sin ejecutar'],
    ['Detalle',detalle||''],['Revisiones pendientes',pendientes],['Última marca recibida',ultima],
    ['Último archivo mensual',PropertiesService.getScriptProperties().getProperty('ARCH_ULTIMO')||'Sin archivar aún']];
  sh.clearContents();sh.getRange(1,1,data.length,2).setValues(data);sh.getRange(1,1,1,2).setFontWeight('bold');
}
function respaldoDiario(){
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const now=new Date(),date=Utilities.formatDate(now,tz_(),'yyyy-MM-dd'),folder=carpetaRespaldos_(),parent=DriveApp.getFileById(CFG.CLIENT_SS).getParents();
    const backupName='Asistencia-Backup-Diario-'+date,exists=folder.getFilesByName(backupName);
    if(!exists.hasNext())DriveApp.getFileById(CFG.CLIENT_SS).makeCopy(backupName,folder);
    const sourceFolder=parent.hasNext()?parent.next():DriveApp.getRootFolder(),files=sourceFolder.getFiles(),month=Utilities.formatDate(now,tz_(),'yyyy-MM');
    const names=[];while(files.hasNext()){const f=files.next(),m=f.getName().match(/^Registros (\d{4})$/);if(m)names.push({file:f,year:m[1]});}
    names.forEach(x=>{
      const archiveName='Asistencia-Backup-Archivo-'+x.year+'-'+month;
      if(!folder.getFilesByName(archiveName).hasNext())x.file.makeCopy(archiveName,folder);
    });
    const cutoff=new Date(now.getTime()-365*864e5),backups=folder.getFiles();
    while(backups.hasNext()){
      const f=backups.next();if(/^Asistencia-Backup-/.test(f.getName())&&f.getDateCreated()<cutoff)f.setTrashed(true);
    }
    const stamp=Utilities.formatDate(now,tz_(),'dd/MM/yyyy HH:mm:ss');
    PropertiesService.getScriptProperties().setProperties({BACKUP_AT:stamp,BACKUP_STATUS:'OK'});
    actualizarMonitoreo_('OK','Respaldo diario '+date+' completado.');
    return {ok:true,fecha:stamp};
  }catch(err){
    PropertiesService.getScriptProperties().setProperty('BACKUP_STATUS','ERROR');
    actualizarMonitoreo_('ERROR',String(err&&err.message||err));
    console.error(err);throw err;
  }finally{lock.releaseLock();}
}
function instalarRespaldoDiario(){
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='respaldoDiario').forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('respaldoDiario').timeBased().everyDays(1).atHour(2).create();
  Logger.log('Respaldo diario instalado para las 2:00 a.m. (zona horaria del proyecto).');
}

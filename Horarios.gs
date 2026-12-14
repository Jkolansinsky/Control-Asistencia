const HORARIOS_MES_HEADERS=['PERIODO','FECHA','ID','SUCURSAL','ENTRADA','SALIDA_COMIDA','ENTRADA_COMIDA','SALIDA','TOLERANCIA_MIN','COMIDA_CUENTA','PUESTO','SEGMENTOS_JSON','ARCHIVO','FIRMA'];
const HORARIOS_IMPORT_HEADERS=['PERIODO','ESTADO','ACTIVA','ACTUALIZADO','FIRMA','DETALLE'];
const HORARIOS_ALIAS_HEADERS=['NOMBRE_DOCUMENTO','ID_EMPLEADO'];
const HORARIOS_FOLDER='Horarios Impresto';
const HORARIOS_TIPOS=['L-J','VIERNES','DOMINGO_EQUIPO1','DOMINGO_EQUIPO2'];
const HORARIOS_MESES=['ENERO','FEBRERO','MARZO','ABRIL','MAYO','JUNIO','JULIO','AGOSTO','SEPTIEMBRE','OCTUBRE','NOVIEMBRE','DICIEMBRE'];
const HORARIOS_ROLES=[
  {texto:'GERENTE',nombre:'Gerente'},
  {texto:'CAJERO',nombre:'Cajero'},
  {texto:'VENTA AL MOSTRADOR',nombre:'Venta al mostrador'},
  {texto:'SERVICIO A DOMICILIO',nombre:'Servicio a domicilio'},
  {texto:'ENCARGADO DE LONAS',nombre:'Encargado de lonas/diseñador'},
  {texto:'DISEÑADOR',nombre:'Encargado de lonas/diseñador'}
];

function hojaHorariosMensuales_(){
  const ss=ss_();let sh=ss.getSheetByName('HorariosMensuales');
  if(!sh)sh=ss.insertSheet('HorariosMensuales');
  if(sh.getMaxColumns()<HORARIOS_MES_HEADERS.length)sh.insertColumnsAfter(sh.getMaxColumns(),HORARIOS_MES_HEADERS.length-sh.getMaxColumns());
  const headers=sh.getRange(1,1,1,HORARIOS_MES_HEADERS.length).getValues()[0];
  const upgrade=HORARIOS_MES_HEADERS.some((x,i)=>String(headers[i]||'')!==x);
  if(upgrade){
    sh.getRange(1,1,1,HORARIOS_MES_HEADERS.length).setValues([HORARIOS_MES_HEADERS]);sh.setFrozenRows(1);
  }
  const last=sh.getLastRow();
  if(upgrade&&last>=2){
    const data=sh.getRange(2,1,last-1,HORARIOS_MES_HEADERS.length).getValues(),firmas={};
    let migrated=false;
    data.forEach(row=>{
      const periodo=String(row[0]||'');
      if(!row[13]&&!Object.prototype.hasOwnProperty.call(firmas,periodo)){
        const estado=filaEstadoHorario_(periodo);
        firmas[periodo]=estado&&estado.v[2]===true?String(estado.v[4]||''):'';
      }
      if(!row[13]&&firmas[periodo]){row[13]=firmas[periodo];migrated=true;}
    });
    if(migrated)sh.getRange(2,14,data.length,1).setValues(data.map(row=>[row[13]]));
  }
  return sh;
}
function hojaImportacionesHorarios_(){
  const ss=ss_();let sh=ss.getSheetByName('ImportacionHorarios');
  if(!sh){sh=ss.insertSheet('ImportacionHorarios');sh.getRange(1,1,1,HORARIOS_IMPORT_HEADERS.length).setValues([HORARIOS_IMPORT_HEADERS]);sh.setFrozenRows(1);}
  return sh;
}
function hojaAliasHorarios_(){
  const ss=ss_();let sh=ss.getSheetByName('AliasHorarios');
  if(!sh){sh=ss.insertSheet('AliasHorarios');sh.getRange(1,1,1,HORARIOS_ALIAS_HEADERS.length).setValues([HORARIOS_ALIAS_HEADERS]);sh.setFrozenRows(1);}
  return sh;
}
function normalizarNombreHorario_(v){
  return String(v||'').replace(/\([^)]*\)/g,' ').normalize('NFD').replace(/[\u0300-\u036f]/g,'')
    .toUpperCase().replace(/[^A-Z0-9]+/g,' ').trim().replace(/\s+/g,' ');
}
function clasificarArchivoHorario_(nombre){
  const periodo=String(nombre||'').match(/(20\d{2})[-_](0?[1-9]|1[0-2])\b/);
  if(!periodo)return null;
  const n=normalizarNombreHorario_(nombre),mes=+periodo[2];
  let tipo='';
  if(n.indexOf('DOMINGO')>=0&&/EQUIPO\s*1/.test(n))tipo='DOMINGO_EQUIPO1';
  else if(n.indexOf('DOMINGO')>=0&&/EQUIPO\s*2/.test(n))tipo='DOMINGO_EQUIPO2';
  else if(n.indexOf('VIERNES')>=0)tipo='VIERNES';
  else if(n.indexOf('LUNES A JUEVES')>=0||/\bL J\b/.test(n))tipo='L-J';
  if(!tipo)return null;
  return {periodo:periodo[1]+'-'+('0'+mes).slice(-2),tipo};
}
function filaEstadoHorario_(periodo){
  const sh=hojaImportacionesHorarios_(),last=sh.getLastRow();
  if(last<2)return null;
  const rows=sh.getRange(2,1,last-1,HORARIOS_IMPORT_HEADERS.length).getValues();
  for(let i=0;i<rows.length;i++)if(String(rows[i][0])===periodo)return {sh,row:i+2,v:rows[i]};
  return null;
}
function guardarEstadoHorario_(periodo,estado,activa,firma,detalle){
  const sh=hojaImportacionesHorarios_(),found=filaEstadoHorario_(periodo),row=[
    periodo,estado,activa===true,new Date(),firma||'',String(detalle||'').slice(0,2000)
  ];
  if(found)sh.getRange(found.row,1,1,row.length).setValues([row]);
  else sh.appendRow(row);
}
function estadoImportacionHorarios_(r){
  const sh=hojaImportacionesHorarios_(),last=sh.getLastRow(),out=[];
  if(last>=2)sh.getRange(2,1,last-1,HORARIOS_IMPORT_HEADERS.length).getValues().slice(-24).reverse().forEach(x=>{
    out.push({periodo:String(x[0]),estado:String(x[1]),activa:x[2]===true,actualizado:hh_(x[3]),detalle:String(x[5]||'')});
  });
  const props=PropertiesService.getScriptProperties();
  return {importaciones:out,carpeta:HORARIOS_FOLDER,escaneo:props.getProperty('HORARIOS_SCAN_AT')||'Pendiente',
    errorEscaneo:props.getProperty('HORARIOS_SCAN_ERROR')||''};
}
function instalarImportadorHorarios(){
  const folders=DriveApp.getFoldersByName(HORARIOS_FOLDER);
  if(!folders.hasNext())throw new Error('No existe la carpeta de Drive "'+HORARIOS_FOLDER+'".');
  const first=folders.next();if(folders.hasNext())throw new Error('Hay más de una carpeta llamada "'+HORARIOS_FOLDER+'". Deja solo una con ese nombre.');
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='sincronizarHorariosDrive_').forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sincronizarHorariosDrive_').timeBased().everyHours(1).create();
  Logger.log('Importación automática instalada. Carpeta: '+first.getName()+'. Escaneo cada hora.');
}
function desinstalarImportadorHorarios(){
  const triggers=ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='sincronizarHorariosDrive_');
  triggers.forEach(t=>ScriptApp.deleteTrigger(t));
  Logger.log('Importador de horarios desinstalado. Se eliminaron '+triggers.length+' disparadores; los datos existentes se conservaron.');
}
function horarioMesActivo_(periodo){
  const row=filaEstadoHorario_(periodo);return !!(row&&row.v[2]===true);
}
function horarioMensualDia_(id,fecha){
  const periodo=fk_(fecha).slice(0,7);
  const iso=fk_(fecha),isActive=horarioMesActivo_(periodo);
  if(isActive){
    const horario=buscarHorarioMensual_(id,periodo,iso);
    if(horario)return {activo:true,horario};
  }
  if(Utilities.formatDate(fecha,tz_(),'u')==='6'){
    const p=iso.split('-').map(Number),periodoSiguiente=fechaUTCHorario_(new Date(Date.UTC(p[0],p[1]-1,p[2]+1))).slice(0,7);
    if(horarioMesActivo_(periodoSiguiente)){
      const horario=buscarHorarioMensual_(id,periodoSiguiente,iso);
      if(horario)return {activo:true,horario};
    }
  }
  return {activo:isActive,horario:null};
}
function buscarHorarioMensual_(id,periodo,iso){
  const estado=filaEstadoHorario_(periodo),sh=hojaHorariosMensuales_(),last=sh.getLastRow();
  if(last<2)return null;
  const row=sh.getRange(2,1,last-1,HORARIOS_MES_HEADERS.length).getValues()
    .find(x=>String(x[0])===periodo&&String(x[13])===String(estado&&estado.v[4]||'')&&fk_(x[1])===iso&&String(x[2]).trim().toUpperCase()===id);
  return row?{
    entrada:horaTxt_(row[4]),salidaComida:horaTxt_(row[5]),entradaComida:horaTxt_(row[6]),
    salida:horaTxt_(row[7]),tolerancia:+row[8]||0,comidaCuenta:row[9]===true,puesto:String(row[10]||'')
  }:null;
}
function normalizarColorHorario_(v){return String(v||'').trim().toLowerCase();}
function colorNeutroHorario_(c){
  const m=normalizarColorHorario_(c).match(/^#([0-9a-f]{6})$/);
  if(!m)return true;
  const r=parseInt(m[1].slice(0,2),16),g=parseInt(m[1].slice(2,4),16),b=parseInt(m[1].slice(4,6),16);
  return Math.min(r,g,b)>238||(Math.max(r,g,b)-Math.min(r,g,b)<18&&Math.max(r,g,b)>90);
}
function rolPorTextoHorario_(texto){
  const n=normalizarNombreHorario_(texto);
  return HORARIOS_ROLES.find(x=>n.indexOf(normalizarNombreHorario_(x.texto))>=0)||null;
}
function mapaColoresHorarios_(libros){
  const mapa={};
  libros.forEach(libro=>libro.hojas.forEach(hoja=>{
    for(let r=0;r<hoja.valores.length;r++){
      const texto=hoja.valores[r].map(x=>String(x||'')).join(' ');
      const rol=rolPorTextoHorario_(texto);if(!rol)continue;
      const color=hoja.colores[r].find(c=>!colorNeutroHorario_(c));
      if(!color)continue;
      const key=normalizarColorHorario_(color);
      if(mapa[key]&&mapa[key]!==rol.nombre)throw new Error('Un mismo color aparece para dos puestos: '+mapa[key]+' y '+rol.nombre+'.');
      mapa[key]=rol.nombre;
    }
  }));
  return mapa;
}
function leerLibroHorario_(file){
  let tempId='';
  try{
    let id=file.getId(),mime=file.getMimeType();
    if(mime!=='application/vnd.google-apps.spreadsheet'){
      const name=file.getName().toLowerCase();
      if(!/\.xlsx$/.test(name))throw new Error('El archivo "'+file.getName()+'" debe ser Google Sheets o .xlsx.');
      const boundary='----HorarioImport'+Utilities.getUuid().replace(/-/g,'');
      const metadata=JSON.stringify({name:'tmp-horario-'+Date.now(),mimeType:'application/vnd.google-apps.spreadsheet'});
      const blob=file.getBlob(),head='--'+boundary+'\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n'+metadata+
        '\r\n--'+boundary+'\r\nContent-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n';
      const bytes=Utilities.newBlob(head).getBytes().concat(blob.getBytes(),Utilities.newBlob('\r\n--'+boundary+'--').getBytes());
      const response=UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart',{
        method:'post',contentType:'multipart/related; boundary='+boundary,
        headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()},payload:bytes,muteHttpExceptions:true
      });
      if(response.getResponseCode()<200||response.getResponseCode()>=300)throw new Error('No se pudo convertir "'+file.getName()+'" a Google Sheets: '+response.getContentText().slice(0,500));
      tempId=String(JSON.parse(response.getContentText()).id||'');
      if(!tempId)throw new Error('Google Drive no devolvió el archivo convertido para "'+file.getName()+'".');
      id=tempId;
    }
    const book=SpreadsheetApp.openById(id);
    return {nombre:file.getName(),hojas:book.getSheets().map(sh=>{
      const range=sh.getDataRange();return {nombre:sh.getName(),valores:range.getValues(),colores:range.getBackgrounds()};
    })};
  }finally{if(tempId)DriveApp.getFileById(tempId).setTrashed(true);}
}
function periodoEnLibroHorario_(libro){
  const texto=normalizarNombreHorario_(libro.hojas.map(h=>h.valores.map(r=>r.join(' ')).join(' ')).join(' '));
  const idx=HORARIOS_MESES.findIndex(m=>texto.indexOf(m)>=0);
  return idx<0?0:idx+1;
}
function fechaUTCHorario_(fecha){
  return fecha.getUTCFullYear()+'-'+('0'+(fecha.getUTCMonth()+1)).slice(-2)+'-'+('0'+fecha.getUTCDate()).slice(-2);
}
function horaNumeroHorario_(v){
  if(typeof v==='number'&&v>=1&&v<=24&&Math.floor(v)===v)return v;
  const m=String(v==null?'':v).trim().match(/^(0?[1-9]|1\d|2[0-4])(?:\.0+)?$/);
  return m?+m[1]:null;
}
function horasFilaHorario_(fila){
  const cols=[],horas=[];let anterior=null;
  fila.forEach((v,i)=>{
    const h=horaNumeroHorario_(v);if(h==null)return;
    let u=h;if(anterior!=null)while(u<anterior)u+=24;
    cols.push(i);horas.push(u);anterior=u;
  });
  return cols.length>=8?{cols,horas}:null;
}
function parsearHoraTextoHorario_(v){
  const m=String(v||'').trim().match(/^([01]?\d|2[0-3]):([0-5]\d)$/);
  return m?+m[1]*60 + +m[2]:null;
}
function filaNombreHorario_(fila,fin){
  for(let i=0;i<fin;i++){const s=String(fila[i]||'').trim();if(s)return s;}
  return '';
}
function esSucursalHorario_(texto){
  const n=normalizarNombreHorario_(texto);
  return n==='TAMULTE'||n==='RUIZ CORTINES'||n==='COUNTRY';
}
function entriesLibroHorario_(libro,roles){
  const out=[];
  libro.hojas.forEach(hoja=>{
    const headers=[];
    hoja.valores.forEach((row,i)=>{const h=horasFilaHorario_(row);if(h)headers.push({fila:i,...h});});
    headers.forEach((header,k)=>{
      const fin=k+1<headers.length?headers[k+1].fila:hoja.valores.length;
      let sucursal='';
      for(let r=header.fila+1;r<fin;r++){
        const fila=hoja.valores[r],name=filaNombreHorario_(fila,header.cols[0]);
        if(!name)continue;
        if(esSucursalHorario_(name)){sucursal=name;continue;}
        const activos=[];
        header.cols.forEach((col,j)=>{
          const color=normalizarColorHorario_(hoja.colores[r][col]);
          if(!colorNeutroHorario_(color)){
            if(!roles[color])throw new Error('Color de puesto sin leyenda en "'+libro.nombre+'" para "'+name+'": '+color+'.');
            activos.push({col,j,rol:roles[color],inicio:header.horas[j]});
          }
        });
        if(!activos.length)continue;
        if(!sucursal)throw new Error('No se pudo identificar la tienda antes de "'+name+'" en "'+libro.nombre+'".');
        const normal=normalizarNombreHorario_(name);
        const sabado=/\(\s*S[AÁ]BADO\s*\)/i.test(name);
        const inicioMin=activos[0].inicio*60;
        const ultima=activos[activos.length-1],finMin=(ultima.inicio+1)*60;
        const expresas=fila.map(parsearHoraTextoHorario_).filter(x=>x!=null);
        const inicio=expresas.length?expresas[0]:inicioMin;
        if(finMin<=inicio||finMin-inicio>16*60)throw new Error('Duración de turno no válida para "'+name+'" en "'+libro.nombre+'".');
        const segmentos=[];
        activos.forEach(a=>{
          const prev=segmentos[segmentos.length-1],a0=a.inicio*60,a1=a0+60;
          if(prev&&prev.puesto===a.rol&&prev.fin===a0)prev.fin=a1;
          else segmentos.push({puesto:a.rol,inicio:a0,fin:a1});
        });
        if(segmentos.length)segmentos[0].inicio=Math.max(segmentos[0].inicio,inicio);
        out.push({nombre:name,nombreNormalizado:normal,sucursal,offset:sabado?-1:0,inicio,fin:finMin,
          puestos:Array.from(new Set(activos.map(x=>x.rol))),segmentos});
      }
    });
  });
  return out;
}
function fechasDomingoAsignadas_(libro,mes){
  const dias={};
  libro.hojas.forEach(hoja=>hoja.valores.forEach((fila,r)=>fila.forEach((v,c)=>{
    let dia=0,mesDato=mes;
    if(v instanceof Date){dia=v.getDate();mesDato=v.getMonth()+1;}
    else{
      const n=normalizarNombreHorario_(v),m=n.match(/^(\d{1,2})\s*[-/ ]\s*([A-Z]+|\d{1,2})$/);
      if(!m)return;
      dia=+m[1];
      if(/^\d+$/.test(m[2]))mesDato=+m[2];
      else{
        const idx=HORARIOS_MESES.findIndex(x=>x.slice(0,3)===m[2].slice(0,3));
        if(idx>=0)mesDato=idx+1;
      }
    }
    if(mesDato!==mes||dia<1||dia>31)return;
    const color=normalizarColorHorario_(hoja.colores[r][c]),hex=color.match(/^#([0-9a-f]{6})$/);
    if(!hex)return;
    const red=parseInt(hex[1].slice(0,2),16),green=parseInt(hex[1].slice(2,4),16),blue=parseInt(hex[1].slice(4,6),16);
    if(red>150&&green<100&&blue<100)dias[dia]=true;
  })));
  const result=Object.keys(dias).map(Number).sort((a,b)=>a-b);
  if(!result.length)throw new Error('No se encontraron domingos asignados en rojo en "'+libro.nombre+'".');
  return result;
}
function idEmpleadoHorario_(nombre,aliasMap,porNombre){
  const key=normalizarNombreHorario_(nombre),alias=aliasMap[key];
  if(alias)return alias;
  const ids=porNombre[key]||[];
  return ids.length===1?ids[0]:'';
}
function mapaAliasHorario_(){
  const sh=hojaAliasHorarios_(),last=sh.getLastRow(),out={};
  if(last>=2)sh.getRange(2,1,last-1,2).getValues().forEach(x=>{
    const key=normalizarNombreHorario_(x[0]),id=String(x[1]||'').trim().toUpperCase();
    if(key&&id)out[key]=id;
  });
  return out;
}
function registrosLibroHorario_(libro,tipo,periodo,mes,roles,aliasMap,porNombre,empleados){
  const entries=entriesLibroHorario_(libro,roles),result=[],dias=[];
  if(tipo==='DOMINGO_EQUIPO1'||tipo==='DOMINGO_EQUIPO2')dias.push.apply(dias,fechasDomingoAsignadas_(libro,mes));
  entries.forEach(e=>{
    const id=idEmpleadoHorario_(e.nombre,aliasMap,porNombre);
    if(!id||!empleados[id])throw new Error('Empleado sin coincidencia: "'+e.nombre+'". Agrega su nombre e ID en la hoja AliasHorarios.');
    const dates=[];
    if(tipo==='L-J'||tipo==='VIERNES'){
      const year=+periodo.slice(0,4),nDias=new Date(Date.UTC(year,mes,0)).getUTCDate();
      for(let d=1;d<=nDias;d++){
        const dow=new Date(Date.UTC(year,mes-1,d)).getUTCDay();
        if(tipo==='L-J'&&dow>=1&&dow<=4||tipo==='VIERNES'&&dow===5)dates.push(d);
      }
    }else dias.forEach(d=>dates.push(d));
    dates.forEach(d=>{
      const y=+periodo.slice(0,4),date=new Date(Date.UTC(y,mes-1,d+e.offset));
      if(tipo.indexOf('DOMINGO_')===0&&new Date(Date.UTC(y,mes-1,d)).getUTCDay()!==0)throw new Error('La fecha '+d+' no cae en domingo para el año '+y+'. Revisa el periodo del archivo.');
      const iso=fechaUTCHorario_(date);
      result.push([periodo,Utilities.parseDate(iso,tz_(),'yyyy-MM-dd'),id,e.sucursal,
        ('0'+Math.floor(e.inicio/60)%24).slice(-2)+':'+('0'+e.inicio%60).slice(-2),'','',
        ('0'+Math.floor(e.fin/60)%24).slice(-2)+':'+('0'+e.fin%60).slice(-2),15,false,
        e.puestos.join(' / '),JSON.stringify(e.segmentos),libro.nombre]);
    });
  });
  return result;
}
function firmaArchivosHorario_(grupo){
  return HORARIOS_TIPOS.map(t=>t+':'+grupo[t].file.getId()+':'+grupo[t].file.getLastUpdated().getTime()).join('|');
}
function sincronizarHorariosDrive_(){
  const lock=LockService.getScriptLock();if(!lock.tryLock(20000))return;
  try{
    const folders=DriveApp.getFoldersByName(HORARIOS_FOLDER);
    if(!folders.hasNext())throw new Error('No existe la carpeta "'+HORARIOS_FOLDER+'" en Google Drive.');
    const folder=folders.next();if(folders.hasNext())throw new Error('Hay más de una carpeta llamada "'+HORARIOS_FOLDER+'".');
    const grupos={},files=folder.getFiles();
    while(files.hasNext()){
      const file=files.next(),meta=clasificarArchivoHorario_(file.getName());if(!meta)continue;
      if(!grupos[meta.periodo])grupos[meta.periodo]={};
      const old=grupos[meta.periodo][meta.tipo];
      if(!old||file.getLastUpdated()>old.file.getLastUpdated())grupos[meta.periodo][meta.tipo]={file};
    }
    Object.keys(grupos).sort().forEach(periodo=>{
      const grupo=grupos[periodo],faltan=HORARIOS_TIPOS.filter(t=>!grupo[t]);
      const anterior=filaEstadoHorario_(periodo),activa=!!(anterior&&anterior.v[2]===true);
      if(faltan.length){
        guardarEstadoHorario_(periodo,'PENDIENTE',activa,anterior?anterior.v[4]:'','Faltan archivos: '+faltan.join(', ')+'.');
        return;
      }
      const firma=firmaArchivosHorario_(grupo);
      if(anterior&&anterior.v[2]===true&&String(anterior.v[4])===firma)return;
      try{
        const libros={};
        HORARIOS_TIPOS.forEach(t=>{libros[t]=leerLibroHorario_(grupo[t].file);});
        const mes=+periodo.slice(5,7);
        HORARIOS_TIPOS.forEach(t=>{
          const encontrado=periodoEnLibroHorario_(libros[t]);
          if(encontrado!==mes)throw new Error('El nombre del archivo indica '+periodo+', pero no se pudo confirmar ese mes en "'+grupo[t].file.getName()+'".');
        });
        const roles=mapaColoresHorarios_(HORARIOS_TIPOS.map(t=>libros[t]));
        if(!Object.keys(roles).length)throw new Error('No se pudieron leer los colores de puestos. Sube las hojas conservando el formato.');
        const empleados=empMap_(),porNombre={};
        Object.keys(empleados).forEach(id=>{
          const key=normalizarNombreHorario_(empleados[id].n);if(!porNombre[key])porNombre[key]=[];porNombre[key].push(id);
        });
        const aliasMap=mapaAliasHorario_(),rows=[];
        HORARIOS_TIPOS.forEach(t=>rows.push.apply(rows,registrosLibroHorario_(libros[t],t,periodo,mes,roles,aliasMap,porNombre,empleados)));
        const vistos={};
        rows.forEach(x=>{
          const key=x[2]+'|'+fk_(x[1]);
          if(vistos[key])throw new Error('Hay más de un turno para el mismo empleado y fecha: '+x[2]+' '+fk_(x[1])+'.');
          vistos[key]=true;
        });
        if(!rows.length)throw new Error('No se encontraron turnos coloreados para el periodo '+periodo+'.');
        const sh=hojaHorariosMensuales_(),last=sh.getLastRow(),versionados=rows.map(x=>x.concat(firma));
        sh.getRange(last+1,1,versionados.length,HORARIOS_MES_HEADERS.length).setValues(versionados);
        const count=Object.keys(vistos).length;
        guardarEstadoHorario_(periodo,'ACTIVO',true,firma,count+' turnos importados; '+Object.keys(roles).length+' puestos reconocidos.');
        audit_('sistema','IMPORTAR_HORARIO_MENSUAL','','',periodo+'; '+count+' turnos; '+firma);
      }catch(err){
        guardarEstadoHorario_(periodo,'ERROR',activa,anterior?anterior.v[4]:'',String(err&&err.message||err));
        console.error('Importación de horarios '+periodo+': '+String(err&&err.stack||err));
      }
    });
    const props=PropertiesService.getScriptProperties();
    props.setProperty('HORARIOS_SCAN_AT',new Date().toISOString());props.deleteProperty('HORARIOS_SCAN_ERROR');
  }catch(err){
    PropertiesService.getScriptProperties().setProperty('HORARIOS_SCAN_ERROR',String(err&&err.message||err));
    console.error('Error al revisar la carpeta de horarios: '+String(err&&err.stack||err));
    throw err;
  }finally{lock.releaseLock();}
}

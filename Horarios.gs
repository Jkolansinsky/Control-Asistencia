const HORARIOS_MES_HEADERS=['PERIODO','FECHA','ID','SUCURSAL','ENTRADA','SALIDA_COMIDA','ENTRADA_COMIDA','SALIDA','TOLERANCIA_MIN','COMIDA_CUENTA','PUESTO','SEGMENTOS_JSON','ARCHIVO','FIRMA'];
const HORARIOS_IMPORT_HEADERS=['PERIODO','ESTADO','ACTIVA','ACTUALIZADO','FIRMA','DETALLE'];
const HORARIOS_ALIAS_HEADERS=['NOMBRE_DOCUMENTO','ID_EMPLEADO'];
const HORARIOS_MES_SHEET='Horarios Empleados';
const HORARIOS_MES_LEGACY_SHEET='HorariosMensuales';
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

function encabezadosHojaHorariosMensualesValidos_(sh){
  if(sh.getMaxColumns()<HORARIOS_MES_HEADERS.length-1)return false;
  const headers=sh.getRange(1,1,1,Math.min(sh.getMaxColumns(),HORARIOS_MES_HEADERS.length)).getDisplayValues()[0];
  return HORARIOS_MES_HEADERS.slice(0,HORARIOS_MES_HEADERS.length-1).every((x,i)=>String(headers[i]||'').trim()===x)&&
    (!headers[HORARIOS_MES_HEADERS.length-1]||String(headers[HORARIOS_MES_HEADERS.length-1]).trim()===HORARIOS_MES_HEADERS[HORARIOS_MES_HEADERS.length-1]);
}
function prepararHojaHorariosMensuales_(sh){
  if(sh.getMaxColumns()<HORARIOS_MES_HEADERS.length)
    sh.insertColumnsAfter(sh.getMaxColumns(),HORARIOS_MES_HEADERS.length-sh.getMaxColumns());
  if(String(sh.getRange(1,HORARIOS_MES_HEADERS.length).getDisplayValue()||'').trim()!==HORARIOS_MES_HEADERS[HORARIOS_MES_HEADERS.length-1])
    sh.getRange(1,HORARIOS_MES_HEADERS.length).setValue(HORARIOS_MES_HEADERS[HORARIOS_MES_HEADERS.length-1]);
  const last=sh.getLastRow();
  if(last>=2){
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
function hojaHorariosMensuales_(estricto){
  const ss=ss_();let sh=ss.getSheetByName(HORARIOS_MES_SHEET),legacy=ss.getSheetByName(HORARIOS_MES_LEGACY_SHEET);
  if(!sh&&legacy){
    if(!encabezadosHojaHorariosMensualesValidos_(legacy))
      throw new Error('No se pudo migrar HorariosMensuales: sus encabezados no coinciden con el formato esperado.');
    legacy.setName(HORARIOS_MES_SHEET);sh=legacy;legacy=null;
  }
  if(!sh){
    sh=ss.insertSheet(HORARIOS_MES_SHEET);
    sh.getRange(1,1,1,HORARIOS_MES_HEADERS.length).setValues([HORARIOS_MES_HEADERS]);
    sh.setFrozenRows(1);
  }
  if(sh.getLastRow()===0){
    if(sh.getMaxColumns()<HORARIOS_MES_HEADERS.length)
      sh.insertColumnsAfter(sh.getMaxColumns(),HORARIOS_MES_HEADERS.length-sh.getMaxColumns());
    sh.getRange(1,1,1,HORARIOS_MES_HEADERS.length).setValues([HORARIOS_MES_HEADERS]);
    sh.setFrozenRows(1);
  }
  if(sh.getMaxColumns()<HORARIOS_MES_HEADERS.length){
    if(encabezadosHojaHorariosMensualesValidos_(sh))sh.insertColumnsAfter(sh.getMaxColumns(),HORARIOS_MES_HEADERS.length-sh.getMaxColumns());
    else if(!estricto&&legacy&&encabezadosHojaHorariosMensualesValidos_(legacy)){
      console.error('La pestaña "'+HORARIOS_MES_SHEET+'" tiene menos columnas; se conserva temporalmente HorariosMensuales para no interrumpir la checada.');
      return prepararHojaHorariosMensuales_(legacy);
    }
    else throw new Error('La pestaña "'+HORARIOS_MES_SHEET+'" tiene menos columnas que el formato esperado. No se modificaron sus datos.');
  }
  if(!encabezadosHojaHorariosMensualesValidos_(sh)){
    if(!estricto&&legacy&&encabezadosHojaHorariosMensualesValidos_(legacy)){
      console.error('La pestaña "'+HORARIOS_MES_SHEET+'" tiene encabezados distintos; se conserva temporalmente HorariosMensuales para no interrumpir la checada.');
      return prepararHojaHorariosMensuales_(legacy);
    }
    throw new Error('La pestaña "'+HORARIOS_MES_SHEET+'" existe con encabezados distintos. No se modificaron sus datos.');
  }
  if(legacy&&legacy.getLastRow()>=2){
    if(!encabezadosHojaHorariosMensualesValidos_(legacy))
      throw new Error('HorariosMensuales existe con encabezados distintos; no se mezclaron los datos.');
    prepararHojaHorariosMensuales_(legacy);
    const oldRows=legacy.getRange(2,1,legacy.getLastRow()-1,HORARIOS_MES_HEADERS.length).getValues();
    const last=sh.getLastRow(),current=last>=2?sh.getRange(2,1,last-1,HORARIOS_MES_HEADERS.length).getValues():[];
    const keys={};
    current.forEach(row=>{keys[String(row[0])+'|'+fk_(row[1])+'|'+String(row[2]).trim().toUpperCase()+'|'+String(row[13]||'')]=true;});
    const missing=oldRows.filter(row=>{
      const key=String(row[0])+'|'+fk_(row[1])+'|'+String(row[2]).trim().toUpperCase()+'|'+String(row[13]||'');
      if(keys[key])return false;keys[key]=true;return true;
    });
    if(missing.length)sh.getRange(sh.getLastRow()+1,1,missing.length,HORARIOS_MES_HEADERS.length).setValues(missing);
  }
  return prepararHojaHorariosMensuales_(sh);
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
      return {activo:true,horario};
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
      const range=sh.getDataRange();return {nombre:sh.getName(),valores:range.getValues(),colores:range.getBackgrounds(),texto:range.getDisplayValues()};
    })};
  }finally{if(tempId)DriveApp.getFileById(tempId).setTrashed(true);}
}
function mesTextoHorario_(texto){
  const normalizado=normalizarNombreHorario_(texto);
  return HORARIOS_MESES.findIndex(m=>normalizado.indexOf(m)>=0)+1;
}
function periodoEnLibroHorario_(libro,nombreArchivo){
  const texto=normalizarNombreHorario_(libro.hojas.map(h=>h.valores.map(r=>r.join(' ')).join(' ')).join(' '));
  const mesContenido=mesTextoHorario_(texto);
  return mesTextoHorario_(nombreArchivo||'')||mesContenido;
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
function entriesLibroHorario_(libro,roles,sucursalLimite){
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
        if(sucursalLimite&&normalizarNombreHorario_(sucursal)!==normalizarNombreHorario_(sucursalLimite))continue;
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
function textoHorarioSeguro_(value,limite){
  let text=String(value==null?'':value).trim();
  if(/^[=+\-@]/.test(text))text="'"+text;
  return text.slice(0,limite||500);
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
function registrosLibroHorario_(libro,tipo,periodo,mes,roles,aliasMap,porNombre,empleados,sucursalLimite){
  const entries=entriesLibroHorario_(libro,roles,sucursalLimite),result=[],dias=[];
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
function validarAccesoHorariosMensuales_(p,accion){
  if(p.rol!=='admin'&&p.rol!=='gerente')throw new ApiError('AUTH_ADMIN','Sin permiso para '+accion+' horarios.');
}
function periodoHorarioValido_(periodo){return /^20\d{2}-(0[1-9]|1[0-2])$/.test(String(periodo||''));}
function valorHorarioMensual_(row){
  const out=row.slice(0,13);
  out[0]=String(out[0]||'');
  out[1]=fk_(out[1]);
  [4,5,6,7].forEach(i=>{out[i]=out[i]?horaLimpieza_(out[i]).slice(0,5):'';});
  out[2]=String(out[2]||'').trim().toUpperCase();
  out[3]=String(out[3]||'').trim();
  out[8]=Number(out[8])||0;
  out[9]=out[9]===true||String(out[9]).trim().toLowerCase()==='true';
  out[10]=String(out[10]||'').trim();
  out[11]=String(out[11]||'[]');
  out[12]=String(out[12]||'');
  return out;
}
function horariosMensualesListar_(r,p){
  validarAccesoHorariosMensuales_(p,'consultar');
  const periodo=String(r.periodo||'').trim();
  if(periodo&&!periodoHorarioValido_(periodo))throw new ApiError('BAD','El mes debe tener formato AAAA-MM.');
  if(r.soloEncabezados===true)return {pestana:HORARIOS_MES_SHEET,encabezados:HORARIOS_MES_HEADERS.slice(0,13),registros:[]};
  const sh=hojaHorariosMensuales_(true),estadoSh=hojaImportacionesHorarios_(),estados={};
  if(estadoSh.getLastRow()>=2)estadoSh.getRange(2,1,estadoSh.getLastRow()-1,HORARIOS_IMPORT_HEADERS.length).getValues().forEach(row=>{
    if(row[2]===true)estados[String(row[0])]=String(row[4]||'');
  });
  const empleados=empMap_(),registros=[];
  if(sh.getLastRow()>=2)sh.getRange(2,1,sh.getLastRow()-1,HORARIOS_MES_HEADERS.length).getValues().forEach(row=>{
    const mes=String(row[0]||''),id=String(row[2]||'').trim().toUpperCase();
    if(!Object.prototype.hasOwnProperty.call(estados,mes)||String(row[13]||'')!==estados[mes]||(periodo&&mes!==periodo))return;
    const datos=valorHorarioMensual_(row);
    if(p.rol==='gerente'&&normalizarNombreHorario_(datos[3])!==normalizarNombreHorario_(p.suc))return;
    registros.push({valores:datos,nombre:empleados[id]?empleados[id].n:id});
  });
  registros.sort((a,b)=>a.valores[0].localeCompare(b.valores[0])||a.valores[1].localeCompare(b.valores[1])||
    a.valores[3].localeCompare(b.valores[3])||a.nombre.localeCompare(b.nombre));
  return {pestana:HORARIOS_MES_SHEET,encabezados:HORARIOS_MES_HEADERS.slice(0,13),registros};
}
function horariosMensualesPorEmpleado_(){
  const sh=hojaHorariosMensuales_(),estadoSh=hojaImportacionesHorarios_(),periodos={},dias={};
  if(estadoSh.getLastRow()>=2)estadoSh.getRange(2,1,estadoSh.getLastRow()-1,HORARIOS_IMPORT_HEADERS.length).getValues().forEach(row=>{
    if(row[2]===true)periodos[String(row[0])]=String(row[4]||'');
  });
  if(sh.getLastRow()>=2)sh.getRange(2,1,sh.getLastRow()-1,HORARIOS_MES_HEADERS.length).getValues().forEach(row=>{
    const periodo=String(row[0]||''),id=String(row[2]||'').trim().toUpperCase(),fecha=fk_(row[1]);
    if(!Object.prototype.hasOwnProperty.call(periodos,periodo)||String(row[13]||'')!==periodos[periodo]||!id||!fechaISOValida_(fecha))return;
    if(!dias[id])dias[id]={};
    dias[id][fecha]={entrada:horaTxt_(row[4]),salida:horaTxt_(row[7]),vigenteDesde:periodo+'-01',periodo};
  });
  return {periodos,dias};
}
function firmaDatosHorario_(valor){
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,JSON.stringify(valor)));
}
function filasHorarioMensualImportadas_(r){
  if(r.spreadsheetId){
    const match=String(r.spreadsheetId).match(/[-\w]{20,}/);
    if(!match)throw new ApiError('BAD','La URL o el ID de Google Sheets no es válido.');
    const book=SpreadsheetApp.openById(match[0]),sheet=book.getSheetByName(HORARIOS_MES_SHEET);
    if(!sheet)throw new ApiError('BAD','El Google Sheets no contiene la pestaña "'+HORARIOS_MES_SHEET+'".');
    return {valores:sheet.getDataRange().getValues(),firma:firmaDatosHorario_(sheet.getDataRange().getDisplayValues())};
  }
  const name=String(r.fileName||'').trim(),encoded=String(r.fileBase64||'');
  if(!name||!encoded)throw new ApiError('BAD','Selecciona un CSV, TSV o Excel exportado de la pestaña Horarios Empleados.');
  if(encoded.length>6000000)throw new ApiError('BAD','El archivo supera el límite de 4.5 MB.');
  let bytes;
  try{bytes=Utilities.base64Decode(encoded);}catch(e){throw new ApiError('BAD','No se pudo leer el archivo enviado.');}
  let values;
  if(/\.xlsx$/i.test(name)){
    let file=null;
    try{
      file=DriveApp.createFile(Utilities.newBlob(bytes,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',name));
      const book=leerLibroHorario_(file),sheet=book.hojas.find(x=>x.nombre===HORARIOS_MES_SHEET);
      if(!sheet)throw new ApiError('BAD','El Excel debe incluir la pestaña "'+HORARIOS_MES_SHEET+'".');
      values=sheet.valores;
    }finally{if(file)file.setTrashed(true);}
  }else{
    if(!/\.(csv|tsv)$/i.test(name))throw new ApiError('BAD','Usa un archivo CSV, TSV o Excel .xlsx exportado de Horarios Empleados.');
    const text=Utilities.newBlob(bytes).getDataAsString('UTF-8').replace(/^\uFEFF/,'');
    values=Utilities.parseCsv(text,/\.tsv$/i.test(name)?'\t':',');
  }
  return {valores:values,firma:firmaDatosHorario_(values)};
}
function validarFilasHorarioMensual_(values,defaultPeriod,p){
  if(!Array.isArray(values)||values.length<2)throw new ApiError('BAD','El archivo no contiene registros de horarios.');
  if(values.length>20001)throw new ApiError('BAD','La importación admite hasta 20,000 registros.');
  const headers=values[0].map(normalizarEncabezadoHorario_),indexes={};
  headers.forEach((x,i)=>{if(x)indexes[x]=i;});
  const required=HORARIOS_MES_HEADERS.slice(0,13).map(normalizarEncabezadoHorario_);
  if(required.some(x=>indexes[x]==null))throw new ApiError('BAD','Los encabezados no corresponden a una exportación de Horarios Empleados.');
  const empleados=empMap_(),seen={},items=[];
  for(let i=1;i<values.length;i++){
    const source=values[i];
    if(!source.some(x=>String(x==null?'':x).trim()))continue;
    const get=header=>source[indexes[normalizarEncabezadoHorario_(header)]];
    const periodo=String(get('PERIODO')||defaultPeriod||'').trim();
    const fecha=fechaHorarioImportada_(get('FECHA'),'');
    const id=String(get('ID')||'').trim().toUpperCase(),sucursal=String(get('SUCURSAL')||'').trim();
    if(!periodoHorarioValido_(periodo))throw new ApiError('BAD','Periodo inválido en fila '+(i+1)+'.');
    if(!fechaISOValida_(fecha))throw new ApiError('BAD','Fecha inválida en fila '+(i+1)+'.');
    if(fecha.slice(0,7)!==periodo){
      const previous=new Date(Date.UTC(+periodo.slice(0,4),+periodo.slice(5,7)-1,0));
      const previousDate=fechaUTCHorario_(previous);
      if(fecha!==previousDate||new Date(Date.UTC(+periodo.slice(0,4),+periodo.slice(5,7)-1,1)).getUTCDay()!==0)
        throw new ApiError('BAD','La fecha de la fila '+(i+1)+' no pertenece al periodo indicado.');
    }
    if(!/^[A-Z0-9]{3,12}$/.test(id)||!empleados[id])throw new ApiError('NO_EMP','ID de empleado inválido o inexistente en fila '+(i+1)+'.');
    if(!sucursal)throw new ApiError('BAD','Falta la sucursal en fila '+(i+1)+'.');
    if(p.rol==='gerente'&&normalizarNombreHorario_(sucursal)!==normalizarNombreHorario_(p.suc))
      throw new ApiError('AUTH_ADMIN','La fila '+(i+1)+' contiene una sucursal fuera de tu alcance.');
    const entrada=horaLimpieza_(get('ENTRADA')),salida=horaLimpieza_(get('SALIDA'));
    if(!/^([01]\d|2[0-3]):[0-5]\d(?::[0-5]\d)?$/.test(entrada)||!/^([01]\d|2[0-3]):[0-5]\d(?::[0-5]\d)?$/.test(salida)||entrada.slice(0,5)===salida.slice(0,5))
      throw new ApiError('BAD','Entrada o salida inválida en fila '+(i+1)+'.');
    const salidaComida=horaLimpieza_(get('SALIDA_COMIDA')),entradaComida=horaLimpieza_(get('ENTRADA_COMIDA'));
    if(!!salidaComida!==!!entradaComida||
      salidaComida&&!/^([01]\d|2[0-3]):[0-5]\d(?::[0-5]\d)?$/.test(salidaComida)||
      entradaComida&&!/^([01]\d|2[0-3]):[0-5]\d(?::[0-5]\d)?$/.test(entradaComida))
      throw new ApiError('BAD','El horario de comida está incompleto o es inválido en fila '+(i+1)+'.');
    const tolerancia=Number(get('TOLERANCIA_MIN')||0);
    if(!isFinite(tolerancia)||tolerancia<0||tolerancia>240)throw new ApiError('BAD','Tolerancia inválida en fila '+(i+1)+'.');
    const countValue=String(get('COMIDA_CUENTA')||'').trim().toLowerCase(),comidaCuenta=get('COMIDA_CUENTA')===true||countValue==='true'||countValue==='1'||countValue==='si'||countValue==='sí';
    const segmentosText=String(get('SEGMENTOS_JSON')||'').trim()||'[]';let segmentos;
    try{segmentos=JSON.parse(segmentosText);}catch(e){throw new ApiError('BAD','Segmentos inválidos en fila '+(i+1)+'.');}
    if(!Array.isArray(segmentos)||segmentos.some(x=>!x||typeof x.puesto!=='string'||!isFinite(+x.inicio)||!isFinite(+x.fin)||+x.inicio<0||+x.fin<=+x.inicio))
      throw new ApiError('BAD','Segmentos inválidos en fila '+(i+1)+'.');
    const key=periodo+'|'+id+'|'+fecha;
    if(seen[key])throw new ApiError('BAD','Hay más de un turno para el mismo empleado y fecha en la fila '+(i+1)+'.');
    seen[key]=true;
    items.push([periodo,Utilities.parseDate(fecha,tz_(),'yyyy-MM-dd'),id,textoHorarioSeguro_(sucursal,100),entrada.slice(0,5),
      salidaComida?salidaComida.slice(0,5):'',entradaComida?entradaComida.slice(0,5):'',salida.slice(0,5),
      tolerancia,comidaCuenta,textoHorarioSeguro_(get('PUESTO'),120),JSON.stringify(segmentos),textoHorarioSeguro_(get('ARCHIVO')||'Importación',200)]);
  }
  if(!items.length)throw new ApiError('BAD','No se encontraron registros de horarios para importar.');
  return items;
}
function publicarHorariosMensuales_(items,p,firma,reemplazoCompleto){
  const porPeriodo={};
  items.forEach(row=>{if(!porPeriodo[row[0]])porPeriodo[row[0]]=[];porPeriodo[row[0]].push(row);});
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const sh=hojaHorariosMensuales_(true),emp=empMap_();let reemplazados=0;
    Object.keys(porPeriodo).sort().forEach(periodo=>{
      const incoming=porPeriodo[periodo],estado=filaEstadoHorario_(periodo),last=sh.getLastRow();
      const all=last>=2?sh.getRange(2,1,last-1,HORARIOS_MES_HEADERS.length).getValues():[];
      const current=estado&&estado.v[2]===true?all.filter(row=>String(row[0])===periodo&&String(row[13])===String(estado.v[4])):[];
      if(estado&&estado.v[2]===true&&String(estado.v[4])===firma){reemplazados+=incoming.length;return;}
      const branches={};
      if(p.rol==='gerente')branches[normalizarNombreHorario_(p.suc)]=true;
      else if(reemplazoCompleto){
        Object.keys(emp).forEach(id=>{if(emp[id].s)branches[normalizarNombreHorario_(emp[id].s)]=true;});
        incoming.forEach(row=>{branches[normalizarNombreHorario_(row[3])]=true;});
      }else incoming.forEach(row=>{branches[normalizarNombreHorario_(row[3])]=true;});
      const preserved=current.filter(row=>!branches[normalizarNombreHorario_(row[3])]).map(row=>row.slice(0,13));
      const version=preserved.concat(incoming);
      const keys={};
      version.forEach(row=>{
        const key=String(row[2]).trim().toUpperCase()+'|'+fk_(row[1]);
        if(keys[key])throw new ApiError('BAD','El periodo '+periodo+' contiene más de un turno para '+key+'.');
        keys[key]=true;
      });
      if(!incoming.length)throw new ApiError('BAD','No hay turnos para publicar en '+periodo+'.');
      const stored=version.map(row=>row.concat(firma));
      sh.getRange(sh.getLastRow()+1,1,stored.length,HORARIOS_MES_HEADERS.length).setValues(stored);
      guardarEstadoHorario_(periodo,'ACTIVO',true,firma,stored.length+' turnos importados desde Horarios y turnos.');
      audit_(p.u,'IMPORTAR_HORARIO_MENSUAL','','',periodo+'; '+incoming.length+' turnos; '+firma);
      reemplazados+=incoming.length;
    });
    return reemplazados;
  }finally{lock.releaseLock();}
}
function horariosMensualesImportar_(r,p){
  validarAccesoHorariosMensuales_(p,'importar');
  const periodDefault=String(r.periodo||'').trim();
  if(periodDefault&&!periodoHorarioValido_(periodDefault))throw new ApiError('BAD','El mes debe tener formato AAAA-MM.');
  const imported=filasHorarioMensualImportadas_(r);
  const items=validarFilasHorarioMensual_(imported.valores,periodDefault,p);
  const byPeriod={};items.forEach(row=>{byPeriod[row[0]]=true;});
  const firma=firmaDatosHorario_([imported.firma,items.map(row=>row.slice(0,13).map(String))]);
  const count=publicarHorariosMensuales_(items,p,firma,true);
  return {importados:count,periodos:Object.keys(byPeriod).sort(),pestana:HORARIOS_MES_SHEET};
}
function tipoPorTextoPlantillaHorario_(text){
  if(/EQUIPO\s*1\s+DOMINGO|DOMINGO\s+EQUIPO\s*1/.test(text))return 'DOMINGO_EQUIPO1';
  if(/EQUIPO\s*2\s+DOMINGO|DOMINGO\s+EQUIPO\s*2/.test(text))return 'DOMINGO_EQUIPO2';
  if(text.indexOf('VIERNES')>=0)return 'VIERNES';
  if(text.indexOf('LUNES A JUEVES')>=0||/\bL J\b/.test(text))return 'L-J';
  return '';
}
function tipoPlantillaHorario_(libro,nombreArchivo){
  const text=normalizarNombreHorario_(libro.hojas.map(hoja=>hoja.valores.slice(0,5).map(row=>row.join(' ')).join(' ')).join(' '));
  return tipoPorTextoPlantillaHorario_(text)||
    tipoPorTextoPlantillaHorario_(normalizarNombreHorario_(nombreArchivo||''));
}
function columnasHorarioUnico_(row){
  const groups=[];let g=null;
  row.forEach((value,index)=>{
    if(index<2)return;
    const text=normalizarNombreHorario_(value);
    if(text==='L J'||text==='LUNES A JUEVES'){g={lunesJueves:index,viernes:-1,sabado:-1,domingos:[]};groups.push(g);}
    else if(!g)return;
    else if(text==='V'||text==='VIERNES')g.viernes=index;
    else if(text==='S'||text==='SABADO')g.sabado=index;
    else if(text==='D'||/^D\s/.test(text))g.domingos.push(index);
  });
  groups.forEach((item,i)=>item.fin=i+1<groups.length?groups[i+1].lunesJueves:row.length);
  const found=groups.filter(x=>x.viernes>=0&&x.sabado>=0&&x.domingos.length>=2);
  return found.length?found:null;
}
// Elige el bloque de columnas cuyo título corresponde al mes (ignora meses anteriores, aunque estén ocultos).
function bloqueMesHorarioUnico_(values,month){
  const first=values.findIndex(row=>!!columnasHorarioUnico_(row));
  if(first<0)return null;
  const groups=columnasHorarioUnico_(values[first]);
  const titled=groups.map(g=>({g,mes:mesTextoHorario_(values.slice(0,first).map(row=>row.slice(g.lunesJueves,g.fin).join(' ')).join(' '))}));
  const match=titled.filter(x=>x.mes===month).pop()||(groups.length===1&&!titled[0].mes?titled[0]:null);
  return match?match.g:null;
}
// Devuelve 0 si el primer domingo del mes usa el primer bloque dominical (equipo 1), 1 si usa el segundo.
function primerDomingoHorarioUnico_(values,periodo,eleccion){
  if(eleccion==='1'||eleccion==='2')return +eleccion-1;
  const year=+periodo.slice(0,4),month=+periodo.slice(5,7);
  const day=1+(7-new Date(Date.UTC(year,month-1,1)).getUTCDay())%7;
  const abbr=HORARIOS_MESES[month-1].slice(0,3);
  const isDate=v=>new RegExp('^0?'+day+' ('+abbr+'[A-Z]*|0?'+month+')( \\d+)?$').test(normalizarNombreHorario_(v));
  for(let i=0;i<values.length;i++){
    const title=normalizarNombreHorario_(values[i].join(' ')).match(/DESCANSO DE DOMINGO EQUIPO ([12])/);
    if(!title)continue;
    for(let j=i+1;j<Math.min(i+5,values.length-1);j++){
      const col=values[j].findIndex(isDate);
      if(col<0)continue;
      const rests=/DESCANSO/.test(normalizarNombreHorario_(values[j+1][col]));
      // El equipo del rol trabaja o descansa; el bloque 0 es el domingo del equipo 1.
      return (+title[1]===2)===rests?0:1;
    }
  }
  throw new ApiError('BAD','No encontré el rol de descanso de '+periodo+' en la hoja. Elige qué bloque dominical trabaja el primer domingo.');
}
function horaMinutosHorarioUnico_(value,allow24){
  const text=horaLimpieza_(value),match=String(text||'').trim().match(/^([01]?\d|2[0-4]):([0-5]\d)(?::([0-5]\d))?$/);
  if(!match)return null;
  const hour=+match[1],minute=+match[2];
  if(hour===24&&(!allow24||minute!==0||+(match[3]||0)!==0))return null;
  return hour*60+minute;
}
function horarioParHorarioUnico_(row,index,rowNumber){
  const first=String(row[index]||'').trim(),second=String(row[index+1]||'').trim();
  const rest=value=>!value||/^(X{2,}|-+|N\/A)$/i.test(value);
  if(rest(first)&&rest(second))return null;
  const start=horaMinutosHorarioUnico_(first,false),end=horaMinutosHorarioUnico_(second,true);
  if(start==null||end==null)throw new ApiError('BAD','Horas incompletas o inválidas en la fila '+rowNumber+': "'+first+' - '+second+'". Usa HH:MM; XXXX significa descanso.');
  let duration=end-start;
  if(duration<=0)duration+=1440;
  if(duration>16*60)throw new ApiError('BAD','El turno supera 16 horas en la fila '+rowNumber+'.');
  const toText=minutes=>('0'+Math.floor((minutes%1440)/60)).slice(-2)+':'+('0'+(minutes%60)).slice(-2);
  return {entrada:toText(start),salida:toText(end)};
}
function horarioUnicoLibro_(r,month){
  let hojas;
  const encoded=String(r.fileBase64||'');
  if(encoded){
    const name=String(r.fileName||'').trim();
    if(!/\.xlsx$/i.test(name)||name.length>200)throw new ApiError('BAD','El archivo debe ser Excel .xlsx.');
    if(encoded.length>6000000)throw new ApiError('BAD','El archivo supera el límite de 4.5 MB.');
    let file=null;
    try{
      file=DriveApp.createFile(Utilities.newBlob(Utilities.base64Decode(encoded),'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',name));
      hojas=leerLibroHorario_(file).hojas.map(h=>({nombre:h.nombre,values:h.texto}));
    }catch(e){throw new ApiError('BAD','No se pudo leer el archivo: '+e.message);}
    finally{if(file)file.setTrashed(true);}
  }else{
    const raw=String(r.spreadsheetUrl||'').trim(),idMatch=raw.match(/[-\w]{20,}/),gidMatch=raw.match(/[?&#]gid=(\d+)/);
    if(!idMatch)throw new ApiError('BAD','Selecciona un archivo .xlsx o pega una URL de Google Sheets válida.');
    let sheets=SpreadsheetApp.openById(idMatch[0]).getSheets();
    if(gidMatch)sheets=sheets.filter(item=>item.getSheetId()===Number(gidMatch[1]));
    hojas=sheets.map(item=>({nombre:item.getName(),values:item.getDataRange().getDisplayValues()}));
  }
  const candidates=hojas.filter(h=>!!bloqueMesHorarioUnico_(h.values,month));
  if(candidates.length!==1)throw new ApiError('BAD',candidates.length?
    'Hay varias pestañas con horario de ese mes. Deja solo una o usa la URL con gid.':
    'No encontré un horario de ese mes con las columnas L-J, V, S y dos domingos. Revisa el mes seleccionado y el título de la hoja.');
  return candidates[0];
}
function filasHorarioUnico_(values,periodo,p,eleccion,avisos){
  if(!values.length)throw new ApiError('BAD','La pestaña de Google Sheets está vacía.');
  const month=+periodo.slice(5,7),block=bloqueMesHorarioUnico_(values,month);
  if(!block)throw new ApiError('BAD','No encontré el horario de '+periodo+' en la pestaña.');
  const primero=primerDomingoHorarioUnico_(values,periodo,eleccion),errores=[];
  const employees=empMap_(),employeesByName={},branches={TAMULTE:true,'RUIZ CORTINES':true,COUNTRY:true};
  Object.keys(employees).forEach(id=>{
    const name=normalizarNombreHorario_(employees[id].n);
    if(!employeesByName[name])employeesByName[name]=[];
    employeesByName[name].push(id);
    const branch=normalizarNombreHorario_(employees[id].s);
    if(branch)branches[branch]=true;
  });
  const aliases=mapaAliasHorario_(),items=[],seen={};
  let branch='';
  function addShift(id,name,store,date,shift,type,rowNumber){
    if(!shift)return;
    if(p.rol==='gerente'&&normalizarNombreHorario_(store)!==normalizarNombreHorario_(p.suc))return;
    const key=id+'|'+date;
    if(seen[key])throw new ApiError('BAD','Hay más de un turno para '+name+' el '+date+'. Revisa las columnas de la plantilla.');
    seen[key]=true;
    items.push([periodo,Utilities.parseDate(date,tz_(),'yyyy-MM-dd'),id,textoHorarioSeguro_(store,100),
      shift.entrada,'','',shift.salida,15,false,'',JSON.stringify([]),
      textoHorarioSeguro_('Google Sheets · '+type,200)]);
  }
  for(let rowIndex=0;rowIndex<values.length;rowIndex++){
    const row=values[rowIndex],first=String(row[0]||'').trim(),normalizedFirst=normalizarNombreHorario_(first);
    if(normalizedFirst==='OBSERVACIONES')break; // debajo solo hay notas y el rol de descansos
    if(branches[normalizedFirst])branch=first;
    if(normalizedFirst==='TIENDA'||normalizedFirst==='SUCURSALES')continue;
    if(columnasHorarioUnico_(row))continue;
    if(!values.slice(0,rowIndex).some(columnasHorarioUnico_)||!first||branches[normalizedFirst])continue;
    const c=block,pairs=[
      {index:c.lunesJueves,kind:'L-J'},
      {index:c.viernes,kind:'VIERNES'},
      {index:c.sabado,kind:'SABADO'},
      {index:c.domingos[0],kind:'DOMINGO_EQUIPO1'},
      {index:c.domingos[1],kind:'DOMINGO_EQUIPO2'}
    ];
    const shifts=pairs.map(item=>{
      try{return {kind:item.kind,shift:horarioParHorarioUnico_(row,item.index,rowIndex+1)};}
      catch(e){errores.push(e.message);return {kind:item.kind,shift:null};}
    });
    if(!shifts.some(item=>item.shift))continue;
    if(!branch)throw new ApiError('BAD','No se pudo determinar la sucursal del empleado "'+first+'" en la fila '+(rowIndex+1)+'.');
    if(p.rol==='gerente'&&normalizarNombreHorario_(branch)!==normalizarNombreHorario_(p.suc))continue;
    const nameKey=normalizarNombreHorario_(first),matches=employeesByName[nameKey]||[];
    const id=aliases[nameKey]||(matches.length===1?matches[0]:'');
    if(!id||!employees[id]){avisos.push(first);continue;}
    const year=+periodo.slice(0,4),daysInMonth=new Date(Date.UTC(year,month,0)).getUTCDate();
    shifts.forEach(item=>{
      if(!item.shift)return;
      if(item.kind==='L-J'||item.kind==='VIERNES'||item.kind==='SABADO'){
        const targetDay=item.kind==='L-J'?[1,2,3,4]:[item.kind==='VIERNES'?5:6];
        for(let day=1;day<=daysInMonth;day++){
          if(targetDay.indexOf(new Date(Date.UTC(year,month-1,day)).getUTCDay())>=0)
            addShift(id,first,branch,fechaUTCHorario_(new Date(Date.UTC(year,month-1,day))),item.shift,item.kind,rowIndex+1);
        }
      }else{
        let sundayNumber=0;
        for(let day=1;day<=daysInMonth;day++){
          if(new Date(Date.UTC(year,month-1,day)).getUTCDay()!==0)continue;
          const assignedTeam=sundayNumber%2===primero?'DOMINGO_EQUIPO1':'DOMINGO_EQUIPO2';
          if(assignedTeam===item.kind)
            addShift(id,first,branch,fechaUTCHorario_(new Date(Date.UTC(year,month-1,day))),item.shift,item.kind,rowIndex+1);
          sundayNumber++;
        }
      }
    });
  }
  if(errores.length)throw new ApiError('BAD','Corrige estas celdas: '+errores.join(' | '));
  if(!items.length)throw new ApiError('BAD','No se encontraron turnos para empleados registrados.'+(avisos.length?' Sin coincidencia en BD: '+avisos.join(', ')+'.':''));
  return items;
}
function horarioUnicoImportar_(r,p){
  validarAccesoHorariosMensuales_(p,'importar');
  const periodo=String(r.periodo||'').trim();
  if(!periodoHorarioValido_(periodo))throw new ApiError('BAD','Selecciona el mes y año del horario.');
  const imported=horarioUnicoLibro_(r,+periodo.slice(5,7)),omitidos=[];
  const items=filasHorarioUnico_(imported.values,periodo,p,String(r.primerDomingo||''),omitidos);
  const firma=firmaDatosHorario_([periodo,items]);
  const count=publicarHorariosMensuales_(items,p,firma,p.rol==='admin');
  return {importados:count,periodo,pestana:HORARIOS_MES_SHEET,hojaOrigen:imported.nombre,omitidos};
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
          const encontrado=periodoEnLibroHorario_(libros[t],grupo[t].file.getName());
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

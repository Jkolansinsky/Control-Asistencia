// ============ REPORTE SEMANAL DE ASISTENCIA (hoja "Reporte") ============
const EMPRESA='impresto!'; // texto que sustituye al logo en el PDF
const LOGO_TEXTO_EN_HOJA=false; // false = en la hoja no se escribe el texto (usa tus imágenes); true = también aparece en la hoja
const MODOS=['Personal asignado a la sucursal','Registros hechos en la sucursal'];
const MES=['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
const DSEM=['domingo','lunes','martes','miércoles','jueves','viernes','sábado'];

function onOpen(){
  try{SpreadsheetApp.getUi().createMenu('📋 Asistencia').addItem('Generar reporte','generarReporte').addItem('Preparar plantilla de reporte','prepararReporte').addToUi();}catch(e){}
}
function alEditar_(e){ // disparador instalable: cambios en BD/Sucursales y casilla "Generar" (I2)
  try{
    const sh=e.range.getSheet(), n=sh.getName();
    if(n==='BD'||n==='Sucursales') bump_();
    else if(n==='Reporte'&&e.range.getA1Notation()==='I2'&&e.range.getValue()===true){ try{generarReporte();}finally{e.range.setValue(false);} }
  }catch(err){console.error(err);}
}
function instalarDisparadores(){
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='alEditar_').forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('alEditar_').forSpreadsheet(CFG.CLIENT_SS).onEdit().create();
}

// Panel de control (filas 1-2). El reporte se dibuja de la fila 3 hacia abajo.
function prepararReporte(){
  const ss=ss_(), sh=ss.getSheetByName('Reporte')||ss.insertSheet('Reporte',0), hoy=new Date();
  sh.getRange(1,1,sh.getMaxRows(),sh.getMaxColumns()).breakApart().clear().clearDataValidations();
  sh.getRange('B1').setValue('Fecha inicio'); sh.getRange('C1').setValue('Fecha fin'); sh.getRange('D1').setValue('Sucursal');
  sh.getRange('F1').setValue('Mostrar'); sh.getRange('I1').setValue('☑ Generar');
  sh.getRange('D1:E1').merge(); sh.getRange('F1:H1').merge(); sh.getRange('D2:E2').merge(); sh.getRange('F2:H2').merge();
  sh.getRange('A1:J1').setFontWeight('bold').setFontColor('#555555').setFontSize(9);
  sh.getRange('B2:C2').setValues([[new Date(hoy.getFullYear(),hoy.getMonth(),hoy.getDate()-6),hoy]]).setNumberFormat('dd/MM/yyyy')
    .setDataValidation(SpreadsheetApp.newDataValidation().requireDate().build());
  sh.getRange('D2').setValue('TODAS').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['TODAS'].concat(sucursales_().map(s=>s.nombre)),true).build());
  sh.getRange('F2').setValue(MODOS[0]).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(MODOS,true).build());
  sh.getRange('I2').insertCheckboxes();
  sh.getRange('B2:I2').setBackground('#FDECEE').setHorizontalAlignment('center').setFontWeight('bold');
  sh.getRange('J2').setValue('Elige fechas (máx. 31 días), sucursal y marca ☑ Generar.').setFontColor('#555555');
  sh.setColumnWidths(1,1,34); sh.setColumnWidths(2,1,200); sh.setColumnWidths(3,1,165);
}

function generarReporte(){
  const sh=ss_().getSheetByName('Reporte');
  if(!sh){prepararReporte();return;}
  const st=t=>{sh.getRange('J2').setValue(t);SpreadsheetApp.flush();};
  const ini=sh.getRange('B2').getValue(), fin=sh.getRange('C2').getValue();
  if(!(ini instanceof Date)||!(fin instanceof Date)) return st('⚠️ Captura fechas válidas en B2 y C2');
  st('⏳ Generando reporte…');
  let r; try{r=dibujarReporte_(sh,{k0:fk_(ini),k1:fk_(fin),sucSel:String(sh.getRange('D2').getValue()||'TODAS').trim(),modo:String(sh.getRange('F2').getValue())});}
  catch(err){console.error(err); return st('❌ Error: '+err.message);} // el error queda visible en J2 y en Ejecuciones
  st(r.ok?'✔ '+r.n+' empleados · '+r.nd+' días · generado '+Utilities.formatDate(new Date(),tz_(),'dd/MM HH:mm'):r.msg);
}

function agregarDetallesIncidencia_(notas,empleado,fecha,filas){
  const detalles=Array.from(new Set((notas||[]).filter(note=>
    note&&note.indexOf('RETARDO_BASE_30_MIN')<0&&!/RETARDO:\s*\d+\s*min/i.test(note))));
  if(!detalles.length)return null;
  const refs=[];
  detalles.forEach(detalle=>{
    refs.push(String(filas.length+3));
    const tipo=/^JUSTIFICACIÓN\s+(APROBADA|PENDIENTE|RECHAZADA)/i.test(detalle)?'Justificación':'Incidencia';
    filas.push([Utilities.parseDate(fecha,tz_(),'yyyy-MM-dd'),empleado.id,empleado.nombre,empleado.asig,tipo,detalle]);
  });
  return {conteo:String(detalles.length),nota:'Consulta la hoja "Detalle incidencias", fila(s): '+refs.join(', ')+'.'};
}

function escribirDetalleIncidencias_(ss,filas){
  const nombre='Detalle incidencias';let sh=ss.getSheetByName(nombre);
  if(!filas.length){
    if(sh){sh.clear();if(!sh.isSheetHidden())sh.hideSheet();}
    return;
  }
  if(!sh)sh=ss.insertSheet(nombre);
  if(sh.getMaxColumns()<6)sh.insertColumnsAfter(sh.getMaxColumns(),6-sh.getMaxColumns());
  sh.getRange(1,1,1,6).breakApart();sh.clear();sh.showSheet();
  sh.getRange(1,1,1,6).merge().setValue('Detalle de incidencias y justificaciones')
    .setFontWeight('bold').setFontSize(14).setHorizontalAlignment('center');
  sh.getRange(2,1,1,6).setValues([['Fecha','ID empleado','Empleado','Sucursal','Tipo','Detalle']])
    .setFontWeight('bold').setBackground('#1F2937').setFontColor('#ffffff');
  sh.getRange(3,1,filas.length,6).setValues(filas).setWrap(true).setVerticalAlignment('top');
  sh.getRange(3,1,filas.length,1).setNumberFormat('dd/MM/yyyy');
  sh.getRange(1,1,filas.length+2,6).setBorder(true,true,true,true,true,true,'#bfbfbf',SpreadsheetApp.BorderStyle.SOLID);
  sh.setColumnWidth(1,95);sh.setColumnWidth(2,95);sh.setColumnWidth(3,170);
  sh.setColumnWidth(4,135);sh.setColumnWidth(5,120);sh.setColumnWidth(6,420);
  sh.setFrozenRows(2);sh.setHiddenGridlines(true);sh.autoResizeRows(3,filas.length);
}

// Dibuja el reporte en la hoja "sh" (la pestaña Reporte, o un archivo temporal para generar el PDF)
function dibujarReporte_(sh,o){
  const ss=ss_(), k0=o.k0, k1=o.k1, sucSel=o.sucSel||'TODAS', suc=sucSel.toUpperCase(), modo=o.modo;
  if(k0>k1) return {ok:false,msg:'⚠️ La fecha de inicio es mayor que la final'};
  const tz=tz_(), dia=(k,n)=>fk_(new Date(Utilities.parseDate(k,tz,'yyyy-MM-dd').getTime()+n*864e5));
  const dias=[]; for(let k=k0,i=0;k<=k1&&i<40;k=dia(k,1),i++) dias.push(k);
  if(dias.length>31) return {ok:false,msg:'⚠️ Máximo 31 días por reporte'};
  const H=CFG.HORARIOS, nd=dias.length, TC=10+nd, hoyK=fk_(new Date());
  const extras=extraAprobadaPorEmpleado_(k0,k1),extrasDia=extraRegistradaPorJornada_(k0,k1),justificaciones=justificacionesPorJornada_(k0,k1);
  // ---- 1. leer registros del rango (±1 día por turnos que cruzan la medianoche): hoja principal + archivo histórico ----
  const rows=leerRegistros_(dia(k0,-1),dia(k1,1));
  // ---- 2. agrupar por empleado y JORNADA ----
  const bd=empMap_(), E={};
  const get=(id,n)=>E[id]||(E[id]={id,nombre:n||(bd[id]?bd[id].n:id),asig:bd[id]?bd[id].s:'',d:{}});
  rows.forEach(x=>{
    const id=String(x[0]).trim().toUpperCase(); if(!id) return;
    const j=x[18]?fk_(x[18]):fk_(x[6]); if(j<k0||j>k1) return;
    const o=get(id,String(x[5]||'')), a=String(x[16]||'').trim(); if(!o.asig&&a) o.asig=a;
    const dd=o.d[j]||(o.d[j]={slots:{},notes:[]}), h=String(x[3]), t=ts_(x);
    if(x[19]&&dd.notes.indexOf(String(x[19]))<0)dd.notes.push(String(x[19]));
    if(!dd.slots[h]||t<dd.slots[h].t) dd.slots[h]={t,s:String(x[2]||'').trim()};
  });
  Object.keys(justificaciones).forEach(id=>{
    Object.keys(justificaciones[id]).forEach(j=>{
      const dd=E[id]&&E[id].d[j];
      if(dd)dd.notes.push.apply(dd.notes,justificaciones[id][j]);
      else{
        const o=get(id),day=o.d[j]||(o.d[j]={slots:{},notes:[]});
        day.notes.push.apply(day.notes,justificaciones[id][j]);
      }
    });
  });
  Object.keys(bd).forEach(id=>{if(bd[id].a) get(id);}); // plantilla activa: así se ven también las faltas
  const historialHorarios=horariosEmpleadosPorEmpleado_();
  const list=Object.keys(E).map(k=>E[k]).filter(o=>{
    if(suc==='TODAS') return true;
    if(modo===MODOS[1]) return Object.keys(o.d).some(j=>Object.keys(o.d[j].slots).some(h=>o.d[j].slots[h].s.toUpperCase()===suc));
    return o.asig.toUpperCase()===suc;
  }).sort((p,q)=>p.nombre.localeCompare(q.nombre));
  // ---- 3. limpiar y dibujar encabezado ----
  sh.setFrozenRows(0); sh.setFrozenColumns(0); // quita inmovilizados de versiones anteriores: impiden combinar celdas
  const z=sh.getRange(3,1,sh.getMaxRows()-2,sh.getMaxColumns()); z.breakApart(); z.clear();
  if(!list.length){escribirDetalleIncidencias_(sh.getParent(),[]);return {ok:false,msg:'⚠️ No hay empleados para esos filtros'};}
  if(sh.getMaxColumns()<TC) sh.insertColumnsAfter(sh.getMaxColumns(),TC-sh.getMaxColumns());
  const R0=8, ROWS_PER_EMP=11, NR=list.length*ROWS_PER_EMP; if(sh.getMaxRows()<R0+NR) sh.insertRowsAfter(sh.getMaxRows(),R0+NR-sh.getMaxRows());
  const pk=k=>{const p=k.split('-').map(Number);return {y:p[0],m:p[1],d:p[2]};}, a0=pk(k0), b0=pk(k1);
  const tit='Reporte de Asistencia\n'+(a0.y===b0.y&&a0.m===b0.m?'del '+a0.d+' al '+b0.d+' de '+MES[b0.m-1]+' del '+b0.y
    :'del '+a0.d+' de '+MES[a0.m-1]+(a0.y!==b0.y?' del '+a0.y:'')+' al '+b0.d+' de '+MES[b0.m-1]+' del '+b0.y);
  sh.setColumnWidths(4,nd,88); sh.setColumnWidths(4+nd,7,72);
  const hd=[0,1,2].map(()=>Array(TC).fill(''));
  hd[2][0]='';hd[0][1]='Sucursal:';hd[1][1]=sucSel;
  dias.forEach((k,c)=>{const p=pk(k);hd[1][3+c]=DSEM[new Date(p.y,p.m-1,p.d).getDay()];hd[2][3+c]=p.d;});
  ['Asist. Correcta','Sin Asist.','Asist. incompleta','Hras. Trabajadas','Hras. Extra registradas','Hras. Extra autorizadas','Retardo total (min)'].forEach((t,i)=>hd[0][3+nd+i]=t);
  sh.getRange(5,1,3,TC).setValues(hd).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.getRange(3,4).setValue(tit);
  if(EMPRESA&&(o.pdf||LOGO_TEXTO_EN_HOJA)){sh.getRange(3,1).setValue(EMPRESA); sh.getRange(3,4+nd).setValue(EMPRESA);}
  sh.getRange(3,1,2,3).merge().setFontSize(28).setFontWeight('bold').setFontStyle('italic').setFontColor('#e60012').setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.getRange(3,4,2,nd).merge().setFontSize(16).setFontWeight('bold').setWrap(true).setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.getRange(3,4+nd,2,7).merge().setFontSize(18).setFontWeight('bold').setFontStyle('italic').setFontColor('#e60012').setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.getRange(5,2).setFontSize(14); sh.getRange(6,2).setFontSize(14).setFontColor('#e60012');
  sh.getRange(6,4,1,nd).setBackground('#1F2937').setFontColor('#ffffff'); sh.getRange(7,4,1,nd).setBackground('#E5E7EB');
  for(let c=0,s=0;c<=nd;c++){ // encabezado de mes agrupado
    const p=c<nd?pk(dias[c]):null, q=pk(dias[s]);
    if(c===nd||p.m!==q.m||p.y!==q.y){const r=sh.getRange(5,4+s,1,c-s); r.setValue(MES[q.m-1]+' de '+q.y); if(c-s>1) r.merge(); s=c;}
  }
  for(let i=0;i<7;i++) sh.getRange(5,4+nd+i,3,1).merge().setBackground('#ffff00').setTextRotation(90).setWrap(true);
  sh.setRowHeights(3,2,30); sh.setRowHeights(5,1,44); sh.setRowHeights(6,2,28);
  // ---- 4. un bloque de 11 filas por empleado ----
  const LAB=['🟢 Hora Entrada','🟡 Salida Comida','🔵 Entrada Comida','🔴 Hora Salida','🟣 Entrada tiempo extra','⚫ Salida tiempo extra','Suc. provisional :','Tiempo de Comida (min)','Horas Trabajadas x día','Retardo (min)','Incidencias (ver hoja)'];
  const RB=['#ffffff','#ffffff','#ffffff','#ffffff','#ede9fe','#e5e7eb','#eeeeee','#fce4d6','#ffffff','#fde2e1','#fff2cc'];
  const fmtS=ms=>{const s=Math.round(ms/1000);return Math.floor(s/3600)+':'+('0'+Math.floor(s%3600/60)).slice(-2)+':'+('0'+s%60).slice(-2);};
  const hms=(t,j)=>{const d=new Date(t),s=Utilities.formatDate(d,tz,'H:mm:ss');return fk_(d)!==j?s+' (+1)':s;};
  const V=[],B=[],F=[],Notes=[],detalleIncidencias=[];
  list.forEach((o,n)=>{
    const v=LAB.map(()=>Array(TC).fill('')), b=RB.map(c=>Array(TC).fill('#ffffff').map((w,i)=>i>=2&&i<3+nd?c:w)), f=LAB.map(()=>Array(TC).fill('#000000'));
    const N=LAB.map(()=>Array(TC).fill(''));
    v[0][0]=n+1; v[0][1]=o.nombre; LAB.forEach((l,r)=>{v[r][2]=l;}); f[6].fill('#c00000');
    let ok=0,sin=0,inc=0,tot=0,retardoTotal=0;
    dias.forEach((k,c)=>{
      const col=3+c, dd=o.d[k]; if(k>hoyK) return;
      if(!dd||!Object.keys(dd.slots).length){
        sin++;for(let r=0;r<11;r++){b[r][col]='#e7e6e6';}
        for(let r=0;r<6;r++){v[r][col]='---';f[r][col]='#999999';}
        if(dd&&dd.notes.length){
          const detalle=agregarDetallesIncidencia_(dd.notes,o,k,detalleIncidencias);
          if(detalle){v[10][col]=detalle.conteo;N[10][col]=detalle.nota;}
        }
        return;
      }
      const T=h=>dd.slots[h]?dd.slots[h].t:0, e=T(H[0]), sc=T(H[1]), ec=T(H[2]), sa=T(H[3]);
      H.forEach((h,r)=>{if(dd.slots[h]) v[r][col]=hms(dd.slots[h].t,k); else{v[r][col]='---';f[r][col]='#999999'; if(r===0||r===3) b[r][col]='#fde2e1';}});
      ['Entrada Tiempo Extra','Salida Tiempo Extra'].forEach((h,i)=>{
        const row=4+i;
        if(dd.slots[h])v[row][col]=hms(dd.slots[h].t,k);
        else{v[row][col]='---';f[row][col]='#999999';}
      });
      const sucs=[]; Object.keys(dd.slots).map(h=>dd.slots[h]).sort((p,q)=>p.t-q.t).forEach(s=>{if(s.s&&sucs.indexOf(s.s)<0) sucs.push(s.s);});
      const otras=o.asig?sucs.filter(s=>s.toUpperCase()!==o.asig.toUpperCase()):[]; // solo sucursales distintas a la asignada en BD
      if(otras.length){v[6][col]=otras.join(' → ');b[6][col]='#fff200';}
      if(sc&&ec&&ec>sc) v[7][col]=Math.round((ec-sc)/6e4)+' min'; else if(sc) v[7][col]='Sin regreso';
      if(e&&sa&&sa>e){let ms=sa-e; if(sc&&ec&&ec>sc) ms-=ec-sc; v[8][col]=fmtS(ms); tot+=ms; ok++;} else{v[8][col]='---';f[8][col]='#999999'; inc++;}
      const horario=horarioEmpleadoEn_(historialHorarios,o.id,k);
      if(e&&horario){
        const entradaProgramada=minutosHora_(horario.entrada);
        const entradaReal=+Utilities.formatDate(new Date(e),tz,'H')*60+ +Utilities.formatDate(new Date(e),tz,'m');
        const retardo=Math.max(0,entradaReal-entradaProgramada-RETARDO_TOLERANCIA_MIN);
        const notasDia=dd.notes.join(' | ');
        const justificado=/JUSTIFICACIÓN\s+APROBADA:/i.test(notasDia);
        if(retardo&&justificado)v[9][col]='Justificado';
        else if(retardo){v[9][col]=String(retardo);retardoTotal+=retardo;}
      }else if(e){
        v[9][col]='Sin horario';f[9][col]='#999999';
      }
      if(dd.notes&&dd.notes.length){
        const detalle=agregarDetallesIncidencia_(dd.notes,o,k,detalleIncidencias);
        if(detalle){v[10][col]=detalle.conteo;N[10][col]=detalle.nota;}
      }
    });
    const extraRegistrada=Object.keys(extrasDia[o.id]||{}).reduce((sum,j)=>sum+Number(extrasDia[o.id][j]||0),0);
    v[0][3+nd]=ok; v[0][4+nd]=sin; v[0][5+nd]=inc; v[0][6+nd]=fmtS(tot);
    v[0][7+nd]=fmtS(extraRegistrada*1000);v[0][8+nd]=fmtS((extras[o.id]||0)*60000);v[0][9+nd]=retardoTotal+' min';
    v.forEach(x=>V.push(x)); b.forEach(x=>B.push(x)); f.forEach(x=>F.push(x));N.forEach(x=>Notes.push(x));
  });
  escribirDetalleIncidencias_(sh.getParent(),detalleIncidencias);
  sh.getRange(R0,4,NR,nd).setNumberFormat('@'); sh.getRange(R0,4+nd,NR,7).setNumberFormat('@');
  const body=sh.getRange(R0,1,NR,TC);
  body.setValues(V).setBackgrounds(B).setFontColors(F).setFontSize(10).setVerticalAlignment('middle').setHorizontalAlignment('center');
  body.setNotes(Notes);
  sh.getRange(R0,3,NR,1).setHorizontalAlignment('left');
  sh.setRowHeights(R0,NR,20);
  sh.getRange(5,1,3+NR,TC).setBorder(true,true,true,true,true,true,'#bfbfbf',SpreadsheetApp.BorderStyle.SOLID);
  list.forEach((o,n)=>{
    const r=R0+n*ROWS_PER_EMP;
    [1,2].concat(Array.from({length:7},(_,i)=>4+nd+i)).forEach(c=>sh.getRange(r,c,ROWS_PER_EMP,1).merge());
    sh.getRange(r,2).setFontWeight('bold').setWrap(true); sh.getRange(r,4+nd,1,7).setFontWeight('bold');
    sh.getRange(r+10,3,1,1+nd).setFontStyle('italic');
    sh.getRange(r,1,ROWS_PER_EMP,TC).setBorder(null,null,true,null,null,null,'#ff0000',SpreadsheetApp.BorderStyle.SOLID_THICK);
  });
  // sh.setFrozenRows(7); sh.setFrozenColumns(3);
  return {ok:true,n:list.length,nd};
}

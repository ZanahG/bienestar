const T={Usuarios:['id','nombre','rol','activo','hash'],Jornadas:['id','fecha','estado','horarios','creada'],Inscripciones:['jornada','usuario','estado','orden','horario'],Historial:['jornada','usuario','resultado','fecha'],Auditoria:['fecha','actor','accion','detalle']};
function doGet(){return HtmlService.createHtmlOutputFromFile('Index').setTitle('Bienestar | Masajes');}
function setup(){const p=PropertiesService.getScriptProperties();if(p.getProperty('DB'))throw Error('Ya instalado');const ss=SpreadsheetApp.getActiveSpreadsheet();if(!ss)throw Error('Ejecutar desde una planilla vinculada');p.setProperty('DB',ss.getId());Object.keys(T).forEach(n=>{let s=ss.getSheetByName(n)||ss.insertSheet(n);s.clear();s.getRange(1,1,1,T[n].length).setValues([T[n]]).setBackground('#194c43').setFontColor('#ffffff').setFontWeight('bold');s.setFrozenRows(1);s.getRange(2,1,Math.max(1,s.getMaxRows()-1),T[n].length).setNumberFormat('@');s.autoResizeColumns(1,T[n].length);});const code=Utilities.getUuid()+Utilities.getUuid();append_('Usuarios',['admin','Administrador','admin',true,hash_(code)]);Logger.log('Código administrador (guardar en privado): '+code);}
function db_(){return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('DB'));}
function rows_(n){return db_().getSheetByName(n).getDataRange().getValues().slice(1).map((r,i)=>Object.assign({_row:i+2},Object.fromEntries(T[n].map((k,j)=>[k,r[j] instanceof Date?Utilities.formatDate(r[j],'America/Santiago','yyyy-MM-dd'):r[j]])))).filter(r=>r[T[n][0]]!=='');}
function append_(n,r){db_().getSheetByName(n).appendRow(r);}
function put_(n,r){db_().getSheetByName(n).getRange(r._row,1,1,T[n].length).setValues([T[n].map(k=>r[k]===undefined?'':r[k])]);}
function hash_(s){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(s)).map(b=>('0'+((b+256)%256).toString(16)).slice(-2)).join('');}
function active_(u){return u&&(u.activo===true||String(u.activo).toLowerCase()==='true');}
function auth_(code,admin){if(typeof code!=='string'||code.length<30||code.length>100)throw Error('Código inválido');let h=hash_(code), users=rows_('Usuarios'),u=users.find(x=>x.hash===h);if(!u){let ses=extra_('Sesiones',['hash','usuario','version','vence']).getDataRange().getValues().slice(1).find(x=>x[0]===h&&Number(x[3])>Date.now());if(ses)u=users.find(x=>x.id===ses[1]&&x.hash===ses[2]);}if(!active_(u)||admin&&u.rol!=='admin')throw Error('Acceso denegado');return u;}
function extra_(name,headers){let db=db_(),sh=db.getSheetByName(name);if(!sh){sh=db.insertSheet(name);sh.getRange(1,1,1,headers.length).setValues([headers]);sh.setFrozenRows(1);}return sh;}
function randomToken_(){return Utilities.getUuid()+Utilities.getUuid();}
function session_(u,remember){let sh=extra_('Sesiones',['hash','usuario','version','vence']),token=randomToken_(),ttl=u.rol==='admin'?8*3600000:remember?90*86400000:8*3600000;sh.appendRow([hash_(token),u.id,u.hash,Date.now()+ttl]);return {session:token,remember:!!remember};}
function loginSession(code,remember){return lock_(()=>{let u=rows_('Usuarios').find(x=>x.hash===hash_(String(code||'')));if(!active_(u))throw Error('Acceso denegado');return session_(u,remember);});}
function endSession(code){return lock_(()=>{let sh=extra_('Sesiones',['hash','usuario','version','vence']),h=hash_(String(code||'')),r=sh.getDataRange().getValues();for(let i=r.length-1;i>0;i--)if(r[i][0]===h)sh.deleteRow(i+1);return true;});}
// true permite otros dominios para pruebas; false restringe a equifax.com.
const MODO_PRUEBAS = true;
function email_(v){let email=String(v||'').trim().toLowerCase();if(email.length>150||! /^[a-z0-9][a-z0-9._%+\-]*@(?:[a-z0-9](?:[a-z0-9-]*[a-z0-9])?\.)+[a-z]{2,63}$/.test(email))throw Error('Correo inválido');if(!MODO_PRUEBAS&&!email.endsWith('@equifax.com'))throw Error('Usa tu correo corporativo @equifax.com');return email;}
function accounts_(){return extra_('Correos',['correo','usuario']);}
function lock_(fn){let l=LockService.getScriptLock();l.waitLock(15000);try{return fn();}finally{SpreadsheetApp.flush();l.releaseLock();}}
function audit_(u,a,d){append_('Auditoria',[new Date(),u.id,a,JSON.stringify(d)]);}
function clean_(v){v=String(v||'').trim().slice(0,100);if(!v||/^[=+\-@]/.test(v))throw Error('Texto inválido');return v;}
// Los ajustes se registran en el orden en que se aplican; no se cambian los resultados antiguos.
const PENALIZACION_CESION = 1;
const PENALIZACION_AUSENCIA = 2;
const MINUTOS_AVISO = 120;
function priority_(id,h){let p=0,last='';h.filter(x=>x.usuario===id).forEach(x=>{let r=String(x.resultado);if(r==='realizado'){p=0;last=x.fecha;}else if(r==='sin_cupo')p++;else if(r==='cedido_tarde')p-=PENALIZACION_CESION;else if(r==='ausente_penalizado')p-=PENALIZACION_AUSENCIA;else if(/^ajuste:[+-]?\d+$/.test(r))p+=Number(r.slice(7));});return {p,last};}
function lateCession_(date,slot,now=new Date()){
  let local=Utilities.formatDate(now,'America/Santiago','yyyy-MM-dd HH:mm:ss');
  let day=local.slice(0,10),time=String(slot||'').split('|')[0];
  if(!/^\d{2}:\d{2}$/.test(time)||day<date)return false;
  if(day>date)return true;
  let [h,m]=time.split(':').map(Number),[nh,nm,ns]=local.slice(11).split(':').map(Number);
  return (h*3600+m*60)-(nh*3600+nm*60+ns)<=MINUTOS_AVISO*60;
}
function adjustment_(r){return /^ajuste:/.test(String(r.resultado));}

function order_(ids,h,random=Math.random){return ids.map(id=>({id,...priority_(id,h),r:random()})).sort((a,b)=>b.p-a.p||String(a.last||'').localeCompare(String(b.last||''))||a.r-b.r).map(x=>x.id);}
function testIds_(){return new Set(extra_('JornadasPrueba',['jornada']).getDataRange().getValues().slice(1).map(r=>String(r[0])));}
function deleteMatching_(sheet,column,ids){let values=sheet.getDataRange().getValues();let count=0;for(let i=values.length-1;i>0;){if(!ids.has(String(values[i][column]))){i--;continue;}let end=i;while(i>0&&ids.has(String(values[i][column])))i--;sheet.deleteRows(i+2,end-i);count+=end-i;}return count;}
function eraseTests_(ids){let set=new Set(ids);let journeys=rows_('Jornadas'),tests=testIds_();if(journeys.some(x=>!tests.has(String(x.id))&&x.estado!=='abierta'&&journeys.some(t=>set.has(String(t.id))&&t.fecha<x.fecha)))throw Error('Existe una jornada oficial posterior; no se puede borrar esta prueba sin revisar su impacto');let db=db_();let result={deleted:ids.length,history:deleteMatching_(db.getSheetByName('Historial'),0,set),entries:deleteMatching_(db.getSheetByName('Inscripciones'),0,set)};deleteMatching_(db.getSheetByName('Jornadas'),0,set);deleteMatching_(extra_('JornadasPrueba',['jornada']),0,set);return result;}
function current_(){return rows_('Jornadas').filter(x=>x.estado!=='cerrada').pop();}
function activeWorkers_(){return rows_('Usuarios').filter(x=>x.rol==='worker'&&(x.activo===true||String(x.activo).toLowerCase()==='true'));}
function defaultSlots_(){return ['10:00','10:15','10:30','10:45','11:00','11:15','11:45','12:00','12:15','12:30','12:45','13:00'].flatMap(t=>[t+'|1',t+'|2']);}
function view(code){return lock_(()=>{let u=auth_(code),j=current_(),h=rows_('Historial'),all=rows_('Inscripciones').filter(x=>j&&x.jornada===j.id),mine=all.find(x=>x.usuario===u.id),directory=rows_('Usuarios'),links=accounts_().getDataRange().getValues().slice(1),aliases=new Map(links.map(x=>[x[1],String(x[0]).split('@')[0]])),aliasCounts=Array.from(aliases.values()).reduce((m,a)=>m.set(a,(m.get(a)||0)+1),new Map()),name=id=>{let a=aliases.get(id);return a?(aliasCounts.get(a)>1?String(links.find(x=>x[1]===id)[0]):a):(directory.find(x=>x.id===id)?.nombre||'Participante')},users=u.rol==='admin'?directory.map(({id,nombre,rol,activo})=>({id,nombre:name(id),rol,activo,puntos:priority_(id,h).p,email:links.find(x=>x[1]===id)?.[0]||''})):[];return {journeys:u.rol==='admin'?(()=>{let tests=testIds_();return rows_('Jornadas').map(x=>({id:x.id,fecha:x.fecha,estado:x.estado,cupos:JSON.parse(x.horarios).length,test:tests.has(String(x.id))}));})():[],audit:u.rol==='admin'?rows_('Auditoria'):[],testMode:MODO_PRUEBAS&&u.rol==='admin',user:{id:u.id,nombre:name(u.id),rol:u.rol},j:j?{...j,test:testIds_().has(String(j.id)),horarios:JSON.parse(j.horarios)}:null,priority:priority_(u.id,h),mine:mine||null,count:all.filter(x=>x.estado!=='retirado').length,agenda:j&&j.estado==='sorteada'?all.filter(x=>x.horario&&['reservado','realizado','ausente','ausente_penalizado'].includes(x.estado)).map(x=>({slot:x.horario,nombre:name(x.usuario),own:x.usuario===u.id})):[],waiting:j&&j.estado==='sorteada'?all.filter(x=>x.estado==='espera').sort((a,b)=>a.orden-b.orden).map((x,i)=>({position:i+1,nombre:name(x.usuario),own:x.usuario===u.id,...priority_(x.usuario,h)})):[],free:j?JSON.parse(j.horarios).filter(t=>!all.some(x=>x.horario===t&&['reservado','realizado','ausente','ausente_penalizado'].includes(x.estado))):[],position:mine&&mine.estado==='espera'?all.filter(x=>x.estado==='espera'&&x.orden<mine.orden).length+1:null,history:h.filter(x=>u.rol==='admin'||x.usuario===u.id),users,entries:u.rol==='admin'?all:[]};});}
function action(code,op,data){return lock_(()=>{data=data||{};let adminOps=['user','open','draw','close','attendance','rotate','active','release','registerAll','seedUsers','upgradeSchedule','linkEmail','revokeSessions','importEmails','testReserveAll','testAttendAll','testCancel','adminReserve','forceClose','resetTestDraw','deleteTestJourney','clearTestJourneys','markTestJourney','setPoints'];let u=auth_(code,adminOps.includes(op)),j=current_(),all=rows_('Inscripciones').filter(x=>j&&x.jornada===j.id),mine=all.find(x=>x.usuario===u.id),result={};
if(op==='setPoints'){
  let worker=rows_('Usuarios').find(x=>x.id===data.id&&x.rol==='worker');
  if(!worker)throw Error('Usuario inexistente');
  let target=Number(data.points),reason=String(data.reason||'').trim();
  if(typeof data.points!=='number'||!Number.isSafeInteger(target)||Math.abs(target)>10000||!reason||reason.length>300)throw Error('Indica un número entero entre -10000 y 10000 y un motivo (máximo 300 caracteres)');
  let test=!!(j&&testIds_().has(String(j.id)));
  if(MODO_PRUEBAS&&!test)throw Error('Abre una jornada de prueba para que el ajuste pueda revertirse al eliminarla');
  if(!MODO_PRUEBAS&&test)throw Error('Elimina la jornada de prueba antes de ajustar puntos oficiales');
  let before=priority_(worker.id,rows_('Historial')).p,delta=target-before;
  if(delta!==0)append_('Historial',[test?j.id:'ajuste:'+Utilities.getUuid(),worker.id,'ajuste:'+delta,Utilities.formatDate(new Date(),'America/Santiago','yyyy-MM-dd')]);
  result={before,after:target,delta};
}else if(['resetTestDraw','deleteTestJourney','clearTestJourneys','markTestJourney'].includes(op)){
  if(!MODO_PRUEBAS)throw Error('Disponible únicamente en modo de pruebas');
  let tests=testIds_(), journeys=rows_('Jornadas'), target=journeys.find(x=>x.id===data.id);
  if(op==='markTestJourney'){
    if(!target||tests.has(String(target.id))||data.confirm!==target.fecha)throw Error('Confirma la fecha de la jornada ficticia');
    extra_('JornadasPrueba',['jornada']).appendRow([target.id]); result={marked:true};
  }else if(op==='clearTestJourneys'){
    if(data.confirm!=='ELIMINAR PRUEBAS')throw Error('Confirmación requerida');
    result=eraseTests_(journeys.filter(x=>tests.has(String(x.id))).map(x=>String(x.id)));
  }else{
    if(!target||!tests.has(String(target.id)))throw Error('La jornada no está identificada como prueba');
    if(data.confirm!==target.fecha)throw Error('Confirma la fecha de la jornada');
    if(op==='deleteTestJourney')result=eraseTests_([String(target.id)]);
    else{
      if(j&&j.id!==target.id)throw Error('Cierra la otra jornada activa primero');
      if(target.estado==='cerrada'&&journeys.some(x=>x.fecha>target.fecha))throw Error('Elimina primero las jornadas posteriores de prueba para no alterar sorteos posteriores');
      deleteMatching_(db_().getSheetByName('Historial'),0,new Set([String(target.id)]));
      rows_('Inscripciones').filter(x=>x.jornada===target.id).forEach(x=>{if(x.estado!=='retirado')x.estado='inscrito';x.orden=0;x.horario='';put_('Inscripciones',x)});
      target.estado='abierta';put_('Jornadas',target);result={reset:true};
    }
  }
}else if(op==='importEmails'){result=importEmails_(data.text);
}else if(op==='revokeSessions'){let x=rows_('Usuarios').find(x=>x.id===data.id&&x.rol==='worker');if(!x)throw Error('Usuario inexistente');let sh=extra_('Sesiones',['hash','usuario','version','vence']),r=sh.getDataRange().getValues();for(let i=r.length-1;i>0;i--)if(r[i][1]===x.id)sh.deleteRow(i+1);
}else if(op==='linkEmail'){let x=rows_('Usuarios').find(x=>x.id===data.id&&x.rol==='worker'),email=email_(data.email),sh=accounts_(),r=sh.getDataRange().getValues().slice(1);if(!x||r.some(y=>y[0]===email||y[1]===x.id))throw Error('Correo o cuenta ya vinculados, o usuario inexistente');sh.appendRow([email,x.id]);
}else if(op==='upgradeSchedule'){
 if(!j||!['abierta','sorteada'].includes(j.estado))throw Error('No hay jornada activa');
 let slots=defaultSlots_(), old=JSON.parse(j.horarios);
 if(all.some(x=>['reservado','realizado','ausente','ausente_penalizado'].includes(x.estado)&&!slots.includes(String(x.horario).includes('|')?x.horario:x.horario+'|1')))throw Error('Hay reservas incompatibles; cerrar jornada primero');
 if(j.estado==='sorteada'&&old.length>slots.length)throw Error('No se puede reducir un sorteo realizado');
 all.filter(x=>x.horario&&!String(x.horario).includes('|')).forEach(x=>{x.horario+='|1';put_('Inscripciones',x)});
 j.horarios=JSON.stringify(slots);put_('Jornadas',j);
 if(j.estado==='sorteada'){let occupied=all.filter(x=>['seleccionado','reservado','realizado','ausente','ausente_penalizado'].includes(x.estado)).length;all.filter(x=>x.estado==='espera').sort((a,b)=>a.orden-b.orden).slice(0,Math.max(0,slots.length-occupied)).forEach(x=>{x.estado='seleccionado';put_('Inscripciones',x)});}
}else if(op==='user'){
  let id=Utilities.getUuid(),token=Utilities.getUuid()+Utilities.getUuid();append_('Usuarios',[id,clean_(data.name),'worker',true,hash_(token)]);result={token,id};
}else if(op==='seedUsers'){
  if(!MODO_PRUEBAS)throw Error('Disponible únicamente en modo de pruebas');
  let qty=Math.max(1,Math.min(500,Number(data.qty)||1));
  let prefix=clean_(data.prefix||'Participante');
  let existing=activeWorkers_().map(x=>x.nombre);
  let created=[];
  for(let i=1;i<=qty;i++){
    let base=prefix+' '+String(i).padStart(3,'0');
    let name=base,n=1;
    while(existing.includes(name)){n++;name=base+'-'+n;}
    existing.push(name);
    append_('Usuarios',[Utilities.getUuid(),name,'worker',true,hash_(Utilities.getUuid()+Utilities.getUuid())]);
    created.push(name);
  }
  result={created:created.length};
}else if(op==='rotate'||op==='active'){
  let x=rows_('Usuarios').find(x=>x.id===data.id&&x.rol==='worker');if(!x)throw Error('Usuario inexistente');if(op==='rotate'){let token=Utilities.getUuid()+Utilities.getUuid();x.hash=hash_(token);result={token};}else{x.activo=Boolean(data.active);if(j&&all.some(y=>y.usuario===x.id&&['inscrito','seleccionado','reservado','espera'].includes(y.estado)))throw Error('Resolver participación activa antes de cambiar acceso');}put_('Usuarios',x);
}else if(op==='open'){
  if(j)throw Error('Cerrar jornada anterior');let date=String(data.date),slots=defaultSlots_();if(!/^\d{4}-\d{2}-\d{2}$/.test(date)||isNaN(new Date(date+'T12:00:00Z').getTime())||new Date(date+'T12:00:00Z').toISOString().slice(0,10)!==date||new Date(date+'T12:00:00Z').getUTCDay()!==4||!slots.length||slots.length>100||new Set(slots).size!==slots.length)throw Error('Fecha jueves y horarios HH:MM únicos requeridos');if(rows_('Jornadas').some(x=>x.fecha===date))throw Error('Fecha ya utilizada');let id=Utilities.getUuid();append_('Jornadas',[id,date,'abierta',JSON.stringify(slots.sort()),new Date()]);if(MODO_PRUEBAS)extra_('JornadasPrueba',['jornada']).appendRow([id]);
}else{
  if(!j)throw Error('No hay jornada activa');
  if(op==='register'){
    if(u.rol!=='worker'||j.estado!=='abierta'||mine)throw Error('No disponible');append_('Inscripciones',[j.id,u.id,'inscrito',0,'']);
  }else if(op==='registerAll'){
    if(u.rol!=='admin'||j.estado!=='abierta'||!MODO_PRUEBAS||!testIds_().has(String(j.id)))throw Error('Disponible únicamente para jornadas abiertas de prueba');
    let existingIds=new Set(all.map(x=>x.usuario));
    let linked=new Set(accounts_().getDataRange().getValues().slice(1).map(x=>x[1]));let workers=activeWorkers_().filter(x=>!existingIds.has(x.id)&&(MODO_PRUEBAS||!linked.has(x.id)));
    if(workers.length){let sh=db_().getSheetByName('Inscripciones');sh.getRange(sh.getLastRow()+1,1,workers.length,5).setValues(workers.map(w=>[j.id,w.id,'inscrito',0,'']));}
    result={added:workers.length};
  }else if(op==='withdraw'){
    if(!mine||j.estado!=='abierta'||mine.estado!=='inscrito')throw Error('No disponible');mine.estado='retirado';put_('Inscripciones',mine);
  }else if(op==='rejoin'){
    if(!mine||j.estado!=='abierta'||mine.estado!=='retirado')throw Error('No disponible');mine.estado='inscrito';put_('Inscripciones',mine);
  }else if(op==='draw'){
    if(j.estado!=='abierta')throw Error('Sorteo ya ejecutado');let candidates=all.filter(x=>x.estado==='inscrito'),ordered=order_(candidates.map(x=>x.usuario),rows_('Historial'));ordered.forEach((id,i)=>{let x=candidates.find(y=>y.usuario===id);x.orden=i+1;x.estado=i<JSON.parse(j.horarios).length?'seleccionado':'espera';put_('Inscripciones',x);});j.estado='sorteada';put_('Jornadas',j);result={ordered};
  }else if(op==='testReserveAll'||op==='testAttendAll'||op==='testCancel'){
    if(!MODO_PRUEBAS||!testIds_().has(String(j.id)))throw Error('Disponible únicamente para jornadas identificadas como prueba');
    if(op==='testCancel'){deleteMatching_(db_().getSheetByName('Historial'),0,new Set([String(j.id)]));j.estado='cerrada';put_('Jornadas',j);result={cancelled:true};}
    else {if(j.estado!=='sorteada')throw Error('Ejecuta el sorteo primero');let slots=JSON.parse(j.horarios),used=new Set(all.filter(x=>['reservado','realizado','ausente','ausente_penalizado'].includes(x.estado)).map(x=>x.horario)),free=slots.filter(t=>!used.has(t)),pending=all.filter(x=>x.estado==='seleccionado').sort((a,b)=>a.orden-b.orden);if(pending.length>free.length)throw Error('No hay suficientes horarios libres');pending.forEach((x,i)=>{x.horario=free[i];x.estado='reservado';put_('Inscripciones',x)});if(op==='testAttendAll')all.filter(x=>x.estado==='reservado').forEach(x=>{x.estado='realizado';put_('Inscripciones',x)});result={assigned:pending.length};}
  }else if(op==='adminReserve'){
    if(j.estado!=='sorteada')throw Error('Ejecuta el sorteo primero');let x=all.find(y=>y.usuario===data.id),t=String(data.time);if(!x||!['seleccionado','reservado'].includes(x.estado)||!JSON.parse(j.horarios).includes(t)||all.some(y=>y.usuario!==x.usuario&&y.horario===t&&['reservado','realizado','ausente','ausente_penalizado'].includes(y.estado)))throw Error('Horario no disponible');x.horario=t;x.estado='reservado';put_('Inscripciones',x);
  }else if(op==='forceClose'){
    if(j.estado!=='sorteada')throw Error('Ejecuta el sorteo primero');let existing=rows_('Historial').filter(x=>x.jornada===j.id&&!adjustment_(x));all.filter(x=>['seleccionado','reservado'].includes(x.estado)).forEach(x=>{x.estado='cedido';x.horario='';put_('Inscripciones',x)});all.filter(x=>x.estado!=='retirado').forEach(x=>{if(!existing.some(y=>y.usuario===x.usuario))append_('Historial',[j.id,x.usuario,x.estado==='espera'?'sin_cupo':x.estado,j.fecha]);});j.estado='cerrada';put_('Jornadas',j);
  }else if(op==='reserve'){
    if(!mine||mine.estado!=='seleccionado'||j.estado!=='sorteada')throw Error('No seleccionado');let t=String(data.time);if(!JSON.parse(j.horarios).includes(t)||all.some(x=>x.horario===t&&['reservado','realizado','ausente','ausente_penalizado'].includes(x.estado)))throw Error('Horario no disponible');mine.horario=t;mine.estado='reservado';put_('Inscripciones',mine);
  }else if(op==='cede'||op==='release'){
    let x=op==='release'?all.find(x=>x.usuario===data.id):mine;if(!x||j.estado!=='sorteada'||!['seleccionado','reservado'].includes(x.estado))throw Error('No hay cupo para ceder');let late=x.estado==='reservado'&&(op==='cede'||data.penalize===true)&&lateCession_(j.fecha,x.horario);x.estado=late?'cedido_tarde':'cedido';x.horario='';put_('Inscripciones',x);result={late,penalty:late?PENALIZACION_CESION:0};let next=(op==='release'&&data.noPromote?[]:all).filter(y=>y.estado==='espera').sort((a,b)=>a.orden-b.orden)[0];if(next){next.estado='seleccionado';put_('Inscripciones',next);}
  }else if(op==='attendance'){
    let x=all.find(x=>x.usuario===data.id);if(j.estado!=='sorteada'||!x||!['reservado','realizado','ausente','ausente_penalizado'].includes(x.estado)||!['realizado','ausente','reservado'].includes(data.status))throw Error('Asistencia inválida');x.estado=data.status==='ausente'?'ausente_penalizado':data.status;put_('Inscripciones',x);
  }else if(op==='close'){
    if(j.estado!=='sorteada'||all.some(x=>['reservado','seleccionado'].includes(x.estado)))throw Error('Resolver reservas y seleccionados pendientes antes de cerrar');let existing=rows_('Historial').filter(x=>x.jornada===j.id&&!adjustment_(x));all.filter(x=>x.estado!=='retirado').forEach(x=>{if(!existing.some(y=>y.usuario===x.usuario))append_('Historial',[j.id,x.usuario,x.estado==='espera'?'sin_cupo':x.estado,j.fecha]);});j.estado='cerrada';put_('Jornadas',j);
  }else throw Error('Operación desconocida');
}
audit_(u,op,op==='user'||op==='rotate'?{id:result.id||data.id}:op==='draw'?result:op==='setPoints'?{id:data.id,reason:String(data.reason).trim(),...result}:op==='importEmails'?{created:result.created.length,skipped:result.skipped.length,invalid:result.invalid.length}:data);return result;});}

function bulkAppend_(sh,rows){if(!rows.length)return;let start=sh.getLastRow()+1,end=start+rows.length-1;if(end>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),end-sh.getMaxRows());sh.getRange(start,1,rows.length,rows[0].length).setValues(rows);}
function parseEmails_(text){if(typeof text!=='string'||text.length>100000)throw Error('Lista demasiado extensa');let seen=new Set(),emails=[],invalid=[],duplicates=[];for(let raw of text.split(/[\s,;]+/)){raw=raw.trim().replace(/^['"<]+|['">]+$/g,'');if(!raw||/^(correo|email|e-mail|correos)$/i.test(raw))continue;try{let mail=email_(raw);if(seen.has(mail))duplicates.push(mail);else{seen.add(mail);emails.push(mail);}}catch(e){invalid.push(raw);}}if(emails.length>500)throw Error('Máximo 500 correos por lote');return {emails,invalid,duplicates};}
function importEmails_(text){let parsed=parseEmails_(text),sh=accounts_(),links=sh.getDataRange().getValues().slice(1),known=new Set(links.map(x=>String(x[0]).toLowerCase())),users=rows_('Usuarios'),created=[],skipped=parsed.duplicates.slice(),userRows=[],linkRows=[];for(let email of parsed.emails){if(known.has(email)){skipped.push(email);continue;}let name=email.split('@')[0].slice(0,100);if(users.some(x=>x.rol==='worker'&&!links.some(l=>l[1]===x.id)&&String(x.nombre).toLowerCase()===name.toLowerCase())){skipped.push(email+' (posible cuenta existente: vincular manualmente)');continue;}let id=Utilities.getUuid(),code=randomToken_();userRows.push([id,clean_(name),'worker',true,hash_(code)]);linkRows.push([email,id]);created.push({email,name,code});known.add(email);}bulkAppend_(db_().getSheetByName('Usuarios'),userRows);bulkAppend_(sh,linkRows);return {created,skipped,invalid:parsed.invalid};}
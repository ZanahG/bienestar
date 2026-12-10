const T={Usuarios:['id','nombre','rol','activo','hash'],Jornadas:['id','fecha','estado','horarios','creada'],Inscripciones:['jornada','usuario','estado','orden','horario'],Historial:['jornada','usuario','resultado','fecha','motivo'],Auditoria:['fecha','actor','accion','detalle']};
function doGet(){return HtmlService.createHtmlOutputFromFile('Index').setTitle('Bienestar | Masajes');}
function setup(){const p=PropertiesService.getScriptProperties();if(p.getProperty('DB'))throw Error('Ya instalado');const ss=SpreadsheetApp.getActiveSpreadsheet();if(!ss)throw Error('Ejecutar desde una planilla vinculada');p.setProperty('DB',ss.getId());Object.keys(T).forEach(n=>{let s=ss.getSheetByName(n)||ss.insertSheet(n);s.clear();s.getRange(1,1,1,T[n].length).setValues([T[n]]).setBackground('#194c43').setFontColor('#ffffff').setFontWeight('bold');s.setFrozenRows(1);s.getRange(2,1,Math.max(1,s.getMaxRows()-1),T[n].length).setNumberFormat('@');s.autoResizeColumns(1,T[n].length);});const code=Utilities.getUuid()+Utilities.getUuid();append_('Usuarios',['admin','Administrador','admin',true,hash_(code)]);Logger.log('Código administrador (guardar en privado): '+code);}
let dbMemo_, rowMemo_={}, readSnapshot_=false;
function invalidate_(){CacheService.getScriptCache().remove('v12-history');PropertiesService.getScriptProperties().setProperty('V12_REV',Utilities.getUuid());}
function revision(){return PropertiesService.getScriptProperties().getProperty('V12_REV')||'initial';}
function syncVersion_(){return revision()+':'+Math.floor(Date.now()/900000);}
function db_(){return dbMemo_||(dbMemo_=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('DB')));}
function rows_(n){if(rowMemo_[n])return rowMemo_[n].map(x=>({...x}));if(readSnapshot_&&n==='Historial'){try{let cached=CacheService.getScriptCache().get('v12-history');if(cached){let o=JSON.parse(cached);rowMemo_[n]=o;return o.map(x=>({...x}));}}catch(e){}}let out=db_().getSheetByName(n).getDataRange().getValues().slice(1).map((r,i)=>Object.assign({_row:i+2},Object.fromEntries(T[n].map((k,j)=>[k,r[j] instanceof Date?Utilities.formatDate(r[j],'America/Santiago','yyyy-MM-dd'):(r[j]??'')])))).filter(r=>r[T[n][0]]!=='');rowMemo_[n]=out;if(readSnapshot_&&n==='Historial'){try{let json=JSON.stringify(out);if(Utilities.newBlob(json).getBytes().length<90000)CacheService.getScriptCache().put('v12-history',json,30);}catch(e){}}return out.map(x=>({...x}));}
function append_(n,r){invalidate_();delete rowMemo_[n];let sh=db_().getSheetByName(n);if(n==='Historial'&&r.length===5){sh.getRange(1,5).setValue('motivo');}sh.appendRow(r);}
function put_(n,r){invalidate_();delete rowMemo_[n];db_().getSheetByName(n).getRange(r._row,1,1,T[n].length).setValues([T[n].map(k=>r[k]===undefined?'':r[k])]);}
function putMany_(n,items){invalidate_();if(!items.length)return;delete rowMemo_[n];let sh=db_().getSheetByName(n),sorted=items.slice().sort((a,b)=>a._row-b._row),start=0;while(start<sorted.length){let end=start+1;while(end<sorted.length&&sorted[end]._row===sorted[end-1]._row+1)end++;let batch=sorted.slice(start,end);sh.getRange(batch[0]._row,1,batch.length,T[n].length).setValues(batch.map(r=>T[n].map(k=>r[k]??'')));start=end;}}
function hash_(s){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(s)).map(b=>('0'+((b+256)%256).toString(16)).slice(-2)).join('');}
function active_(u){return u&&(u.activo===true||String(u.activo).toLowerCase()==='true');}
function auth_(code,admin){if(typeof code!=='string'||code.length<30||code.length>100)throw Error('Código inválido');let h=hash_(code), users=rows_('Usuarios'),u=users.find(x=>x.hash===h);if(u&&passwordRow_(u.id,u.hash))u=null;if(!u){let ses=extra_('Sesiones',['hash','usuario','version','vence']).getDataRange().getValues().slice(1).find(x=>x[0]===h&&Number(x[3])>Date.now());if(ses)u=users.find(x=>x.id===ses[1]&&x.hash===ses[2]);}if(!active_(u)||admin&&u.rol!=='admin')throw Error('Acceso denegado');return u;}
function extra_(name,headers){let db=db_(),sh=db.getSheetByName(name);if(!sh){sh=db.insertSheet(name);sh.getRange(1,1,1,headers.length).setValues([headers]);sh.setFrozenRows(1);}return sh;}
function randomToken_(){return Utilities.getUuid()+Utilities.getUuid();}
function session_(u,remember){pruneSessions_();let sh=extra_('Sesiones',['hash','usuario','version','vence']),token=randomToken_(),ttl=u.rol==='admin'?8*3600000:remember?90*86400000:8*3600000;sh.appendRow([hash_(token),u.id,u.hash,Date.now()+ttl]);return {session:token,remember:!!remember};}
function loginSession(code,remember){return lock_(()=>{let u=rows_('Usuarios').find(x=>x.hash===hash_(String(code||'')));if(!active_(u)||passwordRow_(u.id,u.hash))throw Error('Acceso denegado');return session_(u,remember);});}
function endSession(code){return lock_(()=>{invalidate_();let sh=extra_('Sesiones',['hash','usuario','version','vence']),h=hash_(String(code||'')),r=sh.getDataRange().getValues();for(let i=r.length-1;i>0;i--)if(r[i][0]===h)sh.deleteRow(i+1);return true;});}
// true permite otros dominios para pruebas; false restringe a equifax.com.
const MODO_PRUEBAS = true;
function email_(v){let email=String(v||'').trim().toLowerCase();if(email.length>150||! /^[a-z0-9][a-z0-9._%+\-]*@(?:[a-z0-9](?:[a-z0-9-]*[a-z0-9])?\.)+[a-z]{2,63}$/.test(email))throw Error('Correo inválido');if(!MODO_PRUEBAS&&!email.endsWith('@equifax.com'))throw Error('Usa tu correo corporativo @equifax.com');return email;}
function accounts_(){return extra_('Correos',['correo','usuario']);}
function lock_(fn){rowMemo_={};offersMemo_=null;readSnapshot_=false;let l=LockService.getScriptLock();l.waitLock(15000);try{return fn();}finally{SpreadsheetApp.flush();l.releaseLock();}}
function audit_(u,a,d){append_('Auditoria',[new Date(),u.id,a,JSON.stringify(d)]);}
function clean_(v){v=String(v||'').trim().slice(0,100);if(!v||/^[=+\-@]/.test(v))throw Error('Texto inválido');return v;}
// Los ajustes se registran en el orden en que se aplican; no se cambian los resultados antiguos.
const PENALIZACION_CESION = 1;
const PENALIZACION_AUSENCIA = 2;
const MINUTOS_AVISO = 120;
let priorityMemo_=new WeakMap();
function priority_(id,h){let map=priorityMemo_.get(h);if(!map){map=new Map();for(let x of h){let v=map.get(x.usuario)||{p:0,last:''},r=String(x.resultado);if(r==='realizado'){v.p=0;v.last=x.fecha;}else if(['sin_cupo','oferta_rechazada','oferta_vencida'].includes(r))v.p++;else if(r==='cedido_tarde')v.p-=PENALIZACION_CESION;else if(r==='ausente_penalizado')v.p-=PENALIZACION_AUSENCIA;else if(/^ajuste:[+-]?\d+$/.test(r))v.p+=Number(r.slice(7));map.set(x.usuario,v);}priorityMemo_.set(h,map);}return {...(map.get(id)||{p:0,last:''})};}
function lateCession_(date,slot,now=new Date()){
  let local=Utilities.formatDate(now,'America/Santiago','yyyy-MM-dd HH:mm:ss');
  let day=local.slice(0,10),time=String(slot||'').split('|')[0];
  if(!/^\d{2}:\d{2}$/.test(time)||day<date)return false;
  if(day>date)return true;
  let [h,m]=time.split(':').map(Number),[nh,nm,ns]=local.slice(11).split(':').map(Number);
  return (h*3600+m*60)-(nh*3600+nm*60+ns)<=MINUTOS_AVISO*60;
}
function recordResult_(j,x){
 let sh=db_().getSheetByName('Historial'), prior=rows_('Historial').filter(r=>r.jornada===j.id&&r.usuario===x.usuario&&!adjustment_(r));
 if(prior.length>1)throw Error('Resultado duplicado: revisar historial antes de continuar');
 let terminal=['cedido','cedido_tarde','realizado','ausente_penalizado','ausente'].includes(x.estado);
 if(!terminal){if(prior.length){sh.deleteRow(prior[0]._row);delete rowMemo_.Historial;}return;}
 if(prior.length&&prior[0].resultado===x.estado)return;
 let note='Registrado '+Utilities.formatDate(new Date(),'America/Santiago','yyyy-MM-dd HH:mm:ss');
 if(prior.length){let r=prior[0];r.resultado=x.estado;r.motivo=note;put_('Historial',r);}else append_('Historial',[j.id,x.usuario,x.estado,j.fecha,note]);
}
function reconcileActive_(j,all){if(!j||j.estado!=='sorteada')return;let terminal=all.filter(x=>['cedido','cedido_tarde','realizado','ausente_penalizado','ausente'].includes(x.estado));if(!terminal.length)return;let h=rows_('Historial'),done=new Map(h.filter(r=>r.jornada===j.id&&!adjustment_(r)).map(r=>[r.usuario,r.resultado]));for(let x of terminal)if(done.get(x.usuario)!==x.estado)recordResult_(j,x);}

function adjustment_(r){return /^ajuste:/.test(String(r.resultado));}

function order_(ids,h,random=Math.random){return ids.map(id=>({id,...priority_(id,h),r:random()})).sort((a,b)=>b.p-a.p||String(a.last||'').localeCompare(String(b.last||''))||a.r-b.r).map(x=>x.id);}
function testIds_(){return new Set(extra_('JornadasPrueba',['jornada']).getDataRange().getValues().slice(1).map(r=>String(r[0])));}
function deleteMatching_(sheet,column,ids){invalidate_();delete rowMemo_[sheet.getName()];let values=sheet.getDataRange().getValues();let count=0;for(let i=values.length-1;i>0;){if(!ids.has(String(values[i][column]))){i--;continue;}let end=i;while(i>0&&ids.has(String(values[i][column])))i--;sheet.deleteRows(i+2,end-i);count+=end-i;}return count;}
function eraseTests_(ids){let set=new Set(ids);let journeys=rows_('Jornadas'),tests=testIds_();if(journeys.some(x=>!tests.has(String(x.id))&&x.estado!=='abierta'&&journeys.some(t=>set.has(String(t.id))&&t.fecha<x.fecha)))throw Error('Existe una jornada oficial posterior; no se puede borrar esta prueba sin revisar su impacto');let db=db_();deleteMatching_(offersSheet_(),0,set);offersMemo_=null;let result={deleted:ids.length,history:deleteMatching_(db.getSheetByName('Historial'),0,set),entries:deleteMatching_(db.getSheetByName('Inscripciones'),0,set)};deleteMatching_(db.getSheetByName('Jornadas'),0,set);deleteMatching_(extra_('JornadasPrueba',['jornada']),0,set);return result;}
function current_(){return rows_('Jornadas').filter(x=>x.estado!=='cerrada').pop();}
function activeWorkers_(){return rows_('Usuarios').filter(x=>x.rol==='worker'&&(x.activo===true||String(x.activo).toLowerCase()==='true'));}
function defaultSlots_(){return ['10:00','10:15','10:30','10:45','11:00','11:15','11:45','12:00','12:15','12:30','12:45','13:00'].flatMap(t=>[t+'|1',t+'|2']);}
function view(code,request){return lock_(()=>pageState_(view_(code),request));}
function syncView(code,known,request){let v=syncVersion_();if(known===v&&!request?.force)return {unchanged:true,version:v};return lock_(()=>{let state=pageState_(view_(code),request);return {state,version:state.version};});}
function view_(code){let u=auth_(code);processOffers_();let j=current_(),all=rows_('Inscripciones').filter(x=>j&&x.jornada===j.id);readSnapshot_=true;reconcileActive_(j,all);let h=rows_('Historial'),mine=all.find(x=>x.usuario===u.id),directory=rows_('Usuarios'),links=accounts_().getDataRange().getValues().slice(1),aliases=new Map(links.map(x=>[x[1],String(x[0]).split('@')[0]])),aliasCounts=Array.from(aliases.values()).reduce((m,a)=>m.set(a,(m.get(a)||0)+1),new Map()),name=id=>{let a=aliases.get(id);return a?(aliasCounts.get(a)>1?String(links.find(x=>x[1]===id)[0]):a):(directory.find(x=>x.id===id)?.nombre||'Participante')},users=u.rol==='admin'?directory.map(({id,nombre,rol,activo})=>({id,nombre:name(id),rol,activo,puntos:priority_(id,h).p,email:links.find(x=>x[1]===id)?.[0]||''})):[];return {journeys:u.rol==='admin'?(()=>{let tests=testIds_();return rows_('Jornadas').map(x=>({id:x.id,fecha:x.fecha,estado:x.estado,cupos:JSON.parse(x.horarios).length,test:tests.has(String(x.id))}));})():[],audit:u.rol==='admin'?rows_('Auditoria'):[],testMode:MODO_PRUEBAS&&u.rol==='admin',user:{id:u.id,nombre:name(u.id),rol:u.rol,email:links.find(x=>x[1]===u.id)?.[0]||'',hasPassword:!!passwordRow_(u.id,u.hash)},j:j?{...j,test:testIds_().has(String(j.id)),horarios:JSON.parse(j.horarios)}:null,priority:priority_(u.id,h),mine:mine||null,count:all.filter(x=>x.estado!=='retirado').length,agenda:j&&j.estado==='sorteada'?all.filter(x=>x.horario&&['reservado','realizado','ausente','ausente_penalizado'].includes(x.estado)).map(x=>({slot:x.horario,nombre:name(x.usuario),own:x.usuario===u.id})):[],waiting:j&&j.estado==='sorteada'?all.filter(x=>x.estado==='espera').sort((a,b)=>a.orden-b.orden).map((x,i)=>({position:i+1,nombre:name(x.usuario),own:x.usuario===u.id,...priority_(x.usuario,h)})):[],free:j?JSON.parse(j.horarios).filter(t=>!held_(j.id,t)&&(remaining_(j.fecha,t)>0)&&!all.some(x=>x.horario===t&&['reservado','realizado','ausente','ausente_penalizado'].includes(x.estado))):[],position:mine&&mine.estado==='espera'?all.filter(x=>x.estado==='espera'&&x.orden<mine.orden).length+1:null,history:h.filter(x=>u.rol==='admin'||x.usuario===u.id),users,entries:u.rol==='admin'?all:[],offer:offerFor_(j,u.id),protectedReservation:!!(j&&mine&&protectedOffer_(j.id,u.id,mine.horario)),movements:movements_(h,u,all,j)};}
function action(code,op,data){return lock_(()=>action_(code,op,data));}
function actionAndView(code,op,data,request){return lock_(()=>{let result=action_(code,op,data);invalidate_();SpreadsheetApp.flush();rowMemo_={};offersMemo_=null;return {result,state:pageState_(view_(code),request)};});}
function action_(code,op,data){data=data||{};let adminOps=['user','open','draw','close','attendance','rotate','active','release','registerAll','seedUsers','upgradeSchedule','linkEmail','revokeSessions','importEmails','testReserveAll','testAttendAll','testCancel','adminReserve','forceClose','resetTestDraw','deleteTestJourney','clearTestJourneys','markTestJourney','setPoints'];let u=auth_(code,adminOps.includes(op));if(u.rol==='worker'&&accounts_().getDataRange().getValues().slice(1).some(r=>r[1]===u.id)&&!passwordRow_(u.id,u.hash))throw Error('Crea tu contraseña personal antes de continuar');processOffers_();let j=current_(),all=rows_('Inscripciones').filter(x=>j&&x.jornada===j.id),mine=all.find(x=>x.usuario===u.id),result={};reconcileActive_(j,all);
if(op==='setPoints'){
  let worker=rows_('Usuarios').find(x=>x.id===data.id&&x.rol==='worker');
  if(!worker)throw Error('Usuario inexistente');
  let target=Number(data.points),reason=String(data.reason||'').trim();
  if(typeof data.points!=='number'||!Number.isSafeInteger(target)||Math.abs(target)>10000||!reason||reason.length>300)throw Error('Indica un número entero entre -10000 y 10000 y un motivo (máximo 300 caracteres)');
  let test=!!(j&&testIds_().has(String(j.id)));
  if(MODO_PRUEBAS&&!test)throw Error('Abre una jornada de prueba para que el ajuste pueda revertirse al eliminarla');
  if(!MODO_PRUEBAS&&test)throw Error('Elimina la jornada de prueba antes de ajustar puntos oficiales');
  let before=priority_(worker.id,rows_('Historial')).p,delta=target-before;
  if(delta!==0)append_('Historial',[test?j.id:'ajuste:'+Utilities.getUuid(),worker.id,'ajuste:'+delta,Utilities.formatDate(new Date(),'America/Santiago','yyyy-MM-dd'),safeCell_(reason)]);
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
      deleteMatching_(offersSheet_(),0,new Set([String(target.id)]));offersMemo_=null;deleteMatching_(db_().getSheetByName('Historial'),0,new Set([String(target.id)]));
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
    if(j.estado!=='abierta')throw Error('Sorteo ya ejecutado');let candidates=all.filter(x=>x.estado==='inscrito'),ordered=order_(candidates.map(x=>x.usuario),rows_('Historial'));ordered.forEach((id,i)=>{let x=candidates.find(y=>y.usuario===id);x.orden=i+1;x.estado=i<JSON.parse(j.horarios).length?'seleccionado':'espera';});putMany_('Inscripciones',candidates);j.estado='sorteada';put_('Jornadas',j);result={ordered};
  }else if(op==='testReserveAll'||op==='testAttendAll'||op==='testCancel'){
    if(!MODO_PRUEBAS||!testIds_().has(String(j.id)))throw Error('Disponible únicamente para jornadas identificadas como prueba');
    if(op==='testCancel'){deleteMatching_(offersSheet_(),0,new Set([String(j.id)]));offersMemo_=null;deleteMatching_(db_().getSheetByName('Historial'),0,new Set([String(j.id)]));j.estado='cerrada';put_('Jornadas',j);result={cancelled:true};}
    else {if(j.estado!=='sorteada')throw Error('Ejecuta el sorteo primero');let slots=JSON.parse(j.horarios),used=new Set(all.filter(x=>['reservado','realizado','ausente','ausente_penalizado'].includes(x.estado)).map(x=>x.horario)),free=slots.filter(t=>!used.has(t)&&!held_(j.id,t)),pending=all.filter(x=>x.estado==='seleccionado').sort((a,b)=>a.orden-b.orden);if(pending.length>free.length)throw Error('No hay suficientes horarios libres');pending.forEach((x,i)=>{x.horario=free[i];x.estado='reservado';put_('Inscripciones',x)});if(op==='testAttendAll')all.filter(x=>x.estado==='reservado').forEach(x=>{x.estado='realizado';put_('Inscripciones',x)});result={assigned:pending.length};}
  }else if(op==='adminReserve'){
    if(j.estado!=='sorteada')throw Error('Ejecuta el sorteo primero');let x=all.find(y=>y.usuario===data.id),t=String(data.time);if(x?.estado==='reservado'&&remaining_(j.fecha,x.horario)<=0)throw Error('La reserva ya comenzó; confirma asistencia o ausencia');if(!x||!['seleccionado','reservado'].includes(x.estado)||!JSON.parse(j.horarios).includes(t)||held_(j.id,t)||(remaining_(j.fecha,t)<=0)||all.some(y=>y.usuario!==x.usuario&&y.horario===t&&['reservado','realizado','ausente','ausente_penalizado'].includes(y.estado)))throw Error('Horario no disponible');x.horario=t;x.estado='reservado';put_('Inscripciones',x);
  }else if(op==='forceClose'){
    if(j.estado!=='sorteada')throw Error('Ejecuta el sorteo primero');if(!MODO_PRUEBAS&&all.some(x=>x.estado==='reservado'&&remaining_(j.fecha,x.horario)<=0))throw Error('Confirma asistencia o ausencia de las reservas vencidas antes de cerrar');let existing=rows_('Historial').filter(x=>x.jornada===j.id&&!adjustment_(x));all.filter(x=>['seleccionado','reservado','oferta'].includes(x.estado)).forEach(x=>{x.estado=x.estado==='oferta'?'oferta_vencida':'cedido';x.horario='';put_('Inscripciones',x)});offers_().filter(o=>o.j===String(j.id)&&o.status==='pendiente').forEach(o=>offerStatus_(o,'vencida'));bulkAppend_(db_().getSheetByName('Historial'),all.filter(x=>x.estado!=='retirado'&&!existing.some(y=>y.usuario===x.usuario)).map(x=>[j.id,x.usuario,['espera','oferta'].includes(x.estado)?'sin_cupo':x.estado,j.fecha]));j.estado='cerrada';put_('Jornadas',j);
  }else if(op==='acceptOffer'||op==='declineOffer'){
    if(u.rol!=='worker')throw Error('No disponible');result=respondOffer_(j,u,op==='acceptOffer');
  }else if(op==='reserve'){
    if(u.rol!=='worker'||!mine||!['seleccionado','reservado'].includes(mine.estado)||j.estado!=='sorteada')throw Error('No seleccionado');let t=String(data.time),previous=mine.estado==='reservado'?mine.horario:'';if(previous&&remaining_(j.fecha,previous)<=0)throw Error('Tu masaje ya comenzó. No puedes cambiar el horario.');if(previous===t)throw Error('Ya tienes reservado ese horario');if(!JSON.parse(j.horarios).includes(t)||held_(j.id,t)||!(remaining_(j.fecha,t)>0)||all.some(x=>x.horario===t&&['reservado','realizado','ausente','ausente_penalizado'].includes(x.estado)))throw Error('Horario no disponible. Tu reserva anterior se conserva.');mine.horario=t;mine.estado='reservado';put_('Inscripciones',mine);result={rescheduled:!!previous,previous,slot:t};
  }else if(op==='cede'||op==='release'){
    let x=op==='release'?all.find(x=>x.usuario===data.id):mine;if(!x||j.estado!=='sorteada'||!['seleccionado','reservado'].includes(x.estado))throw Error('No hay cupo para ceder');let slot=x.horario;if(x.estado==='reservado'&&remaining_(j.fecha,slot)<=0)throw Error('El horario ya comenzó. El administrador debe confirmar asistencia o ausencia.');let short=x.estado==='reservado'&&lateCession_(j.fecha,slot),protectedOffer=protectedOffer_(j.id,x.usuario,slot),late=short&&!protectedOffer&&(op==='cede'||data.penalize===true);x.estado=late?'cedido_tarde':protectedOffer?'oferta_rechazada':'cedido';x.horario='';put_('Inscripciones',x);recordResult_(j,x);result={late,penalty:late?PENALIZACION_CESION:0};if(!(op==='release'&&data.noPromote)){if(short&&slot){offerNext_(j,slot);}else{let next=all.filter(y=>y.estado==='espera').sort((a,b)=>a.orden-b.orden)[0];if(next){next.estado='seleccionado';put_('Inscripciones',next);}}}
  }else if(op==='attendance'){
    let x=all.find(x=>x.usuario===data.id);if(j.estado!=='sorteada'||!x||!['reservado','realizado','ausente','ausente_penalizado'].includes(x.estado)||!['realizado','ausente','reservado'].includes(data.status))throw Error('Asistencia inválida');if(!MODO_PRUEBAS&&data.status!=='reservado'&&remaining_(j.fecha,x.horario)>0)throw Error('El horario aún no comienza');x.estado=data.status==='ausente'?'ausente_penalizado':data.status;put_('Inscripciones',x);recordResult_(j,x);
  }else if(op==='close'){
    if(j.estado!=='sorteada'||all.some(x=>['reservado','seleccionado','oferta'].includes(x.estado)))throw Error('Resolver reservas y seleccionados pendientes antes de cerrar');let existing=rows_('Historial').filter(x=>x.jornada===j.id&&!adjustment_(x));bulkAppend_(db_().getSheetByName('Historial'),all.filter(x=>x.estado!=='retirado'&&!existing.some(y=>y.usuario===x.usuario)).map(x=>[j.id,x.usuario,['espera','oferta'].includes(x.estado)?'sin_cupo':x.estado,j.fecha]));j.estado='cerrada';put_('Jornadas',j);
  }else throw Error('Operación desconocida');
}
audit_(u,op,op==='user'||op==='rotate'?{id:result.id||data.id}:op==='draw'||op==='reserve'?result:op==='setPoints'?{id:data.id,reason:String(data.reason).trim(),...result}:op==='importEmails'?{created:result.created.length,skipped:result.skipped.length,invalid:result.invalid.length}:data);return result;}

function bulkAppend_(sh,rows){invalidate_();delete rowMemo_[sh.getName()];if(!rows.length)return;let start=sh.getLastRow()+1,end=start+rows.length-1;if(end>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),end-sh.getMaxRows());sh.getRange(start,1,rows.length,rows[0].length).setValues(rows);}
function parseEmails_(text){if(typeof text!=='string'||text.length>100000)throw Error('Lista demasiado extensa');let seen=new Set(),emails=[],invalid=[],duplicates=[];for(let raw of text.split(/[\s,;]+/)){raw=raw.trim().replace(/^['"<]+|['">]+$/g,'');if(!raw||/^(correo|email|e-mail|correos)$/i.test(raw))continue;try{let mail=email_(raw);if(seen.has(mail))duplicates.push(mail);else{seen.add(mail);emails.push(mail);}}catch(e){invalid.push(raw);}}if(emails.length>500)throw Error('Máximo 500 correos por lote');return {emails,invalid,duplicates};}
function importEmails_(text){let parsed=parseEmails_(text),sh=accounts_(),links=sh.getDataRange().getValues().slice(1),known=new Set(links.map(x=>String(x[0]).toLowerCase())),users=rows_('Usuarios'),created=[],skipped=parsed.duplicates.slice(),userRows=[],linkRows=[];for(let email of parsed.emails){if(known.has(email)){skipped.push(email);continue;}let name=email.split('@')[0].slice(0,100);if(users.some(x=>x.rol==='worker'&&!links.some(l=>l[1]===x.id)&&String(x.nombre).toLowerCase()===name.toLowerCase())){skipped.push(email+' (posible cuenta existente: vincular manualmente)');continue;}let id=Utilities.getUuid(),code=randomToken_();userRows.push([id,clean_(name),'worker',true,hash_(code)]);linkRows.push([email,id]);created.push({email,name,code});known.add(email);}bulkAppend_(db_().getSheetByName('Usuarios'),userRows);bulkAppend_(sh,linkRows);return {created,skipped,invalid:parsed.invalid};}
// V11: ofertas vinculadas al puesto liberado; nunca se confirman sin consentimiento.
let offersMemo_;
function offersSheet_(){return extra_('Ofertas',['jornada','usuario','slot','vence','estado','creada']);}
function offers_(){if(!offersMemo_)offersMemo_=offersSheet_().getDataRange().getValues().slice(1).map((r,i)=>({row:i+2,j:String(r[0]),uid:String(r[1]),slot:String(r[2]),until:Number(r[3]),status:String(r[4]),created:Number(r[5])}));return offersMemo_;}
function offerStatus_(o,status){invalidate_();offersSheet_().getRange(o.row,5).setValue(status);o.status=status;}
function remaining_(date,slot,now=new Date()){let local=Utilities.formatDate(now,'America/Santiago','yyyy-MM-dd HH:mm:ss'),t=String(slot).split('|')[0];return (Date.parse(date+'T'+t+':00Z')-Date.parse(local.replace(' ','T')+'Z'))/60000;}
function held_(j,slot){return offers_().some(o=>o.j===String(j)&&o.slot===slot&&o.status==='pendiente');}
function protectedOffer_(j,uid,slot){return offers_().some(o=>o.j===String(j)&&o.uid===uid&&o.status==='aceptada');}
function offerFor_(j,uid){if(!j)return null;let o=offers_().find(o=>o.j===String(j.id)&&o.uid===uid&&o.status==='pendiente');return o?{slot:o.slot,until:o.until}:null;}
function offerNext_(j,slot){let mins=remaining_(j.fecha,slot);if(mins<=0||held_(j.id,slot))return;let all=rows_('Inscripciones').filter(x=>x.jornada===j.id);if(all.some(x=>x.horario===slot&&['reservado','realizado','ausente','ausente_penalizado'].includes(x.estado)))return;let next=all.filter(x=>x.estado==='espera').sort((a,b)=>a.orden-b.orden)[0];if(!next)return;let now=Date.now(),until=now+Math.min(5*60000,Math.max(0,mins*60000));if(until<=now)return;offersSheet_().appendRow([j.id,next.usuario,slot,until,'pendiente',now]);offersMemo_=null;next.estado='oferta';put_('Inscripciones',next);}
function processOffers_(){let j=current_();if(!j||j.estado!=='sorteada')return;let expired=offers_().filter(o=>o.j===String(j.id)&&o.status==='pendiente'&&(o.until<=Date.now()||remaining_(j.fecha,o.slot)<=0));for(let o of expired){offerStatus_(o,'vencida');let x=rows_('Inscripciones').find(x=>x.jornada===j.id&&x.usuario===o.uid&&x.estado==='oferta');if(x){x.estado='oferta_vencida';put_('Inscripciones',x);}offerNext_(j,o.slot);}}
function respondOffer_(j,u,accept){let o=offers_().find(o=>o.j===String(j.id)&&o.uid===u.id&&o.status==='pendiente'),x=rows_('Inscripciones').find(x=>x.jornada===j.id&&x.usuario===u.id&&x.estado==='oferta');if(!o||!x||o.until<=Date.now()||remaining_(j.fecha,o.slot)<=0)throw Error('La oferta ya no está disponible');if(accept){if(rows_('Inscripciones').some(y=>y.jornada===j.id&&y.horario===o.slot&&['reservado','realizado','ausente','ausente_penalizado'].includes(y.estado)))throw Error('Horario ocupado');x.estado='reservado';x.horario=o.slot;offerStatus_(o,'aceptada');put_('Inscripciones',x);}else{x.estado='oferta_rechazada';put_('Inscripciones',x);offerStatus_(o,'rechazada');offerNext_(j,o.slot);}return {accepted:accept};}
// Ejecutar UNA vez desde el editor, si se desea avanzar ofertas aun sin navegador abierto.
function installOfferTimer(){let a=Session.getActiveUser().getEmail(),b=Session.getEffectiveUser().getEmail();if(!a||a!==b)throw Error('Solo el propietario puede instalar el activador desde el editor');if(!PropertiesService.getScriptProperties().getProperty('DB'))throw Error('Instala la base de datos primero');if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='offerTick_'))ScriptApp.newTrigger('offerTick_').timeBased().everyMinutes(1).create();}
function offerTick_(){let now=new Date(),local=Utilities.formatDate(now,'America/Santiago','u HH');let [day,hour]=local.split(' ').map(Number);if(day!==4||hour<8||hour>14)return;return lock_(()=>processOffers_());}
function safeCell_(s){s=String(s||'');return /^[=+\-@]/.test(s)?"'"+s:s;}
function movements_(h,u,all,j){let admin=u.rol==='admin', balances={},out=[];for(let x of h){let before=balances[x.usuario]||0,r=String(x.resultado),after=before;if(r==='realizado')after=0;else if(['sin_cupo','oferta_rechazada','oferta_vencida'].includes(r))after++;else if(r==='cedido_tarde')after-=PENALIZACION_CESION;else if(r==='ausente_penalizado')after-=PENALIZACION_AUSENCIA;else if(/^ajuste:[+-]?\d+$/.test(r))after+=Number(r.slice(7));balances[x.usuario]=after;if(admin||x.usuario===u.id)out.push({fecha:x.fecha,usuario:x.usuario,resultado:r,motivo:String(x.motivo||''),before,after,delta:after-before,pending:false});}if(j)for(let x of all){if((admin||x.usuario===u.id)&&['cedido','cedido_tarde','ausente_penalizado','realizado','oferta_rechazada','oferta_vencida'].includes(x.estado)&&!h.some(y=>y.jornada===j.id&&y.usuario===x.usuario&&!adjustment_(y)))out.push({fecha:j.fecha,usuario:x.usuario,resultado:x.estado,motivo:'Pendiente de cierre',pending:true});}return out;}
// Credenciales: PBKDF2-SHA256 (600000 iteraciones en navegador); verificador HMAC con sal y secreto del servidor.
function passwords_(){return extra_('Claves',['usuario','version','salt','verifier']);}
function passwordRow_(uid,version){return passwords_().getDataRange().getValues().slice(1).find(r=>r[0]===uid&&r[1]===version);}
function verifier_(derived,salt){let p=PropertiesService.getScriptProperties(),secret=p.getProperty('PASSWORD_PEPPER');if(!secret){secret=randomToken_();p.setProperty('PASSWORD_PEPPER',secret);}return Utilities.computeHmacSha256Signature(salt+':'+derived,secret).map(b=>('0'+((b+256)%256).toString(16)).slice(-2)).join('');}
function validDerived_(d){return typeof d==='string'&&/^[a-f0-9]{64}$/.test(d);}
function loginPassword(email,derived,remember){return lock_(()=>{email=String(email||'').trim().toLowerCase();if(!validDerived_(derived)||email.length>150)throw Error('Acceso denegado');let cache=CacheService.getScriptCache(),key='pw:'+hash_(email),attempts=Number(cache.get(key)||0);if(attempts>=8)throw Error('Demasiados intentos. Intenta en 15 minutos.');cache.put(key,String(attempts+1),900);let link=accounts_().getDataRange().getValues().slice(1).find(r=>String(r[0]).toLowerCase()===email),u=link&&rows_('Usuarios').find(x=>x.id===link[1]),row=active_(u)&&passwordRow_(u.id,u.hash);if(!row||verifier_(derived,row[2])!==row[3])throw Error('Acceso denegado');cache.remove(key);return session_(u,remember);});}
function changePassword(code,derived,oldDerived,remember){return lock_(()=>{let u=auth_(code),link=accounts_().getDataRange().getValues().slice(1).find(r=>r[1]===u.id);if(u.rol!=='worker'||!link||!validDerived_(derived))throw Error('Necesitas una cuenta vinculada a un correo');let old=passwordRow_(u.id,u.hash);if(old&&(!validDerived_(oldDerived)||verifier_(oldDerived,old[2])!==old[3]))throw Error('Contraseña actual incorrecta');let salt=randomToken_(),newVersion=hash_(randomToken_());passwords_().appendRow([u.id,newVersion,salt,verifier_(derived,salt)]);u.hash=newVersion;put_('Usuarios',u);audit_(u,'changePassword',{});return session_(u,remember);});}
function pruneSessions_(){let sh=extra_('Sesiones',['hash','usuario','version','vence']),r=sh.getDataRange().getValues();for(let i=r.length-1;i>0;){if(Number(r[i][3])>Date.now()){i--;continue;}let end=i;while(i>0&&Number(r[i][3])<=Date.now())i--;sh.deleteRows(i+2,end-i);}}

function pageState_(s,request){
 s.version=syncVersion_();s.canCede=!(s.j&&s.mine&&s.mine.estado==='reservado'&&remaining_(s.j.fecha,s.mine.horario)<=0);
 if(!request)request={tab:s.user.rol==='admin'?'main':'home'};
 const admin=s.user.rol==='admin',tab=String(request.tab||''),ps=request.pages||{},fs=request.filters||{};s.pageInfo={};
 let names=Object.fromEntries(s.users.map(x=>[x.id,x.nombre]));s.names=names;
 s.metrics={};for(let x of s.entries)s.metrics[x.estado]=(s.metrics[x.estado]||0)+1;
 let specs={people:['users',s.users.filter(x=>x.rol==='worker').sort((a,b)=>a.nombre.localeCompare(b.nombre))],codes:['users',s.users.filter(x=>x.rol==='worker')],sessions:['journeys',s.journeys],testJourneys:['journeys',s.journeys.slice().reverse()],entries:['entries',s.entries.slice().sort((a,b)=>(a.orden||999999)-(b.orden||999999))],reservations:['entries',s.entries.slice().sort((a,b)=>(a.orden||999999)-(b.orden||999999))],wait:['waiting',s.waiting],history:['movements',s.movements.slice().reverse()],audit:['audit',s.audit.slice().reverse()]};
 const tabs=admin?{main:[],people:['people'],codes:['codes'],sessions:['sessions'],test:s.testMode?['testJourneys']:[],draw:['entries','wait'],agenda:['reservations'],history:['history'],audit:['audit'],import:[]}:{home:['history'],history:['history'],waiting:['wait'],agenda:[],password:[]};
 const fields=['users','journeys','entries','waiting','movements','audit','history'],computed={};
 function getPage(key){
   if(computed[key])return computed[key];
   let [field,items]=specs[key],q=String(fs[key]||'').trim().toLowerCase().slice(0,150);
   let filtered=items.filter(x=>!q||Object.values(x).concat(names[x.usuario]||'',names[x.actor]||'').join(' ').toLowerCase().includes(q));
   let total=filtered.length,n=Math.max(1,Math.ceil(total/12)),i=Math.max(0,Math.min(n-1,Math.floor(Number(ps[key])||0))),rows=filtered.slice(i*12,i*12+12);
   if(['history','audit','testJourneys'].includes(key))rows.reverse();
   return computed[key]={field,rows,meta:{total,n,i}};
 }
 s.tabPages={};
 for(let [name,keys] of Object.entries(tabs)){
   let data={pageInfo:{}};
   for(let key of keys){let p=getPage(key);data[p.field]=p.rows;data.pageInfo[key]=p.meta;}
   s.tabPages[name]=data;
 }
 for(let field of fields)s[field]=[];
 Object.assign(s,s.tabPages[tab]||s.tabPages[admin?'main':'home']);
 return s;
}

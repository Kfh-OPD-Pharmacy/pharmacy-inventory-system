const SHEETS=['Medications','Pharmacies','Users','Sessions','LoginAttempts','InventorySessions','InventoryItems','InventoryBatches','Reservations','AuditLog','Settings'];
const SESSION_MS=28800000,RESERVATION_MS=600000;
function setup(){const ss=SpreadsheetApp.getActive();SHEETS.forEach(n=>{let s=ss.getSheetByName(n)||ss.insertSheet(n);if(!s.getLastRow())s.appendRow(headers_(n));});if(!PropertiesService.getScriptProperties().getProperty('PIN_PEPPER'))PropertiesService.getScriptProperties().setProperty('PIN_PEPPER',Utilities.getUuid());return 'Ready';}
function headers_(n){return ({Medications:['id','name','code','active','pharmacies'],Pharmacies:['id','name','active'],Users:['id','username','name','role','active','pinSalt','pinHash','mustChangePin','createdAt','updatedAt'],Sessions:['id','tokenHash','userId','expiresAt','revokedAt','createdAt','lastSeenAt'],LoginAttempts:['id','username','success','at'],InventorySessions:['id','pharmacyId','status','openedAt','closedAt','startedBy','startedByName'],InventoryItems:['id','sessionId','pharmacyId','medicationId','status','totalQuantity','countedByUserId','countedByName','completedAt','updatedAt','clientRequestId'],InventoryBatches:['id','itemId','batchNumber','expiryDate','quantity'],Reservations:['id','sessionId','pharmacyId','medicationId','userId','token','createdAt','expiresAt'],AuditLog:['id','actorId','actorName','action','entity','entityId','details','at'],Settings:['key','value']})[n];}
function doPost(e){try{return json_({ok:true,data:withLock_(()=>route_(JSON.parse(e.postData.contents||'{}')))})}catch(x){return json_({ok:false,error:String(x)})}}
function doGet(e){return json_({ok:false,error:'Authentication required'})}
function route_(p){if(p.action==='login')return login_(p);const u=requireSession_(p.token);if(u.mustChangePin&&p.action!=='changePin'&&p.action!=='logout')throw Error('PIN change required');if(p.action==='changePin')return changePin_(p,u);if(p.action==='getOrCreateInventorySession')return getOrCreate_(p,u);if(p.action==='listActiveReservations')return listActiveReservations_(p,u);if(p.action==='listCompletedMedications')return listCompletedMedications_(p,u);if(p.action==='releaseReservation')return releaseReservation_(p,u);if(p.action==='saveInventoryItem')return saveInventoryItem_(p,u);if(p.action==='listInventoryRecords')return listInventoryRecords_(p,u);if(p.action==='correctInventoryItem')return correctInventoryItem_(p,u);if(p.action==='reserveMedication')return reserve_(p,u);if(p.action==='renewReservation')return renew_(p,u);if(p.action==='listMedications')return listMedications_();if(p.action==='createMedication'){admin_(u);return createMedication_(p,u);}if(p.action==='updateMedication'){admin_(u);return updateMedication_(p,u);}if(p.action==='setMedicationActive'){admin_(u);return setMedicationActive_(p,u);}if(p.action==='listUsers'){admin_(u);return listUsers_();}if(p.action==='createUser'){admin_(u);return createUser_(p,u);}if(p.action==='setUserActive'){admin_(u);return setUserActive_(p,u);}if(p.action==='resetPin'){admin_(u);return resetPin_(p,u);}if(p.action==='logout'){revoke_(p.token);return {loggedOut:true}};throw Error('Unsupported action')}
function login_(p){const r=findUser_(p.username);if(!r||!r.active||hash_(p.pin,r.salt)!==r.hash)throw Error('Invalid credentials');const t=Utilities.getUuid()+Utilities.getUuid(),now=Date.now();sheet_('Sessions').appendRow([Utilities.getUuid(),hashToken_(t),r.id,now+SESSION_MS,'',new Date(now),new Date(now)]);return {token:t,expiresAt:now+SESSION_MS,user:{id:r.id,username:r.username,name:r.name,role:r.role,active:r.active,mustChangePin:r.mustChangePin}}}
function requireSession_(t){const rows=sheet_('Sessions').getDataRange().getValues(),h=hashToken_(t),now=Date.now();for(let i=1;i<rows.length;i++)if(rows[i][1]===h&&String(rows[i][4])===''&&Number(rows[i][3])>now){const r=findUserById_(rows[i][2]);if(!r||!r.active)throw Error('Session invalid');return r}throw Error('Session expired or invalid')}
function getOrCreate_(p,u){const sh=sheet_('InventorySessions'),rows=sh.getDataRange().getValues();for(let i=1;i<rows.length;i++)if(rows[i][1]===p.pharmacyId&&rows[i][2]==='Active')return {id:rows[i][0],pharmacyId:p.pharmacyId,status:'Active',openedAt:rows[i][3]};const id=Utilities.getUuid(),d=new Date();sh.appendRow([id,p.pharmacyId,'Active',d,'',u.id,u.name]);return {id,pharmacyId:p.pharmacyId,status:'Active',openedAt:d}}
function listCompletedMedications_(p,u){
  const rows=sheet_('InventoryItems').getDataRange().getValues();
  const out=[];
  for(let i=1;i<rows.length;i++){
    if(rows[i][1]===p.sessionId&&rows[i][2]===p.pharmacyId&&rows[i][4]==='Completed')out.push(rows[i][3]);
  }
  return out;
}
function listActiveReservations_(p,u){
  const rows=sheet_('Reservations').getDataRange().getValues();
  const now=Date.now();
  const out=[];
  for(let i=1;i<rows.length;i++){
    if(rows[i][1]===p.sessionId&&rows[i][2]===p.pharmacyId&&Number(rows[i][7])>now)out.push({medicationId:rows[i][3],userId:rows[i][4],expiresAt:Number(rows[i][7])});
  }
  return out;
}function correctInventoryItem_(p,u){
  const itemId=String(p.itemId||''),batches=Array.isArray(p.batches)?p.batches:[];if(!itemId||!batches.length)throw Error('Invalid correction payload');
  const sh=sheet_('InventoryItems'),rows=sh.getDataRange().getValues(),head=rows[0].map(String);const col=n=>head.indexOf(n);const idCol=col('id'),statusCol=col('status'),ownerCol=col('countedByUserId');let idx=-1;for(let i=1;i<rows.length;i++)if(String(rows[i][idCol])===itemId){idx=i;break}if(idx<0||String(rows[idx][statusCol]).trim().toLowerCase()!=='completed')throw Error('Completed inventory record not found');const r=rows[idx];const role=String(u.role||'').trim().toLowerCase();const isAdmin=role==='admin';const authId=String(u.id||u.userId||'');if(!isAdmin&&String(r[ownerCol])!==authId)throw Error('You are not allowed to correct this record');
  const today=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyy-MM-dd'),seen={},old=[];const bs=sheet_('InventoryBatches'),br=bs.getDataRange().getValues();for(let i=1;i<br.length;i++)if(br[i][1]===itemId)old.push({batchNumber:br[i][2],expiryDate:br[i][3],quantity:br[i][4]});let total=0;batches.forEach(b=>{const n=String(b.batchNumber||'').trim(),e=String(b.expiryDate||'').slice(0,10),q=Number(b.quantity);if(!n||!e||e<today||!Number.isInteger(q)||q<0||seen[n.toLowerCase()])throw Error(e<today?'Expired medications cannot be included in inventory.':'Invalid or duplicate batch');seen[n.toLowerCase()]=true;total+=q});
  for(let i=br.length-1;i>=1;i--)if(br[i][1]===itemId)bs.deleteRow(i+1);batches.forEach(b=>bs.appendRow([Utilities.getUuid(),itemId,b.batchNumber,b.expiryDate,b.quantity]));sh.getRange(idx+1,6).setValue(total);sh.getRange(idx+1,10).setValue(new Date());const details={itemId,sessionId:r[1],pharmacyId:r[2],medicationId:r[3],oldBatches:old,newBatches:batches,oldTotal:r[5],newTotal:total};sheet_('AuditLog').appendRow([Utilities.getUuid(),u.id,u.name,'INVENTORY_CORRECTED','InventoryItem',itemId,JSON.stringify(details),new Date()]);return {corrected:true,itemId,totalQuantity:total};
}function medicationPharmacies_(v){if(Array.isArray(v))return v;try{const x=JSON.parse(String(v||'[]'));return Array.isArray(x)?x:[]}catch(e){return String(v||'').split(',').map(x=>x.trim()).filter(Boolean)}}
function listMedications_(){const rows=sheet_('Medications').getDataRange().getValues(),out=[];for(let i=1;i<rows.length;i++)out.push({id:rows[i][0],name:rows[i][1],code:rows[i][2],active:rows[i][3]===true||String(rows[i][3]).toLowerCase()==='true',pharmacies:medicationPharmacies_(rows[i][4])});return out}
function validMedicationPharmacies_(p){const allowed=['PH-MAIL','PH-DIA','PH-OUT'];return Array.isArray(p)&&p.every(x=>allowed.indexOf(String(x))>=0)}
function medicationDuplicate_(name,ignoreId){const n=String(name||'').trim().toLowerCase(),rows=sheet_('Medications').getDataRange().getValues();for(let i=1;i<rows.length;i++)if(String(rows[i][1]).trim().toLowerCase()===n&&rows[i][0]!==ignoreId)return true;return false}
function createMedication_(p,u){const name=String(p.name||'').trim(),ph=Array.isArray(p.pharmacies)?p.pharmacies:[];if(!name)throw Error('Medication name is required');if(!validMedicationPharmacies_(ph))throw Error('Invalid pharmacy availability');if(medicationDuplicate_(name,''))throw Error('Medication name already exists');const id=Utilities.getUuid(),sh=sheet_('Medications');sh.appendRow([id,name,String(p.code||''),true,JSON.stringify(ph)]);sheet_('AuditLog').appendRow([Utilities.getUuid(),u.id,u.name,'MEDICATION_CREATED','Medication',id,JSON.stringify({name,pharmacies:ph}),new Date()]);return {id,name,active:true,pharmacies:ph}}
function updateMedication_(p,u){const id=String(p.id||''),name=String(p.name||'').trim(),ph=Array.isArray(p.pharmacies)?p.pharmacies:[];if(!name||!validMedicationPharmacies_(ph))throw Error('Invalid medication data');const sh=sheet_('Medications'),rows=sh.getDataRange().getValues();for(let i=1;i<rows.length;i++)if(String(rows[i][0])===id){if(medicationDuplicate_(name,id))throw Error('Medication name already exists');const old={name:rows[i][1],pharmacies:medicationPharmacies_(rows[i][4])};sh.getRange(i+1,2).setValue(name);sh.getRange(i+1,5).setValue(JSON.stringify(ph));sheet_('AuditLog').appendRow([Utilities.getUuid(),u.id,u.name,'MEDICATION_UPDATED','Medication',id,JSON.stringify({old,new:{name,pharmacies:ph}}),new Date()]);return {id,name,active:rows[i][3]===true||String(rows[i][3]).toLowerCase()==='true',pharmacies:ph}}throw Error('Medication not found')}
function setMedicationActive_(p,u){const id=String(p.id||''),active=p.active===true||String(p.active).toLowerCase()==='true',sh=sheet_('Medications'),rows=sh.getDataRange().getValues();for(let i=1;i<rows.length;i++)if(String(rows[i][0])===id){const old=rows[i][3]===true||String(rows[i][3]).toLowerCase()==='true';sh.getRange(i+1,4).setValue(active);sheet_('AuditLog').appendRow([Utilities.getUuid(),u.id,u.name,active?'MEDICATION_ACTIVATED':'MEDICATION_DEACTIVATED','Medication',id,JSON.stringify({oldActive:old,newActive:active}),new Date()]);return {id,active}}throw Error('Medication not found')}function listInventoryRecords_(p,u){ 
  const meds=sheet_('Medications').getDataRange().getValues(),pharms=sheet_('Pharmacies').getDataRange().getValues(),items=sheet_('InventoryItems').getDataRange().getValues(),brows=sheet_('InventoryBatches').getDataRange().getValues();
  const medNames={},pharmNames={},batches={};for(let i=1;i<meds.length;i++)medNames[meds[i][0]]=meds[i][1];for(let i=1;i<pharms.length;i++)pharmNames[pharms[i][0]]=pharms[i][1];for(let i=1;i<brows.length;i++){const id=brows[i][1];(batches[id]||(batches[id]=[])).push({batchNumber:brows[i][2],expiryDate:brows[i][3],quantity:brows[i][4]});}
  const out=[];for(let i=1;i<items.length;i++){const r=items[i];if(r[4]!=='Completed'||(u.role!=='admin'&&r[6]!==u.id))continue;out.push({itemId:r[0],sessionId:r[1],pharmacyId:r[2],pharmacyName:pharmNames[r[2]]||r[2],medicationId:r[3],medicationName:medNames[r[3]]||r[3],totalQuantity:r[5],countedByUserId:r[6],countedByName:r[7],completedAt:r[8],batches:batches[r[0]]||[]});}return out;
}function saveInventoryItem_(p,u){
  const sessionId=String(p.sessionId||''),pharmacyId=String(p.pharmacyId||''),medicationId=String(p.medicationId||''),requestId=String(p.clientRequestId||'');
  const batches=Array.isArray(p.batches)?p.batches:[];
  if(!sessionId||!pharmacyId||!medicationId||!requestId||!batches.length)throw Error('Invalid inventory payload');
  const sessionRows=sheet_('InventorySessions').getDataRange().getValues();
  if(!sessionRows.some(r=>r[0]===sessionId&&r[1]===pharmacyId&&r[2]==='Active'))throw Error('Inventory session is not active');
  const itemSh=sheet_('InventoryItems'),itemRows=itemSh.getDataRange().getValues();
  for(let i=1;i<itemRows.length;i++){
    if(itemRows[i][10]===requestId){
      if(itemRows[i][1]!==sessionId||itemRows[i][2]!==pharmacyId||itemRows[i][3]!==medicationId||itemRows[i][6]!==u.id)throw Error('Client request belongs to another context');
      return {saved:true,itemId:itemRows[i][0],clientRequestId:requestId,idempotent:true};
    }
  }
  for(let i=1;i<itemRows.length;i++)if(itemRows[i][1]===sessionId&&itemRows[i][2]===pharmacyId&&itemRows[i][3]===medicationId&&itemRows[i][4]==='Completed')throw Error('Medication already completed');
  const resRows=sheet_('Reservations').getDataRange().getValues(),now=Date.now();let resIndex=-1;for(let i=1;i<resRows.length;i++)if(resRows[i][1]===sessionId&&resRows[i][2]===pharmacyId&&resRows[i][3]===medicationId&&resRows[i][4]===u.id&&Number(resRows[i][7])>now){resIndex=i;break}if(resIndex<0)throw Error('Valid reservation required');
  const today=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyy-MM-dd');let total=0;const seen={};batches.forEach(b=>{const expiry=String(b.expiryDate||'').slice(0,10);if(!expiry||expiry<today)throw Error('Expired medications cannot be included in inventory.');const n=String(b.batchNumber||'').trim(),q=Number(b.quantity);if(!n||!b.expiryDate||!Number.isInteger(q)||q<0||seen[n.toLowerCase()])throw Error('Invalid or duplicate batch');seen[n.toLowerCase()]=true;total+=q});
  const itemId=Utilities.getUuid(),completedAt=new Date(),updatedAt=new Date();itemSh.appendRow([itemId,sessionId,pharmacyId,medicationId,'Completed',total,u.id,u.name,completedAt,updatedAt,requestId]);
  const batchSh=sheet_('InventoryBatches');batches.forEach(b=>batchSh.appendRow([Utilities.getUuid(),itemId,b.batchNumber,b.expiryDate,b.quantity]));
  sheet_('Reservations').getRange(resIndex+1,8).setValue(now);
  const result={saved:true,itemId,clientRequestId:requestId,idempotent:false};sheet_('AuditLog').appendRow([Utilities.getUuid(),u.id,u.name,'INVENTORY_SAVED','InventoryItem',itemId,JSON.stringify({sessionId,pharmacyId,medicationId,clientRequestId:requestId}),new Date()]);return result;
}
function migrateInventoryItemsSchema(){const sh=sheet_('InventoryItems'),rows=sh.getDataRange().getValues();const target=headers_('InventoryItems');if(rows.length===0){sh.appendRow(target);return 'InventoryItems initialized';}const old=rows[0].map(String),idx=n=>old.indexOf(n),out=[target];for(let i=1;i<rows.length;i++){const r=rows[i];out.push([r[idx('id')],r[idx('sessionId')],r[idx('pharmacyId')]||'',r[idx('medicationId')],r[idx('status')],r[idx('totalQuantity')],r[idx('countedByUserId')]||'',r[idx('countedByName')]||r[idx('actorName')]||'',r[idx('completedAt')]||'',r[idx('updatedAt')],r[idx('clientRequestId')]||'']);}sh.getRange(1,1,out.length,target.length).setValues(out);return 'InventoryItems migrated';}function releaseReservation_(p,u){
  const sh=sheet_('Reservations');
  const rows=sh.getDataRange().getValues();
  const now=Date.now();
  for(let i=1;i<rows.length;i++){
    const owned=rows[i][1]===p.sessionId&&rows[i][2]===p.pharmacyId&&rows[i][3]===p.medicationId&&rows[i][4]===u.id&&Number(rows[i][7])>now;
    if(owned){
      sh.getRange(i+1,8).setValue(now);
      sheet_('AuditLog').appendRow([Utilities.getUuid(),u.id,u.name,'RESERVATION_RELEASED','Reservation',rows[i][0],JSON.stringify({sessionId:p.sessionId,pharmacyId:p.pharmacyId,medicationId:p.medicationId}),new Date()]);
      return {released:true};
    }
  }
  throw Error('Reservation not found or not owned by current user');
}function reserve_(p,u){const sh=sheet_('Reservations'),rows=sh.getDataRange().getValues(),now=Date.now();for(let i=1;i<rows.length;i++)if(rows[i][1]===p.sessionId&&rows[i][2]===p.pharmacyId&&rows[i][3]===p.medicationId&&Number(rows[i][7])>now){if(rows[i][4]===u.id)return {reservationId:rows[i][0],token:rows[i][5],expiresAt:now+RESERVATION_MS,reused:true};throw Error('This medication is currently being counted by another user.')}const id=Utilities.getUuid(),t=Utilities.getUuid(),e=now+RESERVATION_MS;sh.appendRow([id,p.sessionId,p.pharmacyId,p.medicationId,u.id,t,new Date(now),e]);return {reservationId:id,token:t,expiresAt:e,reused:false}}
function renew_(p,u){const rows=sheet_('Reservations').getDataRange().getValues(),now=Date.now();for(let i=1;i<rows.length;i++)if(rows[i][5]===p.token&&rows[i][4]===u.id&&Number(rows[i][7])>now){sheet_('Reservations').getRange(i+1,8).setValue(now+RESERVATION_MS);return {expiresAt:now+RESERVATION_MS}}throw Error('Reservation expired')}
function findUser_(n){const rows=sheet_('Users').getDataRange().getValues();for(let i=1;i<rows.length;i++)if(String(rows[i][1]).toLowerCase()===String(n).toLowerCase())return {id:rows[i][0],username:rows[i][1],name:rows[i][2],role:rows[i][3],active:rows[i][4]===true,salt:rows[i][5],hash:rows[i][6],mustChangePin:rows[i][7]===true}}
function findUserById_(id){const r=sheet_('Users').getDataRange().getValues();for(let i=1;i<r.length;i++)if(r[i][0]===id)return findUser_(r[i][1])}
function hash_(p,s){let v=s+'|'+p+'|'+PropertiesService.getScriptProperties().getProperty('PIN_PEPPER');for(let i=0;i<12000;i++)v=hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,v));return v}function hashToken_(x){return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,x))}function hex_(a){return a.map(b=>('0'+((b+256)%256).toString(16)).slice(-2)).join('')}
function revoke_(t){const sh=sheet_('Sessions'),h=hashToken_(t),r=sh.getDataRange().getValues();for(let i=1;i<r.length;i++)if(r[i][1]===h)sh.getRange(i+1,5).setValue(new Date())}function sheet_(n){return SpreadsheetApp.getActive().getSheetByName(n)}function withLock_(f){const l=LockService.getScriptLock();if(!l.tryLock(10000))throw Error('Busy');try{return f()}finally{l.releaseLock()}}function json_(x){return ContentService.createTextOutput(JSON.stringify(x)).setMimeType(ContentService.MimeType.JSON)}
function admin_(u){if(String(u&&u.role||'').trim().toLowerCase()!=='admin')throw Error('Administrator permission required')}
function listUsers_(){return sheet_('Users').getDataRange().getValues().slice(1).map(r=>({id:r[0],username:r[1],name:r[2],role:r[3],active:r[4]===true,mustChangePin:r[7]===true}))}
function createUser_(p,a){const username=String(p.username||'').trim().toLowerCase(),name=String(p.name||'').trim(),role=String(p.role||'').toLowerCase();if(!name||!username||!['admin','employee'].includes(role)||findUser_(username))throw Error('Invalid or duplicate user');const pin=String(Math.floor(100000+Math.random()*900000)),salt=Utilities.getUuid(),id=Utilities.getUuid();sheet_('Users').appendRow([id,username,name,role,true,salt,hash_(pin,salt),true,new Date(),new Date()]);return {user:{id,username,name,role,active:true,mustChangePin:true},temporaryPin:pin}}
function resolveUser_(p){return (p.userId&&findUserById_(p.userId))||findUser_(p.username)}
function setUserActive_(p,a){const r=resolveUser_(p);if(!r)throw Error('User not found');if(r.id===a.id&&!p.active)throw Error('You cannot disable your own account');const sh=sheet_('Users'),rows=sh.getDataRange().getValues();for(let i=1;i<rows.length;i++)if(rows[i][0]===r.id){sh.getRange(i+1,5).setValue(Boolean(p.active));if(!p.active)revokeUserSessions_(r.id);return {active:Boolean(p.active)}}}
function resetPin_(p,a){const r=resolveUser_(p);if(!r)throw Error('User not found');const pin=String(Math.floor(100000+Math.random()*900000)),salt=Utilities.getUuid(),sh=sheet_('Users'),rows=sh.getDataRange().getValues();for(let i=1;i<rows.length;i++)if(rows[i][0]===r.id){sh.getRange(i+1,6,1,3).setValues([[salt,hash_(pin,salt),true]]);revokeUserSessions_(r.id);return {temporaryPin:pin}}}
function changePin_(p,u){const current=String(p.currentPin||''),next=String(p.newPin||''),confirm=String(p.confirmPin||'');if(!/^\d{6}$/.test(next)||next!==confirm)throw Error('New PIN must be 6 matching digits');if(hash_(current,u.salt)!==u.hash)throw Error('Current PIN is incorrect');const salt=Utilities.getUuid(),sh=sheet_('Users'),rows=sh.getDataRange().getValues();for(let i=1;i<rows.length;i++)if(rows[i][0]===u.id){sh.getRange(i+1,6,1,3).setValues([[salt,hash_(next,salt),false]]);return {mustChangePin:false}}throw Error('User not found')}
function revokeUserSessions_(id){const sh=sheet_('Sessions'),r=sh.getDataRange().getValues();for(let i=1;i<r.length;i++)if(r[i][2]===id&&String(r[i][4])==='')sh.getRange(i+1,5).setValue(new Date())}
















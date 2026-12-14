const CFG={DB:'XLSMART Sales Workspace - Database',PROP:'XLSMART_DB_ID',PROFILE:{name:'Jalludin',role:'Outstore Promotor',id:'TF-26055195',phone:'0881080694771',joinDate:'18 Mei 2026',email:'Jalludin.jl@gmail.com'}};
function doGet(){return HtmlService.createHtmlOutputFromFile('Index').setTitle('XLSMART Sales Workspace').addMetaTag('viewport','width=device-width, initial-scale=1');}
function setup(){const ss=db_();sheet_('Activations',['id','number','brand','category','activationDate','createdAt','status','deleted','updatedAt']);sheet_('Audit',['timestamp','action','recordId','details']);sheet_('Targets',['period','total','regular','seeding','smartfren','xl','axis','updatedAt']);repairLegacyNumbers_();migrateEligibleStatuses_();return {ok:true,url:ss.getUrl(),name:ss.getName()};}
let SS_MEMO_=null;
function db_(){if(SS_MEMO_)return SS_MEMO_;const p=PropertiesService.getScriptProperties(),id=p.getProperty(CFG.PROP);if(id){try{SS_MEMO_=SpreadsheetApp.openById(id);return SS_MEMO_}catch(e){}}const s=SpreadsheetApp.create(CFG.DB);p.setProperty(CFG.PROP,s.getId());SS_MEMO_=s;return s;}
function setupOnce_(){const p=PropertiesService.getScriptProperties();if(p.getProperty('SETUP_V27'))return;setup();p.setProperty('SETUP_V27','1');}
function sheet_(n,h){const s=db_();let sh=s.getSheetByName(n);if(!sh)sh=s.insertSheet(n);if(!sh.getLastRow())sh.appendRow(h);return sh;}
function repairLegacyNumbers_(){
  const sh=sheet_('Activations',[]),last=sh.getLastRow();if(last<2)return;
  const range=sh.getRange(2,2,last-1,1),values=range.getValues();let changed=false;
  const fixed=values.map(row=>{let raw=String(row[0]==null?'':row[0]).trim();if(/^8\d{9,11}$/.test(raw))raw='0'+raw;if(raw!==String(row[0]==null?'':row[0]).trim())changed=true;return [raw];});
  if(changed)range.setNumberFormat('@').setValues(fixed);
}
function migrateEligibleStatuses_(){const sh=sheet_('Activations',[]),last=sh.getLastRow();if(last<2)return;const range=sh.getRange(2,7,last-1,1),values=range.getValues();let changed=false;values.forEach(r=>{const status=String(r[0]||'').trim();if(!status||status==='Pending Verification'){r[0]='Eligible';changed=true;}});if(changed)range.setValues(values);}
function rows_(n){const headers=n==='Activations'?['id','number','brand','category','activationDate','createdAt','status','deleted','updatedAt']:n==='Targets'?['period','total','regular','seeding','smartfren','xl','axis','updatedAt']:['timestamp','action','recordId','details'];const v=sheet_(n,headers).getDataRange().getValues();return v.length<2?[]:v.slice(1).filter(r=>r.some(x=>x!==''&&x!==null)).map(r=>v[0].reduce((o,k,i)=>(o[k]=r[i],o),{}));}
function today_(){return Utilities.formatDate(new Date(),'Asia/Jakarta','yyyy-MM-dd');}
function norm_(v){let n=String(v||'').replace(/\D/g,'');if(n.startsWith('62'))n='0'+n.slice(2);else if(n.startsWith('8'))n='0'+n;return n;}
function date_(v){
  if(v instanceof Date&&!isNaN(v.getTime()))return Utilities.formatDate(v,'Asia/Jakarta','yyyy-MM-dd');
  if(typeof v==='number'&&isFinite(v)){const d=new Date(Date.UTC(1899,11,30)+Math.round(v)*86400000);return Utilities.formatDate(d,'Asia/Jakarta','yyyy-MM-dd');}
  const s=String(v==null?'':v).trim();if(!s)return '';
  let m=s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);if(m)return m[1]+'-'+('0'+m[2]).slice(-2)+'-'+('0'+m[3]).slice(-2);
  m=s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/);if(m)return m[3]+'-'+('0'+m[2]).slice(-2)+'-'+('0'+m[1]).slice(-2);
  const months={jan:'01',januari:'01',feb:'02',februari:'02',mar:'03',maret:'03',apr:'04',april:'04',may:'05',mei:'05',jun:'06',juni:'06',jul:'07',juli:'07',aug:'08',agu:'08',agustus:'08',sep:'09',september:'09',oct:'10',okt:'10',oktober:'10',nov:'11',november:'11',dec:'12',des:'12',desember:'12'};
  m=s.toLowerCase().match(/^(\d{1,2})\s+([a-z]+)\s+(\d{4})$/);if(m&&months[m[2]])return m[3]+'-'+months[m[2]]+'-'+('0'+m[1]).slice(-2);
  return s;
}
function displayNumber_(v){return norm_(v);}
function activations_(){return rows_('Activations').filter(r=>String(r.deleted).toLowerCase()!=='true').map(r=>({id:String(r.id),number:displayNumber_(r.number),brand:String(r.brand),category:String(r.category),activationDate:date_(r.activationDate),createdAt:r.createdAt instanceof Date?r.createdAt.getTime():0,status:String(r.status||'Pending Verification'),iccid:String(r.iccid==null?'':r.iccid).trim()}));}
function cnt_(l,cat,st){return l.filter(x=>(!cat||x.category===cat)&&(!st||x.status===st)).length;}
function stats_(l){
  const reg=cnt_(l,'Reguler'),seed=cnt_(l,'Seeding'),badReg=cnt_(l,'Reguler','BAD SRC'),badSeed=cnt_(l,'Seeding','BAD SRC'),nvReg=cnt_(l,'Reguler','NOT VALID'),nvSeed=cnt_(l,'Seeding','NOT VALID');
  return {activation:reg+seed,regular:reg,seeding:seed,bad:badReg+badSeed,badReg:badReg,badSeed:badSeed,notValid:nvReg+nvSeed,nvReg:nvReg,nvSeed:nvSeed,ncaReg:reg-badReg-nvReg,ncaSeed:seed-badSeed-nvSeed,nca:(reg-badReg-nvReg)+(seed-badSeed-nvSeed)};
}
function getInitialData(){const a=activations_(),t=today_(),month=t.slice(0,7),d=a.filter(x=>date_(x.activationDate)===t),m=a.filter(x=>date_(x.activationDate).slice(0,7)===month),target=getMonthlyTarget(month);const ms=stats_(m);ms.byBrand={Smartfren:m.filter(x=>x.brand==='Smartfren'&&x.status==='Eligible').length,XL:m.filter(x=>x.brand==='XL'&&x.status==='Eligible').length,AXIS:m.filter(x=>x.brand==='AXIS'&&x.status==='Eligible').length};return {profile:CFG.PROFILE,today:t,summary:stats_(d),monthly:ms,target,recent:a.sort((x,y)=>y.createdAt-x.createdAt).slice(0,100)};}
function checkNumberRegistered(value){const n=norm_(value);if(n.length<8)return {exists:false,valid:false};const found=activations_().find(x=>norm_(x.number)===n);return {exists:!!found,valid:true,number:n,record:found?{brand:found.brand,category:found.category,status:found.status,activationDate:found.activationDate,iccid:found.iccid||''}:null};}
function iccSame_(a,b){if(!a||!b)return false;return (a.length===6||b.length===6)?a.slice(-6)===b.slice(-6):a===b;}
function updateIccid(o){setupOnce_();const n=norm_(o&&o.number),v=String((o&&o.iccid)||'').replace(/\D/g,'');if(n.length<8)throw Error('Nomor tidak valid.');if(v&&!(v.length===6||/^89\d{16,18}$/.test(v)))throw Error('ICCID harus 6 angka terakhir atau ICCID utuh.');const lock=LockService.getScriptLock();lock.waitLock(20000);try{const sh=sheet_('Activations',[]),col=ensureIccidCol_(sh),last=sh.getLastRow();if(last<2)throw Error('Data kosong.');const h=sh.getRange(1,1,1,Math.max(sh.getLastColumn(),col)).getValues()[0],nc=h.indexOf('number')+1,dc=h.indexOf('deleted')+1,N=last-1,nums=sh.getRange(2,nc,N,1).getValues(),del=dc?sh.getRange(2,dc,N,1).getValues():null,ic=sh.getRange(2,col,N,1).getValues(),isDel=i=>del&&String(del[i][0]).toLowerCase()==='true';let row=-1;for(let i=0;i<N;i++){if(isDel(i))continue;if(norm_(nums[i][0])===n){row=i;break;}}if(row<0)throw Error('Nomor belum terdaftar.');if(v){for(let i=0;i<N;i++){if(i!==row&&!isDel(i)&&iccSame_(String(ic[i][0]||'').trim(),v))throw Error('ICCID sudah dipakai nomor lain.');}}const old=String(ic[row][0]||'').trim();sh.getRange(row+2,col).setNumberFormat('@').setValue(v);audit_('UPDATE_ICCID','',JSON.stringify({number:n,old:old,iccid:v}));return {ok:true};}finally{lock.releaseLock();}}
function setIccid(o){setupOnce_();const n=norm_(o&&o.number),v=String((o&&o.iccid)||'').replace(/\D/g,'');if(n.length<8)throw Error('Nomor tidak valid.');if(!(v.length===6||/^89\d{16,18}$/.test(v)))throw Error('ICCID harus 6 angka terakhir atau ICCID utuh.');const lock=LockService.getScriptLock();lock.waitLock(20000);try{const sh=sheet_('Activations',[]),col=ensureIccidCol_(sh),last=sh.getLastRow();if(last<2)throw Error('Data kosong.');const h=sh.getRange(1,1,1,Math.max(sh.getLastColumn(),col)).getValues()[0],nc=h.indexOf('number')+1,dc=h.indexOf('deleted')+1,N=last-1,nums=sh.getRange(2,nc,N,1).getValues(),del=dc?sh.getRange(2,dc,N,1).getValues():null,ic=sh.getRange(2,col,N,1).getValues(),isDel=i=>del&&String(del[i][0]).toLowerCase()==='true';let row=-1;for(let i=0;i<N;i++){if(isDel(i))continue;if(norm_(nums[i][0])===n){row=i;break;}}if(row<0)throw Error('Nomor belum terdaftar.');if(String(ic[row][0]||'').trim())throw Error('Nomor ini sudah punya ICCID.');for(let i=0;i<N;i++){if(!isDel(i)&&iccSame_(String(ic[i][0]||'').trim(),v))throw Error('ICCID sudah dipakai nomor lain.');}sh.getRange(row+2,col).setNumberFormat('@').setValue(v);audit_('SET_ICCID','',JSON.stringify({number:n,iccid:v}));return {ok:true};}finally{lock.releaseLock();}}
function ensureIccidCol_(sh){const lc=Math.max(sh.getLastColumn(),9),h=sh.getRange(1,1,1,lc).getValues()[0],i=h.indexOf('iccid');if(i>=0)return i+1;const c=lc+1;sh.getRange(1,c).setValue('iccid');return c;}
function saveActivationBatch(d){setupOnce_();if(!d||!Array.isArray(d.numbers)||!d.numbers.length)throw Error('Masukkan minimal satu nomor.');if(!['Smartfren','XL','AXIS'].includes(d.brand))throw Error('Brand tidak valid.');if(!['Reguler','Seeding'].includes(d.category))throw Error('Kategori tidak valid.');const lock=LockService.getScriptLock();lock.waitLock(20000);try{const sh=sheet_('Activations',[]),iccCol=ensureIccidCol_(sh),icc=d.iccids||{},known=new Set(activations_().map(x=>norm_(x.number))),added=[],duplicates=[],invalid=[],batchSeen=new Set();const out=[],stNew=d.status==='NOT VALID'?'NOT VALID':'Eligible';d.numbers.forEach(x=>{const n=norm_(x);if(n.length<8){invalid.push(String(x));return;}if(batchSeen.has(n)||known.has(n)){duplicates.push(n);return;}batchSeen.add(n);const nowD=new Date();const row=[Utilities.getUuid(),n,d.brand,d.category,d.date||today_(),nowD,stNew,false,nowD];while(row.length<iccCol-1)row.push('');row[iccCol-1]=String(icc[n]||icc[x]||'').replace(/\D/g,'');out.push(row);known.add(n);added.push(n);});if(out.length){const start=sh.getLastRow()+1;sh.getRange(start,2,out.length,1).setNumberFormat('@');sh.getRange(start,iccCol,out.length,1).setNumberFormat('@');sh.getRange(start,1,out.length,iccCol).setValues(out);}audit_('BATCH_ADD','',JSON.stringify({brand:d.brand,category:d.category,date:d.date,status:stNew,added,duplicates,invalid}));return {added,duplicates,invalid};}finally{lock.releaseLock();}}
function searchNumbers(q){q=norm_(q);if(q.length<3)return [];return activations_().filter(x=>x.number.includes(q)).slice(0,5);}
function searchBadSrcCandidates(q){q=norm_(q);if(q.length<3)return [];return activations_().filter(x=>x.number.includes(q)&&x.status!=='BAD SRC'&&x.status!=='NOT VALID'&&['Reguler','Seeding'].includes(x.category)).slice(0,50);}
function markBadSrcBatch(ids){if(!Array.isArray(ids)||!ids.length)throw Error('Pilih minimal satu nomor.');const sh=sheet_('Activations',[]),all=activations_(),map=new Map(all.map(x=>[x.id,x]));const unique=[...new Set(ids.map(String))];const valid=unique.map(id=>map.get(id));if(valid.some(x=>!x))throw Error('Ada nomor yang tidak ditemukan dalam riwayat aktivasi.');if(valid.some(x=>x.status==='BAD SRC'))throw Error('Ada nomor yang sudah berstatus BAD SRC. Muat ulang pencarian.');if(valid.some(x=>x.status==='NOT VALID'))throw Error('Ada nomor Tidak valid. Nomor Tidak valid tidak bisa ditandai BAD SRC.');if(valid.some(x=>!['Reguler','Seeding'].includes(x.category)))throw Error('BAD SRC hanya bisa diterapkan pada nomor Reguler atau Seeding.');const rowMap=new Map();const vals=sh.getDataRange().getValues();for(let i=1;i<vals.length;i++)rowMap.set(String(vals[i][0]),i+1);const now=new Date();valid.forEach(x=>{const row=rowMap.get(x.id);if(!row)throw Error('Nomor tidak ditemukan.');sh.getRange(row,7,1,3).setValues([['BAD SRC',vals[row-1][7],now]]);});audit_('MARK_BAD_SRC_BATCH','',JSON.stringify({ids:unique,numbers:valid.map(x=>x.number)}));return {ok:true,updated:valid.length};}
function targetSheet_(){
  const sh=sheet_('Targets',['period','total','regular','seeding','smartfren','xl','axis','updatedAt']);
  const required=['period','total','regular','seeding','smartfren','xl','axis','updatedAt'];
  let lastCol=Math.max(sh.getLastColumn(),1);
  let headers=sh.getRange(1,1,1,lastCol).getValues()[0].map(x=>String(x||'').trim());
  if(!headers.some(Boolean)){sh.getRange(1,1,1,required.length).setValues([required]);headers=required.slice();}
  required.forEach(k=>{if(!headers.includes(k)){headers.push(k);sh.getRange(1,headers.length).setValue(k);}});
  return {sh,headers,map:headers.reduce((o,k,i)=>(o[k]=i+1,o),{})};
}
function periodKey_(v){
  if(v instanceof Date)return Utilities.formatDate(v,Session.getScriptTimeZone(),'yyyy-MM');
  const s=String(v||'').trim();
  if(/^\d{4}-\d{2}$/.test(s))return s;
  const m=s.match(/^(\d{4})[\/-](\d{1,2})/);return m?m[1]+'-'+('0'+m[2]).slice(-2):s;
}
function getMonthlyTarget(period){
  period=String(period||'');if(!/^\d{4}-\d{2}$/.test(period))throw Error('Periode target tidak valid.');
  const o=targetSheet_(),sh=o.sh,last=sh.getLastRow();
  if(last<2)return {period,smartfren:0,xl:0,axis:0,total:0};
  const vals=sh.getRange(2,1,last-1,sh.getLastColumn()).getValues();
  for(let i=vals.length-1;i>=0;i--){
    const row=vals[i],key=periodKey_(row[o.map.period-1]);
    if(key===period){
      const smartfren=Number(row[o.map.smartfren-1]||0),xl=Number(row[o.map.xl-1]||0),axis=Number(row[o.map.axis-1]||0);
      const u=row[o.map.updatedAt-1];return {period,smartfren,xl,axis,total:smartfren+xl+axis,updatedAt:u instanceof Date?u.getTime():null};
    }
  }
  return {period,smartfren:0,xl:0,axis:0,total:0};
}
function saveMonthlyTarget(d){
  if(!d||!/^[0-9]{4}-[0-9]{2}$/.test(String(d.period||'')))throw Error('Periode target tidak valid.');
  const fields=['smartfren','xl','axis'];
  const nums=fields.map(k=>{const raw=String(d[k]==null?'':d[k]).trim();if(raw!==''&&!/^[0-9]+$/.test(raw))throw Error('Target '+k+' harus berupa angka bulat.');const n=raw===''?0:Number(raw);if(!Number.isSafeInteger(n)||n<0)throw Error('Target '+k+' tidak valid.');return n;});
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const o=targetSheet_(),sh=o.sh,map=o.map,period=String(d.period),total=nums.reduce((a,b)=>a+b,0),last=sh.getLastRow();
    let row=0;
    if(last>=2){const vals=sh.getRange(2,map.period,last-1,1).getValues();for(let i=vals.length-1;i>=0;i--){if(periodKey_(vals[i][0])===period){row=i+2;break;}}}
    if(!row)row=last+1;
    const values={period,total,regular:0,seeding:0,smartfren:nums[0],xl:nums[1],axis:nums[2],updatedAt:new Date()};
    Object.keys(values).forEach(k=>sh.getRange(row,map[k]).setValue(values[k]));
    sh.getRange(row,map.period).setNumberFormat('@').setValue(period);
    audit_('SAVE_MONTHLY_TARGET',period,JSON.stringify({smartfren:nums[0],xl:nums[1],axis:nums[2],total}));
    SpreadsheetApp.flush();
    const check=getMonthlyTarget(period);
    if(check.total!==total||check.smartfren!==nums[0]||check.xl!==nums[1]||check.axis!==nums[2])throw Error('Target belum berhasil diverifikasi dari database. Silakan coba lagi.');
    return {ok:true,period,smartfren:nums[0],xl:nums[1],axis:nums[2],total};
  }finally{lock.releaseLock();}
}
function markBadSrc(id){const r=find_(id);if(!r)throw Error('Nomor tidak ditemukan.');const sh=sheet_('Activations',[]);if(sh.getRange(r,7).getValue()==='BAD SRC')throw Error('Nomor sudah BAD SRC.');if(sh.getRange(r,7).getValue()==='NOT VALID')throw Error('Nomor Tidak valid tidak bisa ditandai BAD SRC.');sh.getRange(r,7).setValue('BAD SRC');sh.getRange(r,9).setValue(new Date());audit_('MARK_BAD_SRC',id,'');return {ok:true};}
function markEligible(id){const r=find_(id);if(!r)throw Error('Nomor tidak ditemukan.');const sh=sheet_('Activations',[]);if(sh.getRange(r,7).getValue()==='BAD SRC')throw Error('Nomor BAD SRC tidak bisa Eligible.');sh.getRange(r,7).setValue('Eligible');sh.getRange(r,9).setValue(new Date());audit_('MARK_ELIGIBLE',id,'');return {ok:true};}
function updateActivation(o){const r=find_(o.id);if(!r)throw Error('Nomor tidak ditemukan.');const c=o.changes||{},sh=sheet_('Activations',[]),map={number:2,brand:3,category:4,activationDate:5};if(c.number!==undefined){const n=norm_(c.number);if(n.length<8)throw Error('Nomor tidak valid.');if(activations_().some(x=>x.number===n&&x.id!==o.id))throw Error('Nomor sudah tersimpan.');sh.getRange(r,2).setNumberFormat('@').setValue(n);}if(c.brand!==undefined){if(!['Smartfren','XL','AXIS'].includes(c.brand))throw Error('Brand tidak valid.');sh.getRange(r,3).setValue(c.brand);}if(c.category!==undefined){if(!['Reguler','Seeding'].includes(c.category))throw Error('Kategori tidak valid.');sh.getRange(r,4).setValue(c.category);}if(c.activationDate!==undefined)sh.getRange(r,5).setValue(c.activationDate);sh.getRange(r,9).setValue(new Date());audit_('EDIT',o.id,JSON.stringify(c));return {ok:true};}
function deleteActivation(id){const r=find_(id);if(!r)throw Error('Nomor tidak ditemukan.');const sh=sheet_('Activations',[]);sh.getRange(r,8).setValue(true);sh.getRange(r,9).setValue(new Date());audit_('SOFT_DELETE',id,'');return {ok:true};}
function find_(id){const v=sheet_('Activations',[]).getDataRange().getValues();for(let i=1;i<v.length;i++)if(String(v[i][0])===String(id)&&String(v[i][7]).toLowerCase()!=='true')return i+1;return null;}
function audit_(a,id,d){sheet_('Audit',[]).appendRow([new Date(),a,id,d]);}

const API_TOKEN='jalludin-xk29-rahasia';
// ===== TIDAK VALID (V32) =====
function markNotValid(ids){
  if(!Array.isArray(ids)||!ids.length)throw Error('Pilih minimal satu nomor.');
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const sh=sheet_('Activations',[]),map=new Map(activations_().map(x=>[x.id,x]));
    const unique=[...new Set(ids.map(String))],valid=unique.map(id=>map.get(id));
    if(valid.some(x=>!x))throw Error('Ada nomor yang tidak ditemukan.');
    if(valid.some(x=>x.status==='BAD SRC'))throw Error('Nomor BAD SRC tidak bisa dijadikan Tidak valid.');
    const rowMap=new Map(),vals=sh.getDataRange().getValues();
    for(let i=1;i<vals.length;i++)rowMap.set(String(vals[i][0]),i+1);
    const now=new Date();
    valid.forEach(x=>{const row=rowMap.get(x.id);if(!row)throw Error('Nomor tidak ditemukan.');sh.getRange(row,7).setValue('NOT VALID');sh.getRange(row,9).setValue(now);});
    audit_('MARK_NOT_VALID','',JSON.stringify({ids:unique,numbers:valid.map(x=>x.number)}));
    return {ok:true,updated:valid.length};
  }finally{lock.releaseLock();}
}
function unmarkNotValid(id){
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const r=find_(id);if(!r)throw Error('Nomor tidak ditemukan.');
    const sh=sheet_('Activations',[]);
    if(sh.getRange(r,7).getValue()!=='NOT VALID')throw Error('Nomor ini tidak berstatus Tidak valid.');
    sh.getRange(r,7).setValue('Eligible');sh.getRange(r,9).setValue(new Date());
    audit_('UNMARK_NOT_VALID',id,'');
    return {ok:true};
  }finally{lock.releaseLock();}
}
const API_FUNCS={markNotValid,unmarkNotValid,updateIccid,setIccid,getInitialData,checkNumberRegistered,saveActivationBatch,searchNumbers,searchBadSrcCandidates,markBadSrcBatch,getMonthlyTarget,saveMonthlyTarget,markBadSrc,markEligible,updateActivation,deleteActivation,getBadSrcList,unmarkBadSrc,getFinanceAll,saveFinance,deleteFinance,importActivations,getActivationsByDate,setKoreksi,clearKoreksi,getDatabase,updateFinance};
function doPost(e){
  const out=o=>ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
  try{
    const req=JSON.parse(e.postData.contents||'{}');
    if(!req.token||req.token!==API_TOKEN)return out({ok:false,error:'Token tidak valid.'});
    const fn=API_FUNCS[req.fn];
    if(typeof fn!=='function')return out({ok:false,error:'Fungsi tidak dikenal.'});
    const result=(req.arg===null||req.arg===undefined)?fn():fn(req.arg);
    return out({ok:true,result:result===undefined?null:result});
  }catch(err){return out({ok:false,error:String(err&&err.message?err.message:err)});}
}

function getBadSrcList(period){
  period=String(period||today_().slice(0,7));
  if(!/^\d{4}-\d{2}$/.test(period))throw Error('Periode tidak valid.');
  return activations_()
    .filter(x=>x.status==='BAD SRC'&&date_(x.activationDate).slice(0,7)===period)
    .sort((a,b)=>String(date_(b.activationDate)).localeCompare(String(date_(a.activationDate)))||b.createdAt-a.createdAt)
    .map(x=>({id:x.id,number:x.number,brand:x.brand,category:x.category,activationDate:date_(x.activationDate),status:x.status,iccid:x.iccid||''}));
}
function unmarkBadSrc(id){
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const r=find_(id);if(!r)throw Error('Nomor tidak ditemukan.');
    const sh=sheet_('Activations',[]);
    if(sh.getRange(r,7).getValue()!=='BAD SRC')throw Error('Nomor ini tidak berstatus BAD SRC.');
    sh.getRange(r,7).setValue('Eligible');sh.getRange(r,9).setValue(new Date());
    audit_('UNMARK_BAD_SRC',id,'');
    return {ok:true};
  }finally{lock.releaseLock();}
}

// V24: koreksi In/Out, Data Base
// ===== FINANCE (V22) - catatan pribadi, terpisah dari Dashboard =====
const FIN_HEAD=['id','type','date','cardPrice','service','qty','amount','note','createdAt','deleted','stockMonth'];
function finSheet_(){
  const sh=sheet_('Finance',FIN_HEAD);
  if(String(sh.getRange(1,11).getValue())!=='stockMonth'){sh.getRange(1,11).setValue('stockMonth');}
  return sh;
}
// Bulan stok sebuah penjualan (YYYY-MM). Kosong = ikut bulan tanggalnya.
function sm_(v){
  if(v instanceof Date&&!isNaN(v.getTime()))return Utilities.formatDate(v,'Asia/Jakarta','yyyy-MM');
  const m=String(v==null?'':v).trim().match(/^(\d{4})-(\d{2})/);return m?m[1]+'-'+m[2]:'';
}
function recMonth_(type,dateStr,smVal){return type==='sale'?(sm_(smVal)||dateStr.slice(0,7)):dateStr.slice(0,7);}
function lastDate_(month){const p=month.split('-').map(Number);return month+'-'+('0'+new Date(Date.UTC(p[0],p[1],0)).getUTCDate()).slice(-2);}
function finRows_(){
  const v=finSheet_().getDataRange().getValues();
  if(v.length<2)return [];
  return v.slice(1).filter(r=>r[0]&&String(r[9]).toLowerCase()!=='true').map(r=>({
    id:String(r[0]),type:String(r[1]),date:date_(r[2]),
    cardPrice:Number(r[3])||0,service:Number(r[4])||0,qty:Number(r[5])||0,
    amount:Number(r[6])||0,
    stockMonth:String(r[1])==='sale'?(sm_(r[10])||date_(r[2]).slice(0,7)):''
  }));
}
function getFinanceAll(){return {records:finRows_()};}
function saveFinance(d){
  d=d||{};
  const types=['modal','sale','gaji','insentif'];
  if(types.indexOf(d.type)<0)throw Error('Jenis catatan tidak valid.');
  const num=v=>{const n=Math.round(Number(v)||0);if(n<0)throw Error('Angka tidak boleh minus.');return n;};
  let date,cardPrice=0,service=0,qty=0,amount=0;
  if(d.type==='gaji'||d.type==='insentif'){
    const period=String(d.period||today_().slice(0,7));
    if(!/^\d{4}-\d{2}$/.test(period))throw Error('Periode tidak valid.');
    date=period+'-01';amount=num(d.amount);
    if(amount<=0)throw Error('Jumlah harus lebih dari 0.');
  }else{
    date=String(d.date||today_());
    if(!/^\d{4}-\d{2}-\d{2}$/.test(date))throw Error('Tanggal tidak valid.');
    if(d.type==='modal'){
      qty=num(d.qty);cardPrice=num(d.cardPrice);service=num(d.service);amount=cardPrice+service;
      if(amount<=0&&qty<=0)throw Error('Isi PCS, Kartu, atau Jasa.');
    }else{
      qty=num(d.qty);amount=num(d.amount);
      if(qty<1)throw Error('Jumlah pcs minimal 1.');
    }
  }
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const sh=finSheet_();
    if(d.type==='gaji'){
      const v=sh.getDataRange().getValues();
      for(let i=1;i<v.length;i++){
        if(String(v[i][1])==='gaji'&&String(v[i][9]).toLowerCase()!=='true'&&date_(v[i][2]).slice(0,7)===date.slice(0,7)){
          sh.getRange(i+1,7).setValue(amount);
          audit_('FIN_GAJI_UPDATE',String(v[i][0]),String(amount));
          return {ok:true,id:String(v[i][0]),updated:true};
        }
      }
    }
    const id=Utilities.getUuid(),row=sh.getLastRow()+1;
    sh.getRange(row,3).setNumberFormat('@');
    sh.getRange(row,1,1,10).setValues([[id,d.type,date,cardPrice,service,qty,amount,'',new Date(),false]]);
    let stockMonth='';
    if(d.type==='sale'){
      stockMonth=/^\d{4}-\d{2}$/.test(String(d.stockMonth||''))?String(d.stockMonth):date.slice(0,7);
      sh.getRange(row,11).setNumberFormat('@').setValue(stockMonth);
    }
    audit_('FIN_ADD',id,JSON.stringify({type:d.type,date:date,amount:amount,qty:qty,stockMonth:stockMonth}));
    return {ok:true,id:id,stockMonth:stockMonth};
  }finally{lock.releaseLock();}
}
function deleteFinance(id){
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const sh=finSheet_(),v=sh.getDataRange().getValues();
    for(let i=1;i<v.length;i++){
      if(String(v[i][0])===String(id)&&String(v[i][9]).toLowerCase()!=='true'){
        sh.getRange(i+1,10).setValue(true);audit_('FIN_DELETE',String(id),'');return {ok:true};
      }
    }
    throw Error('Catatan tidak ditemukan.');
  }finally{lock.releaseLock();}
}

// ===== IMPORT NOMOR AKTIVASI (V22) =====
function importActivations(d){
  const rows=(d&&d.rows)||[];
  if(!Array.isArray(rows)||!rows.length)throw Error('Tidak ada baris untuk diimport.');
  if(rows.length>2000)throw Error('Maksimal 2000 baris sekali import.');
  const dry=!!d.dryRun;
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try{
    const sh=sheet_('Activations',[]);
    const known=new Set(activations_().map(x=>norm_(x.number)));
    const out=[],dup=[],bad=[],seen=new Set(),now=new Date();
    rows.forEach(r=>{
      const n=norm_(r&&r.number),dt=date_(r&&r.date);
      if(n.length<8||!/^\d{4}-\d{2}-\d{2}$/.test(dt)||['Smartfren','XL','AXIS'].indexOf(r.brand)<0||['Reguler','Seeding'].indexOf(r.category)<0){bad.push(String(r&&r.number));return;}
      if(known.has(n)||seen.has(n)){dup.push(n);return;}
      seen.add(n);
      out.push([Utilities.getUuid(),n,r.brand,r.category,dt,now,'Eligible',false,now]);
    });
    if(!dry&&out.length){
      const start=sh.getLastRow()+1;
      sh.getRange(start,2,out.length,1).setNumberFormat('@');
      sh.getRange(start,5,out.length,1).setNumberFormat('@');
      sh.getRange(start,1,out.length,9).setValues(out);
      audit_('IMPORT','',JSON.stringify({added:out.length,duplicates:dup.length,invalid:bad.length}));
    }
    return {added:out.length,duplicates:dup.length,invalid:bad.length};
  }finally{lock.releaseLock();}
}

// ===== RIWAYAT PER TANGGAL (V23) =====
function getActivationsByDate(date){
  date=date_(date);
  if(!/^\d{4}-\d{2}-\d{2}$/.test(date))throw Error('Tanggal tidak valid.');
  return activations_()
    .filter(x=>date_(x.activationDate)===date)
    .sort((a,b)=>b.createdAt-a.createdAt)
    .map(x=>({id:x.id,number:x.number,brand:x.brand,category:x.category,activationDate:date_(x.activationDate),status:x.status,iccid:x.iccid||''}));
}

// ===== KOREKSI IN / OUT (V24) =====
// Angka yang diketik user = angka In/Out yang diinginkan pada tanggal itu.
// Selisihnya terhadap hitungan otomatis disimpan sebagai record koreksi_in / koreksi_out (qty bisa minus).
function setKoreksi(d){
  d=d||{};
  const kind=d.kind==='out'?'out':(d.kind==='in'?'in':'');
  if(!kind)throw Error('Jenis koreksi tidak valid.');
  const date=String(d.date||'');
  if(!/^\d{4}-\d{2}-\d{2}$/.test(date))throw Error('Tanggal tidak valid.');
  const value=Number(d.value);
  if(!Number.isFinite(value)||value<0||Math.round(value)!==value)throw Error('Angka harus bilangan bulat 0 atau lebih.');
  const base=kind==='in'?'modal':'sale',ctype='koreksi_'+kind;
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const sh=finSheet_(),v=sh.getDataRange().getValues();
    // Stok dihitung per bulan: hanya catatan bulan yang sama. Di hari terakhir bulan, penjualan susulan dari stok bulan ini ikut terhitung.
    const M=date.slice(0,7),lastDay=(date===lastDate_(M));
    let auto=0,prior=0,rowOnDate=0;
    for(let i=1;i<v.length;i++){
      if(!v[i][0]||String(v[i][9]).toLowerCase()==='true')continue;
      const type=String(v[i][1]),dt=date_(v[i][2]),q=Number(v[i][5])||0;
      if(type===base){if(recMonth_(type,dt,v[i][10])===M&&(dt<=date||lastDay))auto+=q;}
      else if(type===ctype&&dt.slice(0,7)===M){if(dt<date)prior+=q;else if(dt===date)rowOnDate=i+1;}
    }
    const delta=value-auto-prior;
    if(rowOnDate){
      if(delta===0)sh.getRange(rowOnDate,10).setValue(true);
      else sh.getRange(rowOnDate,6).setValue(delta);
    }else if(delta!==0){
      const id=Utilities.getUuid(),row=sh.getLastRow()+1;
      sh.getRange(row,3).setNumberFormat('@');
      sh.getRange(row,1,1,10).setValues([[id,ctype,date,0,0,delta,0,'',new Date(),false]]);
    }
    audit_('FIN_KOREKSI',date,JSON.stringify({kind:kind,value:value,auto:auto,prior:prior,delta:delta}));
    return {ok:true,delta:delta};
  }finally{lock.releaseLock();}
}
function clearKoreksi(d){
  d=d||{};
  const kind=d.kind==='out'?'out':(d.kind==='in'?'in':'');
  if(!kind)throw Error('Jenis koreksi tidak valid.');
  const date=String(d.date||'');
  if(!/^\d{4}-\d{2}-\d{2}$/.test(date))throw Error('Tanggal tidak valid.');
  const ctype='koreksi_'+kind;
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const sh=finSheet_(),v=sh.getDataRange().getValues();let n=0;
    for(let i=1;i<v.length;i++){
      if(!v[i][0]||String(v[i][9]).toLowerCase()==='true')continue;
      if(String(v[i][1])===ctype&&date_(v[i][2])<=date&&date_(v[i][2]).slice(0,7)===date.slice(0,7)){sh.getRange(i+1,10).setValue(true);n++;}
    }
    audit_('FIN_KOREKSI_CLEAR',date,JSON.stringify({kind:kind,removed:n}));
    return {ok:true,removed:n};
  }finally{lock.releaseLock();}
}

// ===== DATA BASE (V24) - semua aktivasi, read-only =====
function getDatabase(){
  return activations_()
    .sort((a,b)=>String(date_(b.activationDate)).localeCompare(String(date_(a.activationDate)))||b.createdAt-a.createdAt)
    .map(x=>({id:x.id,number:x.number,brand:x.brand,category:x.category,activationDate:date_(x.activationDate),status:x.status==='BAD SRC'?'BAD SRC':x.status==='NOT VALID'?'NOT VALID':'Eligible',iccid:x.iccid||''}));
}

// ===== EDIT CATATAN FINANCE (V25) =====
// Ubah catatan modal / sale / gaji / insentif berdasarkan id. Jenis catatan tidak bisa diganti.
function updateFinance(d){
  d=d||{};
  const id=String(d.id||'');
  if(!id)throw Error('Catatan tidak ditemukan.');
  const num=v=>{const n=Math.round(Number(v)||0);if(n<0)throw Error('Angka tidak boleh minus.');return n;};
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const sh=finSheet_(),v=sh.getDataRange().getValues();
    let row=0;
    for(let i=1;i<v.length;i++){
      if(String(v[i][0])===id&&String(v[i][9]).toLowerCase()!=='true'){row=i+1;break;}
    }
    if(!row)throw Error('Catatan tidak ditemukan atau sudah dihapus.');
    const type=String(v[row-1][1]);
    if(type==='modal'||type==='sale'){
      const date=String(d.date||'');
      if(!/^\d{4}-\d{2}-\d{2}$/.test(date))throw Error('Tanggal tidak valid.');
      let qty=num(d.qty),cardPrice=0,service=0,amount=0;
      if(type==='modal'){
        cardPrice=num(d.cardPrice);service=num(d.service);amount=cardPrice+service;
        if(qty<1&&amount<=0)throw Error('Isi PCS, Kartu, atau Jasa.');
      }else{
        amount=num(d.amount);
        if(qty<1)throw Error('Jumlah pcs minimal 1.');
        if(amount<=0)throw Error('Isi total harga.');
      }
      sh.getRange(row,3).setNumberFormat('@');
      sh.getRange(row,3).setValue(date);
      sh.getRange(row,4,1,4).setValues([[cardPrice,service,qty,amount]]);
      let stockMonth='';
      if(type==='sale'){
        stockMonth=/^\d{4}-\d{2}$/.test(String(d.stockMonth||''))?String(d.stockMonth):date.slice(0,7);
        sh.getRange(row,11).setNumberFormat('@').setValue(stockMonth);
      }
      audit_('FIN_UPDATE',id,JSON.stringify({type:type,date:date,qty:qty,cardPrice:cardPrice,service:service,amount:amount,stockMonth:stockMonth}));
      return {ok:true,id:id,type:type,date:date,qty:qty,cardPrice:cardPrice,service:service,amount:amount,stockMonth:stockMonth};
    }
    if(type==='gaji'||type==='insentif'){
      const amount=num(d.amount);
      if(amount<=0)throw Error('Jumlah harus lebih dari 0.');
      sh.getRange(row,7).setValue(amount);
      audit_('FIN_UPDATE',id,JSON.stringify({type:type,amount:amount}));
      return {ok:true,id:id,type:type,amount:amount};
    }
    throw Error('Jenis catatan ini tidak bisa diedit di sini.');
  }finally{lock.releaseLock();}
}

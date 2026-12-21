const tables=['新入生','イベント','参加記録','カスタム項目定義','許可リスト','ステータス','操作履歴','目標','問い合わせ','掲示板','活動種別','担当','プロフィール','配色'];
const columns=['ID,名前,学部,LINE名,状態ID','ID,イベント名,日付','新入生ID,イベントID','ID,項目名,種類,選択肢,表示','メール','ID,名称','操作,対象ID,関連ID','ID,入会,イベント,練習','ID,名前,内容,状態,受付日','ID,本文','イベントID,種別','新入生ID,担当者','メール,表示名','ID,メイン,アクセント'];
const audit=['更新者','更新日時'];
function db_(){return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'))}
function sheet_(i){return db_().getSheetByName(tables[i])}
function setup_(){
 const db=db_(),me=Session.getActiveUser().getEmail();
 if(!me||tables.some(t=>db.getSheetByName(t)))throw Error('専用の空シートで初回のみ実行');
 tables.forEach((t,i)=>{
  const s=db.insertSheet(t);s.appendRow(columns[i].split(',').concat(audit));s.setFrozenRows(1);
  if(i===4){s.getRange(1,4).setValue('役割');s.appendRow([me,'','','管理者']);const p=s.protect();p.addEditor(me);p.removeEditors(p.getEditors());if(p.canDomainEdit())p.setDomainEdit(false)}
  if(i===5)'未連絡 連絡済み 体験参加予定 体験参加済み 入会検討中 入会済み 見送り'.split(' ').forEach((v,k)=>s.appendRow(['s'+k,v]))
 });
 seedFields_(db);
 ScriptApp.newTrigger('direct_').forSpreadsheet(db).onEdit().create()
}
// 管理者が既存のブックで一度実行。既存行を上書きしない。
function migrate_(){
 const db=db_(),lock=LockService.getScriptLock();lock.waitLock(15000);
 try{
  for(let i=7;i<tables.length;i++){
   const sh=db.getSheetByName(tables[i]),header=columns[i].split(',').concat(audit);
   if(sh)check_(JSON.stringify(sh.getRange(1,1,1,header.length).getDisplayValues()[0])===JSON.stringify(header))
  }
  for(let i=7;i<tables.length;i++){
   if(db.getSheetByName(tables[i]))continue;
   const sh=db.insertSheet(tables[i]);sh.appendRow(columns[i].split(',').concat(audit));sh.setFrozenRows(1)
  }
  const allow=sheet_(4),head=allow.getRange(1,4).getDisplayValue();
  check_(!head||head==='役割');
  if(!head){
   const old=rows_(4);check_(old.some(r=>r[0])&&old.every(r=>!r[3]||r[3]==='管理者'));
   allow.getRange(2,4,old.length,1).setValues(old.map(r=>[r[0]?'管理者':'']));
   allow.getRange(1,4).setValue('役割')
  }
  seedFields_(db);
  SpreadsheetApp.flush()
 }finally{lock.releaseLock()}
}
function direct_(e){
 const r=e.range,s=r.getSheet(),i=tables.indexOf(s.getName());
 if(i<0||r.getRow()<2)return;
 const actor=e.user&&e.user.getEmail()||'直接編集・変更履歴参照';
 s.getRange(r.getRow(),columns[i].split(',').length+1,r.getNumRows(),2).setValues(Array.from({length:r.getNumRows()},()=>[actor,new Date().toISOString()]))
}
function rows_(i){return sheet_(i).getDataRange().getDisplayValues().slice(1)}
function auth_(){
 const u=Session.getActiveUser().getEmail().toLowerCase();
 if(!u||u!==Session.getEffectiveUser().getEmail().toLowerCase()||!rows_(4).some(r=>r[0].trim().toLowerCase()===u))throw Error('アクセス不可');
 return u
}
function doGet(){auth_();return HtmlService.createHtmlOutputFromFile('Index').addMetaTag('viewport','width=device-width, initial-scale=1').setTitle('新歓名簿')}
function clean_(v){
 const x=String(v??'').trim();
 if(x.length>1000||/^[=+@\-]/.test(x))throw Error('先頭記号または文字数を確認してください');
 return x
}
function check_(ok){if(!ok)throw Error('入力または更新競合を確認し、再読込してください')}
function valid_(v,t,o){
 if(!v)return;
 if(t!=='複数行テキスト'&&/[\r\n]/.test(v))throw Error('先に改行を取り除いてください');
 if(t==='数字')check_(Number.isFinite(Number(v)));
 if(t==='日付')check_(/^\d{4}-\d\d-\d\d$/.test(v)&&new Date(v).toISOString().slice(0,10)===v);
 if(t==='選択肢')check_(o.split(',').includes(v));
 if(t==='チェック')check_(['1','0'].includes(v))
}
function api(a){
 const lock=LockService.getScriptLock();lock.waitLock(15000);
 try{
 const user=auth_(),allow=rows_(4),email=r=>r[0].trim().toLowerCase();
 const role=allow.find(r=>email(r)===user)[3],admin=role==='管理者';
 check_(admin||role==='利用者');
 if(a&&!admin&&!['person','attendance','issue','resolve','post','profile','event','kind'].includes(a.op))throw Error('管理者専用');
 const [owners,profiles,colors]=[11,12,13].map(rows_);
 const members=allow.filter(r=>email(r)&&['管理者','利用者'].includes(r[3])).map(r=>[email(r),profiles.find(x=>x[0]===email(r))?.[1]||email(r),r[3]]);
 const [people,events,att,fields,status]=[0,1,2,3,5].map(rows_);
 const [goals,issues,posts,kinds]=[7,8,9,10].map(rows_);
 const snapshot={user,role,admin,members,owners,theme:colors.find(r=>r[0]==="club")?.slice(1,3)||null,people,events,att,fields,status,goals,issues,posts,kinds,today:Utilities.formatDate(new Date(),'Asia/Tokyo','yyyy-MM-dd')};
 if(!a)return snapshot;
 const stamp=[user,new Date().toISOString()],id=Utilities.getUuid();
 const find=(list,k)=>list.findIndex(r=>r[0]===k);
 function put(i,k,values){
 const s=sheet_(i),v=values.concat(stamp);
 s.getRange(k<0?s.getLastRow()+1:k+2,1,1,v.length).setNumberFormat('@').setValues([v])
 }
 const label=clean_(a.name);
 switch(a.op){
 case 'profile':check_(label&&label.length<=40);put(12,find(profiles,user),[user,label]);break;
 case 'theme':check_([a.main,a.accent].every(x=>typeof x==='string'&&/^#[a-f0-9]{6}$/i.test(x)));put(13,find(colors,'club'),['club',a.main,a.accent]);break;
 case 'member':{
  const addr=clean_(a.email).toLowerCase(),k=allow.findIndex(r=>email(r)===addr);
  check_(/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(addr)&&['管理者','利用者','削除'].includes(a.role));
  check_(addr!==user&&allow.filter(r=>email(r)===addr).length<=1);
  if(a.role==='削除'){check_(k>=0);sheet_(4).deleteRow(k+2)}
  else sheet_(4).getRange(k<0?sheet_(4).getLastRow()+1:k+2,1,1,4).setNumberFormat('@').setValues([[addr,...stamp,a.role]]);
  break}
 case 'person':{
 const k=find(people,a.id),r=people[k];
 check_(label&&find(status,a.status)>=0&&(!a.id||(r&&JSON.stringify(r)===JSON.stringify(a.original))));
 const ownerIndex=find(owners,a.id);
 if(a.owner!==undefined)check_((!a.id||(owners[ownerIndex]?.[1]||'')===a.previousOwner)&&(a.owner===''||find(members,a.owner)>=0));
 const vals=fields.map((f,j)=>{
 if(f[4]!=='非表示'&&!Object.prototype.hasOwnProperty.call(a.extra,f[0]))throw Error('項目が更新されました。再読込してください');
 const v=clean_(f[4]==='非表示'?r?.[7+j]:a.extra[f[0]]);
 valid_(v,f[2],f[3]);return v
 });
 const data=[a.id||id,label,clean_(a.fac),clean_(a.line),a.status,...stamp,...vals];
 const s=sheet_(0);s.getRange(k<0?s.getLastRow()+1:k+2,1,1,data.length).setNumberFormat('@').setValues([data]);if(a.owner!==undefined)put(11,ownerIndex,[data[0],a.owner]);break}
 case 'attendance':{
 check_(find(people,a.id)>=0&&find(events,a.event)>=0);
 const k=att.findIndex(r=>r[0]===a.id&&r[1]===a.event);
 if(a.on&&k<0)put(2,-1,[a.id,a.event]);
 if(!a.on&&k>=0)sheet_(2).deleteRow(k+2);break}
 case 'goals':{
 const v=a.values;check_(Array.isArray(v)&&v.length===3&&v.every(x=>typeof x==='string'&&/^(0|[1-9]\d{0,6})$/.test(x)));
 put(7,find(goals,'target'),['target',...v]);break}
 case 'issue':{
 const body=clean_(a.body);check_(label&&body);put(8,-1,[id,label,body,'未対応',snapshot.today]);break}
 case 'resolve':{
 const k=find(issues,a.id);check_(k>=0&&['未対応','対応中','完了'].includes(a.state));
 const r=issues[k];put(8,k,[r[0],clean_(r[1]),clean_(r[2]),a.state,r[4]]);break}
 case 'post':{
 const body=clean_(a.body);check_(body);put(9,-1,[id,body]);break}
 case 'kind':{
 check_(find(events,a.id)>=0&&['イベント','練習'].includes(a.kind));put(10,find(kinds,a.id),[a.id,a.kind]);break}
 case 'event':check_(['イベント','練習'].includes(a.kind||'イベント'));check_(label&&a.date);valid_(a.date,'日付');put(1,-1,[id,label,a.date]);if(a.kind==='練習')put(10,-1,[id,a.kind]);break;
 case 'status':{
 const k=find(status,a.id);check_(label&&(!a.id||k>=0)&&!status.some((r,j)=>j!==k&&r[1]===label));put(5,k,[a.id||id,label]);break}
 case 'field':case 'delete':case 'up':{
 const k=find(fields,a.id),s=sheet_(0),d=sheet_(3);
 check_(!a.id||k>=0);
 if(a.op==='delete'){check_(k>=0&&a.confirm===a.id);s.deleteColumn(8+k);d.deleteRow(k+2);break}
 if(a.op==='up'){check_(k>0);s.moveColumns(s.getRange(1,8+k),7+k);d.moveRows(d.getRange(k+2,1),k+1);break}
 const opts=clean_(a.options),t=a.kind;
 check_(label&&['自由記述','複数行テキスト','選択肢','チェック','日付','数字'].includes(t)&&!fields.some((r,j)=>j!==k&&r[1]===label));
 if(t==='選択肢')check_(opts&&opts.split(',').every(x=>clean_(x)===x&&x));
 if(k>=0)people.forEach(r=>valid_(r[7+k],t,opts));
 const c=8+(k<0?fields.length:k);
 if(c>s.getMaxColumns())s.insertColumnAfter(s.getMaxColumns());
 s.getRange(1,c).setValue(label);put(3,k,[a.id||id,label,t,opts,a.hidden?'非表示':'表示']);break}
 default:throw Error('操作不可')
 }
 put(6,-1,[a.op,clean_(a.id||id),clean_(a.event)]);SpreadsheetApp.flush();return true
 }finally{lock.releaseLock()}
}

function seedFields_(db){
 const people=db.getSheetByName(tables[0]),defs=db.getSheetByName(tables[3]);
 const props=PropertiesService.getScriptProperties(),key='rosterDefaults.v1.'+db.getId();
 if(props.getProperty(key))return;
 const rows=defs.getDataRange().getDisplayValues().slice(1);
 if(people.getLastColumn()!==7+rows.length||rows.some(r=>!r[0]||!r[1]))
  throw Error('新入生シートの列数と項目定義を確認してください');
 const add=[['テニス歴','自由記述'],['備考欄','複数行テキスト']].filter(([name])=>!rows.some(r=>r[1].trim()===name));
 const end=7+rows.length+add.length;
 if(end>people.getMaxColumns())people.insertColumnsAfter(people.getMaxColumns(),end-people.getMaxColumns());
 if(add.length){
  const stamp=[Session.getActiveUser().getEmail(),new Date().toISOString()];
  people.getRange(1,8+rows.length,1,add.length).setValues([add.map(r=>r[0])]);
  defs.getRange(rows.length+2,1,add.length,7).setValues(add.map(([name,type])=>[Utilities.getUuid(),name,type,'','表示',...stamp]));
 }
 SpreadsheetApp.flush();
 props.setProperty(key,'1')
}

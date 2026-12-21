const fs=require('node:fs'),vm=require('node:vm'),assert=require('node:assert/strict')
const src=fs.readFileSync('Index.html','utf8').split('<script>')[1].split('</script>')[0]
new vm.Script(src)
let user='staff@example.invalid',seq=0
const fake={getEmail:()=>user}
const c={Session:{getActiveUser:()=>fake,getEffectiveUser:()=>fake},Utilities:{formatDate:()=>'2026-12-21',getUuid:()=>String(++seq)},LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})},SpreadsheetApp:{flush(){}}}
vm.runInNewContext(fs.readFileSync('Code.gs','utf8'),c)
const data=[[],[],[],[],[[user,'','','管理者']],[['s0','未連絡']],[],[],[],[],[],[],[],[]]
c.rows_=i=>data[i]
c.sheet_=i=>({getLastRow:()=>data[i].length+1,getMaxColumns:()=>26,deleteRow:k=>data[i].splice(k-2,1),getRange:k=>({setValue(){},setNumberFormat(){return this},setValues:([row])=>data[i][k-2]=row})})
user='';assert.throws(()=>c.api(null));user='other@example.invalid';assert.throws(()=>c.api({op:'event'}));user=data[4][0][0]
c.api({op:'field',name:'学年',kind:'数字'})
const p={op:'person',status:'s0',name:'テスト部員',extra:{1:'2'}}
assert.throws(()=>c.api({...p,name:'=1+1'}))
assert.throws(()=>c.api({...p,extra:{1:'abc'}}))
c.api(p);assert.equal(c.api(null).people[0][7],'2')
data[0][0][2]='テスト学部';assert.equal(c.api(null).people[0][2],'テスト学部')
c.api({op:'event',name:'体験会',date:'2027-04-01'})
const a={op:'attendance',id:data[0][0][0],event:data[1][0][0],on:true}
c.api(a);c.api(a);assert.equal(data[2].length,1)
c.api({...a,on:false});assert.equal(data[2].length,0)
console.log('PASS')
c.api({op:'kind',id:a.event,kind:'練習'})
c.api({op:'goals',values:['30','20','10']})
c.api({op:'issue',name:'テスト',body:'入会希望'})
c.api({op:'resolve',id:data[8][0][0],state:'対応中'})
c.api({op:'post',body:'お知らせ'})
assert.equal(data[8][0][3],'対応中')
assert.equal(data[9][0][1],'お知らせ')
assert.equal(data[7][0][1],'30')
assert.equal(data[10][0][1],'練習')
assert.throws(()=>c.api({op:'goals',values:['-1','0','1']}))
console.log('Dashboard PASS')
const headers=['id','name','fac','line','state','by','at','学年']
const meta=[['header'],['old','学年','数字']]
const props=new Map()
c.PropertiesService={getScriptProperties:()=>({getProperty:k=>props.get(k),setProperty:(k,v)=>props.set(k,v)})}
const db={getId:()=> 'mock',getSheetByName:n=>n==='新入生'?{getLastColumn:()=>headers.length,getMaxColumns:()=>26,getRange:(r,col)=>({setValues:([v])=>headers.splice(col-1,0,...v)})}:{getDataRange:()=>({getDisplayValues:()=>meta}),getRange:()=>({setValues:v=>meta.push(...v)})}}
c.seedFields_(db);c.seedFields_(db)
assert.deepEqual(headers.slice(7),['学年','テニス歴','備考欄'])
assert.equal(meta.length,4)
data[3].push(...meta.slice(2))
const row=data[0][0],extra={[data[3][0][0]]:'2',[meta[2][0]]:'未経験',[meta[3][0]]:'初参加\n連絡済み'}
c.api({...p,id:row[0],original:row,extra})
assert.equal(data[0][0][9],'初参加\n連絡済み')
assert.throws(()=>c.valid_('a\nb','自由記述'))
assert(src.includes('複数行テキスト'))
console.log('Fields PASS')
const root=user,other='member@example.invalid'
assert.throws(()=>c.api({op:'member',email:root,role:'削除'}))
c.api({op:'member',email:other,role:'利用者'})
c.api({op:'theme',main:'#112233',accent:'#ffaabb'})
assert.throws(()=>c.api({op:'theme',main:'bad',accent:'#ffaabb'}))
user=other
for(const op of ['goals','field','delete','up','status','theme','member'])assert.throws(()=>c.api({op,email:other,role:'管理者'}),/管理者専用/)
c.api({op:'profile',name:'担当A'})
c.api({op:'post',body:'本人の投稿'})
c.api({op:'issue',name:'B',body:'本人が対応中'})
c.api({op:'resolve',id:data[8].at(-1)[0],state:'対応中'})
c.api({...p,id:row[0],original:data[0][0],extra,owner:user,previousOwner:''})
const ui={document:{getElementById:()=>({}),querySelectorAll:()=>[]},snapshot:c.api(null)}
assert.equal(ui.snapshot.theme[0],'#112233')
const render=vm.runInNewContext(src.replace(/load\(home\)\s*$/,'')+'\n(v,fn)=>{D=v;({home,mine,edit})[fn]();return app.innerHTML}',ui)
assert.match(render(ui.snapshot,'edit'),/担当者/)
assert.doesNotMatch(render(ui.snapshot,'home'),/目標を変更/)
const mine=render(ui.snapshot,'mine')
for(const part of ['担当A','本人の投稿','本人が対応中',row[1]])assert(mine.includes(part))
assert(!mine.includes('許可リスト'))
user=root
assert.doesNotMatch(render(c.api(null),'mine'),/本人の投稿|本人が対応中/)
assert.match(render(c.api(null),'mine'),/許可リスト/)
c.api({op:'member',email:other,role:'削除'})
user=other;assert.throws(()=>c.api(null),/アクセス不可/)
console.log('Roles, theme and My Page PASS')

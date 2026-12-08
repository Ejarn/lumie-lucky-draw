const assert = require('node:assert/strict');
const vm = require('node:vm');
const fs = require('node:fs');
const {randomUUID} = require('node:crypto');
const map = new Map();
let onlyFile, locked = false;
function sheet() {
  const rows = [];
  const s = {rows,appendRow(v){rows.push(v.slice())},getLastRow(){return rows.length},
    setFrozenRows(){},autoResizeColumns(){},getRange(r,c,h,w){
      if (typeof r === 'string') return {setNumberFormat(){}};
      const a = {setBackground:()=>a,setFontColor:()=>a,setFontWeight:()=>a,
        getValues:()=>Array.from({length:h},(_,i)=>Array.from({length:w},(_,j)=>rows[r+i-1]?.[c+j-1]??'')),
        getDisplayValues:()=>a.getValues().map(row=>row.map(String)),
        setValues(v){v.forEach((line,i)=>line.forEach((x,j)=>{(rows[r+i-1]??=[])[c+j-1]=x}));}
      };return a;
    }};return s;
}
const gs = vm.createContext({Date,console,
  HtmlService:{createHtmlOutputFromFile:n=>({name:n,setTitle(){return this},addMetaTag(){return this}})},
  LockService:{getScriptLock:()=>({tryLock(){assert.equal(locked,false);locked=true;return true},releaseLock(){assert.equal(locked,true);locked=false}})},
  PropertiesService:{getScriptProperties:()=>({getProperty:k=>map.get(k),setProperty:(k,v)=>map.set(k,v)})},
  Utilities:{formatDate(d,t){return new Intl.DateTimeFormat('en-CA',{timeZone:t,calendar:'gregory',year:'2-digit',month:'2-digit',day:'2-digit'}).format(d).replaceAll('-','')},getUuid:randomUUID},
  Logger:{log(){ }},
  SpreadsheetApp:{flush(){assert.equal(locked,true)},openById(id){assert.equal(id,'local-fake-sheet');return onlyFile},
    create(name){assert(!onlyFile);const tables={};return onlyFile={getName:()=>name,getId:()=> 'local-fake-sheet',getUrl:()=> 'http://test.invalid',setSpreadsheetTimeZone(){},getSheetByName:n=>tables[n],insertSheet:n=>tables[n]=sheet()};}}
});
vm.runInContext(fs.readFileSync(__dirname+'/Code.gs','utf8'),gs);
assert.throws(()=>gs.luckyDraw({hn:'HN123456',branch:'เซ็นทรัล ปิ่นเกล้า',amt:10000,action:'register'}),/HN จำลอง/);
gs.setupLuckyDrawTest_(); gs.setupLuckyDrawTest_(); gs.verifyLuckyDrawTest_();
assert.equal(gs.doGet().name,'Index');
const reg=onlyFile.getSheetByName('Lucky Draw Registration').rows;
const draw=onlyFile.getSheetByName('Lucky Draw Redeem').rows;
assert.equal(reg.length,2); assert.equal(draw.length,3);
const html=fs.readFileSync(__dirname+'/Index.html','utf8');
const source=html.match(/<script>([\s\S]+)<\/script>/)[1];
const E={};
const el=id=>E[id]??={style:{},classList:{toggle(){},add(){},remove(){}},reset(){},hidden:false};
const form=el('#f');
const hn='HNTEST'+(reg[1][1]==='HNTEST000001'?'000009':'000001');
form.amt={value:'20000'};form.hn={value:hn};form.br={value:'เซ็นทรัล ปิ่นเกล้า'};
let firstSpin=true;
const run={withSuccessHandler(ok){return{withFailureHandler(fail){return{luckyDraw(d){
  try{const r=gs.luckyDraw(d); if(d.action==='spin' && firstSpin){firstSpin=false;return fail(Error('simulated lost response after writing'));}ok(r)}catch(err){fail(err)}
}}}}}};
const google={script:{run}};
vm.runInNewContext(source,{document:{querySelector:el,addEventListener(){}},window:{google},google,crypto:{randomUUID},addEventListener(){},matchMedia:()=>({matches:true}),setTimeout:f=>f()});
(async()=>{
 const click={currentTarget:el('#spin')};
 await form.onsubmit({preventDefault(){},currentTarget:form,submitter:{}});
 assert.equal(el('#left').textContent,'เหลือ 2 สิทธิ์');
 await el('#spin').onclick(click);
 assert.match(el('#body').innerHTML,/ยืนยันผลไม่สำเร็จ/);
 assert.equal(draw.filter(r=>r[1]===hn).length,1);
 const first=draw.find(r=>r[1]===hn);
 await el('#spin').onclick(click);
 assert.equal(draw.filter(r=>r[1]===hn).length,1);
 assert(el('#body').innerHTML.includes(first[9]));
 assert.equal(el('#left').textContent,'เหลือ 1 สิทธิ์');
 await el('#spin').onclick(click);
 assert.equal(el('#left').textContent,'เหลือ 0 สิทธิ์');
 assert.equal(el('#spin').hidden,true);
 await el('#spin').onclick(click);
 const row=reg.find(r=>r[1]===hn);
 assert.deepEqual(Array.from(row.slice(4,7)),[2,2,0]);
 const entries=draw.filter(r=>r[1]===hn);
 assert.equal(entries.length,2);
 assert(entries[0][7].endsWith(hn));
 assert.equal(entries[0][7],entries[1][7]);
 assert.notEqual(entries[0][9],entries[1][9]);
 assert.throws(()=>gs.luckyDraw({hn,branch:form.br.value,amt:20000,action:'spin',requestId:randomUUID()}),/ใช้สิทธิ์ครบ/);
 console.log('PASS: frontend register → write → lost response/retry → second spin → cap; server rejects real HN; one registration, two prize rows, stable retry ID.');
})().catch(e=>{console.error(e);process.exitCode=1});

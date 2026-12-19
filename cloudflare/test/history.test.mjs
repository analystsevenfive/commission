import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';

const source=fs.readFileSync(new URL('./history-reference.gs',import.meta.url),'utf8');
const ctx=vm.createContext({console,Date});
vm.runInContext(source+'\nthis.config=CHI;',ctx);
for(const name of Object.keys(ctx).filter(name=>name.startsWith('CHI_test'))){
  test(name,()=>assert.ok(ctx[name]()));
}

test('migrate A:U, save, rerun, edit, delete and preserve a locked payment',()=>{
  const period='2026-12';
  const input=[period,'0126052','ธนบรรณ','BK','ขาย','ค้าส่ง','Sale Dealer',1707.2,0,0,0,1707.2,1707.2,''];
  const table=[ctx.config.HEADER.slice(0,21),ctx.CHI_to21_(input,new Map(),new Date())];
  const sheet={
    getMaxColumns:()=>26,getLastColumn:()=>table[0].length,getLastRow:()=>table.length,getMaxRows:()=>100,
    setFrozenRows(){},hideColumns(){},setColumnWidth(){},getDataRange:()=>({getValues:()=>structuredClone(table)}),
    getRange(r,c,h,w){
      const read=()=>Array.from({length:h},(_,i)=>Array.from({length:w},(_,j)=>table[r-1+i]?.[c-1+j]??''));
      return {getValues:read,getDisplayValues:read,setValues(values){
        assert.equal(values.length,h);
        values.forEach((row,i)=>{assert.equal(row.length,w);table[r-1+i].splice(c-1,w,...row)});
      },setNumberFormat(){},setNumberFormats(){},setWrap(){},setFontFamily(){return this},setFontWeight(){return this},
        setBackground(){return this},setFontColor(){return this},setHorizontalAlignment(){}};
    }
  };
  ctx.SpreadsheetApp={openById:()=>({getId:()=>ctx.config.TARGET_ID,getSheetByName:()=>sheet}),flush(){}};
  ctx.LockService={getScriptLock:()=>({waitLock(){},releaseLock(){}})};
  const run=()=>ctx.CHI_upsert_([input],new Map());
  const call=cmd=>ctx.CHI_dashboard_({period,...cmd},'approver');
  assert.equal(call({op:'list'}).ready,false);
  assert.equal(call({op:'list'}).canInitialize,true);
  const key=call({op:'list'}).records[0].key;
  const cmd={op:'save',key,customer:'A',bill:'IV01',amount:200,version:0};
  call(cmd);
  assert.equal(table[0][21],'หักคอมลูกค้า');
  assert.equal(table[1][17],1507.2);
  assert.throws(()=>call(cmd),/โหลดใหม่/);
  assert.throws(()=>call({...cmd,version:1}),/เลขที่บิล/);
  call({...cmd,bill:'IV02',amount:100,version:1});
  run();run();
  assert.equal(table[1][16],1707.2);
  assert.equal(table[1][17],1407.2);
  assert.equal(table[1][21],300);
  assert.throws(()=>call({...cmd,version:2,id:'1',amount:2000}),/เกิน/);
  call({...cmd,version:2,id:'1',amount:250.5});
  assert.equal(table[1][17],1356.7);
  call({op:'delete',key,id:'2',version:3});
  assert.equal(table[1][17],1456.7);
  table[1][20]=new Date();
  input[12]=2000;
  run();
  assert.equal(table[1][17],1456.7);
  assert.throws(()=>call({...cmd,version:4}),/ล็อก/);
  assert.equal(call({op:'list'}).records[0].events.length,4);
});

test('Summary subtracts normal and already net support payouts once',()=>{
  const html=fs.readFileSync(new URL('../public/index.html',import.meta.url),'utf8');
  new vm.Script([...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].map(m=>m[1]).join('\n'));
  const build=vm.runInNewContext('('+html.slice(html.indexOf('function incomeBuild('),html.indexOf('const incomeFilters=' )).trim()+')',{incNum:Number});
  const period='2026-12';
  const rows=[{period,empId:'0126052',paidStatus:'PAID',totalComm:1707.2,totalOr:0}];
  const employees=[{period,empCode:'0126049',type:'Sale Support Dealer',payableAmount:1295.62,deduction:100}];
  const results=build({rows},{step:[],small:[]},{employees},null,{},[],[
    {period,empCode:'0126052',amount:300},{period,empCode:'0126049',amount:100}]);
  assert.equal(results[0].total,1407.2);
  assert.equal(results[1].total,1295.62);
});

test('Customer deductions have their own page and the Commission table stays unchanged',()=>{
  const html=fs.readFileSync(new URL('../public/index.html',import.meta.url),'utf8');
  assert.doesNotMatch(html,/com-deduct|commissionDeductionButton|deductDialog/);
  assert.match(html,/<section id="page-deduct"/);
  assert.match(html,/onclick="switchTab\('deduct'\)"/);
  assert.match(html,/\['commission','incentive','income','overdue','deduct','salesupport','technician'\]/);
  assert.match(html,/if\(tab==='deduct'&&!\(loginType==='approver'&&window\.historyCommand\)\)return;/);
});

import {calculateHistory,processHistory} from '../src/history.js';
const workerSource=fs.readFileSync(new URL('../src/history.js',import.meta.url),'utf8');
const worker=vm.createContext({console,Date});
vm.runInContext(workerSource.replaceAll('export ','')+'\n'+
  source.slice(source.indexOf('function CHI_testPeriodEligibility_'),source.indexOf('function CHI_upsert_'))+
  source.slice(source.indexOf('function CHI_testHRClassification'),source.indexOf('function CHI_mergeHistoryRows_')),worker);
for(const name of Object.keys(worker).filter(name=>name.startsWith('CHI_test'))){
  test('Worker parity '+name,()=>assert.deepEqual(JSON.parse(JSON.stringify(worker[name]())),JSON.parse(JSON.stringify(ctx[name]()))));
}

const period='2026-12';
function sample(){
  const ids=['0126052','0126049','0999003'];
  const sales=ids.map((code,i)=>({'งวดคิดคอม':period,'รหัสพนักงาน':code,'ชื่อพนักงาน':code,'สาขา':'BK','คิดค่าคอมปกติ':(i+1)*100000,DocuNo:'IV'+i}));
  const hr=ids.map(empcode=>({empcode,name:empcode,orgcode:'BK',department:'แผนกขาย',position:'เจ้าหน้าที่ขายค้าส่ง','วันที่เริ่มงาน':'2022-01-01'}));
  hr.push({empcode:'0620009',name:'NTS',orgcode:'BK',department:'แผนกขาย',position:'เจ้าหน้าที่ขายโชว์รูม.',วันที่เริ่มงาน:'2020-01-01'});
  hr.push({empcode:'0425025',name:'ช่าง',orgcode:'BB',department:'แผนกธุรการช่าง',position:'ผู้จัดการแผนกธุรการช่าง','วันที่เริ่มงาน':'2020-01-01'});
  const rates=ids.map(id=>({'รหัสพนักงาน':id,'สาขา':'BK','com %':'0.3%','com % SALE SUPPORT':'0.1%'}));
  const paid='Commission (ยอดรับชำระ)';
  return {sales:{rows:sales},hr:{rows:hr},rates:{rows:rates},overdue:{rows:[]},approvals:{rows:[]},
    nts:{header:[paid],rows:[{'งวดคิดคอม':period,'รหัสพนักงาน':ids[0],[paid]:20},{'งวดคิดคอม':period,'รหัสพนักงาน':'0620009',[paid]:20}]},
    inc:{rows:[{'งวดจ่ายจริง':period,'งวดยอดขาย':'2026-11','รหัสพนักงาน':ids[0],IncentAmntPaid:50,'แหล่ง Incentive':'Incentive'},
      {'งวดจ่ายจริง':period,'งวดยอดขาย':'2026-11','รหัสพนักงาน':ids[0],IncentAmntPaid:30,'แหล่ง Incentive':'Incentive Smallware'}]},
    leaves:{rows:[{EmpCode:ids[2],LeaveTypeName:'ลาป่วย (ได้รับค่าจ้าง)',LeaveDate:'2026-11-20',HourLeave:'24:00'}]}};
}

test('Worker selected period, automatic run, deductions and locked rows',async()=>{
  let rows=[],rev=0;
  const sources=sample();
  const exchange=cmd=>{
    if(cmd.action==='historyRead')return {rows:structuredClone(rows),sources,revision:String(rev)};
    assert.equal(cmd.revision,String(rev++));
    if(cmd.patch)rows[cmd.patch.index].splice(17,7,...cmd.patch.cells);
    else rows=JSON.parse(JSON.stringify(cmd.rows));
    return {saved:true};
  };
  const call=(op,fields={})=>processHistory({op,period,...fields},'actor',exchange);
  await call('run');
  const get=id=>rows.find(r=>r[6]===id);
  assert.equal(rows[0].length,24);
  assert.deepEqual(get('0126052').slice(15,20),[50,30,0,380,380]);
  assert.equal(get('0620009')[14],20);
  assert.equal(get('0126049')[19],600);
  assert.equal(get('0425025')[11],'Technician');
  assert.match(get('0999003')[20],/ลา/);
  const key=(await call('list')).records.find(r=>r.code==='0126052').key;
  // 5% of 100,000 = 5,000 cut from IV0 only (X9 is not a commission bill of this period); 5,000 × 0.3% = 15.
  const cmd={key,customerCode:'C1',customer:'A',bills:[{bill:'iv0',sales:'40000'},{bill:'X9',sales:'60000'}],percent:'5',version:0};
  await assert.rejects(call('save',{...cmd,bills:[{bill:'B1',sales:''}]}),/ยอดขาย/);
  await assert.rejects(call('save',{...cmd,bills:[{bill:'B1',sales:'1'},{bill:'b1',sales:'2'}]}),/ซ้ำ/);
  await assert.rejects(call('save',{...cmd,bills:[]}),/บิล/);
  await assert.rejects(call('save',{...cmd,percent:'0'}),/%/);
  await assert.rejects(call('save',{...cmd,bills:[{bill:'ZZ',sales:'100'}]}),/ไม่พบบิล/);
  await assert.rejects(call('save',{...cmd,bills:[{bill:'IV0',sales:'200000'}],percent:'100'}),/เกิน/);
  const saved=await call('save',cmd);
  assert.deepEqual(saved.updated,{period,code:'0126052',branch:get('0126052')[8],deduct:15,net:365,remark:get('0126052')[20]});
  assert.deepEqual(get('0126052').slice(17,20),[15,380,365]);
  assert.match(get('0126052')[20],/^หักคอมลูกค้า 15\.00 บาท · C1 A · หักยอดขาย 5,000\.00 บาท \(5% ของ 100,000\.00\) · บิล IV0 100,000\.00 → 95,000\.00$/m);
  await assert.rejects(call('save',cmd),/โหลดใหม่/);
  await processHistory({op:'run'},'cron',exchange,true);
  assert.equal(get('0126052')[19],365);
  assert.equal(get('0126052')[20].match(/หักคอมลูกค้า/g).length,1);
  // A second entry on the same bill counts only the sales left after the first one.
  await assert.rejects(call('save',{...cmd,version:1,bills:[{bill:'IV0',sales:'95000.01'}],percent:'100'}),/เกิน/);
  await call('save',{...cmd,version:1,id:'1',bills:[{bill:'IV0',sales:'200000'}],percent:'1'});
  assert.equal(get('0126052')[19],374);
  assert.match(get('0126052')[20],/หักคอมลูกค้า 6\.00 บาท · C1 A · หักยอดขาย 2,000\.00 บาท \(1% ของ 200,000\.00\) · บิล IV0 100,000\.00 → 98,000\.00/);
  await call('delete',{key,id:'1',version:2});
  assert.equal(get('0126052')[19],380);
  assert.doesNotMatch(get('0126052')[20],/หักคอมลูกค้า/);
  // History: a current line cannot be removed; old lines can, one at a time or all at once.
  await call('save',{...cmd,version:3});
  assert.equal(JSON.parse(get('0126052')[23]).at(-1).id,'2');
  await assert.rejects(call('purge',{key,index:3,version:4}),/ปัจจุบัน/);
  await call('purge',{key,index:0,version:4});
  assert.equal(JSON.parse(get('0126052')[23]).length,3);
  await call('purge',{key,all:true,version:3});
  assert.deepEqual(JSON.parse(get('0126052')[23]).map(e=>e.id),['2']);
  assert.equal(get('0126052')[19],365);
  await assert.rejects(call('purge',{key,all:true,version:1}),/ไม่มีประวัติเก่า/);
  await call('save',{...cmd,version:1,bills:[{bill:'IV0',sales:'1000'}],percent:'10'});
  assert.deepEqual(JSON.parse(get('0126052')[23]).map(e=>e.id),['2','3']);
  await call('delete',{key,id:'3',version:2});
  await call('purge',{key,all:true,version:3});
  await call('delete',{key,id:'2',version:1});
  await call('purge',{key,all:true,version:2});
  assert.equal(get('0126052')[23],'');
  assert.equal(get('0126052')[17],0);
  get('0126052')[22]='2026-12-19';
  sources.sales.rows[0]['คิดค่าคอมปกติ']=100;
  await call('run');
  assert.equal(get('0126052')[19],380);
  await assert.rejects(call('save',{...cmd,version:0}),/ล็อก/);
  await assert.rejects(call('run',{period:'2026-01'}),/ไม่พบงวด/);
});

test('Sheets adapter moves A:U to A:X, refuses a write after a concurrent change and preserves a locked row',async()=>{
  const adapter=fs.readFileSync(new URL('../apps-script/Commission_History.gs',import.meta.url),'utf8');
  const r=calculateHistory(sample(),[],[period]).kept.find(r=>r[6]==='0126052');
  const old=[...r.slice(0,15),r[15]+r[16],r[18],r[19],r[20],r[21],r[22]];
  const table=[Array.from(ctx.config.HEADER).slice(0,21),old];
  const chain={setFontFamily(){return chain},setFontWeight(){return chain},setBackground(){return chain},
    setFontColor(){return chain},setHorizontalAlignment(){return chain}};
  const sheet={getLastRow:()=>table.length,getDataRange:()=>({getValues:()=>structuredClone(table)}),
    getMaxColumns:()=>26,getMaxRows:()=>100,hideColumns(){},showColumns(){},setFrozenRows(){},setColumnWidth(){},
    getRange(r,c,h=1,w=1){return {...chain,
      setValues(values){values.forEach((v,i)=>{table[r-1+i]??=[];table[r-1+i].splice(c-1,w,...v)})},
      setNumberFormat(){},setNumberFormats(){},setWrap(){},clearContent(){table.length=r-1}
    }}};
  const bridge=vm.createContext({
    COMMISSION_HISTORY_ID:ctx.config.TARGET_ID,ScriptApp:{getProjectTriggers:()=>[]},
    LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})},
    SpreadsheetApp:{openById:()=>({getSheetByName:()=>sheet}),flush(){}},
    Utilities:{base64Encode:x=>x,computeDigest:(_,s)=>s,DigestAlgorithm:{},Charset:{}}
  });
  vm.runInContext(adapter,bridge);
  vm.runInContext('CHI_sources_=()=>SOURCES',Object.assign(bridge,{SOURCES:sample()}));
  const request=body=>bridge.CHI_exchange_(JSON.parse(JSON.stringify(body)));
  const {records}=await processHistory({op:'list',period},'actor',request);
  assert.deepEqual(Array.from(table[0]),Array.from(vm.runInContext("CHI.HEADER",bridge)));
  assert.deepEqual(table[1].slice(15,20),[50,30,0,380,380]);
  const save={op:'save',key:records[0].key,period,version:0,customerCode:'C1',customer:'A',bills:[{bill:'IV0',sales:'100000'}],percent:'5'};
  await assert.rejects(processHistory(save,'actor',body=>{
    if(body.action==='historyWrite')table[1][22]='locked';
    return request(body);
  }),/ข้อมูลเปลี่ยน/);
  assert.equal(table[1][19],380);
  table[1][22]='';
  await processHistory(save,'actor',request);
  assert.equal(table[1][17],15);
  assert.equal(table[1][18],380);
  assert.equal(table[1][19],365);
  assert.match(table[1][20],/หักคอมลูกค้า 15\.00 บาท · C1 A · หักยอดขาย 5,000\.00 บาท \(5% ของ 100,000\.00\) · บิล IV0/);
  assert.equal(table[0].length,24);
});

test('Sheets adapter moves the first A:X order (gross before deduction) to the current order',async()=>{
  const adapter=fs.readFileSync(new URL('../apps-script/Commission_History.gs',import.meta.url),'utf8');
  const r=calculateHistory(sample(),[],[period]).kept.find(r=>r[6]==='0126052');
  const x1=r.slice();
  [x1[17],x1[18]]=[r[18],0];
  const table=[null,x1];
  const chain={setFontFamily(){return chain},setFontWeight(){return chain},setBackground(){return chain},
    setFontColor(){return chain},setHorizontalAlignment(){return chain}};
  const sheet={getLastRow:()=>table.length,getDataRange:()=>({getValues:()=>structuredClone(table)}),
    getMaxColumns:()=>26,getMaxRows:()=>100,hideColumns(){},showColumns(){},setFrozenRows(){},setColumnWidth(){},
    getRange(r,c,h=1,w=1){return {...chain,
      setValues(values){values.forEach((v,i)=>{table[r-1+i]??=[];table[r-1+i].splice(c-1,w,...v)})},
      setNumberFormat(){},setNumberFormats(){},setWrap(){},clearContent(){table.length=r-1}
    }}};
  const bridge=vm.createContext({
    COMMISSION_HISTORY_ID:ctx.config.TARGET_ID,ScriptApp:{getProjectTriggers:()=>[]},
    LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})},
    SpreadsheetApp:{openById:()=>({getSheetByName:()=>sheet}),flush(){}},
    Utilities:{base64Encode:x=>x,computeDigest:(_,s)=>s,DigestAlgorithm:{},Charset:{}}
  });
  vm.runInContext(adapter,bridge);
  table[0]=Array.from(vm.runInContext('CHI.X1_HEADER',bridge));
  vm.runInContext('CHI_sources_=()=>SOURCES',Object.assign(bridge,{SOURCES:sample()}));
  const request=body=>bridge.CHI_exchange_(JSON.parse(JSON.stringify(body)));
  assert.equal(request({action:'historyRead'}).layout,'X1');
  await processHistory({op:'list',period},'actor',request);
  assert.deepEqual(Array.from(table[0]),Array.from(vm.runInContext('CHI.HEADER',bridge)));
  assert.equal(table[0][17],'หักคอมลูกค้า');
  assert.deepEqual(table[1].slice(17,20),[0,380,380]);
  assert.equal(request({action:'historyRead'}).layout,'X');
});

test('Customer deduction cuts sales from the 0.5% and normal parts of a bill in proportion',async()=>{
  let rows=[],rev=0;
  const sources=sample();
  // IV2: 100,000 at the 0.5% cap and 200,000 at the employee's 1.5%.
  sources.sales.rows[2]['คิดค่าคอม0.5']=100000;
  sources.sales.rows[2]['คิดค่าคอมปกติ']=200000;
  sources.rates.rows[2]['com %']='1.5%';
  const exchange=cmd=>{
    if(cmd.action==='historyRead')return {rows:structuredClone(rows),sources,revision:String(rev)};
    rev++;
    if(cmd.patch)rows[cmd.patch.index].splice(17,7,...cmd.patch.cells);
    else rows=JSON.parse(JSON.stringify(cmd.rows));
    return {saved:true};
  };
  const call=(op,fields={})=>processHistory({op,period,...fields},'actor',exchange);
  await call('run');
  const row=()=>rows.find(r=>r[6]==='0999003');
  const before=row()[19];
  const key=(await call('list')).records.find(r=>r.code==='0999003').key;
  // 10% of 300,000 = 30,000 sales: 10,000 × 0.5% + 20,000 × 1.5% = 350.
  const result=await call('save',{key,version:0,customerCode:'C2',customer:'B',bills:[{bill:'IV2',sales:'300000'}],percent:'10'});
  assert.equal(row()[17],350);
  assert.equal(row()[19],CHI_round(before-350));
  assert.deepEqual(result.records.find(r=>r.code==='0999003').items[0].alloc,[{bill:'IV2',before:300000,cut:30000}]);
});
function CHI_round(n){return Math.round(n*100)/100}

test('Commission goes to the payment receiver at the receiver rate, except company receipts and earlier periods',()=>{
  const s=sample();
  const add=(DocuNo,p,receiver,amount)=>s.sales.rows.push({'งวดคิดคอม':p,'รหัสพนักงาน':'0126052','ชื่อพนักงาน':'0126052','สาขา':'BK',
    'คิดค่าคอมปกติ':amount,DocuNo,'รหัสพนักงานรับชำระ':receiver,'ชื่อพนักงานรับชำระ':'R'+receiver});
  s.rates.rows[2]['com %']='1%';
  add('R1',period,'0999003',10000);   // receiver 0999003 at 1% = 100
  add('R2',period,'108004',20000);    // company receipt: stays with the seller at 0.3% = 60
  add('R3',period,'0126052',30000);   // same person: 0.3% = 90
  add('R4','2026-11','0999003',40000);// before 2026-12: stays with the seller
  // Credit notes follow the bill they refer to, not their receiver.
  s.sales.rows.push({'งวดคิดคอม':'2026-10','รหัสพนักงาน':'0999003','ชื่อพนักงาน':'x','สาขา':'BK','คิดค่าคอมปกติ':5000,DocuNo:'IVOLD'});
  s.sales.rows.push({'งวดคิดคอม':period,'รหัสพนักงาน':'0126052','ชื่อพนักงาน':'x','สาขา':'BK','คิดค่าคอมปกติ':-5000,DocuNo:'CN1',
    RefDocuNo:'IVOLD','รหัสพนักงานรับชำระ':'0126049','ชื่อพนักงานรับชำระ':'y'});   // → 0999003 at 1% = −50
  s.sales.rows.push({'งวดคิดคอม':period,'รหัสพนักงาน':'0126052','ชื่อพนักงาน':'x','สาขา':'BK','คิดค่าคอมปกติ':-1000,DocuNo:'CN2',
    RefDocuNo:'NOPE','รหัสพนักงานรับชำระ':'0999003','ชื่อพนักงานรับชำระ':'y'});   // original not found: seller 0.3% = −3
  s.sales.rows.push({...s.sales.rows[0],'งวดคิดคอม':'2026-11',DocuNo:'IVN'});
  const run=calculateHistory(s,[],[period]).kept;
  const com=id=>run.find(r=>r[6]===id)[12];
  assert.equal(com('0126052'),300+60+90-3);
  assert.equal(com('0999003'),3000+100-50);
  const nov=calculateHistory(s,[],['2026-11']).kept;
  assert.equal(nov.find(r=>r[6]==='0126052')[12],300+40000*0.003);
});

test('Dashboard engine gives Report, Overdue and Detail rows to the payment receiver',()=>{
  const code=fs.readFileSync(new URL('../../Code.gs',import.meta.url),'utf8');
  const box=vm.createContext({console,Date,Intl,Utilities:{},Session:{}});
  vm.runInContext(code+';this.assign=assignPaymentReceiver_;',box);
  const H=['DocuNo','สาขา','รหัสพนักงาน','ชื่อพนักงาน','งวดคิดคอม','รหัสพนักงานรับชำระ','ชื่อพนักงานรับชำระ','คิดค่าคอม0.5','คิดค่าคอมปกติ','RefDocuNo','lastinvno'];
  const report=[H,['A1','BK','0122042','ขาย','2026-12','0125038','รับ',0,100],['A2','BK','0122042','ขาย','2026-12','0108004','บริษัท',0,100],
    ['A3','BK','0122042','ขาย','2026-11','0125038','รับ',0,100],['A4','BK','0122042','ขาย','2026-12','','',0,100],
    ['IV9','BK','0122042','เดิม','2026-10','0122042','เดิม',0,500],['CN9','BK','0108004','บริษัท','2026-12','0126052','รับ',0,-500,'IV9','']];
  const detail=[['DocuNo','สาขา','รหัสพนักงาน','ชื่อพนักงาน','งวดคิดคอม','สถานะค่าคอม','CommisAmnt'],['A1','BK','0122042','ขาย','2026-12','คิดคอม',100],['A2','BK','0122042','ขาย','2026-12','คิดคอม',100]];
  vm.runInContext('commissionCachedExcelRows_=name=>REPORT',Object.assign(box,{REPORT:report}));
  const rows=Array.from(box.assign('Report Commission',report));
  assert.deepEqual(rows[0].slice(-2),['รหัสพนักงานขาย','ชื่อพนักงานขาย']);
  assert.deepEqual(rows.slice(1).map(r=>[r[2],r[3],r[11]]),[['0125038','รับ','0122042'],['0122042','ขาย','0122042'],['0122042','ขาย','0122042'],['0122042','ขาย','0122042'],
    ['0122042','เดิม','0122042'],['0122042','เดิม','0108004']]);
  assert.deepEqual(Array.from(box.assign('Detail Commission',detail)).slice(1).map(r=>r[2]),['0125038','0122042']);
});

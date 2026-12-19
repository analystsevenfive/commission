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

test('Commission row opens only the matching employee and branch for approvers',()=>{
  const html=fs.readFileSync(new URL('../public/index.html',import.meta.url),'utf8');
  const ctx=vm.createContext({loginType:'approver',window:{historyCommand(){}},escHtml:String,
    normalizeEmpIdKey:v=>v.replace(/^0+/,''),normalizeCompany:v=>v.toUpperCase()});
  vm.runInContext(html.slice(html.indexOf('function commissionDeductionButton('),html.indexOf('function openDeductions(')),ctx);
  const row={empId:'0126052',branch:'BK',period:'2026-12',paidStatus:'PAID'};
  const records=[{code:'0126049',branch:'BK'},{code:'126052',branch:'PK'},{code:'126052',branch:'BK'}];
  assert.match(ctx.commissionDeductionButton(row),/หักคอมลูกค้า/);
  assert.equal(ctx.dcMatchingRecords(records,row)[0],records[2]);
  assert.throws(()=>ctx.dcMatchingRecords(records.slice(0,2),row));
  assert.throws(()=>ctx.dcMatchingRecords([...records,records[2]],row));
  assert.equal(ctx.commissionDeductionButton({...row,paidStatus:'UNPAID'}),'');
  ctx.loginType='admin';
  assert.equal(ctx.commissionDeductionButton(row),'');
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
    inc:{rows:[{'งวดจ่ายจริง':period,'งวดยอดขาย':'2026-11','รหัสพนักงาน':ids[0],IncentAmntPaid:50}]},
    leaves:{rows:[{EmpCode:ids[2],LeaveTypeName:'ลาป่วย (ได้รับค่าจ้าง)',LeaveDate:'2026-11-20',HourLeave:'24:00'}]}};
}

test('Worker selected period, automatic run, deductions and locked rows',async()=>{
  let rows=[],rev=0;
  const sources=sample();
  const exchange=cmd=>{
    if(cmd.action==='historyRead')return {rows:structuredClone(rows),sources,revision:String(rev)};
    assert.equal(cmd.revision,String(rev++));
    if(cmd.patch)rows[cmd.patch.index].splice(17,6,...cmd.patch.cells);
    else rows=JSON.parse(JSON.stringify(cmd.rows));
    return {saved:true};
  };
  const call=(op,fields={})=>processHistory({op,period,...fields},'actor',exchange);
  await call('run');
  const get=id=>rows.find(r=>r[6]===id);
  assert.equal(get('0126052')[17],350);
  assert.equal(get('0620009')[14],20);
  assert.equal(get('0126049')[17],600);
  assert.equal(get('0425025')[11],'Technician');
  assert.match(get('0999003')[18],/ลา/);
  const key=(await call('list')).records.find(r=>r.code==='0126052').key;
  const cmd={key,customer:'A',bill:'IV0',amount:'100',version:0};
  await call('save',cmd);
  assert.equal(get('0126052')[17],250);
  await assert.rejects(call('save',cmd),/โหลดใหม่/);
  await processHistory({op:'run'},'cron',exchange,true);
  assert.equal(get('0126052')[17],250);
  await call('save',{...cmd,version:1,id:'1',amount:10});
  assert.equal(get('0126052')[17],340);
  await call('delete',{key,id:'1',version:2});
  assert.equal(get('0126052')[17],350);
  get('0126052')[20]='2026-12-19';
  sources.sales.rows[0]['คิดค่าคอมปกติ']=100;
  await call('run');
  assert.equal(get('0126052')[17],350);
  await assert.rejects(call('save',{...cmd,version:3}),/ล็อก/);
  await assert.rejects(call('run',{period:'2026-01'}),/ไม่พบงวด/);
});

test('Sheets adapter refuses a write after a concurrent change and preserves a locked row',async()=>{
  const adapter=fs.readFileSync(new URL('../apps-script/Commission_History.gs',import.meta.url),'utf8');
  const table=[Array.from(ctx.config.HEADER).slice(0,21),calculateHistory(sample(),[],[period]).kept.find(r=>r[6]==='0126052').slice(0,21)];
  const sheet={getLastRow:()=>table.length,getDataRange:()=>({getValues:()=>structuredClone(table)}),
    getMaxColumns:()=>26,hideColumns(){},getRange(r,c,h,w){return {
      setValues(values){values.forEach((v,i)=>table[r-1+i].splice(c-1,w,...v))},setNumberFormat(){}
    }}};
  const bridge=vm.createContext({
    COMMISSION_HISTORY_ID:ctx.config.TARGET_ID,ScriptApp:{getProjectTriggers:()=>[]},
    LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})},
    SpreadsheetApp:{openById:()=>({getSheetByName:()=>sheet}),flush(){}},
    Utilities:{base64Encode:x=>x,computeDigest:(_,s)=>s,DigestAlgorithm:{},Charset:{}}
  });
  vm.runInContext(adapter,bridge);
  const request=body=>bridge.CHI_exchange_(JSON.parse(JSON.stringify(body)));
  const {records}=await processHistory({op:'list',period},'actor',request);
  const save={op:'save',key:records[0].key,period,version:0,bill:'IV0',customer:'A',amount:'20'};
  await assert.rejects(processHistory(save,'actor',body=>{
    if(body.action==='historyWrite')table[1][20]='locked';
    return request(body);
  }),/ข้อมูลเปลี่ยน/);
  assert.equal(table[1][17],350);
  table[1][20]='';
  await processHistory(save,'actor',request);
  assert.equal(table[1][17],330);
  assert.equal(table[1][21],20);
  assert.equal(table[0].length,23);
});

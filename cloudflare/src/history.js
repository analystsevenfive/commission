// Server-side payroll rules. Sheet dates arrive as Bangkok calendar strings.
const CHI = Object.freeze({
  MAX_LEAVE: 960,
  LIMITED_RATE: 0.005,
  TEAM_OR_RATE: 0.01,
  // Alias only for accounting/display; always evaluate the source row before remapping.
  EMPLOYEE_ALIASES: {'1120002':'0620009', 'D1120002':'0620009'},
  DEALER_SOURCE_EXCLUSIONS: ['D1120002'],
  // Effective payout-period role override. Never use this code to fix employee
  // identity or replace the general HR position-to-category rules.
  PERIOD_ROLE_OVERRIDES: {
    '0126049': {
      before:'2026-12', beforeType:'Sale Dealer', fromType:'Sale Support Dealer',
      supportFrom:'2027-02', supportType:'Sale Support'
    }
  },
  PERSONAL_SUPPORT: {
    code:"0126049", rate:0.001
  },
  BK_SHARED: ['0123025', '0124053', '0120016', '0120017'],
  BK_PAYEES: [
    ['0123025', 'นริศ โสภโณวงศ์'],
    ['0124053', 'ณัฎฐ์อำพัน ทองรัตนสิทธิ์']
  ],
  // OR จากบิลลูกทีมโอนให้เพ็ญศิริ รหัส 0114166
  TRANSFER_FROM_CODES: ['0122053', '0125028', '0125038'],
  TRANSFER_TO_CODE: '0114166',
  TRANSFER_TO: 'เพ็ญศิริ เรียนคำภีร์',
  BB_MANAGERS: ['ผู้จัดการแผนกธุรการช่าง', 'ผู้ช่วยผู้จัดการแผนกบริการหลังการขาย'],
  BB_STAFF: ['เจ้าหน้าทีธุรการช่าง เบิก/คืนอะไหล่','เจ้าหน้าที่ธุรการช่าง เบิก/คืนอะไหล่'],
  BB_TECHNICIAN_RULE_MONTH: '2026-10',
  BB_ADDITIONAL_STAFF_CODES: ['0425025','0425029','0425015'],
  // จัดกลุ่มจากตำแหน่งใน employee (HR Master) เว้นรายชื่อกลุ่มเจ้าหน้าที่ BB เพิ่มตามงวด
  // เจ้าหน้าที่ประสานงานขายแผนกค้าส่ง = Sale Support Dealer
  // ได้ส่วนแบ่งเฉพาะยอดที่มาจากเจ้าหน้าที่ขายค้าส่งในสาขาเดียวกัน
  LEAVE_TYPES: ['ลากิจ (ไม่ได้รับค่าจ้าง)', 'ลากิจ (ได้รับค่าจ้าง)', 'ลาป่วย (ไม่ได้รับค่าจ้าง)', 'ลาป่วย (ได้รับค่าจ้าง)'],
  HEADER: ['งวดคิดเงินเดือน', 'ช่วงคิดเงินเดือน', 'งวดคิดคอม', 'ช่วงคิดคอม',
    'งวด Incentive', 'ช่วงคิด Incentive', 'รหัสพนักงาน', 'ชื่อพนักงาน',
    'สาขา', 'แผนก', 'ตำแหน่ง', 'ประเภท', 'ยอดคอม', 'ยอดคอม OR',
    'ยอดคอม My Account', 'Incentive', 'Incentive Smallware', 'หักคอมลูกค้า', 'ยอดคอมสรุป',
    'ยอดที่ต้องได้', 'Remark', 'Data Update', 'Date Lock', 'ประวัติหักคอมลูกค้า'],
  DEDUCT_PREFIX: 'หักคอมลูกค้า ',
  // หักคอมลูกค้า: ยอดขายที่หัก = % ของยอดขายรวมของบิลที่ระบุ แล้วนำไปหักจากบิลที่คิดคอมในงวด
  DEDUCT_MAX_BILLS: 50,
  // ยอดคิดคอมเป็นของพนักงานรับชำระ เมื่อไม่ตรงกับคนขาย ตั้งแต่งวดนี้ (เหมือน Code.gs assignPaymentReceiver_)
  PAYMENT_RECEIVER_FROM: '2026-12',
  // รับชำระโดยบัญชีบริษัท: คอมยังเป็นของคนขาย
  PAYMENT_RECEIVER_KEEP_SELLER: ['0108004']
});
// A:X layout. P is Incentive ตามยอดขาย, Q is Smallware, R is the customer deduction, S the gross.
// Layout ids from Apps Script: 21 (A:U), 23 (A:W), 'X1' (A:X with gross before deduction), 'X' (current).
const C=Object.freeze({inc:15,small:16,deduct:17,gross:18,net:19,remark:20,updated:21,lock:22,log:23,width:24,layout:'X'});

/** Lookup tables shared by a full run and by a customer deduction. */
function CHI_context_({overdue,approvals,rates,nts,inc,hr,leaves}) {
    const ntsAmountCol=CHI_findNtsAmountColumn_(nts.header);
    const incPeriodCol='งวดจ่ายจริง';
    const meta = CHI_peopleFromHR_(hr);
    const leaveMap = CHI_leaveMap_(leaves);
    const overdueKeys = new Set(overdue.rows.map(r=>CHI_docKey_(r.DocuNo,r['สาขา'])));
    const approved = new Map(approvals.rows.map(r=>[CHI_docKey_(r.DocuNo,r['สาขา']),CHI_text_(r.Approved).toLowerCase()]));
    const rateMap = new Map();
    rates.rows.forEach(r=>{
      const code=CHI_sourceCode_(r['รหัสพนักงาน']); if (!code) return;
      rateMap.set(code,{code, name:CHI_text_(r['ชื่อพนักงาน']||r['ชื่อหนักงาน']),
        branch:CHI_branch_(r['สาขา']),deleted:CHI_text_(r['สถานะ']).toUpperCase()==='DELETED',
        com:CHI_factor_(r['com %']),support:CHI_factor_(r['com % SALE SUPPORT']),or:CHI_factor_(r['com % OR'])});
    });
    const ntsMap=CHI_componentMap_(nts,'งวดคิดคอม',ntsAmountCol,true);
    const incMap=CHI_componentMap_(inc,incPeriodCol,'IncentAmntPaid');
    const incPeriods=CHI_incentivePeriods_(inc,incPeriodCol);
    const incRemarks=CHI_incentiveRemarks_(inc,incPeriodCol);
    const smallMap=CHI_smallwareMap_(inc);
    return {meta,leaveMap,overdueKeys,approved,rateMap,ntsMap,incMap,incPeriods,incRemarks,smallMap};
}

/** Same key as Code.gs normalizeEmpIdKey. */
function CHI_empKey_(v){const s=CHI_text_(v);return /^\d+$/.test(s)?s.replace(/^0+(?=\d)/,''):s.toUpperCase();}
/** Give each Report Commission row to the employee who received the payment (see CHI.PAYMENT_RECEIVER_FROM). */
// A credit note (CN) never moves to its receiver: it follows whoever earned the commission of the
// bill it refers to (RefDocuNo / lastinvno), and stays with its seller when that bill is not found.
export function CHI_receiverRows_(rows) {
  const keep=new Set(CHI.PAYMENT_RECEIVER_KEEP_SELLER.map(CHI_empKey_));
  const seller=r=>r['รหัสพนักงาน']||r.EmpId||r.empId;
  const doc=v=>CHI_text_(v).replace(/\s+/g,'').toUpperCase();
  const billKey=(no,r)=>no+'|'+doc(r['สาขา']);
  const receiverOf=r=>{
    const receiver=CHI_text_(r['รหัสพนักงานรับชำระ']);
    if(!receiver || !(CHI_period_(r['งวดคิดคอม'])>=CHI.PAYMENT_RECEIVER_FROM)) return null;
    const key=CHI_empKey_(receiver);
    if(key===CHI_empKey_(seller(r)) || keep.has(key)) return null;
    return {code:receiver,name:CHI_text_(r['ชื่อพนักงานรับชำระ'])};
  };
  const originals=new Map(),mixed=new Set();
  for(const r of rows){
    const no=doc(r.DocuNo);
    if(!no || no.startsWith('CN')) continue;
    const key=billKey(no,r),earner=receiverOf(r)||{code:CHI_text_(seller(r)),name:CHI_text_(r['ชื่อพนักงาน'])};
    const seen=originals.get(key);
    if(seen && CHI_empKey_(seen.code)!==CHI_empKey_(earner.code)) mixed.add(key);
    else if(!seen) originals.set(key,earner);
  }
  mixed.forEach(key=>originals.delete(key));
  return rows.map(r=>{
    let earner=receiverOf(r);
    if(earner && doc(r.DocuNo).startsWith('CN')){
      const ref=[r.RefDocuNo,r.lastinvno].map(doc).find(no=>no && originals.has(billKey(no,r)));
      earner=ref?originals.get(billKey(ref,r)):null;
      if(earner && CHI_empKey_(earner.code)===CHI_empKey_(seller(r))) earner=null;
    }
    if(!earner) return r;
    return {...r,'รหัสพนักงาน':earner.code,'ชื่อพนักงาน':earner.name,
      'รหัสพนักงานขาย':r['รหัสพนักงาน'],'ชื่อพนักงานขาย':r['ชื่อพนักงาน']};
  });
}

export function calculateHistory(sources,archived,forcePeriods) {
    const sales={...sources.sales,rows:CHI_receiverRows_(sources.sales.rows)};
    const {meta,leaveMap,overdueKeys,approved,rateMap,ntsMap,incMap,incPeriods,incRemarks,smallMap}=CHI_context_(sources);
    const periods = [...new Set(sales.rows.map(r=>CHI_period_(r['งวดคิดคอม'])).filter(Boolean))].sort();
    if (!periods.length) throw new Error('Report Commission ไม่มีงวดคิดคอมที่อ่านได้');
    const requestedPeriods=forcePeriods;
    const forcedPeriods = requestedPeriods == null ? [] : requestedPeriods.map(value => {
      const period = CHI_period_(value);
      if (!period) throw new Error('รูปแบบงวดที่สั่งคำนวณย้อนหลังไม่ถูกต้อง: ' + value);
      return period;
    }).filter((period,index,list)=>list.indexOf(period)===index);
    const missingForcedPeriods = forcedPeriods.filter(period=>!periods.includes(period));
    if (missingForcedPeriods.length)
      throw new Error('ไม่พบงวดใน Report Commission: ' + missingForcedPeriods.join(', '));

    const output = [];
    const details = [];
    const calculationPeriods = forcedPeriods.length ? forcedPeriods : periods;
    calculationPeriods.forEach(period => {
      const assembled = CHI_calculatePeriod_(period,sales.rows,overdueKeys,approved,rateMap,ntsMap,incMap,meta,leaveMap);
      if (!assembled.rows.length) throw new Error('งวด '+period+' ไม่มีผลคำนวณ หยุดก่อนเขียน History เพื่อตรวจสอบข้อมูล');
      output.push(...assembled.rows);
      details.push({period,rows:assembled.rows.length,normalEmployees:assembled.normalCount,
        saleSupport:assembled.supportCount,technician:assembled.technicianCount,
        bkSharedCommission:assembled.bkSharedCommission});
    });
    if (!output.length) throw new Error('ไม่มีรายการที่คำนวณได้ ไม่เขียนทับ History');

    return {...mergeHistory(output,archived.map(r=>CHI_to24_(r,smallMap)),incPeriods,incRemarks,smallMap),periods:details};
}

/** Smallware lines carry their source sheet; older adapters omit it and stay in Incentive. */
export function CHI_smallwareMap_(inc) {
  return CHI_componentMap_({rows:(inc?.rows||[]).filter(r=>r['แหล่ง Incentive']==='Incentive Smallware')},
    'งวดจ่ายจริง','IncentAmntPaid');
}

/** Convert an A:U, A:W or first A:X History row to A:X, splitting Smallware out of the old Incentive total. */
export function CHI_to24_(row,smallMap,layout) {
  if(row.length===C.width){
    const r=row.slice();
    if(layout==='X1')[r[17],r[18]]=[row[18],row[17]];
    return r;
  }
  if(row.length!==21 && row.length!==23) throw new Error('แถว History ต้องมี 21, 23 หรือ 24 คอลัมน์');
  const total=row[15];
  let small=0;
  const found=CHI_round_(smallMap?.get(CHI_period_(row[2])+'|'+CHI_code_(row[6]))||0);
  if(found && total!=='' && Math.sign(found)===Math.sign(CHI_number_(total)) &&
     Math.abs(found)<=Math.abs(CHI_number_(total))+0.005) small=found;
  const step=total===''?'':CHI_round_(CHI_number_(total)-small);
  return [...row.slice(0,15),step,small,CHI_number_(row[21]),row[16],row[17],row[18],row[19],row[20],row[22]||''];
}

export function historyPrecision(rows) {
  return rows.map(row=>CHI_branch_(row[8])==='BK' && CHI_isBkSharedPayee_(CHI_code_(row[6])) ? 3 : 2);
}

function mergeHistory(newRows,archived,incPeriods,incRemarks,smallMap) {
  const WIDTH=C.width;
  const keyOf=r=>CHI_period_(r[2])+'|'+CHI_code_(r[6])+'|'+CHI_branch_(r[8]);
  const oldMap=new Set();
  archived.forEach(r=>{
    const p=CHI_period_(r[2]),id=CHI_code_(r[6]);
    if(!p||!id)return;
    const key=keyOf(r);
    if(oldMap.has(key))throw new Error('History มีงวด/รหัส/สาขาซ้ำ: '+key);
    oldMap.add(key);
  });
  const auditNow=new Date();
  const calculated=new Map();
  newRows.forEach(row=>{
    const r=CHI_to24_(CHI_to21_(row,incPeriods,auditNow).concat(0,''),smallMap),key=keyOf(r);
    const incentiveKey=CHI_period_(r[2])+'|'+CHI_code_(r[6]);
    const notes=incRemarks.get(incentiveKey);
    const remarks=[CHI_formatHistoryRemark_(r[C.remark],CHI_period_(r[2]))];
    if(CHI_number_(r[C.inc])+CHI_number_(r[C.small])>0 && notes?.size)remarks.push(...notes);
    const remark=remarks.filter(Boolean).join('\n');
    r[C.remark]=remark.startsWith('=')?"'"+remark:remark;
    if(calculated.has(key))throw new Error('คำนวณรายการซ้ำ: '+key);
    calculated.set(key,r);
  });
  const {kept,updated,removed,preservedWithoutNewResult}=CHI_mergeHistoryRows_(archived,calculated,keyOf);
  let inserted=0;
  calculated.forEach(row=>{
    kept.push(row);
    inserted++;
  });
  // Validate shape BEFORE mutating the destination.
  if(kept.some(r=>r.length!==WIDTH))throw new Error('ข้อมูลไม่ครบ 24 คอลัมน์ หยุดการเขียน');

  const precision=historyPrecision(kept);
  return {kept,precision,inserted,updated,removed,preservedWithoutNewResult};
}
function CHI_calculatePeriod_(period,rows,overdue,approved,rates,nts,inc,meta,leave) {
  const ledger=new Map();
  const pools={BK:{com:0,supportContribution:0,companyCom:0,dealerSales:0},
    PK:{sales:0,dealerSales:0},SM:{sales:0,dealerSales:0},BB:{com:0}};
  let sharedCommission=0, transferOR=0, personalSupport=0;
  let hasSharedSales=false, hasTeamSales=false;
  const poolSources=new Map();
  const poolRows=[];
  function recordPoolSource(branch,type,code,name,value) {
    if(!value)return;
    const poolKey=branch+'|'+type;
    if(!poolSources.has(poolKey))poolSources.set(poolKey,new Map());
    const sources=poolSources.get(poolKey);
    const entry=sources.get(code)||{code,name,amount:0};
    if(!entry.name && name)entry.name=name;
    entry.amount+=value;
    sources.set(code,entry);
  }
  function put(code,name,branch,com,or,ntsAmt,incAmt) {
    code=CHI_code_(code); branch=CHI_branch_(branch);
    if (!code || code==='Sale Support' || code==='Technician') return;
    const key=code+'|'+branch;
    let row=ledger.get(key);
    if (!row) {row={period,code,name:CHI_text_(name),branch,com:0,or:0,nts:0,inc:0,remark:''};ledger.set(key,row);}
    if (!row.name && name) row.name=CHI_text_(name);
    row.com+=CHI_number_(com);row.or+=CHI_number_(or);row.nts+=CHI_number_(ntsAmt);row.inc+=CHI_number_(incAmt);
  }
  rows.forEach(r=>{
    if (CHI_period_(r['งวดคิดคอม'])!==period) return;
    const rawCode=CHI_sourceCode_(r['รหัสพนักงาน']||r.EmpId||r.empId);
    const name=CHI_text_(r['ชื่อพนักงาน']);
    const branch=CHI_branch_(r['สาขา']);
    if (!rawCode) return;
    const code=CHI_code_(rawCode);
    // รวมยอดรายคนและ Sale Support ของกัญณภัสสร์จาก PK/SM ที่สาขาต้นสังกัด PK
    const commissionBranch=code==='0208008' && branch==='SM' ? 'PK' : branch;
    const rate=CHI_findSourceRate_(rates,rawCode,code);
    if (rate?.deleted) return;

    const isShared=branch==='BK' && CHI.BK_SHARED.includes(rawCode);
    const personal=CHI_isPersonalSupport_(code,period);
    const isTeamSource=CHI.TRANSFER_FROM_CODES.includes(rawCode);
    const excluded=CHI_excluded_(r,overdue,approved);
    const limited=excluded?0:CHI_commissionAmount_(r['คิดค่าคอม0.5']);
    const regular=excluded?0:CHI_commissionAmount_(r['คิดค่าคอมปกติ']);
    const amount=limited+regular;
    const atRate=factor=>limited*Math.min(factor,CHI.LIMITED_RATE)+regular*factor;

    // Keep a zero result when the only known bills were excluded, so a recalculation
    // can replace the earlier payout for this employee or recipient.
    hasTeamSales = hasTeamSales || isTeamSource;
    if(isTeamSource) transferOR=CHI_round_(transferOR+CHI_round_(atRate(CHI.TEAM_OR_RATE)));
    if (!rate) return;
    hasSharedSales = hasSharedSales || isShared;
    if(personal){
      personalSupport+=atRate(CHI.PERSONAL_SUPPORT.rate);
      return; // Never fund either shared pool with personal bills.
    }
    if (!limited && !regular) {
      if (!isShared && branch!=='BB' && rawCode!=='0108004')
        put(code,name,commissionBranch,0,0,0,0);
      return;
    }
    // สะสม COM เต็มทศนิยมและปัดที่ยอดสุดท้ายรายคน
    const novemberPiyamon=branch==='BK' && period==='2026-11' && code==='0126049';
    const com=atRate((novemberPiyamon || (code==='0126052' && period>='2026-12'))?0.003:rate.com);
    // Sale Support BK ใช้ยอดขายที่ใช้คิดคอม คูณอัตรา Sale Support โดยตรง
    const supportContribution=atRate(rate.support);
    // BK_SERVICE ยังคงคิดคอมตามเดิม แต่ไม่ส่งยอดเข้ากองกลาง Sale Support
    const contributesToSaleSupport=!/^D?0?108001$/i.test(rawCode) &&
      !/^D?0?108001$/i.test(code) &&
      !/^BK_SERVICE$/i.test(name) && !/^BK_SERVICE$/i.test(rate.name||'');
    // ระบุต้นทางจากตำแหน่ง HR Master ไม่พิจารณาชื่อหรือรหัสพนักงานตายตัว
    const sourcePerson=meta.hr.get(code);
    const sourceGroup=CHI_effectiveGroup_(sourcePerson,period);
    // Wholesale source attribution is evaluated before accounting aliases.
    const isWholesale=CHI_isWholesaleDealerSource_(rawCode,code,branch,period,sourcePerson);
    if (branch==='BB') {pools.BB.com+=com;return;}
    if (isShared) {
      sharedCommission+=atRate(0.01);
      if(contributesToSaleSupport && sourceGroup==='Sale Knockdoor' && sourcePerson.branch==='BK'){
        pools.BK.supportContribution+=supportContribution;
        recordPoolSource('BK','Sale Support',rawCode,name||rate.name,supportContribution);
      }
      return;
    }
    if (contributesToSaleSupport && (branch==='PK'||branch==='SM')) {
      if(isWholesale) pools[branch].dealerSales+=amount;
      if(sourceGroup==='Sale Showroom'){
        pools[commissionBranch].sales+=amount;
        recordPoolSource(commissionBranch,'Sale Support',rawCode,name||rate.name,amount*0.001);
      }
    }
    if (contributesToSaleSupport && branch==='BK'&&rawCode!=='0108004') {
      const isBkDealer=novemberPiyamon || isWholesale ||
        (sourceGroup==='Sale Dealer' && sourcePerson.branch==='BK' &&
         !CHI.DEALER_SOURCE_EXCLUSIONS.includes(rawCode));
      if (isBkDealer) {
        pools.BK.dealerSales+=amount;
        recordPoolSource('BK','Sale Support Dealer',rawCode,name||rate.name,amount*0.001);
      }
      // เฉพาะงวด 2026-11 บิลของปิยมนสมทบกอง Sale Support BK เพิ่ม 0.10% ของฐานยอดขาย
      if (novemberPiyamon) {
        const specialContribution=amount*0.001;
        pools.BK.supportContribution+=specialContribution;
        recordPoolSource('BK','Sale Support',rawCode,name||rate.name||'ปิยมน',specialContribution);
      } else if (sourceGroup==='Sale Knockdoor' && sourcePerson.branch==='BK') {
        pools.BK.supportContribution+=supportContribution;
        recordPoolSource('BK','Sale Support',rawCode,name||rate.name,supportContribution);
      }
    }
    if (rawCode==='0108004') {
      if(contributesToSaleSupport && branch==='BK'){
        pools.BK.companyCom+=com;
        recordPoolSource('BK','Sale Support',rawCode,'BK_บริษัท',com);
      }
      return;
    }
    put(code,name,commissionBranch,com,0,0,0);
  });
  // รวม COM และ My Account ของงวดก่อนแบ่ง เก็บเศษครึ่งสตางค์ไว้ในส่วนแบ่ง
  const sharedComTotal=CHI_roundCom_(sharedCommission);
  const sharedNtsRaw=CHI.BK_PAYEES.reduce((sum,[code])=>sum+(nts.get(period+'|'+code)||0),0);
  const sharedNtsTotal=CHI_roundCom_(sharedNtsRaw);
  if(hasSharedSales || sharedNtsTotal){
    const count=CHI.BK_PAYEES.length;
    CHI.BK_PAYEES.forEach(([code,name])=>{
      put(code,name,'BK',sharedComTotal/count,0,sharedNtsTotal/count,0);
    });
  }
  if (hasTeamSales) {
    const existing=[...ledger.values()].find(r=>r.code===CHI.TRANSFER_TO_CODE);
    if (existing) existing.or=CHI_round_(existing.or+transferOR);
    else {
      const recipient=rates.get(CHI.TRANSFER_TO_CODE);
      if (recipient&&!recipient.deleted)
        put(CHI.TRANSFER_TO_CODE,CHI.TRANSFER_TO,recipient.branch,0,transferOR,0,0);
    }
  }
  // NTS/Incentive per person from RAW sources. Pseudo group codes join pools only.
  for (const [key,amt] of nts) {
    const [p,code]=key.split('|'); if(p!==period||!amt) continue;
    if (code!=='0620009') continue; // คอม My Account ของ 0123025 และ 0124053 แบ่งไว้ด้านบน
    const person=meta.byCode.get(CHI_code_(code));
    const rate=rates.get(code);
    put(code,person?person.name:(rate?rate.name:''),person?person.branch:(rate?rate.branch:''),0,0,amt,0);
  }
  for (const [key,amt] of inc) {
    const [p,code]=key.split('|'); if(p!==period||!amt) continue;
    if (code==='Sale Support' || code==='Technician') continue;
    const person=meta.byCode.get(CHI_code_(code));
    const rate=rates.get(code);
    put(code,person?person.name:(rate?rate.name:''),person?person.branch:(rate?rate.branch:''),0,0,0,amt);
  }
  const normalCount=ledger.size;
  const groupRules=[
    {branch:'BK',type:'Sale Support',pool:pools.BK.companyCom+pools.BK.supportContribution},
    {branch:'BK',type:'Sale Support Dealer',pool:pools.BK.dealerSales*0.001},
    {branch:'PK',type:'Sale Support',pool:pools.PK.sales*0.001},
    {branch:'PK',type:'Sale Support Dealer',pool:pools.PK.dealerSales*0.001},
    {branch:'SM',type:'Sale Support',pool:pools.SM.sales*0.001},
    {branch:'SM',type:'Sale Support Dealer',pool:pools.SM.dealerSales*0.001},
    {branch:'BB',type:'Technician',pool:pools.BB.com}
  ];
  // ใช้ Incentive กองกลางตามเดิมสำหรับ PK/SM/BB; My Account เป็นยอดรายคน
  groupRules.forEach(rule=>{
    if (rule.branch==='BK' || rule.type==='Sale Support Dealer') return;
    // Dealer pool จากเจ้าหน้าที่ขายค้าส่งเท่านั้น ไม่บวก NTS/Incentive กองกลาง
    rule.poolInc=inc.get(period+'|'+rule.type)||0;
    rule.pool+=rule.poolInc;
  });
  // Remark documents why a group employee received zero commission.
  // The original policy excludes leave strictly GREATER than 960 minutes (2 days).
  function groupRemark_(person,isSupport) {
    const reasons=[];
    const minutes=CHI_leaveMinutes_(leave,person.code,period);
    if(isSupport && !CHI_fullMonth_(meta.hr.get(person.code),period))
      reasons.push('ทำงานไม่ครบเดือนก่อนรอบจ่ายคอมมิชชัน');
    if(minutes>CHI.MAX_LEAVE)
      reasons.push('ลาเกิน 2 วัน ('+CHI_leaveText_(minutes)+') ไม่มีสิทธิ์รับคอมมิชชัน');
    return reasons.join(' / ');
  }
  function setGroupRemark_(person,branch,text) {
    if(!text)return;
    const row=ledger.get(person.code+'|'+branch);
    if(row)row.remark=row.remark ? row.remark+' / '+text : text;
  }
  const supportPositions={
    'BK|Sale Support':'เจ้าหน้าที่ประสานงานขาย',
    'PK|Sale Support':'เจ้าหน้าที่ประสานงานขาย ภูเก็ต',
    'SM|Sale Support':'เจ้าหน้าที่ประสานงานขาย สมุย',
    'BK|Sale Support Dealer':'เจ้าหน้าที่ประสานงานขายค้าส่ง'
  };
  const money=new Intl.NumberFormat('en-US',{minimumFractionDigits:2,maximumFractionDigits:2});
  // Technician BB ใช้ยอดงวดเดียวกับเดือนปฏิทินของไตรมาส
  const useBBServiceRule=period>=CHI.BB_TECHNICIAN_RULE_MONTH;
  const [periodYear,periodMonth]=period.split('-').map(Number);
  // ฟังก์ชันตรวจอายุงานและการจ้างงานเดิมใช้เดือนก่อนงวดที่ส่งเข้าไป
  const bbCalendarCutoffPeriod=CHI_ym_(new Date(periodYear,periodMonth,1));
  function bbServiceRemark_(person) {
    if (!useBBServiceRule) return '';
    if (!CHI_bbHasOneYearByMonth_(person,period))
      return 'อายุงานยังไม่ครบ 1 ปีในเดือนที่คิดคอมมิชชัน';
    if (!CHI_fullMonth_(person,bbCalendarCutoffPeriod))
      return 'ทำงานไม่ครบเดือนที่คิดคอมมิชชัน';
    return '';
  }
  function bbEligible_(person) {
    return !bbServiceRemark_(person) && CHI_leaveMinutes_(leave,person.code,period)<=CHI.MAX_LEAVE;
  }
  let supportCount=0,technicianCount=0;
  groupRules.forEach(rule=>{
    const branch=rule.branch;
    const cutoffPeriod=useBBServiceRule && branch==='BB' && rule.type==='Technician'
      ? bbCalendarCutoffPeriod : period;
    const allGroupPeople=meta.employees.filter(p=>p.branch===branch && CHI_effectiveGroup_(p,period)===rule.type &&
      CHI_employedAtPeriodCutoff_(p,cutoffPeriod));
    const seen=new Set();
    const unique=allGroupPeople.filter(p=>{if(seen.has(p.code))return false;seen.add(p.code);return true;});
    if (rule.type==='Sale Support' || rule.type==='Sale Support Dealer') {
      // ใช้สิทธิ์จ่ายจริงของงวดเดียวกันก่อนหารกองกลาง (รวมวันลาออก/พ้นสภาพ)
      // ไม่ตัดแถวพนักงานออกจาก unique เพื่อให้ยังแสดงยอด 0 และ Remark ตามเดิม
      const eligible=unique.filter(p=>{
        const hr=meta.hr.get(p.code);
        return CHI_leaveMinutes_(leave,p.code,period)<=CHI.MAX_LEAVE &&
          CHI_fullMonth_(hr,period) &&
          !CHI_payableInfo_(0,period,hr,'',true).disqualified;
      });
      const each=eligible.length?rule.pool/eligible.length:0;
      const poolKey=branch+'|'+rule.type;
      if (supportPositions[poolKey]) {
        const sources=poolSources.get(poolKey)||new Map();
        const poolInc=rule.poolInc||0;
        const total=CHI_roundCom_(rule.pool);
        const lines=['รวมก่อนหาร '+money.format(total)+' บาท / ผู้มีสิทธิ์ '+eligible.length+' คน'];
        [...sources.values()].filter(source=>source.amount!==0)
          .sort((a,b)=>b.amount-a.amount||a.code.localeCompare(b.code))
          .forEach(source=>{
            const label=source.name?source.name+' ('+source.code+')':source.code;
            lines.push(label+' '+money.format(source.amount)+' บาท');
          });
        if(poolInc)lines.push('Incentive กองกลาง '+money.format(poolInc)+' บาท');
        poolRows.push([period,rule.type,rule.type,branch,'แผนกขาย',supportPositions[poolKey],
          rule.type,CHI_roundCom_(rule.pool-poolInc),0,0,
          CHI_roundCom_(poolInc),total,'',lines.join('\n')]);
      }
      unique.forEach(p=>{
        const isEligible=eligible.includes(p);
        const share=isEligible?each:0;
        const personal=branch==='BK' && CHI_isPersonalSupport_(p.code,period);
        const amount=isEligible?share+(personal?personalSupport:0):0;
        put(p.code,p.name,branch,amount,0,0,0);
        const note=groupRemark_(p,true) || (isEligible && !amount ? CHI_noCommissionRemark_(period) : '');
        const split=personal && isEligible ? 'ยอดส่วนตัว 0.1% '+money.format(personalSupport)+' บาท + ส่วนแบ่ง '+rule.type+' BK '+money.format(share)+' บาท' : '';
        setGroupRemark_(p,branch,[note,split].filter(Boolean).join(' / '));
      });
      supportCount+=unique.length;
    } else {
      const managers=unique.filter(p=>!CHI_isBBAdditionalStaff_(p,period) && CHI_isBBManager_(p.position));
      const staff=unique.filter(p=>CHI_isBBAdditionalStaff_(p,period) || CHI_isBBStaff_(p.position));
      const em=managers.filter(bbEligible_);
      const es=staff.filter(bbEligible_);
      const managerPool=rule.pool*0.60, staffPool=rule.pool*0.40;
      const ma=em.length?managerPool/em.length:0;
      const sa=es.length?staffPool/es.length:0;
      managers.forEach(p=>{
        const isEligible=em.some(e=>e.code===p.code);
        put(p.code,p.name,branch,isEligible?ma:0,0,0,0);
        const reasons=[bbServiceRemark_(p),groupRemark_(p,false)].filter(Boolean).join(' / ');
        setGroupRemark_(p,branch,reasons ||
          (isEligible && !ma ? CHI_noCommissionRemark_(period) : ''));
      });
      staff.forEach(p=>{
        const isEligible=es.some(e=>e.code===p.code);
        put(p.code,p.name,branch,isEligible?sa:0,0,0,0);
        const reasons=[bbServiceRemark_(p),groupRemark_(p,false)].filter(Boolean).join(' / ');
        setGroupRemark_(p,branch,reasons ||
          (isEligible && !sa ? CHI_noCommissionRemark_(period) : ''));
      });
      technicianCount+=managers.length+staff.length;
    }
  });
  // Never show unrelated departments, unmatched HR identities, future hires or
  // former employees whose service ended BEFORE this period's earning-month end.
  // Historical eligibility is based on each period, NOT today's employment status.
  const out=[...ledger.values()].filter(r=>{
    const person=meta.hr.get(r.code);
    const group=CHI_effectiveGroup_(person,period);
    const cutoffPeriod=useBBServiceRule && r.branch==='BB' && group==='Technician'
      ? bbCalendarCutoffPeriod : period;
    return !!person && !!group && person.branch===r.branch && CHI_employedAtPeriodCutoff_(person,cutoffPeriod);
  }).map(r=>{
    const p=meta.byCode.get(r.code);
    const hr=meta.hr.get(r.code);
    const name=(hr&&hr.name)||(p&&p.name)||r.name||'';
    const branch=r.branch||(p&&p.branch)||(hr&&hr.branch)||'';
    const dept=(hr&&hr.department)||(p&&p.department)||'';
    const position=(hr&&hr.position)||(p&&p.position)||'';
    const group=CHI_effectiveGroup_(hr||p,period);
    const keepSharedPrecision=branch==='BK' && CHI_isBkSharedPayee_(r.code);
    const com=keepSharedPrecision?r.com:CHI_roundCom_(r.com);
    const or=CHI_round_(r.or), i=CHI_round_(r.inc);
    const n=keepSharedPrecision?r.nts:CHI_round_(r.nts);
    const sum=com+or+n+i;
    const total=keepSharedPrecision?CHI_roundCom_(sum):CHI_round_(sum);
    const remark=CHI_periodRemark_(r.remark||'',period,hr,total);
    const payable=CHI_payableInfo_(total,period,hr,remark,true);
    const leaveMinutes=CHI_leaveMinutes_(leave,r.code,period);
    const hasLeaveReason=/ลาเกิน\s*2\s*วัน/.test(payable.remark);
    const leaveNote=leaveMinutes>0 && !hasLeaveReason?'ลา '+CHI_leaveText_(leaveMinutes):'';
    const finalRemark=[payable.remark,leaveNote].filter(Boolean).join(' / ');
    return [period,r.code,name,branch,dept,position,group,com,or,n,i,total,
      payable.amount,finalRemark];
  }).sort((a,b)=>a[3].localeCompare(b[3],'th')||a[2].localeCompare(b[2],'th'));
  return {rows:out.concat(poolRows),normalCount,supportCount,technicianCount,
    bkSharedCommission:sharedComTotal};
}
/**
 * NTS paid-amount commission: Commission (ยอดรับชำระ). Never use sales-based commission:
 * that would silently overpay staff. The error shows actual columns for diagnosis.
 */
function CHI_findNtsAmountColumn_(headers) {
  const normalize = v => CHI_text_(v).normalize('NFKC')
    .replace(/[\u200B-\u200D\uFEFF]/g, '')
    .replace(/[\s\u00A0]+/g, '')
    .replace(/[（）]/g, x => x === '（' ? '(' : ')')
    .toLowerCase();
  const wanted = [
    'Commission (ยอดรับชำระ)',
    'Commission (ยอดชำระ)',
    'Commission(ยอดชำระ)',
    'Commission (ยอดชำระครบ)',
    'Commission (Paid)',
    'Commission Paid',
    'Commission Amount Paid',
    'Commission-NTS',
    'Commission NTS',
    'COM NTS',
    'ยอดคอมมิชชั่น NTS',
    'ยอดคอมมิชชัน NTS',
    'ยอดคอมมิชชั่นที่ชำระ',
    'ยอดคอมมิชชันที่ชำระ',
    'ยอดคอมที่ชำระ',
    'ยอดคอมชำระ',
    'ยอดค่าคอมมิชชั่น',
    'ยอดค่าคอมมิชชัน',
    'ยอดคอมมิชชั่น',
    'ยอดคอมมิชชัน'
  ];
  for (const name of wanted) {
    const found = headers.find(h => normalize(h) === normalize(name));
    if (found !== undefined) return found;
  }
  // Allow explicit Commission + payout indicator, not generic sales/payment data.
  const found = headers.find(h => {
    const x=normalize(h);
    return /(commission|คอมมิชชั่น|คอมมิชชัน|ค่าคอม)/.test(x) &&
      /(ยอดชำระ|paid|nts)/.test(x);
  });
  if (found !== undefined) return found;
  throw new Error('Commission-NTS ไม่พบคอลัมน์ยอดคอมที่จ่ายจริง' +
    ' | หัวคอลัมน์ที่พบ: ' + headers.filter(Boolean).join(' / ') +
    ' | กรุณาตรวจชื่อหัวคอลัมน์ (ไม่ใช้ยอดขายมาแทนยอดคอม)');
}

/** Builds all employee metadata and payee eligibility from HR Master only. */
function CHI_peopleFromHR_(hrTable) {
  const byCode=new Map(),employees=[],hr=new Map();
  hrTable.rows.forEach(r=>{
    const code=CHI_code_(r.empcode); if(!code) return;
    if(hr.has(code)) throw new Error('employee (HR Master) มีรหัสพนักงานซ้ำ: '+code);
    const branch=CHI_branch_(r.orgcode), position=CHI_text_(r.position);
    const department=CHI_text_(r.department);
    const group=CHI_classifyHR_(code,branch,department,position);
    const person={code,name:(CHI_text_(r.name)+' '+CHI_text_(r.surname)).trim(),
      department,position,branch,group,
      start:CHI_date_(r['วันที่เริ่มงาน']),last:CHI_date_(r['วันทำงานสุดท้าย']),
      terminated:CHI_date_(r['วันที่พ้นสภาพ']),
      startValue:CHI_text_(r['วันที่เริ่มงาน']),
      lastValue:CHI_text_(r['วันทำงานสุดท้าย']),
      terminatedValue:CHI_text_(r['วันที่พ้นสภาพ'])};
    hr.set(code,person);
    byCode.set(code,person);
    employees.push(person);
  });
  return {byCode,employees,hr};
}

/**
 * จัดกลุ่มจากคอลัมน์ position ของ employee (HR Master) เป็นหลัก
 * ไม่ใช้ Employee_Commission หรือ GROUP_BY_CODE
 * เงื่อนไขตำแหน่งขายกำหนดให้สอดคล้องกับกลุ่มเดิม
 */
function CHI_classifyHR_(code,branch,department,position) {
  const pos=CHI_normalizePosition_(position);
  if (!pos) return '';
  const dept=CHI_text_(department).replace(/\s+/g,' ').trim();
  // Relevant operational departments only; a matching job title in another
  // department must NOT create a commission recipient.
  if (branch==='BB') {
    if (!/ธุรการช่าง|บริการหลังการขาย/.test(dept)) return '';
    return (CHI_isBBManager_(pos) || CHI_isBBStaff_(pos)) ? 'Technician' : '';
  }
  if (['BK','PK','SM'].indexOf(branch)<0) return '';
  if (!/ขาย|ค้าส่ง/.test(dept)) return '';
  // ตรวจตำแหน่งค้าส่งก่อน เพื่อไม่ให้ถูกจัดเข้า Sale Support ปกติ
  if (CHI_isWholesaleCoordinator_(pos)) return 'Sale Support Dealer';
  if (/ประสานงาน\s*ขาย/.test(pos)) return 'Sale Support';
  if (/ขาย\s*ออนไลน์|sale\s*online/i.test(pos)) return 'Sale Online';
  if (CHI_isWholesaleSales_(pos) || /ขาย\s*(?:ห้าง|ส่ง|ดีลเลอร์)|dealer/i.test(pos)) return 'Sale Dealer';
  if (/ขาย\s*โชว์รูม|โชว์รูม|showroom/i.test(pos)) return 'Sale Showroom';
  // กลุ่ม Sale Knockdoor เดิม: ตำแหน่งเจ้าหน้าที่ขายทั่วไป/อาวุโส/หัวหน้าแผนกขาย
  if (/knock\s*door|เคาะประตู/i.test(pos) ||
      /^(?:เจ้าหน้าที่ขาย|เจ้าหน้าที่ขายอาวุโส|หัวหน้าแผนกขาย)\.?$/.test(pos))
    return 'Sale Knockdoor';
  return '';
}
/** A historical category is determined by the payout period, never by today's HR
 *  position when an explicitly documented period override exists. */
function CHI_effectiveGroup_(person,period) {
  if(!person)return '';
  if(CHI_isBBAdditionalStaff_(person,period))return 'Technician';
  const special=CHI.PERIOD_ROLE_OVERRIDES[person.code];
  if(!special && period>='2026-12' && person.branch==='BK' && person.group==='Sale Support' &&
     /ประสานงาน\s*ขาย\s*ค้าส่ง/.test(CHI_normalizePosition_(person.position)))return 'Sale Support Dealer';
  if(!special)return person.group||'';
  if(!/^\d{4}-\d{2}$/.test(String(period)))
    throw new Error('งวดคิดคอมไม่ถูกต้องสำหรับการจัดประเภท: '+period);
  if(period<special.before)return special.beforeType;
  if(special.supportFrom && period>=special.supportFrom)return special.supportType;
  return special.fromType;
}
function CHI_isPersonalSupport_(code,period) {
  return code===CHI.PERSONAL_SUPPORT.code && period>=CHI.PERIOD_ROLE_OVERRIDES[code].before;
}
/** Determine source pool attribution BEFORE employee ID alias remapping.
 *  An existing D-prefixed source account never becomes wholesale by remapping. */
function CHI_isWholesaleDealerSource_(rawCode,code,branch,period,person) {
  if(CHI.DEALER_SOURCE_EXCLUSIONS.indexOf(CHI_text_(rawCode))>=0)return false;
  if(!person || person.branch!==branch || !/ขาย|ค้าส่ง/.test(person.department))return false;
  const override=CHI.PERIOD_ROLE_OVERRIDES[code];
  if(override)return period<override.before;
  return CHI_isWholesaleSales_(person.position);
}

/** ตำแหน่งฝ่ายขายค้าส่งที่เป็นเจ้าของยอดขายต้นทางสำหรับ Sale Support Dealer */
function CHI_normalizePosition_(position) {
  return CHI_text_(position).replace(/\s+/g,' ').trim().replace(/[.\uFF0E]+\s*$/,'').trim();
}
function CHI_isWholesaleSales_(position) {
  const p=CHI_normalizePosition_(position);
  return /^(?:เจ้าหน้าที่|หัวหน้า|ผู้จัดการ|ผู้ช่วยผู้จัดการ)?\s*ขาย\s*ค้าส่ง(?:\.|\s.*)?$/.test(p) ||
    /^(?:เจ้าหน้าที่|หัวหน้า|ผู้จัดการ|ผู้ช่วยผู้จัดการ)\s*ขาย\s*ค้าส่ง(?:\.|\s.*)?$/.test(p);
}
/** แยกผู้ประสานงานขายค้าส่งจากผู้ประสานงานขายปกติ */
function CHI_isWholesaleCoordinator_(position) {
  const p=CHI_normalizePosition_(position);
  return /ประสานงาน\s*ขาย\s*แผนก\s*ค้าส่ง/.test(p);
}
function CHI_bbHasOneYearByMonth_(person,commissionMonth) {
  if(!person || !person.start || !commissionMonth)return false;
  const start=person.start;
  const anniversaryMonth=String(start.getFullYear()+1)+'-'+String(start.getMonth()+1).padStart(2,'0');
  return commissionMonth>=anniversaryMonth;
}
function CHI_isBBAdditionalStaff_(person,period) {
  return person.branch==='BB' && CHI.BB_ADDITIONAL_STAFF_CODES.includes(person.code) &&
    period>=CHI.BB_TECHNICIAN_RULE_MONTH;
}
function CHI_isBBManager_(position) {
  const p=CHI_normalizePosition_(position);
  return CHI.BB_MANAGERS.indexOf(p)>=0;
}
function CHI_isBBStaff_(position) {
  const p=CHI_normalizePosition_(position);
  return CHI.BB_STAFF.indexOf(p)>=0 ||
    (/^เจ้าหน้าท[ีี่]ธุรการช่าง/.test(p) && /เบิก/.test(p) && /คืนอะไหล่/.test(p));
}
function CHI_isBkSharedPayee_(code) {
  return CHI.BK_PAYEES.some(([payeeCode])=>payeeCode===code);
}
function CHI_componentMap_(table,periodCol,amountCol,keepSharedNtsPrecision=false) {
  const m=new Map();table.rows.forEach(r=>{
    const p=CHI_period_(r[periodCol]),code=CHI_code_(r['รหัสพนักงาน']);
    if(!p||!code)return;
    const key=p+'|'+code;
    const sum=(m.get(key)||0)+CHI_number_(r[amountCol]);
    m.set(key,keepSharedNtsPrecision && CHI_isBkSharedPayee_(code)?sum:CHI_round_(sum));
  });return m;
}
function CHI_leaveMap_(table) {
  const m=new Map();table.rows.forEach(r=>{
    if(CHI.LEAVE_TYPES.indexOf(CHI_text_(r.LeaveTypeName))<0)return;
    const code=CHI_code_(r.EmpCode),date=CHI_date_(r.LeaveDate);
    if(!code||!date)return;
    const y=date.getFullYear(),mo=date.getMonth(),day=date.getDate();
    const period=day>=16?CHI_ym_(new Date(y,mo+1,1)):CHI_ym_(new Date(y,mo,1));
    const k=code+'|'+period;m.set(k,(m.get(k)||0)+CHI_leaveHoursToMinutes_(r.HourLeave));
  });return m;
}
/** HourLeave is displayed as HH:mm in the HR leave sheet; 08:00 equals 480 minutes (1 day). */
function CHI_leaveHoursToMinutes_(value) {
  const text=CHI_text_(value);
  const match=text.match(/^(\d{1,3}):([0-5]\d)(?::([0-5]\d))?$/);
  if(match) return Math.round(Number(match[1])*60+Number(match[2])+Number(match[3]||0)/60);
  const number=CHI_number_(value);
  // A numeric Google Sheets time fraction represents a fraction of 24 hours.
  if(number>0&&number<1) return Math.round(number*24*60);
  return Math.round(number);
}
function CHI_leaveMinutes_(m,code,period) {return m.get(code+'|'+period)||0;}
function CHI_leaveText_(input) {
  const minutes=Math.round(CHI_number_(input));
  const d=Math.floor(minutes/480),h=Math.floor(minutes%480/60),m=minutes%60;
  return [d?d+' วัน':'',h?h+' ชั่วโมง':'',m?m+' นาที':''].filter(Boolean).join(' ')||'0 นาที';
}
/** The payout period 2026-11 uses 31 Oct 2026 as its eligibility cutoff.
 * A resignation in November does NOT disqualify October's commission.
 * Missing/invalid HR service dates are rejected rather than guessed. */
function CHI_employedAtPeriodCutoff_(person,period) {
  if (!person || !person.start) return false;
  if ((person.startValue && !person.start) ||
      (person.lastValue && !person.last) ||
      (person.terminatedValue && !person.terminated)) return false;
  const m=String(period).match(/^(\d{4})-(\d{2})$/);
  if (!m) return false;
  const cutoff=new Date(Number(m[1]),Number(m[2])-1,0);
  if (person.start>cutoff) return false;
  return [person.last,person.terminated].filter(Boolean).every(d=>d>=cutoff);
}

/** Convert a commission period to an unambiguous Thai payout-month label. */
function CHI_periodLabel_(period) {
  const m=String(period).match(/^(\d{4})-(\d{2})$/);
  if (!m || Number(m[2])<1 || Number(m[2])>12) return String(period);
  const months=['มกราคม','กุมภาพันธ์','มีนาคม','เมษายน','พฤษภาคม','มิถุนายน',
    'กรกฎาคม','สิงหาคม','กันยายน','ตุลาคม','พฤศจิกายน','ธันวาคม'];
  return months[Number(m[2])-1]+' '+(Number(m[1])+543);
}
function CHI_noCommissionRemark_(period) {
  return 'ไม่มียอดคอมมิชชันสำหรับงวด'+CHI_periodLabel_(period);
}
function CHI_shortDate_(date) {
  return date ? CHI_ddmmyyyy_(date) : '';
}
/** A departure is relevant only to the payout month being archived (not today's date).
 * Do not say resignation caused zero payout: that requires separate policy proof.
 * If HR last-work date is absent, use the HR termination date as a distinct fact. */
function CHI_periodDepartureRemark_(hr,period) {
  if (!hr) return '';
  const match=String(period).match(/^(\d{4})-(\d{2})$/);
  if(!match)return '';
  const monthEnd=new Date(Number(match[1]),Number(match[2]),0);
  if(hr.last && hr.last<=monthEnd) return 'วันทำงานวันสุดท้าย '+CHI_shortDate_(hr.last);
  if(!hr.last && hr.terminated && hr.terminated<=monthEnd)
    return 'วันที่พ้นสภาพ '+CHI_shortDate_(hr.terminated);
  return '';
}
/** Rebuild remarks for each row's period. Never infer that zero = resignation. */
function CHI_periodRemark_(remark,period,hr,total) {
  let value=CHI_text_(remark).replace(/ไม่มียอดคอมมิชชันสำหรับงวดนี้/g,CHI_noCommissionRemark_(period));
  const departure=CHI_periodDepartureRemark_(hr,period);
  if(departure && value.indexOf(departure)<0) value=value ? value+' / '+departure : departure;
  // Leave an existing remark intact if no HR departure date was recorded.
  return value;
}

/** Eligibility for the actual payable amount, distinct from gross commission.
 * A documented final work/termination date within or before the payout month
 * disqualifies that payout; preserve the original computed gross in column Q.
 * Leave/group eligibility remarks also disqualify; a no-sales remark alone does not.
 * No inferred resignation without a valid HR date.
 */
function CHI_payableInfo_(total,period,hr,remark,alreadyRounded=false) {
  const gross=alreadyRounded?total:CHI_round_(total);
  const match=CHI_text_(period).match(/^(\d{4})-(\d{2})$/);
  if(!match)throw new Error('งวดจ่ายไม่ถูกต้อง: '+period);
  const payoutEnd=new Date(Number(match[1]),Number(match[2]),0);
  const endDates=hr?[hr.last,hr.terminated].filter(Boolean):[];
  const departure=endDates.some(d=>d<=payoutEnd);
  const leaveDenied=/ลาเกิน\s*2\s*วัน/.test(CHI_text_(remark));
  const employmentDenied=/ทำงานไม่ครบเดือนก่อนรอบจ่ายคอมมิชชัน/.test(CHI_text_(remark));
  let note=CHI_text_(remark);
  if(departure){
    const reason='ไม่มีสิทธิ์รับเงินงวด'+CHI_periodLabel_(period)+' (พ้นสภาพพนักงาน)';
    if(!note.includes(reason))note=note?note+' / '+reason:reason;
  }
  return {amount:(departure||leaveDenied||employmentDenied)?0:gross,remark:note,disqualified:departure||leaveDenied||employmentDenied};
}

function CHI_formatHistoryRemark_(remark,period) {
  const lines=CHI_text_(remark).split(/\s+\/\s+/).filter(Boolean);
  const departureReason='ไม่มีสิทธิ์รับเงินงวด'+CHI_periodLabel_(period)+' (พ้นสภาพพนักงาน)';
  const departureDate=/^(วันทำงานวันสุดท้าย|วันที่พ้นสภาพ) \d{2}\/\d{2}\/\d{4}$/;
  const dateIndex=lines.findIndex(line=>departureDate.test(line));
  const hasDepartureReason=lines.includes(departureReason);
  return lines.flatMap((line,index)=>{
    const leave=line.match(/^ลาเกิน\s*2\s*วัน\s*\(([^)]+)\)\s*ไม่มีสิทธิ์รับคอมมิชชัน$/);
    if(leave)return ['ลา '+leave[1]+' : ลาเกิน 2 วัน ไม่มีสิทธิ์รับคอมมิชชัน'];
    if(index===dateIndex && hasDepartureReason){
      const reason=line.startsWith('วันทำงานวันสุดท้าย')?'ลาออก':'พ้นสภาพพนักงาน';
      return [line+' : '+reason+' ไม่มีสิทธิ์รับคอมมิชชัน'];
    }
    if(line===departureReason){
      return dateIndex<0?['พ้นสภาพพนักงาน ไม่มีสิทธิ์รับคอมมิชชัน']:[];
    }
    return [line];
  }).join('\n');
}

function CHI_fullMonth_(hr,period) {
  if(!hr||!hr.start)return false;
  if((hr.lastValue&&!hr.last)||(hr.terminatedValue&&!hr.terminated))return false;
  const m=period.match(/^(\d{4})-(\d{2})$/);if(!m)return false;
  const y=Number(m[1]),mo=Number(m[2]);
  const start=new Date(y,mo-2,1),end=new Date(y,mo-1,0);
  if(hr.start>start)return false;
  const ends=[hr.last,hr.terminated].filter(Boolean);
  return !ends.length||ends.every(d=>d>=end);
}
/** Convert old History rows and fresh calculations to current 21-column A:U layout. */
function CHI_to21_(row,incPeriods,dataUpdateAt){
  const updated=dataUpdateAt||new Date();
  if(row.length===21)return row.slice();
  if(row.length===19){
    return row.slice(0,19).concat([updated,'']);
  }
  if(row.length===18){
    const old=row.slice();
    const period=CHI_period_(old[2]);
    const gross=CHI_number_(old[16]);
    const payable=CHI_payableInfo_(gross,period, null, old[17]);
    const current19=old.slice(0,17).concat([payable.amount,payable.remark]);
    return current19.concat([updated,'']);
  }
  if(row.length!==13 && row.length!==14)
    throw new Error('CHI_to21_ ต้องได้รับ 13, 14, 18, 19 หรือ 21 คอลัมน์');
  const period=CHI_period_(row[0]);
  const isBBTechnician=row[3]==='BB' && row[6]==='Technician' && period>=CHI.BB_TECHNICIAN_RULE_MONTH;
  const payroll=CHI_payrollInfo_(period,isBBTechnician);
  const incent=CHI_incentiveInfo_(incPeriods,period,row[1],row[10]);
  const gross=CHI_number_(row[11]);
  const payable=(row.length===14)
    ?{amount:row[12]===''?'':CHI_number_(row[12]),remark:row[13]}
    :CHI_payableInfo_(gross,period,null,row[12]);
  const current19=[period,payroll.payrollRange,period,payroll.comRange,
    incent.payout,incent.earningRanges,row[1],row[2],row[3],row[4],row[5],row[6],
    row[7],row[8],row[9],row[10],row[11],payable.amount,payable.remark];
  return current19.concat([updated,'']);
}
function CHI_payrollInfo_(p,useCurrentCommissionMonth=false){
  const period=CHI_period_(p);
  if(!period)return {payrollRange:'',comRange:''};
  const [y,m]=period.split('-').map(Number);
  const commissionMonthEnd=useCurrentCommissionMonth?m:m-1;
  const monthStart=new Date(y,commissionMonthEnd-1,1);
  const monthEnd=new Date(y,commissionMonthEnd,0);
  const payrollStart=new Date(y,m-2,16);
  const payrollEnd=new Date(y,m-1,15);
  return {payrollRange:CHI_compactDateRange_(payrollStart,payrollEnd),
    comRange:CHI_compactDateRange_(monthStart,monthEnd)};
}
function CHI_compactDateRange_(start,end){
  const months=['ม.ค.','ก.พ.','มี.ค.','เม.ย.','พ.ค.','มิ.ย.','ก.ค.','ส.ค.','ก.ย.','ต.ค.','พ.ย.','ธ.ค.'];
  const startDay=start.getDate(),endDay=end.getDate();
  const startMonth=months[start.getMonth()],endMonth=months[end.getMonth()];
  const startYear=start.getFullYear(),endYear=end.getFullYear();
  if(startYear===endYear&&start.getMonth()===end.getMonth())
    return startDay+'-'+endDay+' '+startMonth+' '+startYear;
  if(startYear===endYear)
    return startDay+' '+startMonth+' – '+endDay+' '+endMonth+' '+endYear;
  return startDay+' '+startMonth+' '+startYear+' – '+endDay+' '+endMonth+' '+endYear;
}
function CHI_ddmmyyyy_(d){return String(d.getDate()).padStart(2,'0')+'/'+
  String(d.getMonth()+1).padStart(2,'0')+'/'+d.getFullYear();}

/** Keep payout notes even when the source reports a zero incentive amount. */
function CHI_incentiveRemarks_(table,payoutColumn){
  const remarks=new Map();
  table.rows.forEach(row=>{
    const payout=CHI_period_(row[payoutColumn]);
    const code=CHI_code_(row['รหัสพนักงาน']);
    const note=CHI_text_(row.Remark);
    if(!payout||!code||!note)return;
    const key=payout+'|'+code;
    if(!remarks.has(key))remarks.set(key,new Set());
    remarks.get(key).add(note);
  });
  return remarks;
}

/** Paid records only; group by payout month and real earning month, de-duplicate lines. */
function CHI_incentivePeriods_(table,payoutColumn){
  const groups=new Map();
  table.rows.forEach(r=>{
    const payout=CHI_period_(r[payoutColumn]);
    const earning=CHI_period_(r['งวดยอดขาย']);
    const code=CHI_code_(r['รหัสพนักงาน']);
    const amt=CHI_number_(r.IncentAmntPaid);
    if(!payout||!earning||!code||amt<=0)return;
    const key=payout+'|'+code;
    if(!groups.has(key))groups.set(key,new Set());
    groups.get(key).add(earning);
  });
  return groups;
}
function CHI_incentiveInfo_(groups,period,code,amount){
  const payout=CHI_period_(period),id=CHI_code_(code);
  if(CHI_number_(amount)<=0)return {payout:'',earningRanges:''};
  const months=groups.get(payout+'|'+id);
  if(!months||!months.size)return {payout:'',earningRanges:''};
  const earningRanges=[...months].sort().reverse().map(p=>{
    const [y,m]=p.split('-').map(Number);
    const end=new Date(y,m,0);
    const start=new Date(y,m-1,1);
    return p+' ('+CHI_compactDateRange_(start,end)+')';
  }).join('\n');
  return {payout,earningRanges};
}
function CHI_period_(v){
  if(v instanceof Date)return CHI_ym_(v);
  const s=CHI_text_(v);let m=s.match(/^(\d{4})[-/](\d{1,2})$/);
  if(m)return CHI_year_(m[1])+'-'+String(Number(m[2])).padStart(2,'0');
  m=s.match(/^(\d{1,2})\/(\d{4})$/);
  if(m)return CHI_year_(m[2])+'-'+String(Number(m[1])).padStart(2,'0');
  return '';
}
function CHI_year_(y){let n=Number(y);return n>=2400?n-543:n;}
function CHI_ym_(d){return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0');}
function CHI_date_(v){
  if(v instanceof Date&&!isNaN(v.getTime()))return new Date(v.getFullYear(),v.getMonth(),v.getDate());
  const s=CHI_text_(v);if(!s)return null;
  let m=s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/),y,mo,d;
  if(m){y=CHI_year_(m[1]);mo=Number(m[2]);d=Number(m[3]);}
  else {m=s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);if(!m)return null;d=Number(m[1]);mo=Number(m[2]);y=CHI_year_(m[3]);}
  const out=new Date(y,mo-1,d);
  return out.getFullYear()===y&&out.getMonth()===mo-1&&out.getDate()===d?out:null;
}
function CHI_text_(v){return String(v==null?'':v).trim();}
function CHI_number_(v){if(typeof v==='number')return Number.isFinite(v)?v:0;return Number(CHI_text_(v).replace(/,/g,''))||0;}
// ปัดยอด COM สุดท้ายแบบ ROUND ในชีต รวมถึงบิลคืนเงิน
function CHI_roundCom_(value){
  const amount=CHI_number_(value);
  const cents=Math.abs(amount)*100;
  return Math.sign(amount)*Math.round(cents+cents*Number.EPSILON)/100;
}
function CHI_round_(v){return Math.round((CHI_number_(v)+Number.EPSILON)*100)/100;}
function CHI_factor_(v){const s=CHI_text_(v);if(!s)return 0;return s.indexOf('%')>=0?CHI_number_(s.replace('%',''))/100:CHI_number_(s);}
/** Normalize employee identity for history and employee-level NTS/Incentive totals. */
function CHI_sourceCode_(v){
  const code=CHI_text_(v);
  return /^\d{6}$/.test(code) ? code.padStart(7,'0') : code;
}
function CHI_code_(v){
  const raw=CHI_text_(v);
  return CHI.EMPLOYEE_ALIASES[raw] || raw;
}
/** Rate records can carry the source ID, D-prefixed ID, or the HR employee ID.
 * Source ID takes priority so legacy rate settings retain their original meaning. */
function CHI_findSourceRate_(rates,rawCode,hrCode){
  const original=CHI_text_(rawCode);
  const candidates=[original];
  if(original==='D1120002') candidates.push('1120002');
  if(original==='1120002') candidates.push('D1120002');
  candidates.push(hrCode);
  for (const c of candidates) if(rates.has(c)) return rates.get(c);
  return null;
}
function CHI_branch_(v){const s=CHI_text_(v).toUpperCase();return {'BANGKOK':'BK','กรุงเทพ':'BK','กรุงเทพฯ':'BK','PHUKET':'PK','ภูเก็ต':'PK','SAMUI':'SM','สมุย':'SM'}[s]||s;}
function CHI_docKey_(doc,branch){
  const keyPart=value=>CHI_text_(value).replace(/\s+/g,'').toUpperCase();
  return keyPart(doc)+'|'+keyPart(branch);
}
function CHI_excluded_(r,overdue,approved){
  const docKey=CHI_docKey_(r.DocuNo,r['สาขา']);
  const status=CHI_text_(approved.get(docKey)).toLowerCase();
  return status==='not approve' ||
    (overdue.has(docKey) && !['approved','approve'].includes(status)) ||
    CHI_creditNoteOfRejectedBill_(r,approved);
}
function CHI_creditNoteOfRejectedBill_(row,approved){
  if (!CHI_text_(row.DocuNo).toUpperCase().startsWith('CN')) return false;
  return [row.RefDocuNo,row.lastinvno].some(ref=>CHI_text_(ref) &&
    CHI_text_(approved.get(CHI_docKey_(ref,row['สาขา']))).toLowerCase()==='not approve');
}
function CHI_commissionAmount_(value){
  const cleaned=CHI_text_(value).replace(/^\((.+)\)$/,'-$1');
  if (/^#(?:REF!|VALUE!|N\/A|NUM!|DIV\/0!|NAME\?|NULL!|SPILL!|CALC!)$/i.test(cleaned))
    throw new Error('พบข้อผิดพลาดในค่าที่บันทึกไว้ในไฟล์ Excel ต้นทาง ('+cleaned+')');
  return CHI_number_(cleaned);
}
function CHI_sameName_(a,b){return CHI_text_(a).replace(/\s+/g,' ')===CHI_text_(b).replace(/\s+/g,' ');}
function CHI_mergeHistoryRows_(archived,calculated,keyOf) {
  const periods=new Set(Array.from(calculated.values(), r=>CHI_period_(r[2])));
  if(!periods.size || periods.has('')) throw new Error('ไม่พบงวดที่คำนวณได้ครบถ้วน');
  let updated=0,removed=0,preservedWithoutNewResult=0;
  const kept=[];
  for(const old of archived){
    const key=keyOf(old);
    const fresh=calculated.get(key);
    if(old[C.lock]!=='' && old[C.lock]!=null){
      kept.push(old.slice());
      calculated.delete(key);
      continue;
    }
    if(fresh){
      const ledger=CHI_ledger_(old);
      fresh[C.deduct]=ledger.amount;
      fresh[C.log]=old[C.log]||'';
      fresh[C.net]=CHI_net_(fresh[C.net],ledger.amount);
      fresh[C.remark]=CHI_deductionRemark_(fresh[C.remark],ledger.items.values());
      if(JSON.stringify(old)!==JSON.stringify(fresh)) updated++;
      kept.push(fresh);
      calculated.delete(key);
    }else if(periods.has(CHI_period_(old[2]))){
      if(old[C.deduct] || old[C.log]) throw new Error('ไม่พบผู้มีประวัติหักคอมในผลใหม่ '+key);
      removed++;
    }else{
      kept.push(old.slice());
      preservedWithoutNewResult++;
    }
  }
  return {kept,updated,removed,preservedWithoutNewResult};
}

/** S holds the applied total. X is the append-only revision log, excluded from browser snapshots. */
function CHI_ledger_(row) {
  const events=JSON.parse(row[C.log] || '[]');
  const items=new Map();
  for(const e of events) {
    if(e.deleted) items.delete(e.id);
    else items.set(e.id,e);
  }
  const amount=CHI_roundCom_([...items.values()].reduce((sum,e)=>sum+e.amount,0));
  if(amount!==Number(row[C.deduct]||0)) throw new Error('ยอดหักไม่ตรงกับประวัติ กรุณาตรวจสอบ '+row[6]);
  return {amount,events,items};
}

function CHI_net_(before,amount) {
  if(!amount) return before;
  if(!Number.isFinite(before) || amount>before) throw new Error('ยอดหักเกินยอดที่ต้องได้ก่อนหัก');
  return CHI_roundCom_(before-amount);
}

const CHI_money_=v=>Number(v).toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2});
/** Rebuild the deduction lines at the end of Remark; other remark lines stay as calculated. */
function CHI_deductionRemark_(remark,items) {
  const lines=CHI_text_(remark).replace(/^'/,'').split('\n').filter(l=>l && !l.startsWith(CHI.DEDUCT_PREFIX));
  for(const e of items) lines.push(CHI.DEDUCT_PREFIX+CHI_money_(e.amount)+' บาท · '+
    [e.customerCode,e.customer].filter(Boolean).join(' ')+
    (e.alloc?' · หักยอดขาย '+CHI_money_(e.cut)+' บาท ('+e.percent+'% ของ '+CHI_money_(e.sales)+') · บิล '+
      e.alloc.map(a=>a.bill+' '+CHI_money_(a.before)+' → '+CHI_money_(CHI_roundCom_(a.before-a.cut))).join(', ')
    :(e.bills?.length?' · บิล '+e.bills.map(b=>b.bill).join(', '):e.bill?' · บิล '+e.bill:'')+
      (e.sales!=null && e.sales!==''?' · ยอดขาย '+CHI_money_(e.sales)+' บาท':''))+(e.note?' · '+e.note:''));
  return lines.join('\n');
}

/**
 * Cut the deducted sales from this employee's commission bills of the period, split
 * across the 0.5% and normal parts of each bill, and return the commission it removes.
 * Earlier deductions on the same bills stay applied, so each entry removes only its own share.
 */
function CHI_salesCut_(sources,period,code,branch,bills,cutCents,priorItems) {
  if(!sources?.sales?.rows) throw new Error('ไม่มีข้อมูลยอดขายสำหรับคำนวณยอดหัก');
  const ctx=CHI_context_(sources);
  const salesRows=CHI_receiverRows_(sources.sales.rows);
  const wanted=new Set(bills.map(b=>b.bill.toUpperCase()));
  const rowCode=r=>CHI_code_(CHI_sourceCode_(r['รหัสพนักงาน']||r.EmpId||r.empId));
  const rowBranch=r=>{const b=CHI_branch_(r['สาขา']);return rowCode(r)==='0208008' && b==='SM' ? 'PK' : b;};
  const billOf=r=>CHI_text_(r.DocuNo).toUpperCase();
  const own=r=>CHI_period_(r['งวดคิดคอม'])===period && rowCode(r)===code && rowBranch(r)===branch;
  const amountOf=r=>CHI_commissionAmount_(r['คิดค่าคอม0.5'])+CHI_commissionAmount_(r['คิดค่าคอมปกติ']);
  // Bill totals in satang, from this employee's bills that count for commission.
  const totals=new Map();
  for(const r of salesRows){
    if(!own(r) || CHI_excluded_(r,ctx.overdueKeys,ctx.approved)) continue;
    const bill=billOf(r);
    totals.set(bill,(totals.get(bill)||0)+Math.round(amountOf(r)*100));
  }
  const priorCut=new Map();
  for(const item of priorItems) for(const a of item.alloc||[])
    priorCut.set(a.bill.toUpperCase(),(priorCut.get(a.bill.toUpperCase())||0)+Math.round(a.cut*100));
  const matched=[...totals].filter(([bill,c])=>wanted.has(bill) && c>0).map(([bill,c])=>({bill,total:c,left:c-(priorCut.get(bill)||0)}));
  if(!matched.length) throw new Error('ไม่พบบิลที่ระบุในยอดคิดคอมของพนักงานนี้ในงวด '+period);
  const room=matched.reduce((s,b)=>s+Math.max(0,b.left),0);
  if(cutCents>room) throw new Error('ยอดขายที่หัก '+CHI_money_(cutCents/100)+' เกินยอดขายที่เหลือของบิลที่คิดคอม '+CHI_money_(room/100));
  // Split the cut by each bill's remaining sales; the last bill takes the rounding.
  let given=0;
  const alloc=matched.map((b,i)=>{
    const cut=i===matched.length-1?cutCents-given:Math.round(cutCents*Math.max(0,b.left)/room);
    given+=cut;
    return {bill:b.bill,before:(b.left)/100,cut:cut/100,total:b.total,prior:b.total-b.left};
  });
  const scaled=extra=>salesRows.map(r=>{
    if(!own(r)) return r;
    const a=alloc.find(x=>x.bill===billOf(r));
    if(!a) return r;
    const keep=1-(a.prior+(extra?Math.round(a.cut*100):0))/a.total;
    return {...r,'คิดค่าคอม0.5':CHI_commissionAmount_(r['คิดค่าคอม0.5'])*keep,'คิดค่าคอมปกติ':CHI_commissionAmount_(r['คิดค่าคอมปกติ'])*keep};
  });
  const com=rows=>{
    const out=CHI_calculatePeriod_(period,rows,ctx.overdueKeys,ctx.approved,ctx.rateMap,ctx.ntsMap,ctx.incMap,ctx.meta,ctx.leaveMap).rows;
    const found=out.find(r=>CHI_code_(r[1])===code && CHI_branch_(r[3])===branch);
    return found?CHI_number_(found[7]):0;
  };
  const amount=CHI_roundCom_(com(scaled(false))-com(scaled(true)));
  if(!(amount>0)) throw new Error('บิลที่หักไม่มีคอมรายคนของพนักงานนี้ จึงไม่มียอดคอมให้หัก');
  return {amount,alloc:alloc.map(({bill,before,cut})=>({bill,before,cut}))};
}

function CHI_change_(row,cmd,actor,now,sources) {
  if(!Number.isFinite(row[C.net]) || row[C.lock] || row[C.net]==='' || row[6]===row[11]) throw new Error('รายการนี้ถูกล็อกหรือไม่ใช่ยอดรายคน');
  const {amount,events,items}=CHI_ledger_(row);
  if(cmd.version!==events.length) throw new Error('ข้อมูลเปลี่ยนแล้ว กรุณาโหลดใหม่');
  if(cmd.op==='purge'){
    // Remove history lines only. The latest line of each active entry holds its values, so it stays.
    const current=new Set([...items.values()].map(e=>events.lastIndexOf(e)));
    let keep;
    if(cmd.all===true) keep=events.filter((e,i)=>current.has(i));
    else {
      if(!Number.isInteger(cmd.index) || cmd.index<0 || cmd.index>=events.length) throw new Error('ไม่พบประวัติที่จะลบ');
      if(current.has(cmd.index)) throw new Error('ประวัตินี้เป็นข้อมูลปัจจุบันของรายการหัก ลบรายการหักก่อนจึงลบประวัติได้');
      keep=events.filter((e,i)=>i!==cmd.index);
    }
    if(keep.length===events.length) throw new Error('ไม่มีประวัติเก่าให้ลบ');
    const result=row.slice();
    result[C.log]=keep.length?JSON.stringify(keep):'';
    result[C.updated]=now;
    if(CHI_ledger_(result).amount!==amount) throw new Error('ลบประวัติแล้วยอดหักไม่ตรง กรุณาตรวจสอบ');
    return result;
  }
  const prior=items.get(cmd.id);
  if(cmd.id && !prior) throw new Error('ไม่พบรายการหัก');
  let entry;
  if(cmd.op==='delete'){
    if(!prior) throw new Error('ไม่พบรายการหัก');
    entry={...prior,deleted:true};
  } else {
    const customerCode=CHI_text_(cmd.customerCode), customer=CHI_text_(cmd.customer), note=CHI_text_(cmd.note);
    if(!customerCode || !customer || customerCode.length>40 || customer.length>150 || note.length>300)
      throw new Error('กรุณาตรวจสอบรหัสลูกค้าและชื่อลูกค้า');
    if(!Array.isArray(cmd.bills) || !cmd.bills.length || cmd.bills.length>CHI.DEDUCT_MAX_BILLS)
      throw new Error('ใส่เลขที่บิลและยอดขายอย่างน้อย 1 บิล (ไม่เกิน '+CHI.DEDUCT_MAX_BILLS+' บิล)');
    const bills=cmd.bills.map(b=>({bill:CHI_text_(b?.bill),sales:CHI_text_(b?.sales)}));
    if(bills.some(b=>!b.bill || b.bill.length>40 || !/^\d{1,10}(\.\d{1,2})?$/.test(b.sales) || !(Number(b.sales)>0)))
      throw new Error('กรุณาตรวจสอบเลขที่บิลและยอดขายรายบิล');
    if(new Set(bills.map(b=>b.bill.toUpperCase())).size!==bills.length) throw new Error('เลขที่บิลซ้ำกัน');
    const percentText=CHI_text_(cmd.percent);
    if(!/^\d{1,3}(\.\d{1,2})?$/.test(percentText) || !(Number(percentText)>0) || Number(percentText)>100)
      throw new Error('กรุณาตรวจสอบ % ที่หัก (มากกว่า 0 และไม่เกิน 100)');
    // Whole satang, so the browser and the server get the same sales cut.
    const cents=bills.reduce((sum,b)=>sum+Math.round(Number(b.sales)*100),0);
    const cutCents=Math.round(cents*Math.round(Number(percentText)*100)/10000);
    if(!(cutCents>0)) throw new Error('ยอดขายที่หักต้องมากกว่า 0');
    const others=[...items.values()].filter(e=>e.id!==prior?.id);
    const {amount:deduction,alloc}=CHI_salesCut_(sources,CHI_period_(row[2]),CHI_code_(row[6]),CHI_branch_(row[8]),bills,cutCents,others);
    // History lines can be removed, so a new id follows the largest id ever kept.
    entry={id:prior?prior.id:String(Math.max(0,...events.map(e=>Number(e.id)||0))+1),customerCode,customer,
      bills:bills.map(b=>({bill:b.bill,sales:Number(b.sales)})),sales:cents/100,percent:Number(percentText),
      cut:cutCents/100,alloc,note,amount:deduction};
  }
  const next=CHI_roundCom_(amount-(prior?prior.amount:0)+(entry.deleted?0:entry.amount));
  const net=CHI_net_(CHI_roundCom_(row[C.net]+amount),next);
  const log=JSON.stringify(events.concat({...entry,actor,at:now.toISOString()}));
  if(log.length>49000) throw new Error('ประวัติเต็ม กรุณาติดต่อผู้ดูแล');
  const result=row.slice();
  result[C.net]=net;
  result[C.updated]=now;
  result[C.deduct]=next;
  result[C.log]=log;
  result[C.remark]=CHI_deductionRemark_(row[C.remark],CHI_ledger_(result).items.values());
  return result;
}

// Never accept rows, employee permissions or a write range from the browser.
export async function processHistory(command,actor,exchange,scheduled=false) {
  const {op,period}=command;
  if(!scheduled && !/^\d{4}-(0[1-9]|1[0-2])$/.test(period))throw Error('เลือกงวดคิดคอม');
  if(!['list','preview','run','save','delete','purge'].includes(op)||!actor)throw Error('คำสั่งไม่ถูกต้อง');
  // A save cuts sales from the employee's bills, so it needs the sources too.
  let read=await exchange({action:'historyRead',sources:op==='run'||op==='preview'||op==='save',preview:op==='preview'||op==='save'});
  if(!Array.isArray(read.rows)||!read.revision)throw Error('ข้อมูล History ไม่ครบ');
  if(read.layout && read.layout!==C.layout && op!=='run' && op!=='preview'){
    // One-time move to A:X before any edit; a full run converts while it writes.
    const old=read.sources?read:await exchange({action:'historyRead',sources:true,preview:true});
    const smallMap=CHI_smallwareMap_(old.sources?.inc);
    const migrated=old.rows.map(r=>CHI_to24_(r,smallMap,old.layout));
    await exchange({action:'historyWrite',revision:old.revision,rows:migrated,precision:historyPrecision(migrated)});
    read={...await exchange({action:'historyRead'}),sources:old.sources};
  }
  const {revision,sources}=read;
  // Run and preview convert an old layout in memory; run then writes the full table in A:X.
  const rows=read.layout && read.layout!==C.layout
    ?read.rows.map(r=>CHI_to24_(r,CHI_smallwareMap_(sources?.inc),read.layout)):read.rows;
  if(op!=='run' && rows.some(r=>r.length!==C.width))throw Error('ตรวจสอบคอลัมน์ Commission_History');
  if(op==='run'||op==='preview'){
    if(!sources?.hr?.rows?.length||!sources?.rates?.rows?.length)throw Error('ไม่มีข้อมูล HR หรือ EmpRate');
    const {kept,precision,...summary}=calculateHistory(sources,rows,scheduled?[]:[period]);
    if(op==='preview'){
      const key=row=>JSON.stringify([row[2],String(row[6]),row[8]]);
      const prior=new Map(rows.filter(r=>r[2]===period).map(row=>[key(row),row]));
      const changes=[];
      for(const row of kept.filter(r=>r[2]===period)){
        const old=prior.get(key(row));
        prior.delete(key(row));
        if(!old||old[C.gross]!==row[C.gross]||old[C.net]!==row[C.net])
          changes.push({code:row[6],name:row[7],branch:row[8],before:old?.[C.net]??null,after:row[C.net]});
      }
      for(const row of prior.values())changes.push({code:row[6],name:row[7],branch:row[8],before:row[C.net],after:null});
      return {success:true,changes,count:summary.periods[0].rows};
    }
    await exchange({action:'historyWrite',revision,rows:kept,precision});
    return {success:true,...summary};
  }
  const records=[];
  let patch,updated;
  for(const [index,original] of rows.entries()){
    if(CHI_period_(original[2])!==period||!original[6]||original[6]===original[11]||original[C.net]==='')continue;
    const key=JSON.stringify([String(original[6]),String(original[8])]);
    let row=original;
    if(op!=='list'&&key===command.key){
      if(patch)throw Error('พบพนักงานซ้ำในงวดและสาขาเดียวกัน');
      row=CHI_change_(original,command,actor,new Date(),sources);
      patch={index,key,period,cells:row.slice(C.deduct,C.width)};
      // The browser patches its loaded copy of the sheet, so Summary shows the change at once.
      updated={period,code:String(row[6]),branch:String(row[8]),deduct:row[C.deduct],net:row[C.net],remark:row[C.remark]};
    }
    const ledger=CHI_ledger_(row);
    records.push({key,code:String(row[6]),name:row[7],branch:row[8],gross:row[C.gross],net:row[C.net],
      locked:Boolean(row[C.lock]),amount:ledger.amount,events:ledger.events,items:[...ledger.items.values()]});
  }
  if(op!=='list'){
    if(!patch)throw Error('ไม่พบพนักงานในงวดนี้');
    await exchange({action:'historyWrite',revision,patch});
  }
  return {success:true,ready:true,records,...(updated?{updated}:{})};
}

/** Ask Apps Script to upload a fresh snapshot, so every signed-in browser gets the change. */
export async function pushSnapshot(env) {
  if(!env.APPS_SCRIPT_URL||!env.SYNC_SECRET)return;
  const response=await fetch(env.APPS_SCRIPT_URL,{method:'POST',headers:{'Content-Type':'application/json'},
    body:JSON.stringify({action:'pushSnapshot',secret:env.SYNC_SECRET})});
  const result=await response.json().catch(()=>null);
  if(!result?.success)console.error('pushSnapshot',result?.message||response.status);
}

export async function runHistory(env,command,actor,scheduled=false) {
  if(!env.APPS_SCRIPT_URL||!env.SYNC_SECRET)throw Error('ยังไม่ได้เชื่อม Apps Script');
  const exchange=async payload=>{
    const response=await fetch(env.APPS_SCRIPT_URL,{
      method:'POST',headers:{'Content-Type':'application/json'},
      body:JSON.stringify({...payload,secret:env.SYNC_SECRET})
    });
    const result=await response.json().catch(()=>null);
    if(!response.ok||result?.protocol!==4)throw Error('ตรวจสอบเวอร์ชัน Apps Script แล้วโหลดข้อมูลใหม่');
    if(!result.success)throw Error(result.message||'รับส่งข้อมูล History ไม่สำเร็จ');
    return result;
  };
  return processHistory(command,actor,exchange,scheduled);
}

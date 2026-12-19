/**
 * Sevenfive - Independent Commission History
 * Add this file as Commission_History.gs to the EXISTING Apps Script project.
 * Does not read Commission Report or Summary_*; does not call any old functions.
 * Input: Report Commission, Overdue, ApproveStatus, EmpRate, Commission-NTS,
 *        Incentive, employee (HR), ลา.
 * HR-only employee roster and role mapping; never reads Employee_Commission.
 * Alias 1120002 / D1120002 -> 0620009 for employee history only;
 * D1120002 must not enter Sale Support Dealer pooling.
 * Eligibility: HR position AND relevant department; employee must still be employed
 * at the end of the preceding month of the commission payout period.
 * A person who resigned this payout month remains visible but is excluded from
 * the Sale Support / Sale Support Dealer divisor if not entitled to this payout.
 * 2026-12 onward: 0126049 receives own 0.1% plus Dealer Support through 2027-01, then BK Sale Support.
 * 0126052 earns 0.3% on own bills only.
 * Output: Commission_History only (23 columns). Data Update and Date Lock follow Remark; employee code column G is Plain text (@).
 */
const CHI = Object.freeze({
  SOURCE_ID: '1YHYf6zfw7URz8JNOdcjOwmiZQlJ1P_z_Hw0qeirNO1A',
  SOURCE_EXCEL_ID: '1Jw8p6vna7U7kb9iXkCS39-VQ5U71Pos4',
  TARGET_ID: '1COSus7hgujnwO9ygS0JsCpActFHIbWFbkwFiCEmtUeg',
  NTS_ID: '119866IqCIBpEyWwH2XbSh6_Sptugsl9M',
  NTS_SHEET: 'Commission NTS',
  INC_ID: '138Qp3LplJ1zz2ZiJvBqy7_qJ-dVo3VWE',
  HR_ID: '18Yg6R-T5PktbTfMJLYcXVpVZI4lKPJXYe6bk_PEIr7k',
  LEAVE_ID: '18Yg6R-T5PktbTfMJLYcXVpVZI4lKPJXYe6bk_PEIr7k',
  DEST: 'Commission_History',
  TZ: 'Asia/Bangkok',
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
    'ยอดคอม My Account', 'Incentive', 'ยอดคอมสรุป', 'ยอดที่ต้องได้', 'Remark',
    'Data Update', 'Date Lock', 'หักคอมลูกค้า', 'ประวัติหักคอมลูกค้า']
});

/** Manual run. Calculate directly from RAW files, archive every available period.
 * Uses the shared project lock only for the final write, so the 5-minute
 * CommissionReport sync and other project jobs do not block source reading.
 * Errors include the exact phase to make Apps Script execution logs actionable.
 */
function CHI_runHistory(forcePeriods) {
  let stage = 'ตรวจสอบการตั้งค่า';
  let writeLock = null;
  try {
    if ([CHI.SOURCE_ID,CHI.SOURCE_EXCEL_ID,CHI.NTS_ID,CHI.INC_ID,CHI.HR_ID,CHI.LEAVE_ID].indexOf(CHI.TARGET_ID) >= 0)
      throw new Error('SAFETY STOP: เป้าหมายตรงกับไฟล์ต้นทาง');

    stage = 'อ่านชีต Report Commission';
    const workbook = CHI_commissionExcelWorkbook_();
    const sales = CHI_readCommissionExcel_(workbook, 'Report Commission', ['DocuNo','งวดคิดคอม','รหัสพนักงาน','ชื่อพนักงาน','สาขา','คิดค่าคอม0.5','คิดค่าคอมปกติ','RefDocuNo','lastinvno']);
    stage = 'อ่านชีต Overdue';
    const overdue = CHI_readCommissionExcel_(workbook, 'Overdue', ['DocuNo','สาขา']);
    stage = 'อ่านชีต ApproveStatus';
    const approvals = CHI_read_(CHI.SOURCE_ID, 'ApproveStatus', ['DocuNo','สาขา','Approved']);
    stage = 'อ่านชีต EmpRate';
    const rates = CHI_read_(CHI.SOURCE_ID, 'EmpRate', ['รหัสพนักงาน','สาขา','com %','com % SALE SUPPORT','com % OR','สถานะ']);
    stage = 'อ่าน Commission-NTS.xlsx / ' + CHI.NTS_SHEET;
    const nts = CHI_readNtsExcel_();
    const ntsAmountCol = CHI_findNtsAmountColumn_(nts.header);
    stage = 'อ่านชีต Incentive และ Incentive Smallware';
    const inc = CHI_readCombinedIncentives_();
    const incPeriodCol = 'งวดจ่ายจริง';
    stage = 'อ่านชีต employee (HR)';
    const hr = CHI_read_(CHI.HR_ID, 'employee', ['empcode','name','surname','orgcode','department','position','วันที่เริ่มงาน','วันทำงานสุดท้าย','วันที่พ้นสภาพ']);
    stage = 'อ่านชีต ลา';
    const leaves = CHI_read_(CHI.LEAVE_ID, 'ลา', ['EmpCode','LeaveTypeName','LeaveDate','HourLeave']);

    stage = 'เตรียมข้อมูลพนักงานและอัตราคอม';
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
    const periods = [...new Set(sales.rows.map(r=>CHI_period_(r['งวดคิดคอม'])).filter(Boolean))].sort();
    if (!periods.length) throw new Error('Report Commission ไม่มีงวดคิดคอมที่อ่านได้');
    // Installable clock triggers pass an event object as the first argument.
    const requestedPeriods = forcePeriods?.triggerUid != null ? null : forcePeriods;
    const forcedPeriods = requestedPeriods == null ? [] : requestedPeriods.map(value => {
      const period = CHI_period_(value);
      if (!period) throw new Error('รูปแบบงวดที่สั่งคำนวณย้อนหลังไม่ถูกต้อง: ' + value);
      return period;
    }).filter((period,index,list)=>list.indexOf(period)===index);
    const missingForcedPeriods = forcedPeriods.filter(period=>!periods.includes(period));
    if (missingForcedPeriods.length)
      throw new Error('ไม่พบงวดใน Report Commission: ' + missingForcedPeriods.join(', '));

    stage = 'คำนวณยอดคอมตามงวด';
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

    stage = 'รอคิวเขียน Commission_History';
    writeLock = LockService.getScriptLock();
    if (!writeLock.tryLock(60000))
      throw new Error('มีงานอื่นในโครงการกำลังเขียนข้อมูลอยู่ รอครบ 60 วินาทีแล้วยังไม่ว่าง');
    stage = 'เขียนชีต Commission_History';
    const saved=CHI_upsert_(output,incPeriods,incRemarks);
    return {success:true,source:'RAW only',target:CHI.DEST,periods:details,
      ntsSource:CHI.NTS_SHEET,rerunPeriods:calculationPeriods,
      preservedWithoutNewResult:saved.preservedWithoutNewResult,
      removed:saved.removed,inserted:saved.inserted,updated:saved.updated,totalRows:saved.total};
  } catch (error) {
    const message = error && error.message ? error.message : String(error);
    const wrapped = new Error('CHI_runHistory ล้มเหลวขั้นตอน [' + stage + ']: ' + message);
    if (error && error.stack) wrapped.stack += '\nCaused by: ' + error.stack;
    throw wrapped;
  } finally {
    if (writeLock && writeLock.hasLock()) writeLock.releaseLock();
  }
}
/** อัปเดตงวดเก่าและงวดใหม่ที่ยังมีใน Report Commission ระหว่างตรวจยอด */
function CHI_refreshHistoryForReview() {
  const result = CHI_runHistory();
  console.log(JSON.stringify(result));
  return result;
}

/** คำนวณเฉพาะงวด 2026-12 โดยไม่รีเฟรชงวดอื่นและไม่แก้ไข Trigger */
function CHI_rerunDecember2026() {
  const result=CHI_runHistory(['2026-12']);
  console.log(JSON.stringify(result));
  return result;
}

/**
 * Recalculate the two latest closed commission periods from the raw sources.
 * On 2026-11-18, the active period is 2026-12, so this recalculates 2026-10 and 2026-11.
 * Run manually only when those historical amounts are intended to be refreshed.
 */
function CHI_rerunPreviousTwoClosedPeriods() {
  const active = CHI_activePeriod_();
  const [year,month] = active.split('-').map(Number);
  const periods = [1,2]
    .map(offset=>CHI_ym_(new Date(year,month-1-offset,1)))
    .sort();
  return CHI_runHistory(periods);
}

/** Add only this project's own trigger; no modifications to existing triggers. */
function CHI_installHistoryTrigger() {
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='CHI_runHistory')
    .forEach(t=>ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('CHI_runHistory').timeBased().atHour(22).everyDays(1)
    .inTimezone(CHI.TZ).create();
  return {success:true,function:'CHI_runHistory',schedule:'daily ~22:00 Asia/Bangkok'};
}
function CHI_removeHistoryTrigger() {
  let removed=0;
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='CHI_runHistory')
    .forEach(t=>{ScriptApp.deleteTrigger(t);removed++;});
  return {success:true,removed};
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
    const docKey=CHI_docKey_(r.DocuNo,r['สาขา']);
    const status=CHI_text_(approved.get(docKey)).toLowerCase();
    const excluded=status==='not approve' ||
      (overdue.has(docKey) && !['approved','approve'].includes(status)) ||
      CHI_creditNoteOfRejectedBill_(r,approved);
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

// Read the same saved Excel values as Commission Dashboard, without converting the file.
function CHI_readCombinedIncentives_() {
  const file = DriveApp.getFileById(CHI.INC_ID);
  const book = file.getMimeType() === 'application/vnd.google-apps.spreadsheet'
    ? null : CHI_commissionExcelWorkbook_(file);
  const required = ['รหัสพนักงาน','งวดยอดขาย','IncentAmntPaid'];
  const rows = [];
  for (const name of ['Incentive','Incentive Smallware']) {
    const table = book ? CHI_readCommissionExcel_(book,name,required)
                       : CHI_read_(CHI.INC_ID,name,required);
    const col = ['งวดจ่ายจริง','งวดจ่าย'].find(c=>table.header.includes(c));
    if (!col) throw new Error(name+' ต้องมีคอลัมน์ งวดจ่ายจริง หรือ งวดจ่าย');
    for (const row of table.rows) {
      rows.push({...row, 'งวดจ่ายจริง':row[col]});
    }
  }
  return {rows, header:[...required,'งวดจ่ายจริง','Remark']};
}

function CHI_commissionExcelWorkbook_(sourceFile) {
  // Read the Excel bytes in memory. No Drive files are created or changed.
  const blob = (sourceFile || DriveApp.getFileById(CHI.SOURCE_EXCEL_ID)).getBlob();
  const entries = new Map(Utilities.unzip(blob.setContentType('application/zip'))
    .map(entry => [entry.getName(), entry]));

  const readXml = path => {
    const entry = entries.get(path);
    if (!entry) throw new Error('ไฟล์ Excel ขาดส่วนประกอบ ' + path);
    return XmlService.parse(entry.getDataAsString('UTF-8')).getRootElement();
  };
  const packageRels = readXml('_rels/.rels');
  const office = packageRels.getChildren('Relationship', packageRels.getNamespace())
    .find(rel => CHI_xlsxAttribute_(rel, 'Type').endsWith('/officeDocument'));
  if (!office) throw new Error('ไม่พบสมุดงานในไฟล์ Excel');
  const workbookPath = CHI_xlsxPartPath_('', CHI_xlsxAttribute_(office, 'Target'));
  const directory = workbookPath.slice(0, workbookPath.lastIndexOf('/') + 1);
  const rels = readXml(directory + '_rels/' + workbookPath.slice(directory.length) + '.rels');
  const parts = new Map(rels.getChildren('Relationship', rels.getNamespace())
    .filter(rel => CHI_xlsxAttribute_(rel, 'TargetMode') !== 'External')
    .map(rel => [CHI_xlsxAttribute_(rel, 'Id'), {
      type: CHI_xlsxAttribute_(rel, 'Type').split('/').pop(),
      path: CHI_xlsxPartPath_(directory, CHI_xlsxAttribute_(rel, 'Target'))
    }]));
  const workbook = readXml(workbookPath);
  const ns = workbook.getNamespace();
  const sheets = new Map();
  workbook.getChild('sheets', ns).getChildren('sheet', ns).forEach(sheet => {
    const id = sheet.getAttributes().find(attribute => attribute.getName() === 'id');
    const part = parts.get(id?.getValue());
    if (part?.type === 'worksheet') sheets.set(CHI_xlsxAttribute_(sheet, 'name'), part.path);
  });

  const sharedStrings = [...parts.values()].find(part => part.type === 'sharedStrings');
  const strings = [];
  if (sharedStrings) {
    const xml = entries.get(sharedStrings.path).getDataAsString('UTF-8');
    for (const item of xml.matchAll(/<(?:[\w.-]+:)?si\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:[\w.-]+:)?si\s*>)/g)) {
      strings.push(CHI_xlsxRichText_(item[1] || ''));
    }
  }

  const styles = [...parts.values()].find(part => part.type === 'styles');
  const dateStyles = styles ? CHI_xlsxDateStyles_(readXml(styles.path)) : [];
  const date1904 = /^(1|true)$/i.test(CHI_xlsxAttribute_(workbook.getChild('workbookPr', ns), 'date1904'));
  return {entries, sheets, strings, dateStyles, date1904, dates: new Map()};
}

function CHI_xlsxAttribute_(element, name) {
  return element?.getAttribute(name)?.getValue() || '';
}

function CHI_xlsxPartPath_(directory, target) {
  const pieces = [];
  const path = target.startsWith('/') ? target.slice(1) : directory + target;
  path.split('/').forEach(piece => {
    if (piece === '..') pieces.pop();
    else if (piece && piece !== '.') pieces.push(piece);
  });
  return pieces.join('/');
}

function CHI_xlsxDateStyles_(styles) {
  const ns = styles.getNamespace();
  const formats = new Map((styles.getChild('numFmts', ns)?.getChildren('numFmt', ns) || [])
    .map(format => [Number(CHI_xlsxAttribute_(format, 'numFmtId')), CHI_xlsxAttribute_(format, 'formatCode')]));
  return (styles.getChild('cellXfs', ns)?.getChildren('xf', ns) || []).map(xf => {
    const id = Number(CHI_xlsxAttribute_(xf, 'numFmtId'));
    if ((id >= 14 && id <= 22) || (id >= 27 && id <= 36) ||
        id === 45 || id === 47 || (id >= 50 && id <= 58)) return true;
    const code = formats.get(id) || '';
    if (/\[[hms]+\]/i.test(code)) return false;
    const tokens = code.replace(/"[^"]*"|\\.|_.|\*.|\[[^\]]*\]/g, '');
    return /[ymdhs]/i.test(tokens);
  });
}

function CHI_xlsxDecodeText_(value) {
  const entities = {amp: '&', lt: '<', gt: '>', quot: '"', apos: "'"};
  return value.replace(/&(#x[\da-f]+|#\d+|amp|lt|gt|quot|apos);/gi, (entity, key) => {
    if (key.startsWith('#x') || key.startsWith('#X')) return String.fromCodePoint(parseInt(key.slice(2), 16));
    if (key.startsWith('#')) return String.fromCodePoint(Number(key.slice(1)));
    return entities[key] ?? entity;
  }).replace(/_x([\da-f]{4})_/gi, (_, hex) => String.fromCharCode(parseInt(hex, 16)));
}

function CHI_xlsxRichText_(xml) {
  // Rich text may have phonetic annotations, which are not part of the cell value.
  const shown = xml.replace(/<(?:[\w.-]+:)?rPh\b[^>]*>[\s\S]*?<\/(?:[\w.-]+:)?rPh\s*>/g, '');
  return Array.from(shown.matchAll(/<(?:[\w.-]+:)?t\b[^>]*>([\s\S]*?)<\/(?:[\w.-]+:)?t\s*>/g),
    part => CHI_xlsxDecodeText_(part[1])).join('');
}

function CHI_xlsxCellValue_(attributes, xml, workbook) {
  const type = attributes.match(/(?:^|\s)t\s*=\s*["']([^"']+)["']/)?.[1];
  if (type === 'inlineStr') return CHI_xlsxRichText_(xml);
  const raw = xml.match(/<(?:[\w.-]+:)?v\b[^>]*>([\s\S]*?)<\/(?:[\w.-]+:)?v\s*>/)?.[1];
  if (raw === undefined || raw === '') return '';
  if (type === 's') return workbook.strings[Number(raw)] ?? '';
  if (type === 'b') return raw === '1';
  if (type === 'd') return CHI_xlsxDecodeText_(raw);
  if (type === 'e' || type === 'str') return CHI_xlsxDecodeText_(raw);

  const number = Number(raw);
  if (!Number.isFinite(number)) return CHI_xlsxDecodeText_(raw);
  const style = Number(attributes.match(/(?:^|\s)s\s*=\s*["'](\d+)["']/)?.[1] || 0);
  if (!workbook.dateStyles[style]) return number;

  if (!workbook.dates.has(number)) {
    // Excel stores a wall-clock date as serial days. Use the script time zone
    // so the existing Commission date formatter preserves the day and time.
    const base = workbook.date1904 ? Date.UTC(1904, 0, 1)
      : Date.UTC(1899, 11, number < 60 ? 31 : 30);
    const iso = new Date(base + Math.round(number * 86400000)).toISOString();
    workbook.dates.set(number, Utilities.parseDate(iso.slice(0, 23).replace('T', ' '),
      CHI.TZ, 'yyyy-MM-dd HH:mm:ss.SSS'));
  }
  return workbook.dates.get(number);
}

function CHI_commissionExcelRows_(workbook, name) {
  const path = workbook.sheets.get(name);
  const entry = workbook.entries.get(path);
  if (!entry) throw new Error('ไม่พบชีต ' + name + ' ในไฟล์ Excel ต้นทาง');
  const xml = entry.getDataAsString('UTF-8');

  // Scan only row and cell records in sheetData, including sparse or blank cells.
  // Values come from the workbook's saved data, including cached formula results.
  const sheetData = xml.match(/<(?:[\w.-]+:)?sheetData\b[^>]*>([\s\S]*?)<\/(?:[\w.-]+:)?sheetData\s*>/)?.[1] || '';
  const rows = [];
  let rowNumber = 0;
  for (const record of sheetData.matchAll(/<(?:[\w.-]+:)?row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:[\w.-]+:)?row\s*>)/g)) {
    const ref = record[1].match(/(?:^|\s)r\s*=\s*["'](\d+)["']/);
    rowNumber = ref ? Number(ref[1]) : rowNumber + 1;

    const row = [];
    let column = 0;
    for (const cell of (record[2] || '').matchAll(/<(?:[\w.-]+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:[\w.-]+:)?c\s*>)/g)) {
      const cellRef = cell[1].match(/(?:^|\s)r\s*=\s*["']([A-Z]+)\d+["']/);
      if (cellRef) {
        column = 0;
        for (const letter of cellRef[1]) column = column * 26 + letter.charCodeAt(0) - 64;
      } else {
        column++;
      }
      const value = CHI_xlsxCellValue_(cell[1], cell[2] || '', workbook);
      if (value !== '') row[column - 1] = value;
    }
    if (row.length) rows[rowNumber - 1] = row;
  }
  if (rows.length && !rows[0]) throw new Error('ไม่พบหัวตารางในแถวแรกของชีต ' + name);
  return rows;
}

function CHI_readCommissionExcel_(workbook,name,required) {
  const data=CHI_commissionExcelRows_(workbook,name);
  const header=(data[0]||[]).map(CHI_text_);
  const missing=required.filter(column=>!header.includes(column));
  if(missing.length) throw new Error(name+' ไม่มีคอลัมน์ '+missing.join(', '));
  const rows=data.slice(1).filter(Boolean).map(cells=>{
    const record={};
    header.forEach((column,index)=>{if(column)record[column]=cells[index]??'';});
    return record;
  });
  return {rows,header};
}

function CHI_read_(id,name,required,rawNumericColumn) {
  let book,sheet;
  try {
    book=SpreadsheetApp.openById(id);
  } catch(error) {
    throw new Error('เปิดไฟล์ต้นทางไม่ได้ ('+name+', '+id+'): '+(error&&error.message?error.message:String(error)));
  }
  try {
    sheet=book.getSheetByName(name);
  } catch(error) {
    throw new Error('เข้าถึงชีต '+name+' ไม่ได้: '+(error&&error.message?error.message:String(error)));
  }
  if (!sheet) throw new Error('ไม่พบชีต '+name+' ที่ '+id);
  const lastRow=sheet.getLastRow(),lastCol=sheet.getLastColumn();
  if(!lastRow||!lastCol) throw new Error('ชีต '+name+' ไม่มีหัวตารางหรือข้อมูล');
  let data;
  try {
    data=sheet.getRange(1,1,lastRow,lastCol).getDisplayValues();
  } catch(error) {
    throw new Error('อ่านข้อมูลชีต '+name+' ไม่ได้ ('+lastRow+' แถว x '+lastCol+' คอลัมน์): '+
      (error&&error.message?error.message:String(error)));
  }
  const header=(data[0]||[]).map(CHI_text_);
  const missing=required.filter(h=>header.indexOf(h)<0);
  if(missing.length) throw new Error(name+' ไม่มีคอลัมน์ '+missing.join(', ')+' | หัวตารางที่พบ: '+header.filter(Boolean).join(' / '));
  // อ่านตัวเลขจากผลสูตรจริง เพื่อให้รูปแบบแสดงผลในชีตไม่ตัดทศนิยม
  const rawIndex=rawNumericColumn?header.indexOf(rawNumericColumn):-1;
  const rawValues=rawIndex>=0 && lastRow>1
    ? sheet.getRange(2,rawIndex+1,lastRow-1,1).getValues()
    : [];
  const rows=data.slice(1).map((cells,i)=>{
    const record={};
    header.forEach((name,j)=>{if(name)record[name]=cells[j];});
    const raw=rawValues[i]?.[0];
    if(typeof raw==='number' && Number.isFinite(raw)){
      record.commisAmntDisplay=cells[rawIndex];
      record[rawNumericColumn]=raw;
    }
    return record;
  });
  return {rows,header};
}
/** อ่านค่าที่บันทึกใน Excel โดยตรงจาก Drive ทุกครั้งที่รัน */
function CHI_readNtsExcel_() {
  const blob=DriveApp.getFileById(CHI.NTS_ID).getBlob();
  const entries=new Map(Utilities.unzip(blob.setContentType('application/zip'))
    .map(entry=>[entry.getName(),entry]));
  const xml=path=>{
    const entry=entries.get(path);
    if(!entry)throw new Error('ไม่พบส่วนข้อมูลในไฟล์ Excel: '+path);
    return XmlService.parse(entry.getDataAsString('UTF-8')).getRootElement();
  };
  const workbook=xml('xl/workbook.xml');
  const wbNs=workbook.getNamespace();
  const sheets=workbook.getChild('sheets',wbNs).getChildren('sheet',wbNs);
  const sheet=sheets.find(item=>item.getAttribute('name').getValue()===CHI.NTS_SHEET);
  if(!sheet)throw new Error('ไม่พบชีต '+CHI.NTS_SHEET+' ในไฟล์ Excel');
  const relId=sheet.getAttributes().find(attr=>attr.getName()==='id');
  if(!relId)throw new Error('ไม่พบรหัสอ้างอิงชีต '+CHI.NTS_SHEET);
  const rels=xml('xl/_rels/workbook.xml.rels');
  const rel=rels.getChildren('Relationship',rels.getNamespace())
    .find(item=>item.getAttribute('Id').getValue()===relId.getValue());
  if(!rel)throw new Error('ไม่พบที่เก็บข้อมูลของชีต '+CHI.NTS_SHEET);

  const target=rel.getAttribute('Target').getValue();
  const worksheet=xml(target.startsWith('/')?target.slice(1):'xl/'+target);
  const ns=worksheet.getNamespace();
  const sharedPath='xl/sharedStrings.xml';
  const stringRoot=entries.has(sharedPath)?xml(sharedPath):null;
  const strings=stringRoot?stringRoot.getChildren('si',stringRoot.getNamespace())
    .map(CHI_excelText_):[];
  const data=worksheet.getChild('sheetData',ns).getChildren('row',ns);
  if(!data.length)throw new Error('ชีต '+CHI.NTS_SHEET+' ไม่มีข้อมูล');

  function cells(row){
    const out=new Map();
    row.getChildren('c',ns).forEach(cell=>{
      const ref=cell.getAttribute('r').getValue().match(/^[A-Z]+/);
      if(!ref)return;
      const type=cell.getAttribute('t');
      const kind=type?type.getValue():'';
      const value=cell.getChildText('v',ns);
      if(kind==='e')return;
      if(kind==='inlineStr'){
        const inline=cell.getChild('is',ns);
        out.set(ref[0],inline?CHI_excelText_(inline):'');
      } else if(kind==='s'){
        if(value!=null)out.set(ref[0],strings[Number(value)]||'');
      } else if(value!=null){
        out.set(ref[0],value);
      }
    });
    return out;
  }

  const columns=[...cells(data[0])].map(([col,value])=>[col,CHI_text_(value)])
    .filter(([,name])=>name);
  const header=columns.map(([,name])=>name);
  const required=['งวดคิดคอม','รหัสพนักงาน'];
  const missing=required.filter(name=>!header.includes(name));
  if(missing.length)throw new Error('Commission NTS ไม่มีคอลัมน์ '+missing.join(', '));

  const rows=data.slice(1).map(row=>{
    const values=cells(row);
    const record={};
    columns.forEach(([col,name])=>{record[name]=values.get(col)||'';});
    // รหัสพนักงานใน Excel อาจเป็นตัวเลขที่ตัดศูนย์ด้านหน้า
    const code=CHI_text_(record['รหัสพนักงาน']);
    if(/^\d{1,7}$/.test(code))record['รหัสพนักงาน']=code.padStart(7,'0');
    return record;
  });
  return {rows,header};
}

function CHI_excelText_(element){
  const ns=element.getNamespace();
  return element.getChildren().map(child=>{
    if(child.getName()==='t')return child.getText();
    if(child.getName()==='r')return child.getChildText('t',ns)||'';
    return '';
  }).join('');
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
  return date ? Utilities.formatDate(date,CHI.TZ,'dd/MM/yyyy') : '';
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
/** Safe offline rule check; does not read or write Google Sheets. */
function CHI_testPeriodEligibility_() {
  const parse=s=>CHI_date_(s);
  const cases=[
    {name:'ออกเดือนจ่าย ยังได้งวดก่อน',p:'2026-11',start:'2025-01-01',end:'2026-11-02',want:true},
    {name:'ออกก่อนสิ้นเดือนฐาน ไม่แสดง',p:'2026-11',start:'2025-01-01',end:'2026-10-15',want:false},
    {name:'ปัจจุบันยังทำงาน',p:'2026-11',start:'2025-01-01',end:'',want:true},
    {name:'เริ่มงานหลังเดือนฐาน ไม่แสดง',p:'2026-11',start:'2026-11-01',end:'',want:false},
    {name:'ออกก่อนงวดเก่า แต่ดูย้อนหลัง',p:'2026-09',start:'2024-01-01',end:'2026-09-05',want:true}
  ];
  cases.forEach(c=>{
    const hr={start:parse(c.start),startValue:c.start,last:parse(c.end),
      lastValue:c.end,terminated:null,terminatedValue:''};
    const got=CHI_employedAtPeriodCutoff_(hr,c.p);
    if (got!==c.want) throw new Error(c.name+' expected '+c.want+' got '+got);
  });
  const group=CHI_classifyHR_('X','BK','แผนกบัญชี','เจ้าหน้าที่ขายออนไลน์');
  if(group)throw new Error('Unrelated department must not be included');
  return {passed:cases.length+1};
}

/** A:U, with payroll period, payable amount, audit update timestamp, and lock date. */
function CHI_upsert_(newRows,incPeriods,incRemarks=new Map()) {
  const book=SpreadsheetApp.openById(CHI.TARGET_ID);
  if(book.getId()!==CHI.TARGET_ID) throw new Error('Target ID ไม่ตรง');
  let sh=book.getSheetByName(CHI.DEST);
  if(!sh) sh=book.insertSheet(CHI.DEST);
  const WIDTH=CHI.HEADER.length;
  if(sh.getMaxColumns()<WIDTH)sh.insertColumnsAfter(sh.getMaxColumns(),WIDTH-sh.getMaxColumns());
  const last=sh.getLastRow();
  let archived=[],migration='none';
  if(last>0){
    const top=sh.getRange(1,1,1,Math.min(sh.getMaxColumns(),WIDTH)).getDisplayValues()[0].map(CHI_text_);
    const h=top.concat(Array(Math.max(0,WIDTH-top.length)).fill(''));
    const is21=CHI.HEADER.slice(0,21).every((x,i)=>h[i]===x);
    if ((h[21] || h[22] || sh.getLastColumn()>21) && (!is21 || h[21]!==CHI.HEADER[21] || h[22]!==CHI.HEADER[22]))
      throw new Error('ตรวจสอบคอลัมน์ V:W ก่อนย้ายข้อมูล ห้ามเขียนทับข้อมูลอื่น');
    const previous19=['งวดคิดเงินเดือน','ช่วงคิดเงินเดือน','งวดคิดคอม','ช่วงคิดคอม',
      'งวด Incentive','ช่วงคิด Incentive','รหัสพนักงาน','ชื่อพนักงาน',
      'สาขา','แผนก','ตำแหน่ง','ประเภท','ยอดคอม','ยอดคอม OR',
      'ยอดคอม My Account','Incentive','ยอดคอมสรุป','ยอดที่ต้องได้','Remark'];
    const is19=previous19.every((x,i)=>h[i]===x);
    const previous18=['งวดคิดเงินเดือน','ช่วงคิดเงินเดือน','งวดคิดคอม','ช่วงคิดคอม',
      'งวด Incentive','ช่วงคิด Incentive','รหัสพนักงาน','ชื่อพนักงาน',
      'สาขา','แผนก','ตำแหน่ง','ประเภท','ยอดคอม','ยอดคอม OR',
      'ยอดคอม My Account','Incentive','ยอดคอมสรุป','Remark'];
    const is18=previous18.every((x,i)=>h[i]===x);
    const identity=['งวดคิดคอม','รหัสพนักงาน','ชื่อพนักงาน','สาขา','แผนก','ตำแหน่ง'];
    const oldMoney=['จำนวนเงิน (COM)','จำนวนเงิน (OR)','COM NTS','Incentive','ยอดคอมสรุป'];
    const renamed=['ยอดคอม','ยอดคอม OR','ยอดคอม My Account','Incentive','ยอดคอมสรุป'];
    const moneyG=oldMoney.every((x,i)=>h[i+6]===x) || renamed.every((x,i)=>h[i+6]===x);
    const current13=identity.every((x,i)=>h[i]===x) && h[6]==='ประเภท' &&
      renamed.every((x,i)=>h[i+7]===x) && h[12]==='Remark';
    const old14=identity.every((x,i)=>h[i]===x) && moneyG &&
      h[11]==='PositionName' && h[12]==='สรุป' && h[13]==='Remark';
    const old13=identity.every((x,i)=>h[i]===x) && moneyG &&
      ['ประเภท','สรุป'].includes(h[11]) && h[12]==='Remark';
    const old11=identity.every((x,i)=>h[i]===x) && moneyG && !h[11] && !h[12];
    if(!is21&&!is19&&!is18&&!current13&&!old14&&!old13&&!old11)
      throw new Error('หัวตาราง Commission_History ไม่ตรงกับรูปแบบที่รองรับ จึงไม่ย้ายข้อมูล: '+h.filter(Boolean).join(' / '));
    migration=is21?'21':(is19?'19':(is18?'18':(current13?'13-current':(old14?'14':(old13?'13-legacy':'11')))));
    if(last>1){
      const oldWidth=is21?WIDTH:(is19?19:(is18?18:(old14?14:13)));
      const oldData=sh.getRange(2,1,last-1,oldWidth).getValues();
      const auditNow=new Date();
      archived=oldData.map(row=>{
        if(is21) return row;
        if(is19||is18) return CHI_to21_(row,incPeriods,auditNow);
        const p=CHI_period_(row[0]);
        const base=current13 ? row.slice(0,13) :
          row.slice(0,6).concat([old14?row[12]:(old13?row[11]:'')],
            row.slice(6,11),[old14?row[13]:(old13?row[12]:'')]);
        return CHI_to21_(base,incPeriods,auditNow);
      });
    }
  }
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
    const r=CHI_to21_(row,incPeriods,auditNow),key=keyOf(r);
    const incentiveKey=CHI_period_(r[2])+'|'+CHI_code_(r[6]);
    const notes=incRemarks.get(incentiveKey);
    const remarks=[CHI_formatHistoryRemark_(r[18],CHI_period_(r[2]))];
    if(CHI_number_(r[15])>0 && notes?.size)remarks.push(...notes);
    const remark=remarks.filter(Boolean).join('\n');
    r[18]=remark.startsWith('=')?"'"+remark:remark;
    if(calculated.has(key))throw new Error('คำนวณรายการซ้ำ: '+key);
    calculated.set(key,r);
  });
  const {kept,updated,removed,preservedWithoutNewResult}=CHI_mergeHistoryRows_(archived,calculated,keyOf);
  let inserted=0;
  calculated.forEach(row=>{
    kept.push(row);
    inserted++;
  });
  for (const row of kept) if (row.length===21) row.push(0,'');
  // Validate shape BEFORE mutating the destination.
  if(kept.some(r=>r.length!==WIDTH))throw new Error('ข้อมูลไม่ครบ 23 คอลัมน์ หยุดการเขียน');
  if(kept.length+1>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),kept.length+1-sh.getMaxRows());
  // Preserve leading zeros: employee codes are ALWAYS plain text, even on first write.
  // Apply number format before setValues; formatting afterwards may be too late.
  sh.getRange(2,7,Math.max(1,kept.length),1).setNumberFormat('@');
  kept.forEach(r=>{r[6]=CHI_text_(r[6]);});
  sh.getRange(1,1,kept.length+1,WIDTH).setValues([CHI.HEADER,...kept]);
  if(last>kept.length+1)sh.getRange(kept.length+2,1,last-kept.length-1,WIDTH).clearContent();
  sh.getRange(1,1,1,WIDTH).setFontFamily('Sarabun').setFontWeight('bold')
    .setBackground('#23354D').setFontColor('#FFFFFF').setHorizontalAlignment('center');
  sh.setFrozenRows(1);
  sh.hideColumns(23);
  sh.setColumnWidth(22,145);
  if(kept.length){
    sh.getRange(2,1,kept.length,1).setNumberFormat('@');
    sh.getRange(2,3,kept.length,1).setNumberFormat('@');
    sh.getRange(2,5,kept.length,1).setNumberFormat('@');
    sh.getRange(2,7,kept.length,1).setNumberFormat('@');
    const moneyFormats=kept.map(row=>{
      const detailFormat=CHI_branch_(row[8])==='BK' && CHI_isBkSharedPayee_(CHI_code_(row[6]))
        ? '#,##0.000' : '#,##0.00';
      return [detailFormat,'#,##0.00',detailFormat,'#,##0.00','#,##0.00','#,##0.00'];
    });
    sh.getRange(2,13,kept.length,6).setNumberFormats(moneyFormats);
    sh.getRange(2,20,kept.length,1).setNumberFormat('dd/mm/yyyy hh:mm:ss');
    sh.getRange(2,22,kept.length,1).setNumberFormat('#,##0.00');
    sh.getRange(2,21,kept.length,1).setNumberFormat('dd/mm/yyyy');
    sh.getRange(2,6,kept.length,1).setWrap(true);
    sh.getRange(2,19,kept.length,1).setWrap(true);
  }
  [115,220,115,220,125,315,105,225,75,160,250,160,125,125,160,120,145,145,390]
    .forEach((w,i)=>sh.setColumnWidth(i+1,w));
  SpreadsheetApp.flush();
  return {inserted,updated,removed,preservedWithoutNewResult,total:kept.length,migration};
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
function CHI_activePeriod_(){
  const now=new Date();const day=Number(Utilities.formatDate(now,CHI.TZ,'d'));
  const y=Number(Utilities.formatDate(now,CHI.TZ,'yyyy'));
  const m=Number(Utilities.formatDate(now,CHI.TZ,'M'));
  return CHI_ym_(new Date(y,m-1+(day>=18?1:0),1));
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

/** Test the standard HR classification outside explicit period overrides. */
function CHI_testHRClassification() {
  const positions=[
    ['BK','แผนกขาย','เจ้าหน้าที่ประสานงานขาย','Sale Support'],
    ['PK','แผนกขาย','เจ้าหน้าที่ประสานงานขาย ภูเก็ต','Sale Support'],
    ['BK','แผนกขาย','เจ้าหน้าที่ประสานงานขายแผนกค้าส่ง','Sale Support Dealer'],
    ['BK','แผนกขาย','เจ้าหน้าที่ขายค้าส่ง','Sale Dealer'],
    ['BK','แผนกขาย','เจ้าหน้าที่ขายโชว์รูม.','Sale Showroom'],
    ['BB','แผนกธุรการช่าง','ผู้จัดการแผนกธุรการช่าง','Technician']
  ];
  const failed=positions.filter(c=>CHI_classifyHR_('',c[0],c[1],c[2])!==c[3]);
  if(failed.length) throw new Error('HR classification failed: '+JSON.stringify(failed));
  if(CHI_code_('D1120002')!=='0620009'||CHI_code_('1120002')!=='0620009')
    throw new Error('Employee alias test failed');
  if(CHI.DEALER_SOURCE_EXCLUSIONS.indexOf('D1120002')<0 ||
     CHI_isWholesaleSales_('เจ้าหน้าที่ขายโชว์รูม.'))
    throw new Error('Dealer exclusion test failed');
  const rates=new Map([['1120002',{com:0.01}],['0620009',{com:0.02}]]);
  if(CHI_findSourceRate_(rates,'D1120002','0620009').com!==0.01)
    throw new Error('Source-rate priority test failed');
  return {success:true,positionCases:positions.length,alias:'1120002 / D1120002 -> 0620009',
    dealerExcluded:'D1120002'};
}

/** End-to-end sample for the period-based Piyamon/Thanabun commission rule.
 * Source account D1120002 remains excluded from wholesale pooling. */
function CHI_testWholesaleSupportCommission() {
  function person(code,name,position,branch) {
    return {code,name,branch,department:'แผนกขาย',position,
      group:CHI_classifyHR_(code,branch,'แผนกขาย',position),
      start:new Date(2024,0,1),last:null,terminated:null,
      startValue:'2024-01-01',lastValue:'',terminatedValue:''};
  }
  const base={
    newDealerSupport:person('0999004','New Support','เจ้าหน้าที่ประสานงานขายค้าส่ง','BK'),
    support:person('0999002','Support','เจ้าหน้าที่ประสานงานขาย','BK'),
    sales:person('0999003','Sales','เจ้าหน้าที่ขาย','BK'),
    special:person('0126049','ปิยมน เจนณรงค์','เจ้าหน้าที่ขายค้าส่ง','BK'),
    thanabun:person('0126052','ธนบรรณ ลาภเจริญชัย','เจ้าหน้าที่ขายค้าส่ง','BK'),
    dealer:person('0999001','ตัวอย่าง Dealer','เจ้าหน้าที่ขายค้าส่ง','BK'),
    showroom:person('0620009','นางสาววัลยา รุ้งคีรีศักดิ์','เจ้าหน้าที่ขายโชว์รูม.','BK')
  };
  const meta={hr:new Map(Object.values(base).map(p=>[p.code,p])),
    byCode:new Map(Object.values(base).map(p=>[p.code,p])),
    employees:Object.values(base)};
  const rates=new Map([
    ['0999003',{com:0.01,support:0.001,or:0,deleted:false}],
    ['0126049',{com:0.05,support:0.03,or:0,deleted:false}],
    ['0126052',{com:0.05,support:0.03,or:0,deleted:false}],
    ['0999001',{com:0.05,support:0.03,or:0,deleted:false}],
    ['D1120002',{com:0.05,support:0.03,or:0,deleted:false}]
  ]);
  const source=(period,code,amount)=>({'งวดคิดคอม':period,'รหัสพนักงาน':code,
    'ชื่อพนักงาน':code,'สาขา':'BK','คิดค่าคอมปกติ':amount,DocuNo:code+period});
  const nov='2026-12';
  const rows=[source(nov,'0999003',600000),source(nov,'0126049',200000),source(nov,'0126052',300000),
    source(nov,'0999001',300000),source(nov,'D1120002',900000)];
  const out=CHI_calculatePeriod_(nov,rows,new Set(),new Map(),rates,
    new Map(),new Map(),meta,new Map()).rows;
  const piy=out.find(r=>r[1]==='0126049');
  const dealer=out.find(r=>r[1]==='0999001');
  const showroom=out.find(r=>r[1]==='0620009');
  const other=out.find(r=>r[1]==='0999002');
  const pool=out.find(r=>r[1]==='Sale Support'&&r[3]==='BK');
  const wholesale=out.find(r=>r[1]==='Sale Support Dealer'&&r[3]==='BK');
  if(!piy || piy[6]!=='Sale Support Dealer' || piy[7]!==500 || other?.[7]!==600 || pool?.[7]!==600 || wholesale?.[7]!==600)
    throw new Error('BK payout mismatch '+JSON.stringify(out));
  const thanabun=out.find(r=>r[1]==='0126052');
  if(!thanabun || thanabun[7]!==900)
    throw new Error('Thanabun personal 0.3% payout wrong: '+JSON.stringify(thanabun));
  // Other Dealer gets only their own 300,000*5% = 15,000.
  if(!dealer || dealer[7]!==15000)
    throw new Error('Other Dealer individual COM wrong: '+JSON.stringify(dealer));
  // Alias D1120002 is NOT counted in dealer support base.
  if(!showroom || showroom[7]!==45000)
    throw new Error('D1120002 accounting alias wrong: '+JSON.stringify(showroom));
  const oct=CHI_calculatePeriod_('2026-10',
    [source('2026-10','0126049',200000)],new Set(),new Map(),rates,
    new Map(),new Map(),meta,new Map()).rows;
  const octPiy=oct.find(r=>r[1]==='0126049');
  if(!octPiy || octPiy[6]!=='Sale Dealer' || octPiy[7]!==10000)
    throw new Error('October Dealer payout changed: '+JSON.stringify(octPiy));
  for(const period of ['2026-12','2027-01','2027-02','2027-03']){
    const dealerPeriod=period<'2027-02';
    for(const personalBase of [0,200000,800000]){
      const bills=rows.map(r=>({...r,'งวดคิดคอม':period}));
      bills.find(r=>r['รหัสพนักงาน']==='0126049')['คิดค่าคอมปกติ']=personalBase;
      bills.find(r=>r['รหัสพนักงาน']==='0999003')['คิดค่าคอมปกติ']=400000;
      const result=CHI_calculatePeriod_(period,bills,new Set(),new Map(),rates,new Map(),new Map(),meta,new Map()).rows;
      const get=id=>result.find(r=>r[1]===id && r[3]==='BK');
      if(get('0126049')[7]!==personalBase*0.001+(dealerPeriod?300:200) ||
         get('0999004')[7]!== (dealerPeriod?300:600) || get('0999002')[7]!== (dealerPeriod?400:200) ||
         get('0126052')[7]!==900 || get('Sale Support Dealer')[7]!==600 || get('Sale Support')[7]!==400)
        throw new Error('BK '+period+' '+personalBase+' '+JSON.stringify(result));
    }
  }
  return {passed:true,decemberPiyamon:500,decemberThanabun:900,
    decemberOtherDealer:15000,octoberPiyamon:10000,excludedDealerSource:'D1120002'};
}

/** Offline regression for Piyamon's period-role and personal payout. */
function CHI_testPiyamonPeriodOverride() {
  const person={code:'0126049',branch:'BK',department:'แผนกขาย',
    position:'เจ้าหน้าที่ขายค้าส่ง',group:'Sale Dealer'};
  const dealer=CHI_effectiveGroup_(person,'2026-10');
  const november=CHI_effectiveGroup_(person,'2026-11');
  const support=CHI_effectiveGroup_(person,'2026-12');
  const december=CHI_effectiveGroup_(person,'2026-12');
  if(dealer!=='Sale Dealer'||november!=='Sale Dealer'||support!=='Sale Support Dealer'||december!==support)
    throw new Error('Incorrect effective-period role');
  if(CHI_effectiveGroup_(person,'2027-01')!=='Sale Support Dealer' ||
      CHI_effectiveGroup_(person,'2027-02')!=='Sale Support' ||
      CHI_effectiveGroup_(person,'2027-03')!=='Sale Support')
    throw new Error('Piyamon must move from Dealer Support to BK Sale Support in payroll 2027-02');
  if(CHI_isPersonalSupport_('0126049','2026-10'))
    throw new Error('October must still pay individual Dealer COM');
  if(CHI_isPersonalSupport_('0126049','2026-11'))
    throw new Error('November must still pay individual Dealer COM');
  if(!CHI_isPersonalSupport_('0126049','2026-12'))
    throw new Error('December must enable personal support');
  if(CHI_isWholesaleDealerSource_('0126049','0126049','BK','2026-12',person))
    throw new Error('December 0126049 sales must not fund the Sale Support Dealer pool');
  const updatedPerson=Object.assign({},person,{position:'เจ้าหน้าที่ประสานงานขายแผนกค้าส่ง',group:'Sale Support Dealer'});
  if(CHI_effectiveGroup_(updatedPerson,'2026-10')!=='Sale Dealer')
    throw new Error('Later HR change must not rewrite October role');
  if(CHI_isWholesaleDealerSource_('0126049','0126049','BK','2026-12',updatedPerson))
    throw new Error('December 0126049 sales must stay outside the Dealer Support sales base');
  const aliased={code:'0620009',branch:'BK',department:'แผนกขาย',position:'เจ้าหน้าที่ขายโชว์รูม.',group:'Sale Showroom'};
  if(CHI_isWholesaleDealerSource_('D1120002','0620009','BK','2026-12',aliased))
    throw new Error('D1120002 must not enter Dealer pool');
  return {passed:true,october:dealer,november,december};
}


/** Test calendar layout, multiple paid Incentive earning periods, and payout timing. */
function CHI_testHistory19Columns(){
  if(![23,24].includes(CHI.HEADER.length)||CHI.HEADER[0]!=='งวดคิดเงินเดือน'||
      CHI.HEADER[5]!=='ช่วงคิด Incentive'||CHI.HEADER[11]!=='ประเภท')
    throw new Error('23-column layout incorrect');
  const r=CHI_payrollInfo_('2026-11');
  if(r.comRange!=='1-31 ต.ค. 2026' ||
     r.payrollRange!=='16 ต.ค. – 15 พ.ย. 2026')throw new Error('Calendar mismatch: '+JSON.stringify(r));
  const t={rows:[
    {'งวดจ่ายจริง':'2026-05','งวดยอดขาย':'2026-01','รหัสพนักงาน':'0107018','IncentAmntPaid':'10000'},
    {'งวดจ่ายจริง':'2026-05','งวดยอดขาย':'2026-03','รหัสพนักงาน':'0107018','IncentAmntPaid':'5000'},
    {'งวดจ่ายจริง':'2026-05','งวดยอดขาย':'2026-02','รหัสพนักงาน':'0107018','IncentAmntPaid':'0'}]};
  const map=CHI_incentivePeriods_(t,'งวดจ่ายจริง');
  const inc=CHI_incentiveInfo_(map,'2026-05','0107018',15000);
  if(inc.payout!=='2026-05' || inc.earningRanges!==
    '2026-03 (1-31 มี.ค. 2026)\n2026-01 (1-31 ม.ค. 2026)')
    throw new Error('Incentive 2-period mismatch: '+JSON.stringify(inc));
  const p={code:'0126049',branch:'BK',department:'แผนกขาย',
    position:'เจ้าหน้าที่ขายค้าส่ง',group:'Sale Dealer'};
  if(CHI_effectiveGroup_(p,'2026-11')!=='Sale Dealer' ||
      CHI_effectiveGroup_(p,'2026-12')!=='Sale Support Dealer')
    throw new Error('Piyamon must switch to Sale Support Dealer in December payout, not November');
    const resign={last:CHI_date_('2026-10-07'),terminated:null};
  const pay=CHI_payableInfo_(3885.65,'2026-10',resign,'วันทำงานวันสุดท้าย 07/10/2026');
  if(pay.amount!==0 || !pay.remark.includes('พ้นสภาพพนักงาน'))
    throw new Error('Resigned employee must receive zero while gross remains unchanged');
  const active=CHI_payableInfo_(3885.65,'2026-10',{last:null,terminated:null},'');
  if(active.amount!==3885.65)throw new Error('Eligible employee payout mismatch');
  return {passed:true,columnCount:23,november:r,incentive:inc,terminated:pay,eligible:active};
}

/** Backward-compatible test function name. */
function CHI_testHistory18Columns(){return CHI_testHistory19Columns();}


function CHI_mergeHistoryRows_(archived,calculated,keyOf) {
  const periods=new Set(Array.from(calculated.values(), r=>CHI_period_(r[2])));
  if(!periods.size || periods.has('')) throw new Error('ไม่พบงวดที่คำนวณได้ครบถ้วน');
  let updated=0,removed=0,preservedWithoutNewResult=0;
  const kept=[];
  for(const old of archived){
    const key=keyOf(old);
    const fresh=calculated.get(key);
    if(old[20]!=='' && old[20]!=null){
      kept.push(old.slice());
      calculated.delete(key);
      continue;
    }
    if(fresh){
      const ledger=CHI_ledger_(old);
      fresh[21]=ledger.amount;
      fresh[22]=old[22]||'';
      fresh[17]=CHI_net_(fresh[17],ledger.amount);
      if(JSON.stringify(old)!==JSON.stringify(fresh)) updated++;
      kept.push(fresh);
      calculated.delete(key);
    }else if(periods.has(CHI_period_(old[2]))){
      if(old[21] || old[22]) throw new Error('ไม่พบผู้มีประวัติหักคอมในผลใหม่ '+key);
      removed++;
    }else{
      kept.push(old.slice());
      preservedWithoutNewResult++;
    }
  }
  return {kept,updated,removed,preservedWithoutNewResult};
}

/** V holds the applied total. W is the append-only revision log, excluded from browser snapshots. */
function CHI_ledger_(row) {
  const events=JSON.parse(row[22] || '[]');
  const items=new Map();
  for(const e of events) {
    if(e.deleted) items.delete(e.id);
    else items.set(e.id,e);
  }
  const amount=CHI_roundCom_([...items.values()].reduce((sum,e)=>sum+e.amount,0));
  if(amount!==Number(row[21]||0)) throw new Error('ยอดหักไม่ตรงกับประวัติ กรุณาตรวจสอบ '+row[6]);
  return {amount,events,items};
}

function CHI_net_(before,amount) {
  if(!amount) return before;
  if(!Number.isFinite(before) || amount>before) throw new Error('ยอดหักเกินยอดที่ต้องได้ก่อนหัก');
  return CHI_roundCom_(before-amount);
}

function CHI_change_(row,cmd,actor,now) {
  if(!Number.isFinite(row[17]) || row[20] || row[17]==='' || row[6]===row[11]) throw new Error('รายการนี้ถูกล็อกหรือไม่ใช่ยอดรายคน');
  const {amount,events,items}=CHI_ledger_(row);
  if(cmd.version!==events.length) throw new Error('ข้อมูลเปลี่ยนแล้ว กรุณาโหลดใหม่');
  const prior=items.get(cmd.id);
  if(cmd.id && !prior) throw new Error('ไม่พบรายการหัก');
  let entry;
  if(cmd.op==='delete'){
    if(!prior) throw new Error('ไม่พบรายการหัก');
    entry={...prior,deleted:true};
  } else {
    const customer=CHI_text_(cmd.customer), bill=CHI_text_(cmd.bill), note=CHI_text_(cmd.note);
    if(!customer || !bill || customer.length>150 || bill.length>80 || note.length>300 ||
       !/^\d{1,9}(\.\d{1,2})?$/.test(String(cmd.amount)) || !(Number(cmd.amount)>0))
      throw new Error('กรุณาตรวจสอบลูกค้า เลขที่บิล และยอดหัก');
    if([...items.values()].some(e=>e.id!==cmd.id && e.bill.toUpperCase()===bill.toUpperCase()))
      throw new Error('มีเลขที่บิลนี้แล้ว กรุณาแก้ไขรายการเดิม');
    entry={id:prior?prior.id:String(events.length+1),customer,bill,note,amount:Number(cmd.amount)};
  }
  const next=CHI_roundCom_(amount-(prior?prior.amount:0)+(entry.deleted?0:entry.amount));
  const net=CHI_net_(CHI_roundCom_(row[17]+amount),next);
  const log=JSON.stringify(events.concat({...entry,actor,at:now.toISOString()}));
  if(log.length>49000) throw new Error('ประวัติเต็ม กรุณาติดต่อผู้ดูแล');
  const result=row.slice();
  result[17]=net;
  result[19]=now;
  result[21]=next;
  result[22]=log;
  return result;
}

function CHI_dashboard_(cmd,actor) {
  if(!actor || !/^\d{4}-(0[1-9]|1[0-2])$/.test(cmd.period)) throw new Error('กรุณาเลือกงวด');
  if(cmd.op==='run'){
    const approvalLock=LockService.getScriptLock();
    approvalLock.waitLock(20000);
    try {cfMirrorApprovalsToSheet_();SpreadsheetApp.flush();}
    finally {approvalLock.releaseLock();}
    return CHI_runHistory([cmd.period]); // Takes its own write lock.
  }
  if(!['list','save','delete'].includes(cmd.op)) throw new Error('คำสั่งไม่ถูกต้อง');
  const lock=LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh=SpreadsheetApp.openById(CHI.TARGET_ID).getSheetByName(CHI.DEST);
    if(!sh) throw new Error('กรุณาคำนวณงวดก่อน');
    const [header,...data]=sh.getDataRange().getValues();
    if(!CHI.HEADER.slice(0,21).every((v,i)=>v===header[i])) throw new Error('หัวตาราง History ไม่ตรง');
    let ready=CHI.HEADER.every((v,i)=>v===header[i]);
    const canInitialize=sh.getLastColumn()===21;
    if(cmd.op!=='list' && data.filter(row=>CHI_period_(row[2])===cmd.period &&
        JSON.stringify([String(row[6]),String(row[8])])===cmd.key).length!==1)
      throw new Error('ไม่พบรายการ หรือพบพนักงานซ้ำในงวดและสาขาเดียวกัน');
    const records=[];
    let changed=false;
    data.forEach((row,i)=>{
      if(CHI_period_(row[2])!==cmd.period || !row[6] || row[6]===row[11] || row[17]==='') return;
      const key=JSON.stringify([String(row[6]),String(row[8])]);
      if(cmd.op!=='list' && cmd.key===key){
        if(!ready && !canInitialize) throw new Error('กรุณาตรวจสอบคอลัมน์ V:W');
        row=CHI_change_(row,cmd,actor,new Date());
        if(!ready){
          if(sh.getMaxColumns()<23)sh.insertColumnsAfter(sh.getMaxColumns(),23-sh.getMaxColumns());
          sh.getRange(1,22,1,2).setValues([CHI.HEADER.slice(21)]);
          sh.getRange(2,22,sh.getMaxRows()-1,1).setNumberFormat('#,##0.00');
          sh.hideColumns(23);
          ready=true;
        }
        const cells=row.slice(17,23);
        if(String(cells[1]).startsWith('=')) cells[1]="'"+cells[1];
        sh.getRange(i+2,18,1,6).setValues([cells]);
        SpreadsheetApp.flush();
        changed=true;
      }
      const ledger=CHI_ledger_(ready?row:row.slice(0,21));
      records.push({key,code:String(row[6]),name:row[7],branch:row[8],gross:row[16],net:row[17],
        locked:Boolean(row[20]),amount:ledger.amount,events:ledger.events,items:[...ledger.items.values()]});
    });
    if(cmd.op!=='list' && !changed) throw new Error('ไม่พบพนักงานในงวดนี้');
    return {success:true,ready,canInitialize,records};
  } finally {lock.releaseLock();}
}

// Runs the browser engine (built from Code.gs) in Node with a small made-up snapshot.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';

const source = fs.readFileSync(new URL('../src/generated/engine.txt', import.meta.url), 'utf8');

function loadEngine() {
  const context = vm.createContext({ console, Intl, crypto, btoa, Map, Set, WeakMap, Date, JSON, Math });
  vm.runInContext(source + '\nthis.CommissionEngine = CommissionEngine;', context);
  return context.CommissionEngine;
}

// Dates as the Apps Script parser gives them: absolute instants in the script time zone.
const bkk = (y, m, d) => new Date(Date.UTC(y, m - 1, d) - 7 * 3600 * 1000);

const REPORT_HEADERS = ['DocuNo', 'DocuDate', 'สาขา', 'รหัสพนักงาน', 'ชื่อพนักงาน', 'ชื่อลูกค้า', 'งวดคิดคอม',
  'คิดค่าคอม0.5', 'คิดค่าคอมปกติ', 'RefDocuNo', 'lastinvno', 'Data Update'];

function snapshot() {
  return {
    format: 1,
    tz: 'Asia/Bangkok',
    excel: {
      'Commission-NTS': [
        ['งวดคิดคอม','รหัสพนักงาน','ชื่อพนักงาน','Commission (ยอดขาย)','Commission (ยอดรับชำระ)'],
        ['2026-10',111111,'A',99,'1,234.565'],
        ['2026-10','0222222','B',0,42]
      ],
      'Report Commission': [
        REPORT_HEADERS,
        ['IV001', bkk(2026, 10, 5), 'BK', '0111111', 'สมชาย', 'ลูกค้า A', '2026-10', 10000, 20000, '', '', bkk(2026, 11, 1)],
        ['IV002', bkk(2026, 10, 6), 'BK', '0111111', 'สมชาย', 'ลูกค้า B', '2026-10', 0, 5000, '', ''],
        // Overdue and not approved -> UNPAID
        ['IV003', bkk(2026, 10, 7), 'BK', '0222222', 'สมหญิง', 'ลูกค้า C', '2026-10', 0, 8000, '', ''],
        // Excluded employee key
        ['IV004', bkk(2026, 10, 7), 'BK', '0119056', 'ไม่คิด', 'ลูกค้า D', '2026-10', 0, 8000, '', '']
      ],
      'Detail Commission': [
        ['DocuNo', 'สาขา', 'รหัสพนักงาน', 'งวดคิดคอม', 'สถานะค่าคอม', 'CommisAmnt', 'GoodCode', 'GoodName1'],
        ['IV001', 'BK', '0111111', '2026-10', 'คิดค่าคอมปกติ', 20000, 'G1', 'สินค้า 1'],
        ['IV001', 'BK', '0111111', '2026-10', 'คิดค่าคอม0.5', 10000, 'G2', 'สินค้า 2']
      ],
      Overdue: [
        ['DocuNo', 'DocuDate', 'สาขา', 'รหัสพนักงาน', 'ชื่อพนักงาน', 'ชื่อลูกค้า', 'งวดคิดคอม', 'CommisAmnt', 'OverDueDays'],
        ['IV003', bkk(2026, 10, 7), 'BK', '0222222', 'สมหญิง', 'ลูกค้า C', '2026-10', 8000, 45]
      ]
    },
    incentiveFileId: '138Qp3LplJ1zz2ZiJvBqy7_qJ-dVo3VWE',
    incentive: {
      Incentive: [
        ['งวดจ่ายจริง', 'งวดยอดขาย', 'รหัสพนักงาน', 'ชื่อพนักงาน', 'ยอดขาย', 'IncentAmntPaid', 'วันที่แตะเป้า', 'Data Update'],
        ['2026-12', '2026-09', '111111', 'สมชาย', 1500000, '5,000', bkk(2026, 11, 11), '15/12/2026 10:24'],
        ['2026-12', '2026-09', '0222222', 'สมหญิง', 1200000, 5000, bkk(2026, 11, 12), '15/12/2026 10:24']
      ],
      Detail_Incentive: [
        ['งวดจ่ายจริง', 'งวดยอดขาย', 'รหัสพนักงาน', 'ชื่อพนักงาน', 'DocuDate', 'DocuNo', 'ยอดขาย', 'ประเภทแถว', 'IncentAmntPaid'],
        ['2026-12', '2026-09', '0111111', 'สมชาย', bkk(2026, 9, 2), 'IV100', 1500000, 'บิลประกอบยอด', ''],
        ['2026-11', '2026-08', '0111111', 'สมชาย', bkk(2026, 8, 2), 'IV099', 900000, 'บิลประกอบยอด', '']
      ],
      'Incentive Smallware': [
        ['งวดจ่ายจริง', 'งวดยอดขาย', 'รหัสพนักงาน', 'ชื่อพนักงาน', 'รหัสลูกค้า', 'IncentAmntPaid'],
        ['2026-12', '2026-08', '0111111', 'สมชาย', 'ม2007-0016', 806.40]
      ],
      Detail_Smallware: [
        ['งวดจ่ายจริง', 'งวดยอดขาย', 'รหัสพนักงาน', 'ชื่อพนักงาน', 'เลขที่บิล', 'IncentAmntPaid'],
        ['2026-12', '2026-08', '0111111', 'สมชาย', 'IVC0109211', 806.40]
      ]
    },
    sheets: {
      EmpRate: [
        ['รหัสพนักงาน', 'ชื่อหนักงาน', 'สาขา', 'com %', 'com % SALE SUPPORT', 'com % OR', 'สถานะ'],
        // Percent cells hold fractions (1% = 0.01), as normalizeRate expects.
        ['0111111', 'สมชาย', 'BK', 0.01, 0.002, 0, 'OK'],
        ['0222222', 'สมหญิง', 'BK', '1.5%', 0, 0, 'OK']
      ],
      Bills: [['IV003', 'BK', bkk(2026, 10, 20)]],
      BillsArchive: [['IV003', 'BK', bkk(2026, 10, 25)], ['IV001', 'BK', bkk(2026, 10, 9)]],
      Commission_History: [
        ['งวดคิดคอม', 'รหัสพนักงาน', 'ชื่อพนักงาน', 'สาขา', 'แผนก', 'ตำแหน่ง', 'ประเภท', 'ยอดคอมสรุป', 'ยอดที่ต้องได้', 'Remark'],
        ['2026-10', '111111', 'สมชาย', 'BK', 'ขาย', 'พนักงานขาย', 'Sale Support', '1,000', '800', ''],
        ['2026-10', '0222222', 'สมหญิง', 'BK', 'ขาย', 'หัวหน้าฝ่ายขาย', 'Commission', '', '', '']
      ]
    }
  };
}

const TOKEN = '11111111-2222-3333-4444-555555555555';

function ready(role = 'approver', approvals = []) {
  const engine = loadEngine();
  engine.load(snapshot(), approvals);
  engine.setSession(TOKEN, { empId: 'A001', loginType: role, visibleIds: [] });
  return engine;
}

test('commission summary matches the Code.gs rules', () => {
  const engine = ready();
  const result = engine.call('getCommissionData', [TOKEN, true]);
  const somchai = result.rows.find(row => row.empId === '0111111');
  // 10000 at min(1%, 0.5%) + 20000 at 1% + 5000 at 1% = 50 + 200 + 50
  assert.equal(somchai.totalComm, 300);
  assert.equal(somchai.totalAmnt, 35000);
  assert.equal(somchai.paidStatus, 'PAID');
  // SALE SUPPORT 0.2%: 10000*0.2% + 20000*0.2% (row 1) + 5000*0.2% (row 2) = 60 + 10
  assert.equal(somchai.totalSale, 70);

  const somying = result.rows.find(row => row.empId === '0222222');
  assert.equal(somying.paidStatus, 'UNPAID');
  assert.equal(somying.totalComm, 120);
  assert.ok(!result.rows.some(row => row.empId === '0119056'), 'excluded employee is hidden');
  assert.deepEqual([...result.periods], ['2026-10']);
  assert.ok(result.breakdowns, 'breakdowns are included');
});

test('approving the overdue bill moves it to PAID', () => {
  const engine = ready('approver', [['IV003', 'BK', 'Approved', 'A001', '01/11/2026 10:00:00', '', '', '', '']]);
  const somying = engine.call('getCommissionData', [TOKEN, false]).rows.find(row => row.empId === '0222222');
  assert.equal(somying.paidStatus, 'PAID');
});

test('overdue page reads approvals and Bills delivery dates', () => {
  const engine = ready('account');
  const result = engine.call('getOverduePageData', [TOKEN]);
  assert.equal(result.rows.length, 1);
  assert.equal(result.rows[0].status, 'Pending');
  assert.equal(result.rows[0].docuDate, '07/10/2026');
  assert.equal(result.rows[0].delivDate, '20/10/2026');
  assert.equal(result.kpi.pending, 1);
});

test('merged approvals replace the earlier record for the same bill', () => {
  const engine = ready('approver', [['IV003', 'BK', 'Pending', '', '', '', '', '', '']]);
  engine.mergeApprovals([['iv003 ', 'bk', 'Not Approve', 'A001', '02/11/2026 09:00:00', '', 'ไม่จ่าย', '', '']]);
  const row = engine.call('getOverduePageData', [TOKEN]).rows[0];
  assert.equal(row.status, 'Not Approve');
  assert.equal(row.remark, 'ไม่จ่าย');
});

test('breakdown and bill detail work', () => {
  const engine = ready();
  const breakdown = engine.call('getCommissionBreakdown', [TOKEN, '0111111', '2026-10', 'BK']);
  const paid = breakdown.sections.find(section => section.status === 'PAID');
  assert.equal(paid.rows.length, 2);
  const details = engine.call('getCommissionBillDetails', [TOKEN, '0111111', '2026-10', 'BK']);
  const iv001 = details.find(entry => entry.docuNo === 'IV001');
  assert.equal(iv001.bill.lines.length, 2);
});

test('data update date is formatted in the script time zone', () => {
  const engine = ready();
  assert.equal(engine.call('getDataUpdate', []), '01/11/2026 00:00:00');
});

test('delivery dates fall back to the Archive sheet, Bills first', () => {
  const engine = ready('account');
  // IV003 is in both: the Bills date wins, as in readDeliveryDateMap_.
  assert.equal(engine.call('getOverduePageData', [TOKEN]).rows[0].delivDate, '20/10/2026');
  const archiveOnly = snapshot();
  archiveOnly.sheets.Bills = [];
  const second = loadEngine();
  second.load(archiveOnly, []);
  second.setSession(TOKEN, { empId: 'ACC', loginType: 'account', visibleIds: [] });
  assert.equal(second.call('getOverduePageData', [TOKEN]).rows[0].delivDate, '25/10/2026');
});

test('incentive summary comes from the incentive workbook', () => {
  const engine = ready();
  const result = engine.call('getIncentiveData', [TOKEN]);
  assert.equal(result.step.length, 2);
  assert.equal(result.step[0]['รหัสพนักงาน'], '0111111', 'ids are padded to 7 digits');
  assert.equal(result.step[0].IncentAmntPaid, 5000, 'amount text is converted to a number');
  assert.equal(result.step[0]['วันที่แตะเป้า'], '11/11/2026');
  assert.equal(result.small[0].IncentAmntPaid, 806.40);
});

test('incentive bills are read for one employee and pay period', () => {
  const engine = ready();
  const step = engine.call('getIncentiveData', [TOKEN, 'step', '0111111', '2026-12']);
  assert.deepEqual([...step.map(row => row.DocuNo)], ['IV100']);
  assert.equal(step[0].DocuDate, '02/09/2026');
  const small = engine.call('getIncentiveData', [TOKEN, 'small', '0111111', '2026-12']);
  assert.deepEqual([...small.map(row => row['เลขที่บิล'])], ['IVC0109211']);
  assert.throws(() => engine.call('getIncentiveData', [TOKEN, 'other', '0111111', '2026-12']), /ประเภท/);
});

test('income history returns payouts and positions for approvers', () => {
  const engine = ready();
  const history = engine.call('getIncomeHistory', [TOKEN]);
  assert.equal(history.positions['2026-10|0111111'], 'พนักงานขาย');
  assert.equal(history.positions['2026-10|0222222'], 'หัวหน้าฝ่ายขาย');
  assert.equal(history.myAccount.length, 2);
  assert.equal(history.myAccount[0].amount, 1234.565);
  engine.setSession(TOKEN, {empId:'0111111', loginType:'normal', visibleIds:['0111111']});
  const own = engine.call('getIncomeHistory', [TOKEN]).myAccount;
  assert.equal(own.length, 1);
  assert.equal(own[0].empCode, '111111');
  assert.ok(Array.isArray(history.ss.employees));
  assert.ok(Array.isArray(history.tech.rows));
});

test('income history for admins has positions but no approver-only payouts', () => {
  const engine = ready('admin');
  const history = engine.call('getIncomeHistory', [TOKEN]);
  assert.equal(history.ss, null);
  assert.equal(history.tech, null);
  assert.equal(history.positions['2026-10|0111111'], 'พนักงานขาย');
});

test('role checks', () => {
  const admin = ready('admin');
  assert.throws(() => admin.call('getSaleSupportSummaryData', [TOKEN]), /Approver/);
  assert.equal(admin.call('getIncentiveData', [TOKEN]).step.length, 2, 'admins see incentive');
  const account = ready('account');
  assert.throws(() => account.call('getIncentiveData', [TOKEN]), /สิทธิ์/);
  assert.throws(() => account.call('getIncomeHistory', [TOKEN]), /สิทธิ์/);
});

test('an unknown session is refused', () => {
  const engine = ready();
  assert.throws(() => engine.call('getCommissionData', ['99999999-2222-3333-4444-555555555555', false]), /เซสชัน/);
});

test('dealer sales stay separate and Piyamon switches support pools by period', () => {
  const data = snapshot();
  const engine = loadEngine();
  const periods = ['2026-11','2026-12','2027-01','2027-02'];
  const ids = ['0126049','0126052'];
  for (const id of ids) data.sheets.EmpRate.push([id,id,'BK',0.01,0,0,'OK']);
  for (const period of periods) {
    ids.forEach((id,i) => data.excel['Report Commission'].push([
      period+id,bkk(2026,11,1),'BK',id,id,'A',period,0,10000*(i+1),'','']));
    for (const type of ['Sale Support','Sale Support Dealer']) {
      const dealer = type.endsWith('Dealer');
      const amount = dealer ? (period === '2026-11' ? 30 : 20) : 100;
      const hasShare = period !== '2026-11' && dealer === (period < '2027-02');
      const hasStaff = !dealer || period === '2027-02';
      const count = Number(hasShare) + Number(hasStaff);
      data.sheets.Commission_History.push([period,type,type,'BK','','',type,amount,'','ผู้มีสิทธิ์ '+count+' คน']);
      const share = count ? amount / count : 0;
      if (hasStaff) data.sheets.Commission_History.push([period,dealer?'NEW':'BK1','staff','BK','','',type,share,share,'']);
      if (hasShare) data.sheets.Commission_History.push([period,ids[0],'ปิยมน','BK','','',type,share,share,'']);
    }
  }
  engine.load(data, []);
  engine.setSession(TOKEN, {empId:'A001',loginType:'approver',visibleIds:[]});
  const sales = engine.call('getCommissionData',[TOKEN,true]).rows;
  const payouts = engine.call('getSaleSupportSummaryData',[TOKEN]).employees;
  for (const period of periods) {
    const [p,t] = ids.map(id => sales.find(r => r.period === period && r.empId === id));
    assert.equal(t.totalAmnt,20000);
    assert.equal(t.totalComm,60);
    const bills = engine.call('getCommissionBreakdown',[TOKEN,ids[1],period,'BK']).sections.flatMap(section => section.rows);
    assert.equal(bills.length,1);
    assert.equal(bills[0].docuNo,period+ids[1]);
    const details = engine.call('getCommissionBillDetails',[TOKEN,ids[1],period,'BK']);
    assert.equal(details.length,1);
    assert.equal(details[0].docuNo,period+ids[1]);
    assert.equal(t.totalSale,20);
    assert.equal(p.totalComm,period === '2026-11' ? 30 : 10);
    assert.equal(p.totalSale,period === '2026-11' ? 10 : 0);
    const share = payouts.filter(r => r.period === period && r.empCode === ids[0]);
    assert.equal(share.length,period === '2026-11' ? 0 : 1);
    if (share.length) assert.equal(share[0].payableAmount,period === '2027-02' ? 50 : 20);
  }
  assert.equal(payouts.find(r => r.empCode === 'NEW').payableAmount,20);
});

test('December Summary counts personal commission included in Dealer payout once', () => {
  const html = fs.readFileSync(new URL('../public/index.html', import.meta.url),'utf8');
  const build = vm.runInNewContext('(' + html.slice(html.indexOf('function incomeBuild('),html.indexOf('const incomeFilters=' )).trim() + ')',{incNum:Number});
  const period='2026-12';
  const rows = [['0126052',1707.20],['0126049',826.55]].map(([empId,totalComm]) =>
    ({empId,totalComm,period,paidStatus:'PAID',totalOr:0}));
  const payout={period,empCode:'126049',type:'Sale Support Dealer',payableAmount:1395.62,
    remark:'ยอดส่วนตัว 0.1% 826.55 บาท + ส่วนแบ่ง Sale Support Dealer BK 569.07 บาท'};
  const summary = () => build({rows},{step:[],small:[]},{employees:[payout]},null);
  assert.equal(summary().find(r=>r.id==='0126052').com,1707.20);
  assert.equal(summary().find(r=>r.id==='0126049').com,1395.62);
  payout.remark='';
  payout.payableAmount=569.07;
  assert.equal(summary().find(r=>r.id==='0126049').com,1395.62);
});

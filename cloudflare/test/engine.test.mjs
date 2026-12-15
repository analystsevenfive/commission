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
    incentive: {
      Incentive: [
        ['งวดจ่ายจริง', 'งวดยอดขาย', 'รหัสพนักงาน', 'ชื่อพนักงาน', 'ยอดขาย', 'IncentAmntPaid', 'Data Update'],
        ['2026-12', '2026-09', '0111111', 'สมชาย', 1500000, 5000, '15/12/2026 10:24']
      ],
      Detail_Incentive: [
        ['งวดจ่ายจริง', 'งวดยอดขาย', 'รหัสพนักงาน', 'เลขที่บิล', 'ยอดขาย'],
        ['2026-12', '2026-09', '0111111', 'IV100', 1500000]
      ],
      'Incentive Smallware': [
        ['งวดจ่ายจริง', 'งวดยอดขาย', 'รหัสพนักงาน', 'ชื่อพนักงาน', 'Incentive'],
        ['2026-12', '2026-08', '0111111', 'สมชาย', 806.40]
      ],
      Detail_Smallware: [
        ['งวดจ่ายจริง', 'งวดยอดขาย', 'รหัสพนักงาน', 'เลขที่บิล', 'Incentive'],
        ['2026-12', '2026-08', '0111111', 'IVC0109211', 806.40]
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
      Commission_History: [['งวดคิดคอม', 'รหัสพนักงาน', 'ชื่อพนักงาน', 'สาขา', 'แผนก', 'ตำแหน่ง', 'ประเภท', 'ยอดคอมสรุป', 'ยอดที่ต้องได้', 'Remark']]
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

test('incentive workbook is exposed to approvers', () => {
  const engine = ready();
  const result = engine.call('getIncentiveData', [TOKEN]);
  assert.deepEqual([...result.periods], ['2026-12']);
  assert.equal(result.sheets.Incentive[0].IncentAmntPaid, 5000);
  assert.equal(result.sheets['Incentive Smallware'][0].Incentive, 806.40);
  assert.equal(result.updatedAt, '15/12/2026 10:24');
});

test('approver-only tabs reject other roles', () => {
  const engine = ready('admin');
  assert.throws(() => engine.call('getSaleSupportSummaryData', [TOKEN]), /Approver/);
  assert.throws(() => engine.call('getIncentiveData', [TOKEN]), /Approver/);
});

test('an unknown session is refused', () => {
  const engine = ready();
  assert.throws(() => engine.call('getCommissionData', ['99999999-2222-3333-4444-555555555555', false]), /เซสชัน/);
});

// End-to-end check against `wrangler dev` (http://127.0.0.1:8787). Not part of `npm test`.
// Usage: node test/e2e-local.mjs
import assert from 'node:assert/strict';
import fs from 'node:fs';
import zlib from 'node:zlib';

const BASE = process.env.BASE_URL || 'http://127.0.0.1:8787';
const vars = Object.fromEntries(fs.readFileSync(new URL('../.dev.vars', import.meta.url), 'utf8')
  .split(/\r?\n/).filter(Boolean).map(line => line.split('=')));
const SYNC = { Authorization: 'Bearer ' + vars.SYNC_SECRET };

async function call(path, { method = 'GET', body, headers = {}, raw = false } = {}) {
  const response = await fetch(BASE + path, {
    method,
    headers: { ...(body !== undefined && !(body instanceof Uint8Array) ? { 'Content-Type': 'application/json' } : {}), ...headers },
    body: body === undefined ? undefined : body instanceof Uint8Array ? body : JSON.stringify(body)
  });
  if (raw) return response;
  const data = await response.json().catch(() => null);
  return { status: response.status, data };
}

const bkk = (y, m, d) => Date.UTC(y, m - 1, d) - 7 * 3600 * 1000;
const snapshot = {
  format: 1, generatedAt: Date.now(), tz: 'Asia/Bangkok',
  excel: {
    'Report Commission': [
      ['DocuNo', 'DocuDate', 'สาขา', 'รหัสพนักงาน', 'ชื่อพนักงาน', 'งวดคิดคอม', 'คิดค่าคอม0.5', 'คิดค่าคอมปกติ', 'RefDocuNo', 'lastinvno', 'Data Update'],
      ['IV003', { excelDate: bkk(2026, 10, 7) }, 'BK', '0222222', 'สมหญิง', '2026-10', 0, 8000, '', '', { excelDate: bkk(2026, 11, 1) }]
    ],
    'Detail Commission': [['DocuNo', 'สาขา', 'รหัสพนักงาน', 'งวดคิดคอม', 'สถานะค่าคอม', 'CommisAmnt']],
    Overdue: [
      ['DocuNo', 'DocuDate', 'สาขา', 'รหัสพนักงาน', 'ชื่อพนักงาน', 'ชื่อลูกค้า', 'งวดคิดคอม', 'CommisAmnt'],
      ['IV003', { excelDate: bkk(2026, 10, 7) }, 'BK', '0222222', 'สมหญิง', 'ลูกค้า C', '2026-10', 8000]
    ]
  },
  incentive: {
    Incentive: [
      ['งวดจ่ายจริง', 'งวดยอดขาย', 'รหัสพนักงาน', 'ชื่อพนักงาน', 'ยอดขาย', 'IncentAmntPaid', 'Data Update'],
      ['2026-12', '2026-09', '0125023', 'ผู้อนุมัติทดสอบ', 1500000, 5000, '15/12/2026 10:24']
    ],
    Detail_Incentive: [
      ['งวดจ่ายจริง', 'งวดยอดขาย', 'รหัสพนักงาน', 'เลขที่บิล', 'ยอดขาย'],
      ['2026-12', '2026-09', '0125023', 'IV-DEMO-001', 1500000]
    ],
    'Incentive Smallware': [
      ['งวดจ่ายจริง', 'งวดยอดขาย', 'รหัสพนักงาน', 'ชื่อพนักงาน', 'Incentive'],
      ['2026-12', '2026-08', '0125023', 'ผู้อนุมัติทดสอบ', 806.40]
    ],
    Detail_Smallware: [
      ['งวดจ่ายจริง', 'งวดยอดขาย', 'รหัสพนักงาน', 'เลขที่บิล', 'Incentive'],
      ['2026-12', '2026-08', '0125023', 'IVC-DEMO-001', 806.40]
    ]
  },
  sheets: {
    EmpRate: [['รหัสพนักงาน', 'ชื่อหนักงาน', 'สาขา', 'com %', 'com % SALE SUPPORT', 'com % OR', 'สถานะ'], ['0222222', 'สมหญิง', 'BK', 0.015, 0, 0, 'OK']],
    Bills: [],
    Commission_History: []
  }
};

const step = (name) => console.log('✔ ' + name);

// Sync side
assert.equal((await call('/api/sync/status')).status, 401);
step('sync endpoints need the secret');
for (const user of [{ empId: 'A001', role: 'approver', password: 'approver-pass' }, { empId: 'ACC', role: 'account', password: 'account-pass' }]) {
  assert.equal((await call('/api/sync/user', { method: 'POST', body: user, headers: SYNC })).data.success, true);
}
step('users created');
const gz = new Uint8Array(zlib.gzipSync(JSON.stringify(snapshot)));
const put = await call('/api/sync/snapshot', { method: 'PUT', body: gz, headers: { ...SYNC, 'Content-Type': 'application/octet-stream' } });
assert.equal(put.data.success, true, JSON.stringify(put));
step('snapshot uploaded (' + gz.length + ' bytes gzip)');
const imported = await call('/api/sync/approvals/import', {
  method: 'POST', headers: SYNC,
  body: { reset: true, rows: [{ docuNo: 'IV999', branch: 'PK', status: 'Approved', approvedBy: 'A001', approvedDate: '01/10/2026 08:00:00' }] }
});
assert.equal(imported.data.imported, 1);
step('approvals imported');

// Browser side
assert.equal((await call('/api/snapshot')).status, 401);
assert.equal((await call('/api/engine')).status, 401);
step('data and engine need a session');
assert.equal((await call('/api/login', { method: 'POST', body: { empId: 'A001', password: 'wrong' } })).data.message, 'รหัสผ่านไม่ถูกต้อง');
const login = (await call('/api/login', { method: 'POST', body: { empId: 'a001', password: 'approver-pass' } })).data;
assert.equal(login.success, true, JSON.stringify(login));
assert.equal(login.loginType, 'approver');
assert.deepEqual(login.overduePermissions, { edit: false, approve: true });
const AUTH = { Authorization: 'Bearer ' + login.sessionToken };
step('login works (case-insensitive id) and wrong password is refused');

const engine = await call('/api/engine', { headers: AUTH, raw: true });
assert.equal(engine.status, 200);
assert.match(await engine.text(), /var CommissionEngine/);
step('engine served to signed-in user');

const snap = await call('/api/snapshot', { headers: AUTH, raw: true });
assert.equal(snap.status, 200);
const etag = snap.headers.get('etag');
assert.equal(JSON.parse(await snap.text()).excel.Overdue.length, 2);
const notModified = await call('/api/snapshot', { headers: { ...AUTH, 'If-None-Match': etag }, raw: true });
assert.equal(notModified.status, 304);
step('snapshot streams gzip and answers 304 when unchanged');

const approvals = (await call('/api/approvals', { headers: AUTH })).data;
assert.deepEqual(approvals.rows, [['IV999', 'PK', 'Approved', 'A001', '01/10/2026 08:00:00', '', '', '', '']]);
step('approvals listed');

const bill = { docuNo: 'IV003', branch: 'BK', docuDate: '07/10/2026', custName: 'ลูกค้า C', empName: 'สมหญิง', period: '2026-10', recpNo: '', recpDate: '', amnt: 8000, delivDate: '' };
const denied = await call('/api/overdue/save', { method: 'POST', headers: AUTH, body: { items: [{ docuNo: 'IV003', branch: 'BK', remark: 'x', bill }] } });
assert.equal(denied.status, 400);
step('approver cannot edit remark (edit right needed)');
const saved = await call('/api/overdue/save', { method: 'POST', headers: AUTH, body: { items: [{ docuNo: 'IV003', branch: 'BK', status: 'Approved', bill }] } });
assert.equal(saved.data.success, true, JSON.stringify(saved));
assert.equal(saved.data.rows[0].status, 'Approved');
assert.equal(saved.data.rows[0].approvedBy, 'A001');
assert.match(saved.data.rows[0].approvedDate, /^\d{2}\/\d{2}\/\d{4} \d{2}:\d{2}:\d{2}$/);
step('approver approved the bill: ' + saved.data.rows[0].approvedDate);

const acc = (await call('/api/login', { method: 'POST', body: { empId: 'ACC', password: 'account-pass' } })).data;
const ACC = { Authorization: 'Bearer ' + acc.sessionToken };
const dated = await call('/api/overdue/save', { method: 'POST', headers: ACC, body: { items: [{ docuNo: 'IV003', branch: 'BK', delivDate: '2026-10-21', remark: 'ส่งแล้ว', bill }] } });
assert.equal(dated.data.rows[0].delivDate, '21/10/2026', JSON.stringify(dated));
const again = await call('/api/overdue/save', { method: 'POST', headers: ACC, body: { items: [{ docuNo: 'IV003', branch: 'BK', delivDate: '2026-10-25', bill }] } });
assert.equal(again.status, 409);
assert.equal((await call('/api/overdue/save', { method: 'POST', headers: ACC, body: { items: [{ docuNo: 'IV003', branch: 'BK', status: 'Pending', bill }] } })).status, 400);
step('account sets delivery date once, cannot change it or approve');

const changes = (await call('/api/sync/approvals?since=1', { headers: SYNC })).data.rows;
assert.equal(changes.length, 1);
assert.equal(changes[0].status, 'Approved');
assert.equal(changes[0].deliv_date, '21/10/2026');
assert.equal(JSON.parse(changes[0].meta).custName, 'ลูกค้า C');
step('changes listed for the sheet mirror (imported rows excluded)');

assert.equal((await call('/api/password', { method: 'POST', headers: ACC, body: { oldPassword: 'nope', newPassword: 'abcdefg' } })).data.success, false);
assert.equal((await call('/api/password', { method: 'POST', headers: ACC, body: { oldPassword: 'account-pass', newPassword: 'new-account-pass' } })).data.success, true);
assert.equal((await call('/api/login', { method: 'POST', body: { empId: 'ACC', password: 'new-account-pass' } })).data.success, true);
step('password change');

await call('/api/logout', { method: 'POST', headers: AUTH, body: {} });
assert.equal((await call('/api/approvals', { headers: AUTH })).status, 401);
step('logout ends the session');

for (let i = 0; i < 8; i++) await call('/api/login', { method: 'POST', body: { empId: 'A001', password: 'bad' } });
const locked = (await call('/api/login', { method: 'POST', body: { empId: 'A001', password: 'approver-pass' } })).data;
assert.match(locked.message, /15 นาที/);
step('repeated wrong passwords lock the id for 15 minutes');

const status = (await call('/api/sync/status', { headers: SYNC })).data;
assert.equal(status.approvals, 2);
step('sync status: ' + JSON.stringify(status.snapshot));
console.log('\nAll end-to-end checks passed.');

// Commission Dashboard API on Cloudflare Workers.
//
// Payroll runs on the Worker. Interactive bill views still use the browser snapshot.
// D1 holds only small, mutable data: users, sessions and approvals (ApproveStatus).

import {runHistory,pushSnapshot} from './history.js';
import engineSource from './generated/engine.txt';

const SESSION_SECONDS = 21600;         // 6 hours, same as the Apps Script version
const PBKDF2_ITERATIONS = 20000;        // kept low enough for the free-plan CPU limit
const LOGIN_WINDOW_MS = 15 * 60 * 1000;
const LOGIN_MAX_FAILURES = 8;
const MAX_SNAPSHOT_BYTES = 25 * 1024 * 1024; // KV value limit
const OVERDUE_STATUSES = ['Pending', 'Approved', 'Not Approve'];
const ROLES = ['admin', 'approver', 'account'];

const encoder = new TextEncoder();

export default {
  async scheduled(event,env) {
    if(event.cron!=='30 15 * * *'||env.HISTORY_CRON!=='enabled')return;
    const summary=await runHistory(env,{op:'run'},'cron',true);
    console.log('Commission_History',JSON.stringify(summary));
  },
  async fetch(request, env, ctx) {
    const url = new URL(request.url);
    if (!url.pathname.startsWith('/api/')) return env.ASSETS.fetch(request);
    try {
      return await route(request, env, url, ctx);
    } catch (error) {
      if (error instanceof HttpError) return fail(error.message, error.status);
      console.error(error && error.stack || error);
      return fail('เกิดข้อผิดพลาดที่ server', 500);
    }
  }
};

async function route(request, env, url, ctx) {
  const { pathname } = url;
  const method = request.method;

  if (pathname === '/api/login' && method === 'POST') return login(request, env);
  if (pathname === '/api/logout' && method === 'POST') return logout(request, env);
  if (pathname === '/api/engine' && method === 'GET') return getEngine(request, env);
  // Older Apps Script snapshots omit Commission-NTS.
  if (pathname === '/api/commission-nts' && method === 'GET') {
    const session = await requireSession(request, env);
    if (!['admin', 'approver'].includes(session.role)) return json({ rows: [] });
    const data = await env.SNAPSHOTS.get('commission-nts-v1', 'json');
    return data ? json(data) : fail('ยังไม่มีข้อมูล Commission-NTS', 503);
  }
  if (pathname === '/api/history' && method === 'POST') {
    const session = await requireSession(request, env);
    if (session.role !== 'approver') return fail('เฉพาะ Approver',403);
    const command=await readJson(request,8192);
    try {
      const result=await runHistory(env,command,session.emp_id);
      if(['save','delete','run'].includes(command.op))ctx.waitUntil(pushSnapshot(env).catch(e=>console.error('pushSnapshot',e)));
      return json(result);
    } catch(error) {
      return fail(error.message,400);
    }
  }
  if (pathname === '/api/snapshot' && method === 'GET') return getSnapshot(request, env);
  if (pathname === '/api/approvals' && method === 'GET') return getApprovals(request, env);
  if (pathname === '/api/overdue/save' && method === 'POST') return saveOverdue(request, env, ctx);
  if (pathname === '/api/password' && method === 'POST') return changePassword(request, env);

  if (pathname.startsWith('/api/sync/')) {
    requireSyncSecret(request, env);
    if (pathname==='/api/sync/history-preview' && method==='POST') {
      const {period}=await readJson(request,512);
      try {
        const result=await runHistory(env,{op:'preview',period},'sync');
        return json({success:true,count:result.count,changed:result.changes.length});
      } catch(error) {
        return fail(error.message,502);
      }
    }
    if (pathname === '/api/sync/snapshot' && method === 'PUT') return putSnapshot(request, env);
    if (pathname === '/api/sync/approvals' && method === 'GET') return listApprovalChanges(env, url);
    if (pathname === '/api/sync/approvals/import' && method === 'POST') return importApprovals(request, env);
    if (pathname === '/api/sync/user' && method === 'POST') return upsertUser(request, env);
    if (pathname === '/api/sync/status' && method === 'GET') return syncStatus(env);
  }
  return fail('ไม่พบ API นี้', 404);
}

// ─── Responses & helpers ─────────────────────────────────────

class HttpError extends Error {
  constructor(status, message) {
    super(message);
    this.status = status;
  }
}

function json(data, status = 200, headers = {}) {
  return new Response(JSON.stringify(data), {
    status,
    headers: { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store', ...headers }
  });
}

function fail(message, status = 400) {
  return json({ success: false, message }, status);
}

async function readJson(request, maxBytes = 2 * 1024 * 1024) {
  const length = Number(request.headers.get('Content-Length') || 0);
  if (length > maxBytes) throw new HttpError(413, 'ข้อมูลที่ส่งมีขนาดใหญ่เกินไป');
  try {
    return await request.json();
  } catch {
    throw new HttpError(400, 'ข้อมูลที่ส่งมาไม่ถูกต้อง');
  }
}

function bearer(request) {
  const header = request.headers.get('Authorization') || '';
  return header.startsWith('Bearer ') ? header.slice(7).trim() : '';
}

function safeEqual(a, b) {
  const x = encoder.encode(String(a));
  const y = encoder.encode(String(b));
  let diff = x.length ^ y.length;
  for (let i = 0; i < Math.max(x.length, y.length); i++) diff |= (x[i] || 0) ^ (y[i] || 0);
  return diff === 0;
}

function requireSyncSecret(request, env) {
  if (!env.SYNC_SECRET || env.SYNC_SECRET.length < 32) {
    throw new HttpError(500, 'ยังไม่ได้ตั้งค่า SYNC_SECRET (อย่างน้อย 32 ตัวอักษร)');
  }
  if (!safeEqual(bearer(request), env.SYNC_SECRET)) throw new HttpError(401, 'Sync secret ไม่ถูกต้อง');
}

// Same rules as normalizeEmpIdKey / normalizeDocNo / normalizeCompany / overdueKey_ in Code.gs.
function normalizeEmpIdKey(value) {
  const id = String(value == null ? '' : value).trim();
  if (/^\d+$/.test(id)) return id.replace(/^0+(?=\d)/, '');
  return id.toUpperCase();
}

function normalizeCode(value) {
  return String(value || '').trim().replace(/\s+/g, '').toUpperCase();
}

function overdueKey(docuNo, branch) {
  return JSON.stringify([normalizeCode(docuNo), normalizeCode(branch)]);
}

function formatInZone(date, timeZone, withTime) {
  const parts = Object.fromEntries(new Intl.DateTimeFormat('en-US', {
    timeZone, year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23'
  }).formatToParts(date).map(part => [part.type, part.value]));
  const day = `${parts.day}/${parts.month}/${parts.year}`;
  return withTime ? `${day} ${parts.hour}:${parts.minute}:${parts.second}` : day;
}

// ─── Passwords ───────────────────────────────────────────────

function toBase64(bytes) {
  let text = '';
  for (const byte of bytes) text += String.fromCharCode(byte);
  return btoa(text);
}

function fromBase64(text) {
  return Uint8Array.from(atob(text), char => char.charCodeAt(0));
}

async function hashPassword(password, saltB64, iterations, pepper) {
  const salt = new Uint8Array([...fromBase64(saltB64), ...encoder.encode(pepper || '')]);
  const key = await crypto.subtle.importKey('raw', encoder.encode(password), 'PBKDF2', false, ['deriveBits']);
  const bits = await crypto.subtle.deriveBits({ name: 'PBKDF2', hash: 'SHA-256', salt, iterations }, key, 256);
  return toBase64(new Uint8Array(bits));
}

async function newPasswordRecord(password, env) {
  if (!env.PASSWORD_PEPPER) throw new HttpError(500, 'ยังไม่ได้ตั้งค่า PASSWORD_PEPPER');
  const salt = toBase64(crypto.getRandomValues(new Uint8Array(16)));
  const hash = await hashPassword(password, salt, PBKDF2_ITERATIONS, env.PASSWORD_PEPPER);
  return { hash, salt, iterations: PBKDF2_ITERATIONS };
}

async function verifyPassword(user, password, env) {
  const hash = await hashPassword(password, user.pw_salt, user.pw_iter, env.PASSWORD_PEPPER);
  return safeEqual(hash, user.pw_hash);
}

// ─── Sessions ────────────────────────────────────────────────

async function requireSession(request, env) {
  const token = bearer(request);
  if (/^[a-f0-9-]{36}$/i.test(token)) {
    const session = await env.DB.prepare(
      'SELECT token, emp_id, role FROM sessions WHERE token = ? AND expires_at > ?'
    ).bind(token, Date.now()).first();
    if (session) return session;
  }
  throw new HttpError(401, 'เซสชันหมดอายุ กรุณาเข้าสู่ระบบใหม่');
}

function overduePermissions(env, empId, role) {
  const fullAccess = String(env.OVERDUE_FULL_ACCESS_IDS || '').split(',')
    .map(normalizeEmpIdKey).filter(Boolean);
  const allActions = fullAccess.includes(normalizeEmpIdKey(empId));
  return { edit: allActions || role === 'account', approve: allActions || role === 'approver' };
}

// Mirrors buildRoleLoginResult in Code.gs.
function roleLoginResult(empId, role) {
  const isAdmin = role === 'admin';
  const isApproverRole = role === 'approver';
  const isAccount = role === 'account';
  return {
    success: true,
    empId,
    role,
    isAdmin,
    isApprover: isApproverRole || isAdmin,
    isAccount,
    canSeeAll: isApproverRole || isAdmin,
    canApprove: isApproverRole || isAdmin || isAccount,
    canManageEmpRate: isApproverRole || isAdmin,
    loginType: role,
    visibleIds: [],
    passwordChanged: true,
    requirePasswordChangeReminder: false
  };
}

async function login(request, env) {
  const body = await readJson(request, 4096);
  const idRaw = String(body.empId ?? '').trim();
  const idUpper = idRaw.toUpperCase();
  const password = String(body.password ?? '');
  if (!idRaw) return json({ success: false, message: 'กรุณาใส่รหัสพนักงาน' });

  const now = Date.now();
  const attempts = await env.DB.prepare(
    'SELECT failures, window_start FROM login_attempts WHERE emp_key = ?'
  ).bind(idUpper).first();
  if (attempts && now - attempts.window_start < LOGIN_WINDOW_MS && attempts.failures >= LOGIN_MAX_FAILURES) {
    return json({ success: false, message: 'ใส่รหัสผ่านผิดหลายครั้ง กรุณารอ 15 นาทีแล้วลองใหม่' });
  }

  const user = await env.DB.prepare(
    'SELECT emp_id, role, pw_hash, pw_salt, pw_iter FROM users WHERE emp_id IN (?, ?) ORDER BY emp_id = ? DESC LIMIT 1'
  ).bind(idRaw, idUpper, idRaw).first();

  if (!user || !(await verifyPassword(user, password, env))) {
    const fresh = !attempts || now - attempts.window_start >= LOGIN_WINDOW_MS;
    await env.DB.prepare(
      'INSERT INTO login_attempts (emp_key, failures, window_start) VALUES (?, 1, ?) ' +
      'ON CONFLICT (emp_key) DO UPDATE SET failures = CASE WHEN ? THEN 1 ELSE failures + 1 END, ' +
      'window_start = CASE WHEN ? THEN excluded.window_start ELSE window_start END'
    ).bind(idUpper, now, fresh ? 1 : 0, fresh ? 1 : 0).run();
    return json({ success: false, message: user ? 'รหัสผ่านไม่ถูกต้อง' : 'ไม่พบรหัสผู้ใช้งาน' });
  }

  const token = crypto.randomUUID();
  await env.DB.batch([
    env.DB.prepare('DELETE FROM login_attempts WHERE emp_key = ?').bind(idUpper),
    env.DB.prepare('DELETE FROM sessions WHERE expires_at <= ?').bind(now),
    env.DB.prepare('INSERT INTO sessions (token, emp_id, role, expires_at) VALUES (?, ?, ?, ?)')
      .bind(token, user.emp_id, user.role, now + SESSION_SECONDS * 1000)
  ]);

  return json({
    ...roleLoginResult(user.emp_id, user.role),
    sessionToken: token,
    overduePermissions: overduePermissions(env, user.emp_id, user.role)
  });
}

async function logout(request, env) {
  const token = bearer(request);
  if (token) await env.DB.prepare('DELETE FROM sessions WHERE token = ?').bind(token).run();
  return json({ success: true });
}

async function changePassword(request, env) {
  const session = await requireSession(request, env);
  const body = await readJson(request, 4096);
  const oldPassword = String(body.oldPassword ?? '');
  const newPassword = String(body.newPassword ?? '');
  const user = await env.DB.prepare(
    'SELECT emp_id, role, pw_hash, pw_salt, pw_iter FROM users WHERE emp_id = ?'
  ).bind(session.emp_id).first();
  if (!user) throw new HttpError(401, 'เซสชันหมดอายุ กรุณาเข้าสู่ระบบใหม่');
  if (!(await verifyPassword(user, oldPassword, env))) {
    return json({ success: false, message: 'รหัสผ่านปัจจุบันไม่ถูกต้อง' });
  }
  if (newPassword.length < 6) return json({ success: false, message: 'รหัสผ่านใหม่ต้องมีอย่างน้อย 6 ตัวอักษร' });
  const record = await newPasswordRecord(newPassword, env);
  await env.DB.batch([
    env.DB.prepare('UPDATE users SET pw_hash = ?, pw_salt = ?, pw_iter = ?, updated_at = ? WHERE emp_id = ?')
      .bind(record.hash, record.salt, record.iterations, Date.now(), user.emp_id),
    env.DB.prepare('DELETE FROM sessions WHERE emp_id = ? AND token <> ?').bind(user.emp_id, session.token)
  ]);
  return json({ success: true, message: 'เปลี่ยนรหัสผ่านสำเร็จ' });
}

// ─── Data for the browser ────────────────────────────────────

async function getEngine(request, env) {
  await requireSession(request, env);
  return new Response(engineSource, {
    headers: { 'Content-Type': 'text/javascript; charset=utf-8', 'Cache-Control': 'no-store' }
  });
}

async function getSnapshot(request, env) {
  await requireSession(request, env);
  const { value, metadata } = await env.SNAPSHOTS.getWithMetadata('snapshot', { type: 'stream' });
  if (!value) return fail('ยังไม่มีข้อมูลบน Cloudflare กรุณารัน syncNow ใน Apps Script ก่อน', 404);
  const etag = `"${metadata && metadata.version || '0'}"`;
  const cacheHeaders = { ETag: etag, 'Cache-Control': 'private, no-cache' };
  const ifNoneMatch = (request.headers.get('If-None-Match') || '').replace(/^W\//, '');
  if (ifNoneMatch === etag) {
    await value.cancel();
    return new Response(null, { status: 304, headers: cacheHeaders });
  }
  // The stored bytes are already gzip; pass them through without re-encoding.
  return new Response(value, {
    headers: {
      ...cacheHeaders,
      'Content-Type': 'application/json; charset=utf-8',
      'Content-Encoding': 'gzip',
      'X-Snapshot-Generated-At': String(metadata && metadata.generatedAt || '')
    },
    encodeBody: 'manual'
  });
}

const APPROVAL_COLUMNS = 'docu_no, branch, status, approved_by, approved_date, deliv_date, remark, recp_no, recp_date';

async function getApprovals(request, env) {
  await requireSession(request, env);
  const rows = await env.DB.prepare(`SELECT ${APPROVAL_COLUMNS} FROM approvals`).raw();
  return json({ rows });
}

// Same validation and update rules as saveOverdueChanges in Code.gs. The browser checks
// that each bill is in the Overdue list and sends the bill details used for new rows.
async function saveOverdue(request, env, ctx) {
  const session = await requireSession(request, env);
  const rights = overduePermissions(env, session.emp_id, session.role);
  if (!rights.edit && !rights.approve) throw new HttpError(403, 'ไม่มีสิทธิ์แก้ไขรายการ Overdue');
  const body = await readJson(request);
  const items = body.items;
  if (!Array.isArray(items) || !items.length) throw new HttpError(400, 'ไม่มีรายการที่ต้องบันทึก');
  if (items.length > 1000) throw new HttpError(400, 'บันทึกได้ครั้งละไม่เกิน 1,000 รายการ');

  const keys = new Set();
  const changes = items.map(item => {
    if (!item || typeof item !== 'object' || !item.bill || typeof item.bill !== 'object') {
      throw new HttpError(400, 'รายการไม่ถูกต้อง');
    }
    const bill = item.bill;
    const key = overdueKey(item.docuNo, item.branch);
    if (!normalizeCode(bill.docuNo) || !normalizeCode(bill.branch) || overdueKey(bill.docuNo, bill.branch) !== key) {
      throw new HttpError(400, 'ไม่พบบิล Overdue ในรายการที่เข้าถึงได้');
    }
    if (keys.has(key)) throw new HttpError(400, 'พบเลขที่บิลและสาขาซ้ำในรายการที่ต้องบันทึก');
    keys.add(key);
    const patch = {};
    for (const field of Object.keys(item)) {
      if (field === 'docuNo' || field === 'branch' || field === 'bill') continue;
      if (field === 'status' && rights.approve && OVERDUE_STATUSES.includes(item.status)) patch.status = item.status;
      else if (field === 'delivDate' && rights.edit && typeof item.delivDate === 'string') {
        patch.delivDate = parseDeliveryDate(item.delivDate);
      } else if (field === 'remark' && rights.edit && typeof item.remark === 'string') {
        patch.remark = item.remark.slice(0, 5000);
      } else throw new HttpError(400, 'ข้อมูลไม่ถูกต้องหรือไม่มีสิทธิ์แก้ไขช่องนี้');
    }
    if (!Object.keys(patch).length) throw new HttpError(400, 'ไม่มีข้อมูลที่ต้องบันทึก');
    return { key, bill, patch };
  });

  const { results: existingRows } = await env.DB.prepare(
    'SELECT * FROM approvals WHERE key IN (SELECT value FROM json_each(?))'
  ).bind(JSON.stringify([...keys])).all();
  const existing = new Map(existingRows.map(row => [row.key, row]));

  const now = Date.now();
  const nowText = formatInZone(new Date(now), env.TZ_NAME || 'Asia/Bangkok', true);
  const writes = [];
  const saved = changes.map(({ key, bill, patch }) => {
    const current = existing.get(key);
    const row = current ? { ...current } : {
      key,
      docu_no: text(bill.docuNo).trim(),
      branch: text(bill.branch).trim(),
      status: 'Pending',
      approved_by: '',
      approved_date: '',
      deliv_date: '',
      remark: '',
      recp_no: text(bill.recpNo),
      recp_date: text(bill.recpDate),
      meta: JSON.stringify({
        docuDate: text(bill.docuDate), custName: text(bill.custName), empName: text(bill.empName),
        period: text(bill.period), amnt: Number(bill.amnt) || 0
      })
    };
    const savedDate = row.deliv_date;
    const accountDate = session.role === 'account' ? (savedDate || text(bill.delivDate)) : '';
    if (accountDate && patch.delivDate !== undefined && patch.delivDate !== accountDate) {
      throw new HttpError(409, 'บิล ' + row.docu_no + ' มีวันที่ส่งของแล้ว กรุณาโหลดรายการใหม่');
    }
    let changed = !current;
    if (patch.status !== undefined && patch.status !== (row.status || 'Pending')) {
      row.status = patch.status;
      row.approved_by = patch.status === 'Pending' ? '' : session.emp_id;
      row.approved_date = patch.status === 'Pending' ? '' : nowText;
      changed = true;
    }
    if (!accountDate && patch.delivDate !== undefined && patch.delivDate !== savedDate) {
      row.deliv_date = patch.delivDate;
      changed = true;
    }
    if (patch.remark !== undefined && patch.remark !== row.remark) {
      row.remark = patch.remark;
      changed = true;
    }
    if (changed) {
      row.updated_at = now;
      writes.push(row);
    }
    return {
      docuNo: row.docu_no, branch: row.branch,
      status: row.status || 'Pending',
      approvedBy: row.approved_by,
      approvedDate: row.approved_date,
      delivDate: row.deliv_date || accountDate,
      remark: row.remark
    };
  });

  if (writes.length) {
    await upsertApprovalRows(env, writes);
    if (ctx) ctx.waitUntil(notifyAppsScript(env));
  }
  return json({
    success: true,
    rows: saved,
    records: writes.map(row => [row.docu_no, row.branch, row.status, row.approved_by, row.approved_date,
      row.deliv_date, row.remark, row.recp_no, row.recp_date])
  });
}

// Ask the Apps Script web app (doPost in Sync.gs) to copy new approvals into the
// ApproveStatus sheet right away. The 10-minute trigger still catches anything missed.
async function notifyAppsScript(env) {
  if (!env.APPS_SCRIPT_URL || !env.SYNC_SECRET) return;
  try {
    await fetch(env.APPS_SCRIPT_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ action: 'mirrorApprovals', secret: env.SYNC_SECRET }),
      redirect: 'manual'
    });
  } catch (error) {
    console.error('notifyAppsScript: ' + (error && error.message || error));
  }
}

function text(value) {
  return value == null ? '' : String(value);
}

function parseDeliveryDate(value) {
  if (value === '') return '';
  const parts = /^(\d{4})-(\d{2})-(\d{2})$/.exec(value);
  if (parts) {
    const [year, month, day] = parts.slice(1).map(Number);
    const date = new Date(Date.UTC(year, month - 1, day));
    if (date.getUTCFullYear() === year && date.getUTCMonth() === month - 1 && date.getUTCDate() === day) {
      return `${parts[3]}/${parts[2]}/${parts[1]}`;
    }
  }
  throw new HttpError(400, 'วันที่ส่งของไม่ถูกต้อง');
}

// One statement for many rows (the free plan allows 50 D1 queries per request).
async function upsertApprovalRows(env, rows) {
  const columns = ['key', 'docu_no', 'branch', 'status', 'approved_by', 'approved_date', 'deliv_date',
    'remark', 'recp_no', 'recp_date', 'meta', 'updated_at'];
  const select = columns.map(column => `json_extract(value, '$.${column}')`).join(', ');
  const statements = [];
  for (let i = 0; i < rows.length; i += 500) {
    const chunk = rows.slice(i, i + 500).map(row => Object.fromEntries(columns.map(column => [column, row[column] ?? null])));
    statements.push(env.DB.prepare(
      `INSERT OR REPLACE INTO approvals (${columns.join(', ')}) SELECT ${select} FROM json_each(?)`
    ).bind(JSON.stringify(chunk)));
  }
  await env.DB.batch(statements);
}

// ─── Sync endpoints (called by Apps Script with SYNC_SECRET) ─

async function putSnapshot(request, env) {
  const bytes = new Uint8Array(await request.arrayBuffer());
  if (bytes.length < 20 || bytes[0] !== 0x1f || bytes[1] !== 0x8b) throw new HttpError(400, 'ข้อมูลต้องเป็น gzip');
  if (bytes.length > MAX_SNAPSHOT_BYTES) throw new HttpError(413, 'Snapshot ใหญ่เกิน 25MB');
  const version = Date.now().toString(36) + '-' + crypto.randomUUID().slice(0, 8);
  const generatedAt = Number(request.headers.get('X-Generated-At')) || Date.now();
  await env.SNAPSHOTS.put('snapshot', bytes, { metadata: { version, generatedAt, size: bytes.length } });
  return json({ success: true, version, size: bytes.length });
}

async function syncStatus(env) {
  const { metadata } = await env.SNAPSHOTS.getWithMetadata('snapshot', { type: 'stream' })
    .then(async result => {
      if (result.value) await result.value.cancel();
      return result;
    });
  const users = await env.DB.prepare('SELECT emp_id, role FROM users ORDER BY role, emp_id').all();
  const approvals = await env.DB.prepare('SELECT COUNT(*) AS count FROM approvals').first();
  return json({ success: true, snapshot: metadata || null, users: users.results, approvals: approvals.count });
}

async function listApprovalChanges(env, url) {
  const since = Math.max(1, Number(url.searchParams.get('since')) || 1);
  const { results } = await env.DB.prepare(
    'SELECT * FROM approvals WHERE updated_at >= ? ORDER BY updated_at LIMIT 2000'
  ).bind(since).all();
  return json({ success: true, rows: results });
}

async function importApprovals(request, env) {
  const body = await readJson(request, 4 * 1024 * 1024);
  if (!Array.isArray(body.rows)) throw new HttpError(400, 'rows ต้องเป็น array');
  if (body.reset === true) await env.DB.prepare('DELETE FROM approvals').run();
  const rows = body.rows.map(item => {
    const docuNo = text(item.docuNo).trim();
    if (!docuNo) return null;
    return {
      key: overdueKey(docuNo, item.branch),
      docu_no: docuNo,
      branch: text(item.branch).trim(),
      status: text(item.status),
      approved_by: text(item.approvedBy),
      approved_date: text(item.approvedDate),
      deliv_date: text(item.delivDate),
      remark: text(item.remark),
      recp_no: text(item.recpNo),
      recp_date: text(item.recpDate),
      meta: null,
      updated_at: 0
    };
  }).filter(Boolean);
  if (rows.length) await upsertApprovalRows(env, rows);
  return json({ success: true, imported: rows.length });
}

async function upsertUser(request, env) {
  const body = await readJson(request, 4096);
  const empId = String(body.empId ?? '').trim();
  const role = String(body.role ?? '');
  if (!empId) throw new HttpError(400, 'ต้องระบุ empId');
  if (body.remove === true) {
    await env.DB.batch([
      env.DB.prepare('DELETE FROM users WHERE emp_id = ?').bind(empId),
      env.DB.prepare('DELETE FROM sessions WHERE emp_id = ?').bind(empId)
    ]);
    return json({ success: true, removed: empId });
  }
  if (!ROLES.includes(role)) throw new HttpError(400, 'role ต้องเป็น admin, approver หรือ account');
  const password = String(body.password ?? '');
  if (!password) throw new HttpError(400, 'ต้องระบุรหัสผ่าน');
  const record = await newPasswordRecord(password, env);
  await env.DB.prepare(
    'INSERT INTO users (emp_id, role, pw_hash, pw_salt, pw_iter, updated_at) VALUES (?, ?, ?, ?, ?, ?) ' +
    'ON CONFLICT (emp_id) DO UPDATE SET role = excluded.role, pw_hash = excluded.pw_hash, ' +
    'pw_salt = excluded.pw_salt, pw_iter = excluded.pw_iter, updated_at = excluded.updated_at'
  ).bind(empId, role, record.hash, record.salt, record.iterations, Date.now()).run();
  return json({ success: true, empId, role });
}

// ============================================================
// Cloudflare sync — add this file to the existing Apps Script project (next to Code.gs).
//
// 1. Script Properties (Project Settings > Script Properties):
//      CF_BASE_URL     e.g. https://commission-dashboard.<your-subdomain>.workers.dev
//      CF_SYNC_SECRET  the same value as the Worker secret SYNC_SECRET
// 2. Run once, in this order:
//      syncNow()                       upload the data snapshot
//      migrateUsersToCloudflare()      copy Admin / Approver / Account logins (passwords are hashed by the Worker)
//      migrateApprovalsToCloudflare()  copy the ApproveStatus sheet into D1
//      setupCloudflareSync()           every 10 minutes: re-upload when the sources change,
//                                      and copy approvals saved on the web back into ApproveStatus
// ============================================================

const CF_SYNC_EVERY_MINUTES = 10;
const CF_SNAPSHOT_MAX_BYTES = 25 * 1024 * 1024;
// The incentive workbook read by getIncentiveData in Code.gs (keep the two ids the same).
const CF_INCENTIVE_EXCEL_ID = '138Qp3LplJ1zz2ZiJvBqy7_qJ-dVo3VWE';
const CF_INCENTIVE_SHEETS = ['Incentive', 'Detail_Incentive', 'Incentive Smallware', 'Detail_Smallware'];

function cfConfig_() {
  const props = PropertiesService.getScriptProperties();
  const baseUrl = String(props.getProperty('CF_BASE_URL') || '').replace(/\/+$/, '');
  const secret = String(props.getProperty('CF_SYNC_SECRET') || '');
  if (!/^https:\/\//.test(baseUrl)) throw new Error('ตั้งค่า Script Property CF_BASE_URL ก่อน (ขึ้นต้นด้วย https://)');
  if (secret.length < 32) throw new Error('ตั้งค่า Script Property CF_SYNC_SECRET ก่อน (อย่างน้อย 32 ตัวอักษร)');
  return {baseUrl, secret};
}

function cfFetch_(path, options) {
  const {baseUrl, secret} = cfConfig_();
  const request = Object.assign({muteHttpExceptions: true}, options || {});
  request.headers = Object.assign({}, (options && options.headers) || {}, {Authorization: 'Bearer ' + secret});
  const response = UrlFetchApp.fetch(baseUrl + path, request);
  const code = response.getResponseCode();
  let body = null;
  try { body = JSON.parse(response.getContentText()); } catch (e) { body = null; }
  if (code < 200 || code >= 300) {
    throw new Error('Cloudflare ' + path + ' ตอบกลับ ' + code + ': ' + ((body && body.message) || response.getContentText().slice(0, 300)));
  }
  return body;
}

function cfJson_(path, payload) {
  return cfFetch_(path, {method: 'post', contentType: 'application/json', payload: JSON.stringify(payload)});
}

// ─── Snapshot ────────────────────────────────────────────────

function syncNow() {
  const result = cfPushSnapshot_(true);
  Logger.log(JSON.stringify(result));
  return result;
}

function setupCloudflareSync() {
  ScriptApp.getProjectTriggers()
    .filter(trigger => trigger.getHandlerFunction() === 'cloudflareSyncTick')
    .forEach(trigger => ScriptApp.deleteTrigger(trigger));
  ScriptApp.newTrigger('cloudflareSyncTick').timeBased().everyMinutes(CF_SYNC_EVERY_MINUTES).create();
  Logger.log('ตั้ง trigger cloudflareSyncTick ทุก ' + CF_SYNC_EVERY_MINUTES + ' นาทีแล้ว');
}

function cloudflareSyncTick() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    const errors = [];
    try { cfPushSnapshot_(false); } catch (e) { errors.push('snapshot: ' + e.message); }
    try { cfMirrorApprovalsToSheet_(); } catch (e) { errors.push('approvals: ' + e.message); }
    if (errors.length) throw new Error(errors.join(' | '));
  } finally {
    lock.releaseLock();
  }
}

// A cheap fingerprint of every source, so unchanged data is not uploaded again.
function cfSourceRevision_() {
  const empRate = getOrCreateEmpRateSheet().getDataRange().getValues();
  const empRateHash = Utilities.base64Encode(Utilities.computeDigest(
    Utilities.DigestAlgorithm.MD5, JSON.stringify(empRate)));
  return [
    SHEET_NTS,
    DriveApp.getFileById(COMMISSION_EXCEL_ID).getLastUpdated().getTime(),
    DriveApp.getFileById(CF_INCENTIVE_EXCEL_ID).getLastUpdated().getTime(),
    DriveApp.getFileById(BILL_SPREADSHEET_ID).getLastUpdated().getTime(),
    DriveApp.getFileById(COMMISSION_HISTORY_ID).getLastUpdated().getTime(),
    empRateHash,
    Session.getScriptTimeZone()
  ].join('|');
}

function cfPushSnapshot_(force) {
  const props = PropertiesService.getScriptProperties();
  const revision = cfSourceRevision_();
  if (!force && props.getProperty('CF_LAST_REVISION') === revision) return {skipped: true};

  const started = Date.now();
  const json = JSON.stringify(cfBuildSnapshot_(), function(cellKey, value) {
    const cell = this[cellKey];
    return cell instanceof Date ? {excelDate: cell.getTime()} : value;
  });
  const gz = Utilities.gzip(Utilities.newBlob(json, 'application/json'));
  const bytes = gz.getBytes();
  if (bytes.length > CF_SNAPSHOT_MAX_BYTES) {
    throw new Error('Snapshot หลังบีบอัดมีขนาด ' + bytes.length + ' bytes เกินขีดจำกัด 25MB ของ Cloudflare KV');
  }
  const result = cfFetch_('/api/sync/snapshot', {
    method: 'put',
    contentType: 'application/octet-stream',
    payload: bytes,
    headers: {'X-Generated-At': String(Date.now())}
  });
  props.setProperty('CF_LAST_REVISION', revision);
  return {uploaded: true, version: result.version, jsonChars: json.length, gzipBytes: bytes.length, ms: Date.now() - started};
}

function cfBuildSnapshot_() {
  const excel = {};
  [SHEET_REPORT, SHEET_DETAIL, SHEET_OVERDUE, SHEET_NTS].forEach(name => { excel[name] = commissionExcelRows_(name); });
  const incentiveBook = readDashboardWorkbook_(DriveApp.getFileById(CF_INCENTIVE_EXCEL_ID));
  const incentive = {};
  CF_INCENTIVE_SHEETS.forEach(name => { incentive[name] = commissionExcelRows_(name, Infinity, incentiveBook); });

  const historySheet = SpreadsheetApp.openById(COMMISSION_HISTORY_ID).getSheetByName('Commission_History');
  return {
    format: 1,
    generatedAt: Date.now(),
    tz: Session.getScriptTimeZone(),
    excel,
    incentive,
    incentiveFileId: CF_INCENTIVE_EXCEL_ID,
    sheets: {
      EmpRate: getOrCreateEmpRateSheet().getDataRange().getValues(),
      Bills: cfBillsForOverdue_(excel[SHEET_OVERDUE], BILL_SHEET_NAME),
      BillsArchive: cfBillsForOverdue_(excel[SHEET_OVERDUE], BILL_ARCHIVE_SHEET_NAME),
      Commission_History: historySheet ? historySheet.getDataRange().getDisplayValues().map(row=>row.slice(0,23)) : []
    }
  };
}

// Delivery dates are only looked up for Overdue bills: keep docuno (B), company (E)
// and senddate_actual (U) for those bills only, from Bills or its Archive sheet.
function cfBillsForOverdue_(overdueRows, sheetName) {
  const headers = (overdueRows[0] || []).map(h => String(h).trim());
  const docIdx = headers.indexOf('DocuNo');
  const wanted = new Set();
  overdueRows.slice(1).forEach(row => {
    const docNo = row && normalizeDocNo(row[docIdx]);
    if (docNo) wanted.add(docNo);
  });
  const sheet = SpreadsheetApp.openById(BILL_SPREADSHEET_ID).getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 2, sheet.getLastRow() - 1, 20).getValues()
    .filter(row => wanted.has(normalizeDocNo(row[0])) && row[19] !== '' && row[19] !== null)
    .map(row => [row[0], row[3], row[19]]);
}

// ─── One-time migration ──────────────────────────────────────

function migrateUsersToCloudflare() {
  const users = [];
  Object.entries(getRolePasswordMap_(ADMIN_USERS, 'ADMIN_PW_OVERRIDES'))
    .forEach(([empId, password]) => users.push({empId, role: 'admin', password}));
  Object.entries(getApprovers_())
    .forEach(([empId, password]) => users.push({empId, role: 'approver', password}));
  Object.entries(getRolePasswordMap_(ACCOUNT_USERS, 'ACCOUNT_PW_OVERRIDES'))
    .forEach(([empId, password]) => users.push({empId, role: 'account', password}));
  users.forEach(user => cfJson_('/api/sync/user', user));
  Logger.log('ย้ายผู้ใช้แล้ว: ' + users.map(user => user.empId + ' (' + user.role + ')').join(', '));
}

// Add, change the password of, or remove a sign-in on Cloudflare.
// Example: cfSetUser('ACC', 'account', 'new-password')   cfRemoveUser('A001')
function cfSetUser(empId, role, password) {
  return cfJson_('/api/sync/user', {empId, role, password});
}

function cfRemoveUser(empId) {
  return cfJson_('/api/sync/user', {empId, remove: true});
}

function migrateApprovalsToCloudflare() {
  const data = getApproveSheet_().getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim());
  const col = name => headers.indexOf(name);
  const idx = {
    docuNo: col('DocuNo'), branch: col('สาขา'), status: col('Approved'), approvedBy: col('ApprovedBy'),
    approvedDate: col('Approved Date'), delivDate: col('วันที่ส่งของ'), remark: col('Remark'),
    recpNo: col('RecpNo'), recpDate: col('RecpDate')
  };
  if ([idx.docuNo, idx.branch, idx.status].some(i => i < 0)) {
    throw new Error('ApproveStatus ต้องมีคอลัมน์ DocuNo, สาขา และ Approved');
  }
  const value = (row, i) => i >= 0 ? row[i] : '';
  // Values are stored exactly as getApproveMap_ in Code.gs reads them.
  const rows = data.slice(1).map(row => ({
    docuNo: String(value(row, idx.docuNo) || '').trim(),
    branch: String(value(row, idx.branch) || '').trim(),
    status: String(value(row, idx.status) || ''),
    approvedBy: String(value(row, idx.approvedBy) || ''),
    approvedDate: formatDateTime(value(row, idx.approvedDate)),
    delivDate: formatDate(value(row, idx.delivDate)),
    remark: String(value(row, idx.remark) || ''),
    recpNo: String(value(row, idx.recpNo) || ''),
    recpDate: formatDate(value(row, idx.recpDate))
  })).filter(row => row.docuNo);

  const batch = 400;
  for (let i = 0; i < rows.length; i += batch) {
    cfJson_('/api/sync/approvals/import', {reset: i === 0, rows: rows.slice(i, i + batch)});
  }
  PropertiesService.getScriptProperties().setProperty('CF_APPROVALS_SINCE', '1');
  PropertiesService.getScriptProperties().deleteProperty('CF_APPROVALS_SEEN');
  Logger.log('ย้าย ApproveStatus แล้ว ' + rows.length + ' แถว');
}

// ─── Mirror approvals saved on the web back to the ApproveStatus sheet ─

function cfParseSheetDate_(text, pattern) {
  if (!text) return '';
  try {
    return Utilities.parseDate(text, Session.getScriptTimeZone(), pattern);
  } catch (e) {
    return text;
  }
}

function cfMirrorApprovalsToSheet_() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('CF_APPROVALS_SINCE')) return; // migration has not run yet
  const since = Number(props.getProperty('CF_APPROVALS_SINCE')) || 1;
  // Rows saved in the same millisecond as the last mirrored row are fetched again
  // (updated_at >= since); skip the ones already written.
  const seen = new Set(JSON.parse(props.getProperty('CF_APPROVALS_SEEN') || '[]'));
  const changes = (cfFetch_('/api/sync/approvals?since=' + since, {method: 'get'}).rows || [])
    .filter(change => !(Number(change.updated_at) === since && seen.has(change.key)));
  if (!changes.length) return;

  const sheet = getApproveSheet_();
  const data = sheet.getDataRange().getValues();
  const index = Object.fromEntries(data[0].map((header, i) => [String(header).trim(), i]));
  const width = data[0].length;
  const rowsByKey = new Map();
  data.slice(1).forEach((row, offset) => rowsByKey.set(overdueKey_(row[index.DocuNo], row[index['สาขา']]), offset + 2));

  const set = (row, header, value) => { if (index[header] !== undefined) row[index[header]] = overdueSheetValue_(value); };
  const additions = [];
  let maxUpdated = since;
  changes.forEach(change => {
    maxUpdated = Math.max(maxUpdated, Number(change.updated_at) || 0);
    const number = rowsByKey.get(change.key);
    const row = number ? data[number - 1].slice() : Array(width).fill('');
    if (!number) {
      const meta = JSON.parse(change.meta || '{}');
      set(row, 'DocuNo', change.docu_no);
      set(row, 'DocuDate', meta.docuDate || '');
      set(row, 'ชื่อลูกค้า', meta.custName || '');
      set(row, 'ชื่อพนักงาน', meta.empName || '');
      set(row, 'สาขา', change.branch);
      set(row, 'งวดคิดคอม', meta.period || '');
      set(row, 'RecpNo', change.recp_no);
      set(row, 'RecpDate', change.recp_date);
      set(row, 'ยอดสุทธิ', meta.amnt || 0);
    }
    set(row, 'Approved', change.status || 'Pending');
    set(row, 'ApprovedBy', change.approved_by);
    set(row, 'Approved Date', cfParseSheetDate_(change.approved_date, 'dd/MM/yyyy HH:mm:ss'));
    set(row, 'วันที่ส่งของ', cfParseSheetDate_(change.deliv_date, 'dd/MM/yyyy'));
    set(row, 'Remark', change.remark);
    if (number) {
      sheet.getRange(number, 1, 1, width).setValues([row]);
      data[number - 1] = row;
    } else {
      additions.push(row);
      rowsByKey.set(change.key, data.length + additions.length);
    }
  });
  if (additions.length) sheet.getRange(sheet.getLastRow() + 1, 1, additions.length, width).setValues(additions);
  const bodyRows = sheet.getLastRow() - 1;
  if (bodyRows > 0 && index['วันที่ส่งของ'] !== undefined) {
    sheet.getRange(2, index['วันที่ส่งของ'] + 1, bodyRows, 1).setNumberFormat('dd/MM/yyyy');
  }
  if (bodyRows > 0 && index['Approved Date'] !== undefined) {
    sheet.getRange(2, index['Approved Date'] + 1, bodyRows, 1).setNumberFormat('dd/MM/yyyy HH:mm:ss');
  }
  SpreadsheetApp.flush();
  const seenNow = changes.filter(change => Number(change.updated_at) === maxUpdated).map(change => change.key);
  if (maxUpdated === since) seen.forEach(key => seenNow.push(key));
  props.setProperty('CF_APPROVALS_SINCE', String(maxUpdated));
  props.setProperty('CF_APPROVALS_SEEN', JSON.stringify([...new Set(seenNow)]));
}

// Called by the Worker right after an approval is saved on the web, so the
// ApproveStatus sheet updates within seconds instead of waiting for the trigger.
// Needs the web app deployed (Execute as: Me, Who has access: Anyone).
function doPost(e) {
  const reply = data => ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
  let body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { body = {}; }
  const secret = String(PropertiesService.getScriptProperties().getProperty('CF_SYNC_SECRET') || '');
  if (!secret || body.secret !== secret) return reply({success: false, message: 'unauthorized'});
  if (body.action==='historyRead' || body.action==='historyWrite') {
    try {
      return reply({protocol:4,success:true,...CHI_exchange_(body)});
    } catch(err) {
      console.error(err.message);
      return reply({protocol:4,success:false,message:err.message});
    }
  }
  // Sent by the Worker after a customer deduction is saved: upload the snapshot now.
  if (body.action === 'pushSnapshot') {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) return reply({success: false, message: 'busy'});
    try {
      return reply({success: true, result: cfPushSnapshot_(true)});
    } catch (err) {
      console.error('doPost pushSnapshot: ' + err.message);
      return reply({success: false, message: err.message});
    } finally {
      lock.releaseLock();
    }
  }
  if (body.action !== 'mirrorApprovals') return reply({success: false, message: 'unknown action'});

  const lock = LockService.getScriptLock();
  // If a sync is already running, the next push or the 10-minute trigger picks this change up.
  if (!lock.tryLock(20000)) return reply({success: false, message: 'busy'});
  try {
    cfMirrorApprovalsToSheet_();
    return reply({success: true});
  } catch (err) {
    console.error('doPost mirrorApprovals: ' + err.message);
    return reply({success: false, message: err.message});
  } finally {
    lock.releaseLock();
  }
}

// Run this once by hand to copy web approvals into ApproveStatus immediately.
function syncApprovalsNow() {
  cfMirrorApprovalsToSheet_();
  Logger.log('คัดลอกสถานะอนุมัติลงชีต ApproveStatus แล้ว');
}

function cfStatus() {
  const status = cfFetch_('/api/sync/status', {method: 'get'});
  Logger.log(JSON.stringify(status, null, 2));
  return status;
}

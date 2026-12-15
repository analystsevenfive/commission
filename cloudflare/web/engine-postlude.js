// ─── Code.gs ends above. Browser-side replacements follow ────────────────
// Declarations here replace the Code.gs functions of the same name.

// The Excel rows come from the snapshot instead of parsing the .xlsx files.
// snapshot.excel = commission workbook, snapshot.incentive = incentive workbook.
function readDashboardWorkbook_(file) {
  var id = file && file.__fileId;
  var snapshot = __engine.snapshot || {};
  if (id === COMMISSION_EXCEL_ID) return { source: 'excel' };
  // Snapshots from the earlier Sync.gs have incentive rows but no incentiveFileId.
  if (snapshot.incentive && (id === snapshot.incentiveFileId || !snapshot.incentiveFileId)) return { source: 'incentive' };
  throw new Error('ไฟล์ Excel ' + id + ' ไม่อยู่ในข้อมูลที่ sync ขึ้น Cloudflare');
}

// Same contract as Code.gs: rows[rowNumber - 1]; with visit, each non-empty row is
// passed as visit(row, rowNumber) and nothing is kept.
function commissionExcelRows_(name, limit, workbook, visit) {
  var source = workbook && workbook.source === 'incentive' ? 'incentive' : 'excel';
  var book = __engine.snapshot && __engine.snapshot[source];
  var rows = book && book[name];
  if (!rows) throw new Error('ไม่พบชีต ' + name + ' ในไฟล์ Excel ต้นทาง');
  if (limit !== undefined && limit !== null && limit !== Infinity) rows = rows.slice(0, limit);
  if (!visit) return rows;
  rows.forEach(function (row, index) { if (row && row.length) visit(row, index + 1); });
  return [];
}

// index.html (สรุปรายได้) calls getIncomeHistory, which is not in Code.gs. Returns the
// Sale Support and Technician payouts (approvers only) and each employee's position
// per period from Commission_History. If Code.gs later defines getIncomeHistory,
// delete this one: this declaration comes last and would replace it.
function getIncomeHistory(sessionToken) {
  var session = getCommissionSession_(sessionToken);
  var all = ['admin', 'approver'].includes(session.loginType);
  var allowed = new Set((session.visibleIds || []).map(normalizeEmpIdKey));
  if (!all && (!allowed.size || session.loginType === 'account')) throw new Error('ไม่มีสิทธิ์ดูสรุปรายได้');
  var history = readCommissionHistory_(['งวดคิดคอม', 'รหัสพนักงาน', 'ตำแหน่ง']);
  var idx = history.idx;
  var positions = {};
  history.values.slice(1).forEach(function (line) {
    var period = String(line[idx['งวดคิดคอม']] || '').trim();
    var raw = String(line[idx['รหัสพนักงาน']] || '').trim();
    var position = String(line[idx['ตำแหน่ง']] || '').trim();
    if (!period || !raw || !position) return;
    if (!all && !allowed.has(normalizeEmpIdKey(raw))) return;
    var id = /^\d+$/.test(raw) ? raw.padStart(7, '0') : raw;
    var key = period + '|' + id;
    if (!positions[key]) positions[key] = position;
  });
  var approver = session.loginType === 'approver';
  return {
    ss: approver ? getSaleSupportSummaryData(sessionToken) : null,
    tech: approver ? getTechnicianSummaryData(sessionToken) : null,
    positions: positions
  };
}

function commissionCachedExcelRows_(name) {
  if (commissionExcelRowsByName_.has(name)) return commissionExcelRowsByName_.get(name);
  var rows = commissionExcelRows_(name);
  commissionExcelRowsByName_.set(name, rows);
  return rows;
}

// Same checks as Code.gs getSheet, but returns one object per sheet so that
// sheetToObjects below can reuse its result.
var __excelSheets = new Map();
function getSheet(name) {
  if (Object.prototype.hasOwnProperty.call(COMMISSION_EXCEL_COLUMNS, name)) {
    var sheet = __excelSheets.get(name);
    if (!sheet) {
      var rows = commissionCachedExcelRows_(name);
      var headers = (rows[0] || []).map(function (value) { return String(value).trim(); });
      var missing = COMMISSION_EXCEL_COLUMNS[name].filter(function (header) { return !headers.includes(header); });
      if (missing.length) throw new Error('ชีต ' + name + ' ไม่มีคอลัมน์ ' + missing.join(', '));
      var values = rows.filter(Boolean);
      sheet = { getDataRange: function () { return { getValues: function () { return values; } }; } };
      __excelSheets.set(name, sheet);
    }
    return sheet;
  }
  return openSS().getSheetByName(name);
}

// Code.gs never changes the row objects, so they are converted once per data load.
function sheetToObjects(sheet) {
  if (!sheet) return [];
  var cached = __engine.objectsCache.get(sheet);
  if (cached) return cached.slice();
  var data = sheet.getDataRange().getValues();
  var result = [];
  if (data.length >= 2) {
    var headers = data[0].map(function (h) { return String(h).trim(); });
    result = data.slice(1).map(function (row) {
      var obj = {};
      headers.forEach(function (h, i) { if (h) obj[h] = row[i] ?? ''; });
      return obj;
    });
  }
  __engine.objectsCache.set(sheet, result);
  return result.slice();
}

function __buildApproveSheet() {
  var values = [__APPROVE_HEADERS];
  __engine.approvals.forEach(function (record) { values.push(record.slice(0, __APPROVE_HEADERS.length)); });
  __engine.sheets.set(SHEET_APPROVE, __makeSheet(values));
  CacheService.getScriptCache().remove('APPROVE_MAP_V8');
}

function __clearDataCaches() {
  commissionExcelRowsByName_.clear();
  __excelSheets.clear();
  __engine.objectsCache = new WeakMap();
  Array.from(__engine.cache.keys()).forEach(function (key) {
    if (key.indexOf('COM_SESSION_') !== 0) __engine.cache.delete(key);
  });
}

function __setApprovals(records, merge) {
  if (!merge) __engine.approvals = new Map();
  (records || []).forEach(function (record) {
    var key = overdueKey_(record[0], record[1]);
    // Re-insert so the latest record wins, as with the last matching sheet row.
    __engine.approvals.delete(key);
    __engine.approvals.set(key, record);
  });
  __buildApproveSheet();
}

function __load(snapshot, approvalRecords) {
  if (!snapshot || !snapshot.excel || !snapshot.sheets) throw new Error('ข้อมูล snapshot ไม่ครบ');
  __engine.snapshot = snapshot;
  __engine.tz = snapshot.tz || 'Asia/Bangkok';
  __clearDataCaches();
  __engine.sheets = new Map();
  __engine.sheets.set(SHEET_EMPRATE, __makeSheet(snapshot.sheets.EmpRate || []));
  __engine.sheets.set('Commission_History', __makeSheet(snapshot.sheets.Commission_History || []));
  // Bills and Archive keep only docuno (B), company (E) and senddate_actual (U).
  function billSheet(list) {
    var rows = [[]];
    (list || []).forEach(function (bill) {
      var row = [];
      row[1] = bill[0];
      row[4] = bill[1];
      row[20] = bill[2];
      rows.push(row);
    });
    return __makeSheet(rows);
  }
  __engine.sheets.set(BILL_SHEET_NAME, billSheet(snapshot.sheets.Bills));
  // Snapshots made before Archive was synced have no BillsArchive: leave the sheet out.
  if (snapshot.sheets.BillsArchive) __engine.sheets.set(BILL_ARCHIVE_SHEET_NAME, billSheet(snapshot.sheets.BillsArchive));
  __setApprovals(approvalRecords, false);
}

var __functions = {
  getCommissionData: getCommissionData,
  getCommissionBreakdown: getCommissionBreakdown,
  getCommissionBillDetails: getCommissionBillDetails,
  getCommissionBillDetail: getCommissionBillDetail,
  getSaleSupportSummaryData: getSaleSupportSummaryData,
  getTechnicianSummaryData: getTechnicianSummaryData,
  getTechnicianSourceData: getTechnicianSourceData,
  getIncentiveData: getIncentiveData,
  getIncomeHistory: getIncomeHistory,
  getOverduePageData: getOverduePageData,
  getOverdueData: getOverdueData,
  getReportData: getReportData,
  getDetailData: getDetailData,
  getExportConfig: getExportConfig,
  getDataUpdate: getDataUpdate
};

return {
  load: __load,
  setApprovals: function (records) { __setApprovals(records, false); },
  mergeApprovals: function (records) { __setApprovals(records, true); },
  hasData: function () { return Boolean(__engine.snapshot); },
  setSession: function (token, session) {
    CacheService.getScriptCache().put('COM_SESSION_' + token, JSON.stringify(session));
  },
  endSession: endCommissionSession,
  overdueKey: overdueKey_,
  call: function (name, args) {
    var fn = __functions[name];
    if (!fn) throw new Error('ไม่รองรับฟังก์ชัน ' + name);
    return fn.apply(null, args || []);
  }
};

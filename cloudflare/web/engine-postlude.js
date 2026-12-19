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
      var rows = assignPaymentReceiver_(name, commissionCachedExcelRows_(name).filter(Boolean));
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

// After a deduction is saved on the Worker, update the loaded Commission_History
// the same way getDisplayValues shows it, so Summary changes without a new snapshot.
function __patchHistory(change) {
  var values = __engine.snapshot && __engine.snapshot.sheets && __engine.snapshot.sheets.Commission_History;
  if (!values || !values.length || !change) return false;
  var header = values[0].map(function (h) { return String(h == null ? '' : h).trim(); });
  var col = function (name) { return header.indexOf(name); };
  var period = col('งวดคิดคอม'), code = col('รหัสพนักงาน'), branch = col('สาขา');
  var deduct = col('หักคอมลูกค้า'), net = col('ยอดที่ต้องได้'), remark = col('Remark');
  if ([period, code, branch, deduct, net].some(function (i) { return i < 0; })) return false;
  var id = function (v) { var s = String(v == null ? '' : v).trim(); return /^\d+$/.test(s) ? s.padStart(7, '0') : s; };
  var money = function (n) { return Number(n).toLocaleString('en-US', {minimumFractionDigits: 2, maximumFractionDigits: 2}); };
  var row = values.slice(1).find(function (line) {
    return line && String(line[period] || '').trim() === change.period &&
      id(line[code]) === id(change.code) && String(line[branch] || '').trim() === change.branch;
  });
  if (!row) return false;
  row[deduct] = money(change.deduct);
  row[net] = money(change.net);
  if (remark >= 0) row[remark] = String(change.remark || '').replace(/^'/, '');
  __clearDataCaches();
  __engine.sheets.set('Commission_History', __makeSheet(values));
  return true;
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
  patchHistory: __patchHistory,
  call: function (name, args) {
    var fn = __functions[name];
    if (!fn) throw new Error('ไม่รองรับฟังก์ชัน ' + name);
    return fn.apply(null, args || []);
  }
};

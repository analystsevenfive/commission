// ─── Code.gs ends above. Browser-side replacements follow ────────────────
// Declarations here replace the Code.gs functions of the same name.

// The Excel rows come from the snapshot instead of parsing the .xlsx file.
function commissionExcelRows_(name, limit) {
  var rows = __engine.snapshot && __engine.snapshot.excel && __engine.snapshot.excel[name];
  if (!rows) throw new Error('ไม่พบชีต ' + name + ' ในไฟล์ Excel ต้นทาง');
  return limit === undefined || limit === Infinity ? rows : rows.slice(0, limit);
}

function incentiveExcelRows_(name, limit) {
  var rows = __engine.snapshot && __engine.snapshot.incentive && __engine.snapshot.incentive[name];
  if (!rows) throw new Error('ไม่พบชีต ' + name + ' ในไฟล์ Incentive');
  return limit === undefined || limit === Infinity ? rows : rows.slice(0, limit);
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
  INCENTIVE_SHEETS.forEach(function (name) {
    __engine.sheets.set(name, __makeSheet((snapshot.incentive && snapshot.incentive[name]) || []));
  });
  // Bills keeps only docuno (B), company (E) and senddate_actual (U).
  var bills = [[]];
  (snapshot.sheets.Bills || []).forEach(function (bill) {
    var row = [];
    row[1] = bill[0];
    row[4] = bill[1];
    row[20] = bill[2];
    bills.push(row);
  });
  __engine.sheets.set(BILL_SHEET_NAME, __makeSheet(bills));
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

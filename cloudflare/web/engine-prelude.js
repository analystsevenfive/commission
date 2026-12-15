// ─── Apps Script stand-ins for running Code.gs in the browser ─────────────
// Code.gs reads data through SpreadsheetApp / CacheService / Utilities. These
// objects serve the same calls from the snapshot downloaded from Cloudflare.

var __engine = {
  snapshot: null,
  tz: 'Asia/Bangkok',
  cache: new Map(),
  sheets: new Map(),
  approvals: new Map(),
  objectsCache: new WeakMap()
};

var __APPROVE_HEADERS = ['DocuNo', 'สาขา', 'Approved', 'ApprovedBy', 'Approved Date', 'วันที่ส่งของ', 'Remark', 'RecpNo', 'RecpDate'];

function __cell(value) {
  return value === undefined || value === null ? '' : value;
}

function __makeSheet(values, displayValues) {
  values = values || [];
  var display = displayValues || values;
  var width = values.reduce(function (max, row) { return Math.max(max, row ? row.length : 0); }, 0);
  function readRange(source, row, column, rows, columns) {
    var out = [];
    for (var r = 0; r < rows; r++) {
      var line = source[row - 1 + r] || [];
      var cells = [];
      for (var c = 0; c < columns; c++) cells.push(__cell(line[column - 1 + c]));
      out.push(cells);
    }
    return out;
  }
  function range(row, column, rows, columns) {
    rows = rows || 1;
    columns = columns || 1;
    return {
      getValues: function () { return readRange(values, row, column, rows, columns); },
      getDisplayValues: function () { return readRange(display, row, column, rows, columns); },
      getValue: function () { return readRange(values, row, column, 1, 1)[0][0]; },
      setValue: function () { return this; },
      setValues: function () { return this; },
      setNumberFormat: function () { return this; }
    };
  }
  return {
    getDataRange: function () {
      return {
        getValues: function () { return values; },
        getDisplayValues: function () { return display; }
      };
    },
    getLastRow: function () { return values.length; },
    getLastColumn: function () { return width; },
    getRange: range
  };
}

var SpreadsheetApp = {
  openById: function () {
    return {
      getSheetByName: function (name) { return __engine.sheets.get(name) || null; },
      insertSheet: function () { throw new Error('ระบบบน Cloudflare อ่านชีตได้อย่างเดียว'); }
    };
  },
  flush: function () {}
};

var CacheService = {
  getScriptCache: function () {
    var cache = __engine.cache;
    return {
      get: function (key) { return cache.has(key) ? cache.get(key) : null; },
      getAll: function (keys) {
        var out = {};
        keys.forEach(function (key) { if (cache.has(key)) out[key] = cache.get(key); });
        return out;
      },
      put: function (key, value) { cache.set(key, String(value)); },
      putAll: function (values) { Object.keys(values).forEach(function (key) { cache.set(key, String(values[key])); }); },
      remove: function (key) { cache.delete(key); }
    };
  }
};

var __dateFormats = new Map();
function __dateParts(date, timeZone) {
  var format = __dateFormats.get(timeZone);
  if (!format) {
    format = new Intl.DateTimeFormat('en-US', {
      timeZone: timeZone, year: 'numeric', month: '2-digit', day: '2-digit',
      hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23'
    });
    __dateFormats.set(timeZone, format);
  }
  var parts = {};
  format.formatToParts(date).forEach(function (part) { parts[part.type] = part.value; });
  return parts;
}

var Utilities = {
  DigestAlgorithm: { MD5: 'MD5', SHA_256: 'SHA_256' },
  formatDate: function (date, timeZone, pattern) {
    var p = __dateParts(date, timeZone);
    var map = { yyyy: p.year, MM: p.month, dd: p.day, HH: p.hour, mm: p.minute, ss: p.second };
    return pattern.replace(/yyyy|MM|dd|HH|mm|ss/g, function (token) { return map[token]; });
  },
  getUuid: function () { return crypto.randomUUID(); },
  // Only used to build cache keys, so any stable digest works.
  computeDigest: function (_algorithm, text) {
    var hash = 2166136261;
    var out = [];
    for (var i = 0; i < text.length; i++) {
      hash ^= text.charCodeAt(i);
      hash = Math.imul(hash, 16777619);
      if (i % 4 === 3) out.push(hash & 255);
    }
    for (var j = 0; j < 16; j++) { hash = Math.imul(hash ^ j, 16777619); out.push(hash & 255); }
    return out;
  },
  base64EncodeWebSafe: function (bytes) {
    return btoa(String.fromCharCode.apply(null, bytes.map(function (b) { return b & 255; })))
      .replace(/\+/g, '-').replace(/\//g, '_');
  }
};

// Code.gs opens Excel files by id; readDashboardWorkbook_ (engine-postlude.js) turns the
// handle into the matching snapshot section.
var DriveApp = { getFileById: function (id) { return { __fileId: String(id) }; } };

var Session = { getScriptTimeZone: function () { return __engine.tz; } };
var LockService = { getScriptLock: function () { return { waitLock: function () {}, releaseLock: function () {} }; } };
var Logger = { log: function () { console.log.apply(console, arguments); } };
var PropertiesService = {
  getScriptProperties: function () {
    return {
      getProperty: function () { return null; },
      setProperty: function () { throw new Error('ระบบบน Cloudflare ไม่ใช้ PropertiesService'); }
    };
  }
};

// ─── Code.gs (calculation logic) starts below ────────────────────────────

// ============================================================
// Commission Dashboard - Google Apps Script Backend v7.1
// Overdue membership determines Report visibility.
// FIX:
// - แก้แท็บ Commission / Report / Detail ไม่ขึ้นข้อมูล
// - ปรับให้ลื่นขึ้น โดย cache เฉพาะข้อมูลขนาดเล็ก
// - เพิ่ม getDeliveryDates: ดึงวันที่ส่งของจาก Bills และ Archive โดยคงค่า ApproveStatus เดิม
// - ปรับ bulkApprove เป็น batch + flush เพื่อลดเวลา save และให้ Report เห็น Approved ทันที
// - เพิ่มสถานะ DELETED สำหรับ EmpRate: ซ่อนจากหน้า EmpRate / Report / Export และไม่ Sync กลับมาเป็น NEW
// ============================================================

const SPREADSHEET_ID         = '1YHYf6zfw7URz8JNOdcjOwmiZQlJ1P_z_Hw0qeirNO1A';
const SPREADSHEET_APPROVE_ID = '1YHYf6zfw7URz8JNOdcjOwmiZQlJ1P_z_Hw0qeirNO1A';
const SHEET_REPORT   = 'Report Commission';
const SHEET_DETAIL   = 'Detail Commission';
const SHEET_OVERDUE  = 'Overdue';
const SHEET_NTS = 'Commission-NTS';
const COMMISSION_EXCEL_ID = '1Jw8p6vna7U7kb9iXkCS39-VQ5U71Pos4';
const COMMISSION_EXCEL_COLUMNS = {
  [SHEET_NTS]: ['งวดคิดคอม', 'รหัสพนักงาน', 'ชื่อพนักงาน', 'Commission (ยอดรับชำระ)'],
  [SHEET_REPORT]: ['DocuNo', 'สาขา', 'รหัสพนักงาน', 'งวดคิดคอม', 'คิดค่าคอม0.5', 'คิดค่าคอมปกติ', 'RefDocuNo', 'lastinvno'],
  [SHEET_DETAIL]: ['DocuNo', 'สาขา', 'รหัสพนักงาน', 'งวดคิดคอม', 'สถานะค่าคอม', 'CommisAmnt'],
  [SHEET_OVERDUE]: ['DocuNo', 'สาขา', 'รหัสพนักงาน', 'งวดคิดคอม', 'CommisAmnt']
};
const COMMISSION_LIMITED_RATE = 0.005;
const TEAM_OR_RATE = 0.01;
let commissionExcelWorkbookCache_ = null;
let commissionExcelFile_ = null;
let commissionExcelRevision_ = null;
const commissionExcelRowsByName_ = new Map();
const COMMISSION_EXCEL_CACHE_PART_SIZE = 75000;
const COMMISSION_EXCEL_CACHE_MAX_PARTS = 24;
const COMMISSION_EXCEL_CACHE_SECONDS = 1800;
const SHEET_EMPRATE  = 'EmpRate';
const SHEET_APPROVE  = 'ApproveStatus';

const BILL_SPREADSHEET_ID = '1gdQfJjVaYF21QzvZNDuNLuMrqBiSv56Jerw0ei_DAJ8';
const BILL_SHEET_NAME     = 'Bills';
const BILL_ARCHIVE_SHEET_NAME = 'Archive';

// ─── Approver credentials ────────────────────────────────────
const APPROVERS = {
  'A001': 'approve123',
  'Aru': '*75*',
  '0125023': '071998'
};

// ─── Extra role credentials ──────────────────────────────────
// ปรับ username/password ได้ตรงนี้
// Admin / Approver เห็นทุกหน้า
// Sale Support เห็นหน้าสรุปยอด Sale Support จากเซลล์ทั้งหมด
// Account เห็นเมนูตรวจสอบบิลค้างชำระ
const ADMIN_USERS = {
  'ADMIN': 'admin123'
};


const ACCOUNT_USERS = {
  // Login หลักสำหรับฝ่ายบัญชี
  'ACCOUNT': '1234',
  'ACC': '1234'
};

// ─── Special Group IDs ───────────────────────────────────────
const SP_EMP_IDS  = ['0124053', '0123025', '0120016', '0120017'];
const SP_PAYEES = {
  '0124053': 'ณัฏฐ์อำพัน ทองรัตนสิทธิ์',
  '0123025': 'นริศ โสภโณวงศ์'
};
const COMMISSION_HISTORY_ID = '1COSus7hgujnwO9ygS0JsCpActFHIbWFbkwFiCEmtUeg';
const BB_EMP_IDS  = ['0108003', '0108001', '0119040', '0119039'];
const BB_TECHNICIAN_ID = 'BB-TECHNICIAN';
const COMMISSION_EXCLUDED_EMP_KEYS = new Set(['0119056', '75002', '75001'].map(normalizeEmpIdKey));
const WAL_EMP_IDS = ['1120002', 'D1120002'];
const WAL_SUMMARY_EMP_ID = '0620009';
const WAL_SUMMARY_EMP_NAME = 'วัลยา รุ้งคีรีศักดิ์';
const KANYAPHAT_EMP_ID = '0208008';
const ACH_EMP_IDS = ['0125049', '0325004'];

// OR จากบิลลูกทีมโอนให้เพ็ญศิริ โดยใช้อัตรา OR ของผู้รับ
const OR_TRANSFER_FROM_IDS = ['0122053', '0125028', '0125038'];
const OR_TRANSFER_TO_ID = '0114166';
const OR_TRANSFER_TO_NAME = 'เพ็ญศิริ เรียนคำภีร์';

const EXPORT_NAME_MAP = {
  '0124053': 'Shopee Lazada',
  '0123025': 'Shopee Lazada',
  '0120016': 'Shopee Lazada',
  '0120017': 'Shopee Lazada',

  '1120002': 'วัลยา รุ้งคีรีศักดิ์',
  'D1120002': 'วัลยา รุ้งคีรีศักดิ์',

  '0125049': 'อัจฉรา แสนบุตรดี',
  '0325004': 'อัจฉรา แสนบุตรดี'
};

// ─── Entry Point ─────────────────────────────────────────────
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Commission Dashboard')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ─── Spreadsheet helper ──────────────────────────────────────
function openSS() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

// ยอดคิดคอมเป็นของพนักงานรับชำระ เมื่อรหัสพนักงานรับชำระไม่ตรงกับรหัสพนักงาน (คนขาย)
// คิดตามเรตและเงื่อนไขของรหัสพนักงานรับชำระ ตั้งแต่งวด PAYMENT_RECEIVER_FROM
// ยกเว้นรับชำระโดยบัญชีบริษัท 0108004: คอมยังเป็นของคนขาย
const PAYMENT_RECEIVER_FROM = '2026-12';
const PAYMENT_RECEIVER_KEEP_SELLER = ['0108004'];

function paymentReceiverPeriod_(value) {
  if (value instanceof Date) return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM');
  return String(value == null ? '' : value).trim();
}

/**
 * Who earns the commission of a Report Commission or Overdue row: {code, name}, or null for the seller.
 * A credit note (CN) never moves to its receiver: it follows whoever earned the commission of the
 * bill it refers to (RefDocuNo / lastinvno), and stays with its seller when that bill is not found.
 */
function paymentReceiverOf_(row, idx, originals) {
  if (idx.receiver < 0) return null;
  const receiver = String(row[idx.receiver] == null ? '' : row[idx.receiver]).trim();
  if (!receiver || !(paymentReceiverPeriod_(row[idx.period]) >= PAYMENT_RECEIVER_FROM)) return null;
  const key = normalizeEmpIdKey(receiver);
  if (key === normalizeEmpIdKey(row[idx.code])) return null;
  if (PAYMENT_RECEIVER_KEEP_SELLER.some(code => normalizeEmpIdKey(code) === key)) return null;
  if (idx.doc >= 0 && normalizeDocNo(row[idx.doc]).startsWith('CN')) {
    for (const i of [idx.ref, idx.lastinv]) {
      const ref = i >= 0 ? normalizeDocNo(row[i]) : '';
      const original = ref && originals && originals.get(ref + '|' + normalizeCompany(row[idx.branch]));
      if (original) return normalizeEmpIdKey(original.code) === normalizeEmpIdKey(row[idx.code]) ? null : original;
    }
    return null;
  }
  return {code: receiver, name: idx.receiverName >= 0 ? String(row[idx.receiverName] == null ? '' : row[idx.receiverName]).trim() : ''};
}

/** Bill (DocuNo|สาขา) → the employee who earns its commission, from Report Commission. */
function paymentReceiverOriginals_(report) {
  const idx = paymentReceiverIndex_((report[0] || []).map(value => String(value == null ? '' : value).trim()));
  const originals = new Map(), mixed = new Set();
  if (idx.code < 0 || idx.doc < 0) return originals;
  report.slice(1).forEach(row => {
    const doc = normalizeDocNo(row[idx.doc]);
    if (!doc || doc.startsWith('CN')) return;
    const key = doc + '|' + normalizeCompany(row[idx.branch]);
    const earner = paymentReceiverOf_(row, idx, null) ||
      {code: String(row[idx.code] == null ? '' : row[idx.code]).trim(), name: idx.name >= 0 ? String(row[idx.name] == null ? '' : row[idx.name]).trim() : ''};
    const seen = originals.get(key);
    // A bill earned by more than one employee is ambiguous: its credit notes stay with their seller.
    if (seen && normalizeEmpIdKey(seen.code) !== normalizeEmpIdKey(earner.code)) mixed.add(key);
    else if (!seen) originals.set(key, earner);
  });
  mixed.forEach(key => originals.delete(key));
  return originals;
}

function paymentReceiverIndex_(headers) {
  const col = name => headers.indexOf(name);
  return {code: col('รหัสพนักงาน'), name: col('ชื่อพนักงาน'), period: col('งวดคิดคอม'),
    receiver: col('รหัสพนักงานรับชำระ'), receiverName: col('ชื่อพนักงานรับชำระ'),
    doc: col('DocuNo'), branch: col('สาขา'), ref: col('RefDocuNo'), lastinv: col('lastinvno')};
}

/**
 * Give each row to the employee who earns its commission. The seller stays in
 * รหัสพนักงานขาย / ชื่อพนักงานขาย. Detail Commission has no receiver columns, so its
 * lines follow the receiver of the same bill, period and seller in Report Commission.
 */
function assignPaymentReceiver_(name, values) {
  if (![SHEET_REPORT, SHEET_OVERDUE, SHEET_DETAIL].includes(name) || !values.length) return values;
  const headers = (values[0] || []).map(value => String(value == null ? '' : value).trim());
  const idx = paymentReceiverIndex_(headers);
  if (idx.code < 0 || idx.period < 0) return values;
  const report = commissionCachedExcelRows_(SHEET_REPORT).filter(Boolean);
  const originals = paymentReceiverOriginals_(report);
  let receiverOf = row => paymentReceiverOf_(row, idx, originals);
  if (name === SHEET_DETAIL) {
    const reportIdx = paymentReceiverIndex_((report[0] || []).map(value => String(value == null ? '' : value).trim()));
    const billKey = (row, i) => [normalizeDocNo(row[i.doc]), normalizeCompany(row[i.branch]),
      paymentReceiverPeriod_(row[i.period]), normalizeEmpIdKey(row[i.code])].join('|');
    const byBill = new Map();
    if (reportIdx.code >= 0 && reportIdx.doc >= 0) report.slice(1).forEach(row => {
      const key = billKey(row, reportIdx);
      const receiver = paymentReceiverOf_(row, reportIdx, originals);
      const seen = byBill.get(key);
      // A bill paid to more than one receiver in the period keeps its lines with the seller.
      if (seen === undefined) byBill.set(key, receiver);
      else if (JSON.stringify(seen) !== JSON.stringify(receiver)) byBill.set(key, null);
    });
    receiverOf = row => idx.doc >= 0 ? byBill.get(billKey(row, idx)) || null : null;
  }
  const sellerCode = headers.length, sellerName = headers.length + 1;
  return [headers.concat('รหัสพนักงานขาย', 'ชื่อพนักงานขาย')].concat(values.slice(1).map(row => {
    const copy = row.slice();
    copy[sellerCode] = row[idx.code];
    copy[sellerName] = idx.name >= 0 ? row[idx.name] : '';
    const receiver = receiverOf(row);
    if (receiver) {
      copy[idx.code] = receiver.code;
      if (idx.name >= 0) copy[idx.name] = receiver.name;
    }
    return copy;
  }));
}

function getSheet(name) {
  if (Object.prototype.hasOwnProperty.call(COMMISSION_EXCEL_COLUMNS, name)) {
    const rows = assignPaymentReceiver_(name, commissionCachedExcelRows_(name).filter(Boolean));
    const headers = (rows[0] || []).map(value => String(value).trim());
    const missing = COMMISSION_EXCEL_COLUMNS[name].filter(header => !headers.includes(header));
    if (missing.length) throw new Error('ชีต ' + name + ' ไม่มีคอลัมน์ ' + missing.join(', '));
    return { getDataRange: () => ({ getValues: () => rows.filter(Boolean) }) };
  }
  return openSS().getSheetByName(name);
}

function getCommissionExcelFile_() {
  if (!commissionExcelFile_) commissionExcelFile_ = DriveApp.getFileById(COMMISSION_EXCEL_ID);
  return commissionExcelFile_;
}

function commissionCachedExcelRows_(name) {
  if (commissionExcelRowsByName_.has(name)) return commissionExcelRowsByName_.get(name);

  let cache = null;
  let key = '';
  if (name === SHEET_REPORT || name === SHEET_OVERDUE) {
    try {
      if (commissionExcelRevision_ === null) commissionExcelRevision_ = getCommissionExcelFile_().getLastUpdated().getTime();
      key = ['COM_XLS_ROWS_V1', COMMISSION_EXCEL_ID, commissionExcelRevision_, Session.getScriptTimeZone(), name].join(':');
      cache = CacheService.getScriptCache();
      const manifest = JSON.parse(cache.get(key) || 'null');
      if (manifest && Number.isInteger(manifest.count) && manifest.count > 0 &&
          manifest.count <= COMMISSION_EXCEL_CACHE_MAX_PARTS) {
        const keys = Array.from({length: manifest.count}, (_, i) => key + ':' + manifest.batch + ':' + i);
        const parts = cache.getAll(keys);
        if (keys.every(part => typeof parts[part] === 'string')) {
          const blob = Utilities.newBlob(Utilities.base64Decode(keys.map(part => parts[part]).join('')));
          const rows = JSON.parse(Utilities.ungzip(blob).getDataAsString('UTF-8'), (_key, value) => {
            if (value === null) return undefined;
            return value && typeof value === 'object' && typeof value.excelDate === 'number'
              ? new Date(value.excelDate) : value;
          });
          if (!Array.isArray(rows)) throw new Error("Invalid cached worksheet");
          commissionExcelRowsByName_.set(name, rows);
          return rows;
        }
      }
    } catch (error) {
      // Read the original workbook if the cache is unavailable or incomplete.
    }
  }

  const rows = commissionExcelRows_(name);
  commissionExcelRowsByName_.set(name, rows);
  if (cache && key) {
    try {
      const json = JSON.stringify(rows, function(cellKey, value) {
        const cell = this[cellKey];
        return cell instanceof Date ? {excelDate: cell.getTime()} : value;
      });
      const encoded = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(json)).getBytes());
      const count = Math.ceil(encoded.length / COMMISSION_EXCEL_CACHE_PART_SIZE);
      if (count <= COMMISSION_EXCEL_CACHE_MAX_PARTS) {
        const batch = Utilities.getUuid();
        const parts = {};
        for (let i = 0; i < count; i++) {
          const offset = i * COMMISSION_EXCEL_CACHE_PART_SIZE;
          parts[key + ':' + batch + ':' + i] = encoded.slice(offset, offset + COMMISSION_EXCEL_CACHE_PART_SIZE);
        }
        cache.putAll(parts, COMMISSION_EXCEL_CACHE_SECONDS);
        cache.put(key, JSON.stringify({batch, count}), COMMISSION_EXCEL_CACHE_SECONDS);
      }
    } catch (error) {
      // Cache writes are optional; the current request already has the rows.
    }
  }
  return rows;
}

function commissionExcelWorkbook_() {
  if (commissionExcelWorkbookCache_) return commissionExcelWorkbookCache_;

  return commissionExcelWorkbookCache_ = readDashboardWorkbook_(getCommissionExcelFile_());
}

function readDashboardWorkbook_(file) {
  // Read the Excel bytes in memory. No Drive files are created or changed.
  const blob = file.getBlob();
  const entries = new Map(Utilities.unzip(blob.setContentType('application/zip'))
    .map(entry => [entry.getName(), entry]));

  const readXml = path => {
    const entry = entries.get(path);
    if (!entry) throw new Error('ไฟล์ Excel ขาดส่วนประกอบ ' + path);
    return XmlService.parse(entry.getDataAsString('UTF-8')).getRootElement();
  };
  const packageRels = readXml('_rels/.rels');
  const office = packageRels.getChildren('Relationship', packageRels.getNamespace())
    .find(rel => xlsxAttribute_(rel, 'Type').endsWith('/officeDocument'));
  if (!office) throw new Error('ไม่พบสมุดงานในไฟล์ Excel');
  const workbookPath = xlsxPartPath_('', xlsxAttribute_(office, 'Target'));
  const directory = workbookPath.slice(0, workbookPath.lastIndexOf('/') + 1);
  const rels = readXml(directory + '_rels/' + workbookPath.slice(directory.length) + '.rels');
  const parts = new Map(rels.getChildren('Relationship', rels.getNamespace())
    .filter(rel => xlsxAttribute_(rel, 'TargetMode') !== 'External')
    .map(rel => [xlsxAttribute_(rel, 'Id'), {
      type: xlsxAttribute_(rel, 'Type').split('/').pop(),
      path: xlsxPartPath_(directory, xlsxAttribute_(rel, 'Target'))
    }]));
  const workbook = readXml(workbookPath);
  const ns = workbook.getNamespace();
  const sheets = new Map();
  workbook.getChild('sheets', ns).getChildren('sheet', ns).forEach(sheet => {
    const id = sheet.getAttributes().find(attribute => attribute.getName() === 'id');
    const part = parts.get(id?.getValue());
    if (part?.type === 'worksheet') sheets.set(xlsxAttribute_(sheet, 'name'), part.path);
  });

  const sharedStrings = [...parts.values()].find(part => part.type === 'sharedStrings');
  const strings = [];
  if (sharedStrings) {
    const xml = entries.get(sharedStrings.path).getDataAsString('UTF-8');
    for (const item of xml.matchAll(/<(?:[\w.-]+:)?si\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:[\w.-]+:)?si\s*>)/g)) {
      strings.push(xlsxRichText_(item[1] || ''));
    }
  }

  const styles = [...parts.values()].find(part => part.type === 'styles');
  const dateStyles = styles ? xlsxDateStyles_(readXml(styles.path)) : [];
  const date1904 = /^(1|true)$/i.test(xlsxAttribute_(workbook.getChild('workbookPr', ns), 'date1904'));
  return {entries, sheets, strings, dateStyles, date1904, dates: new Map()};
}

function xlsxAttribute_(element, name) {
  return element?.getAttribute(name)?.getValue() || '';
}

function xlsxPartPath_(directory, target) {
  const pieces = [];
  const path = target.startsWith('/') ? target.slice(1) : directory + target;
  path.split('/').forEach(piece => {
    if (piece === '..') pieces.pop();
    else if (piece && piece !== '.') pieces.push(piece);
  });
  return pieces.join('/');
}

function xlsxDateStyles_(styles) {
  const ns = styles.getNamespace();
  const formats = new Map((styles.getChild('numFmts', ns)?.getChildren('numFmt', ns) || [])
    .map(format => [Number(xlsxAttribute_(format, 'numFmtId')), xlsxAttribute_(format, 'formatCode')]));
  return (styles.getChild('cellXfs', ns)?.getChildren('xf', ns) || []).map(xf => {
    const id = Number(xlsxAttribute_(xf, 'numFmtId'));
    if ((id >= 14 && id <= 22) || (id >= 27 && id <= 36) ||
        id === 45 || id === 47 || (id >= 50 && id <= 58)) return true;
    const code = formats.get(id) || '';
    if (/\[[hms]+\]/i.test(code)) return false;
    const tokens = code.replace(/"[^"]*"|\\.|_.|\*.|\[[^\]]*\]/g, '');
    return /[ymdhs]/i.test(tokens);
  });
}

function xlsxDecodeText_(value) {
  const entities = {amp: '&', lt: '<', gt: '>', quot: '"', apos: "'"};
  return value.replace(/&(#x[\da-f]+|#\d+|amp|lt|gt|quot|apos);/gi, (entity, key) => {
    if (key.startsWith('#x') || key.startsWith('#X')) return String.fromCodePoint(parseInt(key.slice(2), 16));
    if (key.startsWith('#')) return String.fromCodePoint(Number(key.slice(1)));
    return entities[key] ?? entity;
  }).replace(/_x([\da-f]{4})_/gi, (_, hex) => String.fromCharCode(parseInt(hex, 16)));
}

function xlsxRichText_(xml) {
  // Rich text may have phonetic annotations, which are not part of the cell value.
  const shown = xml.replace(/<(?:[\w.-]+:)?rPh\b[^>]*>[\s\S]*?<\/(?:[\w.-]+:)?rPh\s*>/g, '');
  return Array.from(shown.matchAll(/<(?:[\w.-]+:)?t\b[^>]*>([\s\S]*?)<\/(?:[\w.-]+:)?t\s*>/g),
    part => xlsxDecodeText_(part[1])).join('');
}

function xlsxCellValue_(attributes, xml, workbook) {
  const type = attributes.match(/(?:^|\s)t\s*=\s*["']([^"']+)["']/)?.[1];
  if (type === 'inlineStr') return xlsxRichText_(xml);
  const raw = xml.match(/<(?:[\w.-]+:)?v\b[^>]*>([\s\S]*?)<\/(?:[\w.-]+:)?v\s*>/)?.[1];
  if (raw === undefined || raw === '') return '';
  if (type === 's') return workbook.strings[Number(raw)] ?? '';
  if (type === 'b') return raw === '1';
  if (type === 'd') return xlsxDecodeText_(raw);
  if (type === 'e' || type === 'str') return xlsxDecodeText_(raw);

  const number = Number(raw);
  if (!Number.isFinite(number)) return xlsxDecodeText_(raw);
  const style = Number(attributes.match(/(?:^|\s)s\s*=\s*["'](\d+)["']/)?.[1] || 0);
  if (!workbook.dateStyles[style]) return number;

  if (!workbook.dates.has(number)) {
    // Excel stores a wall-clock date as serial days. Use the script time zone
    // so the existing Commission date formatter preserves the day and time.
    const base = workbook.date1904 ? Date.UTC(1904, 0, 1)
      : Date.UTC(1899, 11, number < 60 ? 31 : 30);
    const iso = new Date(base + Math.round(number * 86400000)).toISOString();
    workbook.dates.set(number, Utilities.parseDate(iso.slice(0, 23).replace('T', ' '),
      Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss.SSS'));
  }
  return workbook.dates.get(number);
}

function commissionExcelRows_(name, limit = Infinity, workbook = commissionExcelWorkbook_(), visit = null) {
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
    if (rowNumber > limit) break;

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
      const value = xlsxCellValue_(cell[1], cell[2] || '', workbook);
      if (value !== '') row[column - 1] = value;
    }
    if (row.length && visit) visit(row,rowNumber);
    else if (row.length) rows[rowNumber - 1] = row;
  }
  if (rows.length && !rows[0]) throw new Error('ไม่พบหัวตารางในแถวแรกของชีต ' + name);
  return rows;
}

// ─── Generic helpers ─────────────────────────────────────────
function sheetToObjects(sheet) {
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  const headers = data[0].map(h => String(h).trim());

  return data.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => { if (h) obj[h] = row[i] ?? ''; });
    return obj;
  });
}

function formatDate(d) {
  if (!d || d === '') return '';

  if (d instanceof Date) {
    return Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd/MM/yyyy');
  }

  const s = String(d).trim();

  // รองรับวันที่จาก Bills ที่มาเป็นข้อความรูปแบบ 2026-06-13
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
    const p = s.split('-');
    return p[2] + '/' + p[1] + '/' + p[0];
  }

  // รองรับกรณีเป็นข้อความวันที่พร้อมเวลา เช่น 2026-06-13 00:00:00
  if (/^\d{4}-\d{2}-\d{2}[ T]/.test(s)) {
    const p = s.substring(0, 10).split('-');
    return p[2] + '/' + p[1] + '/' + p[0];
  }

  return s;
}

function formatDateTime(d) {
  if (!d || d === '') return '';
  if (d instanceof Date) {
    return Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');
  }
  return String(d);
}

function round2(n) {
  return Math.round((Number(n) || 0) * 100) / 100;
}

function normalizeRate(val) {
  const n = parseFloat(val) || 0;
  if (String(val).trim().endsWith('%')) return { factor: n / 100, display: round2(n) };
  if (Math.abs(n) <= 1) {
    return {
      factor: n,
      display: round2(n * 100)
    };
  }
  return {
    factor: n / 100,
    display: round2(n)
  };
}

function getValueByKeys(row, keys, defaultValue) {
  for (let i = 0; i < keys.length; i++) {
    const key = keys[i];
    if (Object.prototype.hasOwnProperty.call(row, key) &&
        row[key] !== '' &&
        row[key] !== null &&
        row[key] !== undefined) {
      return row[key];
    }
  }
  return defaultValue;
}

function getEmpIdFromRow(row) {
  const id = String(getValueByKeys(row, ['รหัสพนักงาน', 'EmpId', 'empId'], '')).trim();
  return /^\d{6}$/.test(id) ? id.padStart(7, '0') : id;
}

function normalizeEmpIdKey(value) {
  const id = String(value == null ? '' : value).trim();
  if (/^\d+$/.test(id)) return id.replace(/^0+(?=\d)/, '');
  return id.toUpperCase();
}

function filterByVisible(rows, visibleIds) {
  const allowed = visibleIds?.length ? new Set(visibleIds.map(normalizeEmpIdKey)) : null;
  return rows.filter(row => {
    const empKey = normalizeEmpIdKey(getEmpIdFromRow(row));
    return !COMMISSION_EXCLUDED_EMP_KEYS.has(empKey) && (!allowed || allowed.has(empKey));
  });
}

// ─── Safe cache helpers ──────────────────────────────────────
function cacheGetJson(key) {
  const cache = CacheService.getScriptCache();
  const txt = cache.get(key);
  return txt ? JSON.parse(txt) : null;
}

function cachePutJsonSafe(key, value, seconds) {
  try {
    const txt = JSON.stringify(value);
    if (txt.length <= 90000) {
      CacheService.getScriptCache().put(key, txt, seconds || 60);
    }
  } catch (e) {
    // ignore cache overflow / stringify issues
  }
}

function clearDataCaches() {
  const cache = CacheService.getScriptCache();
  [
    'EMP_RATES_V7',
    'APPROVE_MAP_V8',
    'EMP_RATE_PAGE_V1'
  ].forEach(k => cache.remove(k));
}

// ─── Auth ────────────────────────────────────────────────────
function getDefaultPasswordForUser(empId, loginType) {
  const id = String(empId || '').trim();
  const upperId = id.toUpperCase();
  const type = String(loginType || '').trim();

  if (type === 'special') {
    return upperId;
  }

  if (id.length >= 4) return id.slice(-4);
  return id;
}

function isUsingCustomPassword(empId) {
  const id = String(empId || '').trim();
  return !!getEmployeeCustomPassword_(id, getNormalPasswords_());
}

function getEmployeeCustomPassword_(id, passwords) {
  return passwords[id] || (id === WAL_SUMMARY_EMP_ID ? passwords[WAL_EMP_IDS[0]] : '');
}

function getApprovers_() {
  const base = Object.assign({}, APPROVERS);
  try {
    const overrides = JSON.parse(PropertiesService.getScriptProperties().getProperty('PW_OVERRIDES') || '{}');
    Object.assign(base, overrides);
  } catch(e) {}
  return base;
}

function getRolePasswordMap_(baseMap, propKey) {
  const base = Object.assign({}, baseMap || {});
  try {
    const overrides = JSON.parse(PropertiesService.getScriptProperties().getProperty(propKey) || '{}');
    Object.assign(base, overrides);
  } catch(e) {}
  return base;
}

function buildRoleLoginResult(empId, role) {
  const isAdmin = role === 'admin';
  const isApproverRole = role === 'approver';
  const isAccount = role === 'account';
  return {
    success: true,
    empId: empId,
    role: role,
    isAdmin: isAdmin,
    isApprover: isApproverRole || isAdmin,
    isAccount: isAccount,
    canSeeAll: isApproverRole || isAdmin,
    canApprove: isApproverRole || isAdmin || isAccount,
    canManageEmpRate: isApproverRole || isAdmin,
    loginType: role,
    visibleIds: [],
    passwordChanged: true,
    requirePasswordChangeReminder: false
  };
}

function login(empId, password) {
  const result = checkCommissionLogin_(empId, password);
  if (!result.success) return result;
  const sessionToken = Utilities.getUuid();
  CacheService.getScriptCache().put('COM_SESSION_' + sessionToken, JSON.stringify({
    empId: result.empId,
    loginType: result.loginType,
    visibleIds: result.visibleIds
  }), 21600);
  return {...result, sessionToken, overduePermissions: getOverduePermissions_(result.empId, result.loginType)};
}

function loginWithDashboard(empId, password) {
  const result = login(empId, password);
  if (!result.success) return result;
  try {
    const initialData = result.isAccount
      ? getOverdueData(result.sessionToken)
      : getCommissionData(result.sessionToken, true);
    const updatedAt = commissionExcelRowsByName_.has(SHEET_REPORT) ? getDataUpdate() : null;
    return {...result, initialData, exportConfig: getExportConfig(), updatedAt};
  } catch (error) {
    endCommissionSession(result.sessionToken);
    console.error('loginWithDashboard: ' + error.message);
    return {success: false, message: 'เปิดหน้าสรุปไม่สำเร็จ กรุณาเข้าสู่ระบบอีกครั้ง'};
  }
}

function getCommissionSession_(token) {
  const key = String(token || '');
  const stored = /^[a-f0-9-]{36}$/i.test(key)
    ? CacheService.getScriptCache().get('COM_SESSION_' + key) : null;
  if (stored) {
    const session = JSON.parse(stored);
    const empKey = normalizeEmpIdKey(session.empId);
    if (empKey !== 'BB' && !WAL_EMP_IDS.includes(empKey)) return session;
  }
  throw new Error('เซสชันหมดอายุ กรุณาเข้าสู่ระบบใหม่');
}

function endCommissionSession(token) {
  const key = String(token || '');
  if (/^[a-f0-9-]{36}$/i.test(key)) CacheService.getScriptCache().remove('COM_SESSION_' + key);
}

function getCommissionSessionIds_(session, useSharedBills) {
  const isSharedPayee = Object.keys(SP_PAYEES)
    .some(id => normalizeEmpIdKey(id) === normalizeEmpIdKey(session.empId));
  return useSharedBills && session.loginType === 'normal' && isSharedPayee
    ? SP_EMP_IDS : session.visibleIds;
}

function checkCommissionLogin_(empId, password) {
  const idRaw = String(empId).trim();
  const id = idRaw.toUpperCase();
  if (id === 'BB') return {success: false, message: 'กรุณาเข้าสู่ระบบด้วยรหัสพนักงานของตัวเอง'};
  const approvers = getApprovers_();
  const inputPassword = String(password == null ? '' : password);

  const admins = getRolePasswordMap_(ADMIN_USERS, 'ADMIN_PW_OVERRIDES');
  const accounts = getRolePasswordMap_(ACCOUNT_USERS, 'ACCOUNT_PW_OVERRIDES');

  if (admins[idRaw] || admins[id]) {
    const key = admins[idRaw] ? idRaw : id;
    if (admins[key] === inputPassword) return buildRoleLoginResult(key, 'admin');
    return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
  }

  if (approvers[idRaw] || approvers[id]) {
    const key = approvers[idRaw] ? idRaw : id;
    if (approvers[key] === inputPassword) return buildRoleLoginResult(key, 'approver');
    return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
  }

  if (accounts[idRaw] || accounts[id]) {
    const key = accounts[idRaw] ? idRaw : id;
    if (accounts[key] === inputPassword) return buildRoleLoginResult(key, 'account');
    return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
  }

  if (id === 'SP') return {success:false, message:'กรุณาเข้าสู่ระบบด้วยรหัสพนักงานของตัวเอง'};

  const empKey = normalizeEmpIdKey(idRaw);
  if (WAL_EMP_IDS.includes(empKey)) {
    return {success: false, message: 'กรุณาใช้รหัสพนักงาน 0620009 เพื่อเข้าสู่ระบบ'};
  }
  if (empKey === normalizeEmpIdKey(WAL_SUMMARY_EMP_ID)) {
    const customPw = getEmployeeCustomPassword_(WAL_SUMMARY_EMP_ID, getNormalPasswords_());
    const expectedPassword = customPw || getDefaultPasswordForUser(WAL_SUMMARY_EMP_ID, 'merged');
    if (inputPassword !== expectedPassword) {
      return { success: false, message: customPw ? 'รหัสผ่านไม่ถูกต้อง' : 'รหัสผ่านเริ่มต้นไม่ถูกต้อง' };
    }
    return {
      success: true,
      empId: WAL_SUMMARY_EMP_ID,
      isApprover: false,
      loginType: 'merged',
      visibleIds: [WAL_SUMMARY_EMP_ID, ...WAL_EMP_IDS],
      exportName: WAL_SUMMARY_EMP_NAME,
      passwordChanged: !!customPw,
      requirePasswordChangeReminder: !customPw,
      defaultPasswordLabel: expectedPassword
    };
  }

  const empSheet = getSheet(SHEET_EMPRATE);
  const empData = empSheet ? empSheet.getDataRange().getValues() : [];
  if (empData.length < 2) return { success: false, message: 'ไม่พบข้อมูลพนักงาน' };

  const idIdx = empData[0].indexOf('รหัสพนักงาน');
  let empFound = false;

  for (let i = 1; i < empData.length; i++) {
    if (String(empData[i][idIdx]).trim() === idRaw ||
        (Object.prototype.hasOwnProperty.call(SP_PAYEES, idRaw) &&
          normalizeEmpIdKey(empData[i][idIdx]) === normalizeEmpIdKey(idRaw))) {
      empFound = true;
      break;
    }
  }

  if (!empFound) return { success: false, message: 'ไม่พบรหัสพนักงาน' };

  const normalPws = getNormalPasswords_();
  const customPw = normalPws[idRaw];
  const expectedPassword = customPw || getDefaultPasswordForUser(idRaw, 'normal');
  if (inputPassword !== expectedPassword) {
    return { success: false, message: customPw ? 'รหัสผ่านไม่ถูกต้อง' : 'รหัสผ่านเริ่มต้นไม่ถูกต้อง' };
  }

  return {
    success: true,
    empId: idRaw,
    isApprover: false,
    loginType: 'normal',
    visibleIds: [idRaw],
    passwordChanged: !!customPw,
    requirePasswordChangeReminder: !customPw,
    defaultPasswordLabel: expectedPassword
  };
}

// ─── ApproveStatus ───────────────────────────────────────────
function openApproveSS_() {
  return SpreadsheetApp.openById(SPREADSHEET_APPROVE_ID);
}

function getApproveSheet_() {
  const sheet = openApproveSS_().getSheetByName(SHEET_APPROVE);
  if (!sheet || !sheet.getLastRow()) throw new Error('ไม่พบชีต ApproveStatus หรือหัวตารางเดิม');
  return sheet;
}

function getApproveMap_(fresh = false) {
  const cached = fresh ? null : cacheGetJson('APPROVE_MAP_V8');
  if (cached) return cached;

  const sh = getApproveSheet_();
  const data = sh.getDataRange().getValues();
  const map = {};

  const headers = data[0].map(h => String(h).trim());
  const idxDocuNo      = headers.indexOf('DocuNo');
  const idxSaxa        = headers.indexOf('สาขา');
  const idxStatus      = headers.indexOf('Approved');
  if ([idxDocuNo, idxSaxa, idxStatus].some(index => index < 0)) {
    throw new Error('ApproveStatus ต้องมีคอลัมน์ DocuNo, สาขา และ Approved');
  }
  const idxApprovedBy  = headers.indexOf('ApprovedBy');
  const idxApprovedDate= headers.indexOf('Approved Date');
  const idxDelivDate   = headers.indexOf('วันที่ส่งของ');
  const idxRemark      = headers.indexOf('Remark');
  const idxRecpNo      = headers.indexOf('RecpNo');
  const idxRecpDate    = headers.indexOf('RecpDate');

  for (let i = 1; i < data.length; i++) {
    const docuNo = String(data[i][idxDocuNo >= 0 ? idxDocuNo : 0] || '').trim();
    const saxa   = String(data[i][idxSaxa   >= 0 ? idxSaxa   : 4] || '').trim();
    if (!docuNo) continue;
    const key = overdueKey_(docuNo, saxa);
    map[key] = {
      status:       idxStatus       >= 0 ? (data[i][idxStatus]       || 'Pending') : 'Pending',
      approvedBy:   idxApprovedBy   >= 0 ? (data[i][idxApprovedBy]   || '')        : '',
      approvedDate: idxApprovedDate >= 0 ? formatDateTime(data[i][idxApprovedDate]) : '',
      delivDate:    idxDelivDate    >= 0 ? formatDate(data[i][idxDelivDate])        : '',
      remark:       idxRemark       >= 0 ? String(data[i][idxRemark]  || '')        : '',
      recpNo:       idxRecpNo       >= 0 ? String(data[i][idxRecpNo]  || '')        : '',
      recpDate:     idxRecpDate     >= 0 ? formatDate(data[i][idxRecpDate])         : ''
    };
  }

  cachePutJsonSafe('APPROVE_MAP_V8', map, 60);
  return map;
}

function getOverduePermissions_(employeeId, loginType) {
  const allActions = normalizeEmpIdKey(employeeId) === normalizeEmpIdKey('0125023');
  return {
    edit: allActions || loginType === 'account',
    approve: allActions || loginType === 'approver'
  };
}

function overdueKey_(docuNo, branch) {
  return JSON.stringify([normalizeDocNo(docuNo), normalizeCompany(branch)]);
}

function parseOverdueDeliveryDate_(value) {
  if (value === '') return '';
  const parts = /^(\d{4})-(\d{2})-(\d{2})$/.exec(value);
  if (parts) {
    const [year, month, day] = parts.slice(1).map(Number);
    const date = new Date(year, month - 1, day);
    if (date.getFullYear() === year && date.getMonth() === month - 1 && date.getDate() === day) return date;
  }
  throw new Error('วันที่ส่งของไม่ถูกต้อง');
}

function saveOverdueChanges(items, sessionToken) {
  const session = getCommissionSession_(sessionToken);
  const rights = getOverduePermissions_(session.empId, session.loginType);
  if (!rights.edit && !rights.approve) throw new Error('ไม่มีสิทธิ์แก้ไขรายการ Overdue');
  if (!Array.isArray(items) || !items.length) throw new Error('ไม่มีรายการที่ต้องบันทึก');
  const statuses = ['Pending', 'Approved', 'Not Approve'];
  const visible = new Map(getOverdueData(sessionToken).rows.map(row => [overdueKey_(row.docuNo, row.branch), row]));
  const keys = new Set();
  const changes = items.map(item => {
    if (!item || typeof item !== 'object') throw new Error('รายการไม่ถูกต้อง');
    const key = overdueKey_(item.docuNo, item.branch);
    const bill = visible.get(key);
    if (!bill || !bill.docuNo || !bill.branch) throw new Error('ไม่พบบิล Overdue ในรายการที่เข้าถึงได้');
    if (keys.has(key)) throw new Error('พบเลขที่บิลและสาขาซ้ำในรายการที่ต้องบันทึก');
    keys.add(key);
    const patch = {};
    for (const field of Object.keys(item)) {
      if (field === 'docuNo' || field === 'branch') continue;
      if (field === 'status' && rights.approve && statuses.includes(item.status)) patch.status = item.status;
      else if (field === 'delivDate' && rights.edit && typeof item.delivDate === 'string') {
        patch.delivDate = parseOverdueDeliveryDate_(item.delivDate);
      } else if (field === 'remark' && rights.edit && typeof item.remark === 'string') {
        patch.remark = item.remark;
      } else throw new Error('ข้อมูลไม่ถูกต้องหรือไม่มีสิทธิ์แก้ไขช่องนี้');
    }
    if (!Object.keys(patch).length) throw new Error('ไม่มีข้อมูลที่ต้องบันทึก');
    return {key, bill, patch};
  });

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = getApproveSheet_();
    const data = sheet.getDataRange().getValues();
    const index = Object.fromEntries(data[0].map((header, i) => [String(header).trim(), i]));
    const required = ['DocuNo', 'สาขา', 'Approved'];
    if (changes.some(({patch}) => patch.status !== undefined)) required.push('ApprovedBy', 'Approved Date');
    if (changes.some(({patch}) => patch.delivDate !== undefined)) required.push('วันที่ส่งของ');
    if (changes.some(({patch}) => patch.remark !== undefined)) required.push('Remark');
    const missing = required.filter(header => index[header] === undefined);
    if (missing.length) throw new Error('ApproveStatus ไม่มีคอลัมน์ ' + missing.join(', '));
    const rows = new Map();
    data.slice(1).forEach((row, offset) => {
      rows.set(overdueKey_(row[index.DocuNo], row[index['สาขา']]), {row, number: offset + 2});
    });
    const tableWidth = data[0].length;
    const additions = [];
    const writes = new Map();
    const now = new Date();
    const saved = changes.map(({key, bill, patch}) => {
      const existing = rows.get(key);
      const row = existing ? existing.row : Array(tableWidth).fill('');
      const savedDate = formatDate(row[index['วันที่ส่งของ']]);
      const accountDate = session.loginType === 'account' ? (savedDate || bill.delivDate) : '';
      if (accountDate && patch.delivDate !== undefined && formatDate(patch.delivDate) !== accountDate) {
        throw new Error('บิล ' + bill.docuNo + ' มีวันที่ส่งของแล้ว กรุณาโหลดรายการใหม่');
      }
      if (!existing) {
        const metadata = {
          DocuNo: bill.docuNo, DocuDate: bill.docuDate, 'ชื่อลูกค้า': bill.custName,
          'ชื่อพนักงาน': bill.empName, 'สาขา': bill.branch, 'งวดคิดคอม': bill.period,
          RecpNo: bill.recpNo, RecpDate: bill.recpDate, 'ยอดสุทธิ': bill.amnt, Approved: 'Pending'
        };
        Object.entries(metadata).forEach(([header, value]) => {
          if (index[header] !== undefined) row[index[header]] = value;
        });
      }
      const updates = {};
      if (patch.status !== undefined && patch.status !== (row[index.Approved] || 'Pending')) {
        updates.Approved = patch.status;
        updates.ApprovedBy = patch.status === 'Pending' ? '' : session.empId;
        updates['Approved Date'] = patch.status === 'Pending' ? '' : now;
      }
      if (!accountDate && patch.delivDate !== undefined && formatDate(patch.delivDate) !== savedDate) {
        updates['วันที่ส่งของ'] = patch.delivDate;
      }
      if (patch.remark !== undefined && patch.remark !== String(row[index.Remark] || '')) updates.Remark = patch.remark;
      for (const [header, value] of Object.entries(updates)) {
        const column = index[header];
        row[column] = value;
        if (existing) {
          if (!writes.has(header)) writes.set(header, []);
          writes.get(header).push({number: existing.number, value: overdueSheetValue_(value)});
        }
      }
      if (!existing) additions.push(row.map(overdueSheetValue_));
      return {
        docuNo: bill.docuNo, branch: bill.branch,
        status: row[index.Approved] || 'Pending',
        approvedBy: row[index.ApprovedBy] || '',
        approvedDate: formatDateTime(row[index['Approved Date']]),
        delivDate: formatDate(row[index['วันที่ส่งของ']]) || accountDate,
        remark: String(row[index.Remark] || '')
      };
    });

    const dateFormats = {'วันที่ส่งของ': 'dd/MM/yyyy', 'Approved Date': 'dd/MM/yyyy HH:mm:ss'};
    for (const [header, cells] of writes) {
      const column = index[header] + 1;
      cells.sort((a, b) => a.number - b.number);
      for (let i = 0; i < cells.length;) {
        const first = cells[i].number;
        const values = [[cells[i++].value]];
        while (i < cells.length && cells[i].number === first + values.length) {
          values.push([cells[i++].value]);
        }
        const range = sheet.getRange(first, column, values.length, 1);
        range.setValues(values);
        if (dateFormats[header]) range.setNumberFormat(dateFormats[header]);
      }
    }

    if (additions.length) {
      const first = sheet.getLastRow() + 1;
      sheet.getRange(first, 1, additions.length, tableWidth).setValues(additions);
      if (index['วันที่ส่งของ'] !== undefined) {
        sheet.getRange(first, index['วันที่ส่งของ'] + 1, additions.length, 1).setNumberFormat('dd/MM/yyyy');
      }
      if (index['Approved Date'] !== undefined) {
        sheet.getRange(first, index['Approved Date'] + 1, additions.length, 1).setNumberFormat('dd/MM/yyyy HH:mm:ss');
      }
    }
    SpreadsheetApp.flush();
    return {success: true, rows: saved};
  } finally {
    try {
      clearDataCaches();
    } finally {
      lock.releaseLock();
    }
  }
}

function overdueSheetValue_(value) {
  return typeof value === 'string' && value.startsWith('=') ? "'" + value : value;
}

function getOverdueDeliveryDates(sessionToken) {
  return getOverdueDeliveryDatesForRows_(getOverdueData(sessionToken).rows);
}

function getOverduePageData(sessionToken) {
  const session = getCommissionSession_(sessionToken);
  const result = getOverdueDataForSession_(session);
  if (session.loginType !== 'account') result.deliveryDates = getOverdueDeliveryDatesForRows_(result.rows);
  return result;
}

function getOverdueDeliveryDatesForRows_(rows) {
  return getDeliveryDatesByList_(rows.map(row => ({docNo: row.docuNo, branch: row.branch})));
}

// ─── EmpRate ─────────────────────────────────────────────────
function getOrCreateEmpRateSheet() {
  const ss = openSS();
  let sh = ss.getSheetByName(SHEET_EMPRATE);

  const HEADERS = ['รหัสพนักงาน', 'ชื่อหนักงาน', 'สาขา', 'com %', 'com % SALE SUPPORT', 'com % OR', 'สถานะ'];

  if (!sh) {
    sh = ss.insertSheet(SHEET_EMPRATE);
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    return sh;
  }

  const lastCol = Math.max(sh.getLastColumn(), HEADERS.length);
  const existing = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());

  HEADERS.forEach((h, i) => {
    if (!existing.includes(h)) {
      sh.getRange(1, i + 1).setValue(h);
    }
  });

  return sh;
}


function getDeletedEmpIdMap() {
  const rows = sheetToObjects(getOrCreateEmpRateSheet());
  const map = {};
  rows.forEach(r => {
    const id = String(r['รหัสพนักงาน'] || '').trim();
    const status = String(r['สถานะ'] || 'OK').trim().toUpperCase();
    if (id && status === 'DELETED') map[id] = true;
  });
  return map;
}

function isEmpRateDeleted(empId, deletedMap) {
  const id = String(empId || '').trim();
  return !!(id && deletedMap && deletedMap[id]);
}

function syncEmpRateFromReport() {
  // เพิ่มพนักงานใน EmpRate ได้จากการกรอกที่ชีต EmpRate เท่านั้น
  return { added: 0, message: 'จัดการ EmpRate ที่ Google Sheet เท่านั้น' };
  const reportRows = sheetToObjects(getSheet(SHEET_REPORT));
  const sh = getOrCreateEmpRateSheet();
  const data = sh.getDataRange().getValues();
  const headers = data[0].map(h => String(h || '').trim());

  const idx = name => headers.indexOf(name);
  const idCol = idx('รหัสพนักงาน');
  const nameCol = idx('ชื่อหนักงาน') >= 0 ? idx('ชื่อหนักงาน') : idx('ชื่อพนักงาน');
  const branchCol = idx('สาขา');
  const comCol = idx('com %');
  const saleCol = idx('com % SALE SUPPORT');
  const orCol = idx('com % OR');
  const statusCol = idx('สถานะ');

  const existingIds = {};
  for (let i = 1; i < data.length; i++) {
    const id = String(data[i][idCol] || '').trim();
    if (id) existingIds[id] = true;
  }

  const toAppend = [];
  const seenNew = {};

  reportRows.forEach(r => {
    const empId = getEmpIdFromRow(r);
    if (!empId || existingIds[empId] || seenNew[empId]) return;

    const row = Array(headers.length).fill('');
    if (idCol >= 0) row[idCol] = empId;
    if (nameCol >= 0) row[nameCol] = r['ชื่อพนักงาน'] || '';
    if (branchCol >= 0) row[branchCol] = String(r['สาขา'] || '').trim();
    if (comCol >= 0) row[comCol] = 0;
    if (saleCol >= 0) row[saleCol] = 0;
    if (orCol >= 0) row[orCol] = 0;
    if (statusCol >= 0) row[statusCol] = 'NEW';

    toAppend.push(row);
    seenNew[empId] = true;
  });

  if (toAppend.length) {
    sh.getRange(sh.getLastRow() + 1, 1, toAppend.length, headers.length).setValues(toAppend);
    clearDataCaches();
  }

  return {
    added: toAppend.length
  };
}

function getEmpRates() {
  const cached = cacheGetJson('EMP_RATES_V7');
  if (cached) return cached;

  const rows = sheetToObjects(getOrCreateEmpRateSheet());
  const map = {};

  rows.forEach(r => {
    const id = String(r['รหัสพนักงาน'] || '').trim();
    const status = String(r['สถานะ'] || 'OK').trim().toUpperCase() || 'OK';
    if (!id || status === 'DELETED') return;

    const com  = normalizeRate(r['com %']);
    const sale = normalizeRate(r['com % SALE SUPPORT']);
    const orr  = normalizeRate(r['com % OR']);

    map[id] = {
      name: r['ชื่อหนักงาน'] || r['ชื่อพนักงาน'] || '',
      branch: String(r['สาขา'] || '').trim(),
      comRate: com.display,
      saleRate: sale.display,
      orRate: orr.display,
      status: status,
      comFactor: com.factor,
      saleFactor: sale.factor,
      orFactor: orr.factor
    };
  });

  cachePutJsonSafe('EMP_RATES_V7', map, 300);
  return map;
}

function getEmpRateData() {
  const rows = sheetToObjects(getOrCreateEmpRateSheet()).map(r => {
    const id = String(r['รหัสพนักงาน'] || '').trim();
    const status = String(r['สถานะ'] || 'OK').trim().toUpperCase() || 'OK';
    return {
      empId: id,
      empName: String(r['ชื่อหนักงาน'] || r['ชื่อพนักงาน'] || ''),
      branch: String(r['สาขา'] || '').trim(),
      comRate: normalizeRate(r['com %']).display,
      saleRate: normalizeRate(r['com % SALE SUPPORT']).display,
      orRate: normalizeRate(r['com % OR']).display,
      status: status
    };
  }).filter(r => r.empId && r.status !== 'DELETED');

  rows.sort((a, b) => {
    if ((a.status === 'NEW') !== (b.status === 'NEW')) return a.status === 'NEW' ? -1 : 1;
    const nameA = (a.empName || '').toLowerCase();
    const nameB = (b.empName || '').toLowerCase();
    if (nameA === nameB) return a.empId.localeCompare(b.empId);
    return nameA.localeCompare(nameB, 'th');
  });

  return {
    rows: rows,
    newCount: rows.filter(r => r.status === 'NEW').length,
    branches: [...new Set(rows.map(r => r.branch).filter(Boolean))].sort()
  };
}

function saveEmpRateRows(items) {
  return { success: false, message: 'แก้ไข EmpRate ที่ Google Sheet เท่านั้น' };
  if (!items || !items.length) return { success: true, updated: 0 };

  const sh = getOrCreateEmpRateSheet();
  const data = sh.getDataRange().getValues();
  const headers = data[0].map(h => String(h || '').trim());

  const idx = name => headers.indexOf(name);
  const idCol = idx('รหัสพนักงาน');
  const nameCol = idx('ชื่อหนักงาน') >= 0 ? idx('ชื่อหนักงาน') : idx('ชื่อพนักงาน');
  const branchCol = idx('สาขา');
  const comCol = idx('com %');
  const saleCol = idx('com % SALE SUPPORT');
  const orCol = idx('com % OR');
  const statusCol = idx('สถานะ');

  const rowMap = {};
  for (let i = 1; i < data.length; i++) {
    const id = String(data[i][idCol] || '').trim();
    if (id) rowMap[id] = i + 1;
  }

  const toAppend = [];
  let updated = 0;

  items.forEach(item => {
    const empId = String(item.empId || '').trim();
    if (!empId) return;

    const rowNo = rowMap[empId];
    const comVal = parseFloat(item.comRate);
    const saleVal = parseFloat(item.saleRate);
    const orVal = parseFloat(item.orRate);
    const statusVal = String(item.status || 'OK').trim().toUpperCase() || 'OK';

    if (rowNo) {
      if (nameCol >= 0) sh.getRange(rowNo, nameCol + 1).setValue(item.empName || '');
      if (branchCol >= 0) sh.getRange(rowNo, branchCol + 1).setValue(item.branch || '');
      if (comCol >= 0) sh.getRange(rowNo, comCol + 1).setValue(isNaN(comVal) ? 0 : comVal);
      if (saleCol >= 0) sh.getRange(rowNo, saleCol + 1).setValue(isNaN(saleVal) ? 0 : saleVal);
      if (orCol >= 0) sh.getRange(rowNo, orCol + 1).setValue(isNaN(orVal) ? 0 : orVal);
      if (statusCol >= 0) sh.getRange(rowNo, statusCol + 1).setValue(statusVal);
      updated++;
    } else {
      const row = Array(headers.length).fill('');
      if (idCol >= 0) row[idCol] = empId;
      if (nameCol >= 0) row[nameCol] = item.empName || '';
      if (branchCol >= 0) row[branchCol] = item.branch || '';
      if (comCol >= 0) row[comCol] = isNaN(comVal) ? 0 : comVal;
      if (saleCol >= 0) row[saleCol] = isNaN(saleVal) ? 0 : saleVal;
      if (orCol >= 0) row[orCol] = isNaN(orVal) ? 0 : orVal;
      if (statusCol >= 0) row[statusCol] = statusVal;
      toAppend.push(row);
      updated++;
    }
  });

  if (toAppend.length) {
    sh.getRange(sh.getLastRow() + 1, 1, toAppend.length, headers.length).setValues(toAppend);
  }

  clearDataCaches();

  return { success: true, updated: updated };
}

function addEmpRateRow(item) {
  return { success: false, message: 'เพิ่มพนักงานที่ Google Sheet ชีต EmpRate เท่านั้น' };
  if (!item) return { success: false, message: 'ไม่พบข้อมูล' };

  const empId = String(item.empId || '').trim();
  const empName = String(item.empName || '').trim();
  const branch = String(item.branch || '').trim();
  const comRate = String(item.comRate == null ? '' : item.comRate).trim();
  const saleRate = String(item.saleRate == null ? '' : item.saleRate).trim();
  const orRate = String(item.orRate == null ? '' : item.orRate).trim();

  if (!empId || !empName || !branch || comRate === '' || saleRate === '' || orRate === '') {
    return { success: false, message: 'กรุณากรอกข้อมูลให้ครบทุกช่อง' };
  }

  const sh = getOrCreateEmpRateSheet();
  const data = sh.getDataRange().getValues();
  const headers = data[0].map(h => String(h || '').trim());
  const idCol = headers.indexOf('รหัสพนักงาน');

  const statusCol = headers.indexOf('สถานะ');
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][idCol] || '').trim() === empId) {
      const currentStatus = statusCol >= 0 ? String(data[i][statusCol] || '').trim().toUpperCase() : '';
      if (currentStatus === 'DELETED') {
        return saveEmpRateRows([{
          empId: empId,
          empName: empName,
          branch: branch,
          comRate: comRate,
          saleRate: saleRate,
          orRate: orRate,
          status: 'OK'
        }]);
      }
      return { success: false, message: 'รหัสพนักงานนี้มีอยู่แล้ว' };
    }
  }

  return saveEmpRateRows([{
    empId: empId,
    empName: empName,
    branch: branch,
    comRate: comRate,
    saleRate: saleRate,
    orRate: orRate,
    status: 'OK'
  }]);
}


function deleteEmpRateRows(empIds, deletedBy) {
  return { success: false, message: 'ลบพนักงานที่ Google Sheet ชีต EmpRate เท่านั้น' };
  const ids = [...new Set((empIds || []).map(id => String(id || '').trim()).filter(Boolean))];
  if (!ids.length) return { success: false, message: 'ไม่พบรหัสพนักงาน' };

  const sh = getOrCreateEmpRateSheet();
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return { success: false, message: 'ไม่พบข้อมูล EmpRate' };

  const headers = data[0].map(h => String(h || '').trim());
  const idCol = headers.indexOf('รหัสพนักงาน');
  const statusCol = headers.indexOf('สถานะ');
  if (idCol < 0 || statusCol < 0) return { success: false, message: 'ไม่พบคอลัมน์ที่จำเป็น' };

  const targetMap = {};
  ids.forEach(id => { targetMap[id] = true; });

  let deleted = 0;
  const missing = [];
  const found = {};

  for (let i = 1; i < data.length; i++) {
    const id = String(data[i][idCol] || '').trim();
    if (!id || !targetMap[id]) continue;
    found[id] = true;
    if (String(data[i][statusCol] || '').trim().toUpperCase() !== 'DELETED') {
      data[i][statusCol] = 'DELETED';
      deleted++;
    }
  }

  ids.forEach(id => { if (!found[id]) missing.push(id); });

  if (deleted > 0) {
    sh.getRange(2, 1, data.length - 1, headers.length).setValues(data.slice(1));
    SpreadsheetApp.flush();
    clearDataCaches();
  }

  return { success: true, deleted: deleted, requested: ids.length, missing: missing, deletedBy: deletedBy || '' };
}

function deleteEmpRateRow(empId, deletedBy) {
  const result = deleteEmpRateRows([empId], deletedBy);
  if (result.success) {
    result.empId = String(empId || '').trim();
  }
  return result;
}

function getOverdueKeyMap(rows) {
  const map = {};
  (rows || sheetToObjects(getSheet(SHEET_OVERDUE))).forEach(r => {
    if (normalizeDocNo(r.DocuNo)) map[overdueKey_(r.DocuNo, r['สาขา'])] = true;
  });
  return map;
}

function commissionApprovalStatus_(approveMap, docuNo, branch) {
  return String(approveMap[overdueKey_(docuNo, branch)]?.status || '').trim().toLowerCase();
}

function isOverdueApproved_(approveMap, docuNo, branch) {
  return ['approved', 'approve'].includes(commissionApprovalStatus_(approveMap, docuNo, branch));
}

function isPaidReportRow(row, approveMap, overdueKeyMap) {
  const branch = row['สาขา'];
  const status = commissionApprovalStatus_(approveMap, row.DocuNo, branch);
  if (status === 'not approve') return false;
  return !overdueKeyMap[overdueKey_(row.DocuNo, branch)] || isOverdueApproved_(approveMap, row.DocuNo, branch);
}

function rejectedCommissionCreditNotes_(rows, approveMap) {
  const notes = new Map();
  rows.forEach(row => {
    if (!normalizeDocNo(row.DocuNo).startsWith('CN')) return;
    const branch = row['สาขา'];
    const key = detailBillKey_(row.DocuNo, branch);
    if (notes.has(key)) return;
    const ref = [row.RefDocuNo, row.lastinvno].find(value => normalizeDocNo(value) &&
      commissionApprovalStatus_(approveMap, value, branch) === 'not approve');
    if (ref) notes.set(key, String(ref).trim());
  });
  return notes;
}

const EXCLUDED_COMMISSION_BASES = Object.freeze({limited: 0, regular: 0, total: 0});

function commissionAmount_(value) {
  const cleaned = String(value ?? '').trim().replace(/,/g, '').replace(/^\((.+)\)$/, '-$1');
  if (/^#(?:REF!|VALUE!|N\/A|NUM!|DIV\/0!|NAME\?|NULL!|SPILL!|CALC!)$/i.test(cleaned)) {
    throw new Error('พบข้อผิดพลาดในค่าที่บันทึกไว้ในไฟล์ Excel ต้นทาง (' + cleaned + ')');
  }
  const number = Number(cleaned);
  return Number.isFinite(number) ? number : 0;
}

function commissionBases_(row) {
  const limited = commissionAmount_(row['คิดค่าคอม0.5']);
  const regular = commissionAmount_(row['คิดค่าคอมปกติ']);
  return {limited, regular, total: limited + regular};
}

function commissionAtRate_(bases, factor) {
  return bases.limited * Math.min(factor, COMMISSION_LIMITED_RATE) + bases.regular * factor;
}

function commissionSourceRate_(rates, sourceId, byKey) {
  return rates[sourceId] || byKey.get(normalizeEmpIdKey(sourceId)) ||
    (sourceId === 'D1120002' ? rates['1120002'] : sourceId === '1120002' ? rates.D1120002 : null);
}

// ─── Build employee dropdown ─────────────────────────────────
function buildEmpList(rows) {
  const list = [];
  const seenIds = new Set();
  const allIds = [...new Set(rows.map(r => String(r.empId || '').trim()).filter(Boolean))];
  const allIdKeys = new Set(allIds.map(normalizeEmpIdKey));

  const addGroup = (groupId, label, ids) => {
    // Keep the actual IDs from the report rows so the UI selection can match
    // rows whether Sheets returned a numeric ID or a zero-padded text ID.
    const inData = ids.filter(id => allIdKeys.has(normalizeEmpIdKey(id)))
      .map(id => allIds.find(actualId => normalizeEmpIdKey(actualId) === normalizeEmpIdKey(id)))
      .filter((id, index, arr) => id && arr.indexOf(id) === index);
    if (!inData.length) return;

    list.push({ id: groupId, name: label, exportName: label, isGroup: true, memberIds: inData });
    inData.forEach(id => {
      seenIds.add(id);
      const r = rows.find(x => x.empId === id);
      list.push({
        id,
        name: r ? r.empName : id,
        exportName: label,
        isGroup: false,
        isSub: true,
        parentId: groupId
      });
    });
  };

  addGroup('__SP__', 'Shopee Lazada', SP_EMP_IDS);
  addGroup('__WAL__', 'วัลยา รุ้งคีรีศักดิ์', WAL_EMP_IDS);
  addGroup('__ACH__', 'อัจฉรา แสนบุตรดี', ACH_EMP_IDS);

  const empMap = {};
  rows.forEach(r => {
    if (!seenIds.has(r.empId) && !empMap[r.empId]) empMap[r.empId] = r.empName;
  });

  Object.entries(empMap)
    .sort((a, b) => a[1].localeCompare(b[1], 'th'))
    .forEach(([id, name]) => {
      list.push({ id, name, exportName: name, isGroup: false, isSub: false });
    });

  return list;
}

function roundCommissionAmount_(amount) {
  const satang = Math.abs(amount) * 100;
  return Math.sign(amount) * Math.round(satang + satang * Number.EPSILON) / 100;
}

function getShopeeLazadaViewRows_(reportRows, visibleIds, empRates, ratesByKey, deletedMap, approveMap, overdueKeyMap, commissionRows, selection, rejectedNotes) {
  const allowed = new Set((visibleIds || []).map(normalizeEmpIdKey));
  const payees = Object.keys(SP_PAYEES).filter(id => !allowed.size || allowed.has(normalizeEmpIdKey(id)));
  if (!payees.length) return [];

  const sourceIds = new Map(SP_EMP_IDS.map(id => [normalizeEmpIdKey(id), id]));
  const groups = new Map();
  const original = new Map(commissionRows.filter(r => String(r.branch).toUpperCase() === 'BK')
    .map(r => [[normalizeEmpIdKey(r.empId), r.period, r.paidStatus].join('|'), r]));
  reportRows.forEach(row => {
    const rawId = getEmpIdFromRow(row);
    const id = sourceIds.get(normalizeEmpIdKey(rawId));
    const branch = String(row['สาขา'] || '').trim().toUpperCase();
    const period = detailBillPeriod_(row);
    const rate = commissionSourceRate_(empRates, rawId, ratesByKey);
    if (!id || branch !== 'BK' || !period || !rate ||
        isEmpRateDeleted(rawId, deletedMap) || isEmpRateDeleted(id, deletedMap)) return;
    const rejectedRefDocuNo = rejectedNotes.get(detailBillKey_(row.DocuNo, branch));
    const bases = commissionBases_(row);
    if (!rejectedRefDocuNo && !bases.limited && !bases.regular) return;
    const factor = 0.01;
    const comm = commissionAtRate_(bases, factor);
    const paidStatus = !rejectedRefDocuNo && isPaidReportRow(row, approveMap, overdueKeyMap) ? 'PAID' : 'UNPAID';
    const key = period + '|' + paidStatus;
    if (!groups.has(key)) groups.set(key, { period, branch, paidStatus, base: 0, comm: 0 });
    const group = groups.get(key);
    if (!rejectedRefDocuNo) {
      group.base += bases.total;
      group.comm += comm;
    }
    if (selection && (selection.all || (group.period === selection.period &&
        (!selection.branch || group.branch === selection.branch) &&
        payees.some(id => normalizeEmpIdKey(id) === selection.empId)))) {
      (group.bills || (group.bills = [])).push(
        commissionBreakdownBill_(row, {limited: bases.limited / 2, regular: bases.regular / 2},
          factor, comm / 2, 0, 0, rejectedRefDocuNo));
    }
  });

  function makeSummaryRow(group, empId, empName, totalAmnt, totalComm, totalSale, totalOr, moneyDecimals) {
    const paid = group.paidStatus === 'PAID';
    return {
      empId, empName, period: group.period, branch: group.branch, paidStatus: group.paidStatus,
      totalAmnt, totalComm, totalSale, totalOr, moneyDecimals,
      paidComm: paid ? totalComm : 0,
      unpaidAmnt: paid ? 0 : totalAmnt,
      unpaidComm: paid ? 0 : totalComm
    };
  }

  const individual = [];
  groups.forEach(group => {
    const totalComm = roundCommissionAmount_(group.comm);
    const originalRow = id => original.get([normalizeEmpIdKey(id), group.period, group.paidStatus].join('|'));
    payees.forEach(id => {
      const own = originalRow(id);
      const summary = makeSummaryRow(group, id, own?.empName || SP_PAYEES[id],
        group.base / 2, totalComm / 2, own?.totalSale || 0, own?.totalOr || 0, 3);
      if (commissionBreakdownMatches_(summary, selection)) {
        const extras = (own?.bills || []).filter(bill => bill.sale || bill.or)
          .map(bill => ({...bill, supportLimitedBase:bill.limitedBase, supportRegularBase:bill.regularBase, amnt: 0, limitedBase: 0, regularBase: 0, limitedRate: 0, comRate: 0, comm: 0}));
        summary.bills = [...(group.bills || []), ...extras];
      }
      individual.push(summary);
    });
  });
  return individual;
}

// ─── Tab 1: Commission ───────────────────────────────────────
function attachHalfPercentRemarks_(summaries) {
  const groups=new Map();
  const key=(period,doc,branch,id)=>JSON.stringify([period,detailBillKey_(doc,branch),normalizeEmpIdKey(id)]);
  for(const summary of summaries){
    for(const bill of summary.bills||[]){
      if(!bill.docuNo || bill.rejectedRefDocuNo)continue;
      const targets=[bill.limitedBase,bill.regularBase];
      [bill.limitedRate,bill.comRate].forEach((rate,i)=>{
        if(Math.abs(Number(rate)-0.5)>1e-9||!Number.isFinite(Number(rate))||!targets[i])return;
        const k=key(summary.period,bill.docuNo,bill.branch,bill.sourceEmpId);
        if(!groups.has(k))groups.set(k,[new Set(),new Set(),[]]);
        groups.get(k)[i].add(bill);
      });
    }
  }
  if(!groups.size)return;
  for(const item of sheetToObjects(getSheet(SHEET_DETAIL))){
    const group=groups.get(key(detailBillPeriod_(item),item.DocuNo,item['สาขา'],getEmpIdFromRow(item)));
    if(!group)continue;
    const pool=['คิดคอม0.5','คิดคอมปกติ'].indexOf(detailCommissionStatus_(item['สถานะค่าคอม']));
    if(pool<0||!group[pool].size)continue;
    const amount=commissionAmount_(item.CommisAmnt);
    if(amount)group[2].push({pool,amount,code:String(item.GoodCode??'').trim()||'(ไม่ระบุรหัส)'});
  }
  const fmt=new Intl.NumberFormat('en-US',{minimumFractionDigits:2,maximumFractionDigits:2});
  for(const [limited,regular,items] of groups.values()){
    const totals=[0,0];
    items.forEach(x=>totals[x.pool]+=x.amount);
    for(const bill of new Set([...limited,...regular])){
      const targets=[limited.has(bill)?bill.limitedBase:0,regular.has(bill)?bill.regularBase:0];
      const notes=[];
      for(const {pool,amount,code} of items){
        if(!targets[pool]||Math.abs(totals[pool])<1e-9)continue;
        const base=amount*(targets[pool]/totals[pool]);
        notes.push('ขายรหัสสินค้า '+code+' = '+fmt.format(base)+' คิดคอม 0.5% = '+fmt.format(base*0.005));
      }
      if(targets.some((v,i)=>v&&Math.abs(totals[i])<1e-9))notes.push('ตรวจสอบรายละเอียดสินค้า 0.5% ใน Detail Commission');
      bill.halfPercentRemark=notes.join('\n');
    }
  }
}

function getCommissionData(sessionToken, withBreakdowns) {
  const session = getCommissionSession_(sessionToken);
  const result = getCommissionData_(getCommissionSessionIds_(session, false), withBreakdowns === true ? {all: true} : null);
  if (withBreakdowns !== true) return result;
  attachHalfPercentRemarks_(result.rows);
  const groups = new Map();
  result.rows.forEach(row => {
    const key = JSON.stringify([normalizeEmpIdKey(row.empId), row.period]);
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(row);
  });
  result.breakdowns = Object.fromEntries([...groups].map(([key, rows]) => {
    const branches = [...new Set(rows.map(row => row.branch))];
    return [key, {
      all: commissionBreakdownFromRows_(rows),
      branches,
      byBranch: branches.length > 1 ? Object.fromEntries(branches.map(branch =>
        [branch, commissionBreakdownFromRows_(rows.filter(row => row.branch === branch))])) : null
    }];
  }));
  result.rows = result.rows.map(({bills, orSources, ...summary}) => summary);
  return result;
}

function getCommissionBreakdown(sessionToken, empId, period, branch) {
  const session = getCommissionSession_(sessionToken);
  return getCommissionBreakdownForSession_(session, empId, period, branch);
}

function getCommissionBreakdownForSession_(session, empId, period, branch, sheets) {
  const selection = {
    empId: normalizeEmpIdKey(empId),
    period: String(period ?? '').trim(),
    branch: String(branch ?? '').trim()
  };
  if (!selection.empId) return {sections: []};
  const visibleIds = getCommissionSessionIds_(session, false);
  if (visibleIds?.length && selection.empId !== BB_TECHNICIAN_ID &&
      !visibleIds.some(id => normalizeEmpIdKey(commissionSummaryEmpId_(id)) === selection.empId)) {
    return {sections: []};
  }
  const rows = getCommissionData_(visibleIds, selection, sheets).rows
    .filter(row => commissionBreakdownMatches_(row, selection));
  if (!sheets) attachHalfPercentRemarks_(rows);
  return commissionBreakdownFromRows_(rows);
}

function commissionBreakdownFromRows_(rows) {
  if (!rows.length) return {sections: []};
  const showOrSources = normalizeEmpIdKey(rows[0].empId) === normalizeEmpIdKey(OR_TRANSFER_TO_ID) ||
    rows.some(row => row.orSources?.size);
  return {
    empName: rows[0].empName,
    empId: rows[0].empId,
    period: rows[0].period,
    orSources: showOrSources ? commissionOrSources_(rows) : null,
    sections: ['PAID', 'UNPAID'].map(status => {
      const group = rows.filter(row => row.paidStatus === status);
      const bills = group.flatMap(row => row.bills || []);
      return {
        status,
        rows: bills,
        totalAmnt: round2(group.reduce((sum, row) => sum + row.totalAmnt, 0)),
        totalComm: group.reduce((sum, row) => sum + row.totalComm, 0),
        totalSale: group.reduce((sum, row) => sum + row.totalSale, 0),
        totalOr: round2(bills.reduce((sum, bill) => sum + bill.or, 0)),
        moneyDecimals: group.some(row => row.moneyDecimals === 3) ? 3 : 2
      };
    })
  };
}

function commissionOrSources_(summaries) {
  const sources = new Map();
  summaries.forEach(summary => {
    const status = summary.paidStatus === 'PAID' ? 'paid' : 'unpaid';
    (summary.orSources || new Map()).forEach(({empId, empName, amount}) => {
      if (!sources.has(empId)) sources.set(empId, {empId, empName, paid: 0, unpaid: 0});
      sources.get(empId)[status] += amount;
    });
  });
  return [...sources.values()].map(source => ({
    ...source,
    paid: round2(source.paid),
    unpaid: round2(source.unpaid),
    total: round2(source.paid + source.unpaid)
  })).sort((a, b) => a.empName.localeCompare(b.empName, 'th') || a.empId.localeCompare(b.empId));
}

function isBBTechnicianCommissionRow_(row) {
  if (normalizeCompany(row.branch) !== 'BB') return false;
  const empId = normalizeEmpIdKey(row.empId);
  return empId === BB_TECHNICIAN_ID || BB_EMP_IDS.some(id => normalizeEmpIdKey(id) === empId);
}

function commissionBreakdownMatches_(summary, selection) {
  if (!selection || selection.all) return Boolean(selection);
  const empId = isBBTechnicianCommissionRow_(summary) ? BB_TECHNICIAN_ID : normalizeEmpIdKey(summary.empId);
  const branch = empId === BB_TECHNICIAN_ID ? 'BB' : summary.branch;
  return empId === selection.empId && summary.period === selection.period &&
    (!selection.branch || branch === selection.branch);
}

function commissionBreakdownBill_(row, bases, factor, comm, sale, or, rejectedRefDocuNo, supportFactor=0) {
  const saleFactor=rejectedRefDocuNo?0:Number(supportFactor||0);
  const includedBases = rejectedRefDocuNo ? EXCLUDED_COMMISSION_BASES : bases;
  const includedRate = rejectedRefDocuNo ? 0 : factor;
  return {
    docuNo: String(row['DocuNo'] || '').trim(),
    sourceEmpId: getEmpIdFromRow(row),
    sourceEmpName: String(getValueByKeys(row, ['ชื่อพนักงาน', 'EmpName'], '')).trim(),
    docuDate: formatDate(row['DocuDate']),
    customer: row['ชื่อลูกค้า'] || '',
    refDocuNo: String(row.RefDocuNo ?? '').trim(),
    lastinvno: String(row.lastinvno ?? '').trim(),
    branch: String(row['สาขา'] || '').trim(),
    custId: String(row['รหัสลูกค้า'] ?? '').trim(),
    saleFactor, saleLimitedFactor: Math.min(saleFactor, COMMISSION_LIMITED_RATE),
    amnt: includedBases.limited + includedBases.regular,
    limitedBase: includedBases.limited, regularBase: includedBases.regular,
    limitedRate: Math.min(includedRate, COMMISSION_LIMITED_RATE) * 100,
    comRate: includedRate * 100,
    comm: rejectedRefDocuNo ? 0 : comm,
    sale: rejectedRefDocuNo ? 0 : sale,
    or: rejectedRefDocuNo ? 0 : or,
    ...(rejectedRefDocuNo ? {rejectedRefDocuNo, excludedComm: comm} : {})
  };
}

function getCommissionBillDetail(sessionToken, empId, period, branch, docuNo, billBranch, sourceEmpId) {
  const breakdown = getCommissionBreakdown(sessionToken, empId, period, branch);
  const key = detailBillKey_(docuNo, billBranch);
  const owner = normalizeEmpIdKey(sourceEmpId);
  if (!owner || !normalizeDocNo(docuNo)) return null;
  const bill = breakdown.sections.flatMap(section => section.rows).find(row =>
    detailBillKey_(row.docuNo, row.branch) === key && normalizeEmpIdKey(row.sourceEmpId) === owner);
  if (!bill) return null;
  return getDetailData_([bill.sourceEmpId], {
    key, period: breakdown.period, rejectedRefDocuNo: bill.rejectedRefDocuNo, excludedComm: bill.excludedComm
  }).rows[0] || null;
}

function getCommissionBillDetails(sessionToken, empId, period, branch) {
  const session = getCommissionSession_(sessionToken);
  const sheets = {
    [SHEET_REPORT]: sheetToObjects(getSheet(SHEET_REPORT)),
    [SHEET_OVERDUE]: sheetToObjects(getSheet(SHEET_OVERDUE))
  };
  const breakdown = getCommissionBreakdownForSession_(session, empId, period, branch, sheets);
  const targets = new Map();
  breakdown.sections.forEach(section => section.rows.forEach(row => {
    if (!row.docuNo || !row.sourceEmpId) return;
    const key = detailBillKey_(row.docuNo, row.branch);
    const owner = normalizeEmpIdKey(row.sourceEmpId);
    const id = JSON.stringify([key, owner]);
    if (!targets.has(id)) targets.set(id, {key, row, sheets: {}});
  }));
  if (!targets.size) return [];
  sheets[SHEET_DETAIL] = sheetToObjects(getSheet(SHEET_DETAIL));
  Object.entries(sheets).forEach(([sheetName, rows]) => {
    rows.forEach(row => {
      const key = detailBillKey_(getValueByKeys(row, ['DocuNo', 'DocNo', 'เลขที่เอกสาร'], ''),
        getValueByKeys(row, ['สาขา', 'Branch', 'BrchCode'], ''));
      const target = targets.get(JSON.stringify([key, normalizeEmpIdKey(getEmpIdFromRow(row))]));
      if (target) (target.sheets[sheetName] || (target.sheets[sheetName] = [])).push(row);
    });
  });
  const approveMap = getApproveMap_();
  return [...targets.values()].map(({key, row, sheets}) => ({
    docuNo: row.docuNo,
    branch: row.branch,
    sourceEmpId: row.sourceEmpId,
    bill: getDetailData_([row.sourceEmpId], {
      key, period: breakdown.period, rejectedRefDocuNo: row.rejectedRefDocuNo, excludedComm: row.excludedComm
    }, sheets, approveMap).rows[0] || null
  }));
}

function groupBBTechnicianCommission_(rows) {
  const groups = new Map();
  const result = [];
  const fields = ['totalAmnt', 'totalComm', 'totalSale', 'totalOr', 'paidComm', 'unpaidAmnt', 'unpaidComm'];
  rows.forEach(row => {
    if (!isBBTechnicianCommissionRow_(row)) {
      result.push(row);
      return;
    }
    const key = JSON.stringify([row.period, row.paidStatus]);
    if (!groups.has(key)) {
      const group = {empId: BB_TECHNICIAN_ID, empName: 'Technician', empCode: 'BB',
        branch: 'BB', period: row.period, paidStatus: row.paidStatus};
      fields.forEach(field => { group[field] = 0; });
      groups.set(key, group);
      result.push(group);
    }
    const group = groups.get(key);
    fields.forEach(field => { group[field] += row[field]; });
    if (row.bills?.length) {
      (group.bills || (group.bills = [])).push(...row.bills);
    }
    if (row.orSources?.size) {
      const sources = group.orSources || (group.orSources = new Map());
      row.orSources.forEach((source, id) => {
        if (!sources.has(id)) sources.set(id, {...source, amount: 0});
        sources.get(id).amount += source.amount;
      });
    }
  });
  groups.forEach(group => fields.forEach(field => { if(field !== 'totalSale') group[field] = round2(group[field]); }));
  return result;
}

function commissionSummaryEmpId_(empId) {
  const empKey = normalizeEmpIdKey(empId);
  if (WAL_EMP_IDS.includes(empKey)) return WAL_SUMMARY_EMP_ID;
  if (empKey === '326013' || empKey === '326017') return '0326017';
  return empId;
}

// Sales stay with the seller. Support payouts come directly from Commission_History.
const PIYAMON_ID_ = '0126049';
function dealerRate_(id, period, rate) {
  if (period < '2026-11' || !/^20[0-9]{2}-(0[1-9]|1[0-2])$/.test(period) ||
      (id !== PIYAMON_ID_ && id !== '0126052')) return rate;
  const support = id === PIYAMON_ID_ && period >= '2026-12';
  return {...rate, comFactor: support ? 0.001 : 0.003, comRate: support ? 0.1 : 0.3,
    saleFactor: support ? 0 : 0.001, saleRate: support ? 0 : 0.1, orFactor: 0, orRate: 0};
}

function getCommissionData_(visibleIds, selection, sheets) {
  const approveMap = getApproveMap_();
  const reportRows = sheets ? sheets[SHEET_REPORT] : sheetToObjects(getSheet(SHEET_REPORT));
  const rejectedNotes = rejectedCommissionCreditNotes_(reportRows, approveMap);
  const empRates = getEmpRates();
  const ratesByKey = new Map(Object.entries(empRates).map(([id, rate]) => [normalizeEmpIdKey(id), rate]));
  const overdueKeyMap = getOverdueKeyMap(sheets?.[SHEET_OVERDUE]);
  const deletedMap = getDeletedEmpIdMap();
  const filtered   = filterByVisible(reportRows, visibleIds);

  const agg = {};

  filtered.forEach(r => {
    const empId      = getEmpIdFromRow(r);
    const period     = detailBillPeriod_(r);
    const branch     = String(r['สาขา'] || '').trim();
    if (!empId || isEmpRateDeleted(empId, deletedMap)) return;
    const rejectedRefDocuNo = rejectedNotes.get(detailBillKey_(r.DocuNo, branch));
    const bases = commissionBases_(r);
    if (!rejectedRefDocuNo && !bases.limited && !bases.regular) return;

    const paidStatus = !rejectedRefDocuNo && isPaidReportRow(r, approveMap, overdueKeyMap) ? 'PAID' : 'UNPAID';
    const summaryEmpId = commissionSummaryEmpId_(empId);
    const summaryBranch = normalizeEmpIdKey(empId) === normalizeEmpIdKey(KANYAPHAT_EMP_ID) &&
      ['PK', 'SM'].includes(normalizeCompany(branch)) ? 'PK' : branch;
    const aggKey = summaryEmpId + '|' + period + '|' + summaryBranch + '|' + paidStatus;

    const baseRate = commissionSourceRate_(empRates, empId, ratesByKey) || {
      comRate: 0, saleRate: 0, orRate: 0,
      comFactor: 0, saleFactor: 0, orFactor: 0
    };

    const rate=dealerRate_(empId, period, baseRate);
    // Accumulate the unrounded bill commission before rounding the employee summary.
    const lineComm = commissionAtRate_(bases, rate.comFactor);
    const lineSale = commissionAtRate_(bases, rate.saleFactor);
    // OR ของลูกทีมย้ายไปแสดงที่ผู้รับ ไม่แสดงซ้ำใต้ลูกทีม
    const lineOr = OR_TRANSFER_FROM_IDS.includes(empId)
      ? 0
      : round2(bases.total * rate.orFactor);

    if (!agg[aggKey]) {
      agg[aggKey] = {
        empId: summaryEmpId,
        period,
        empName: summaryEmpId === WAL_SUMMARY_EMP_ID ? WAL_SUMMARY_EMP_NAME : (r['ชื่อพนักงาน'] || ''),
        branch: summaryBranch,
        paidStatus,
        totalAmnt: 0,
        totalComm: 0,
        totalSale: 0,
        totalOr: 0,
        paidComm: 0,
        unpaidAmnt: 0,
        unpaidComm: 0
      };
    }

    if (commissionBreakdownMatches_(agg[aggKey], selection)) {
      const summary = agg[aggKey];
      (summary.bills || (summary.bills = [])).push(
        commissionBreakdownBill_(r, bases, rate.comFactor, lineComm, lineSale, lineOr, rejectedRefDocuNo, rate.saleFactor));
    }

    if (rejectedRefDocuNo) return;
    agg[aggKey].totalAmnt += bases.total;
    agg[aggKey].totalComm += lineComm;
    agg[aggKey].totalSale += lineSale;
    agg[aggKey].totalOr   += lineOr;
    if (paidStatus === 'PAID') {
      agg[aggKey].paidComm += lineComm;
    } else {
      agg[aggKey].unpaidAmnt += bases.total;
      agg[aggKey].unpaidComm += lineComm;
    }
  });

  // คิด OR จากยอดขายต้นทางของลูกทีม แล้วแสดงรวมในแถว 0114166
  // คำนวณให้ผู้รับเห็นได้ แม้ผู้รับจะไม่มีสิทธิ์เห็นแถวต้นทางเป็นรายพนักงาน
  const recipientVisible = !visibleIds || visibleIds.length === 0 ||
    visibleIds.includes(OR_TRANSFER_TO_ID);
  if (recipientVisible) {
    reportRows.forEach(r => {
      const sourceEmpId = getEmpIdFromRow(r);
      if (!OR_TRANSFER_FROM_IDS.includes(sourceEmpId)) return;

      if (isEmpRateDeleted(sourceEmpId, deletedMap)) return;

      const period = detailBillPeriod_(r);
      const branch = String(r['สาขา'] || '').trim();
      if (rejectedNotes.has(detailBillKey_(r.DocuNo, branch))) return;
      const paidStatus = isPaidReportRow(r, approveMap, overdueKeyMap) ? 'PAID' : 'UNPAID';
      const transferOr = round2(commissionAtRate_(commissionBases_(r), TEAM_OR_RATE));
      if (!transferOr) return;

      const targetKey = OR_TRANSFER_TO_ID + '|' + period + '|' + branch + '|' + paidStatus;
      if (!agg[targetKey]) {
        const recipientRate = empRates[OR_TRANSFER_TO_ID] || {};
        agg[targetKey] = {
          empId: OR_TRANSFER_TO_ID,
          period,
          empName: recipientRate.name || OR_TRANSFER_TO_NAME,
          branch: recipientRate.branch || branch,
          paidStatus,
          totalAmnt: 0,
          totalComm: 0,
          totalSale: 0,
          totalOr: 0,
          paidComm: 0,
          unpaidAmnt: 0,
          unpaidComm: 0
        };
      }
      agg[targetKey].totalOr += transferOr;
      if (commissionBreakdownMatches_(agg[targetKey], selection)) {
        const summary = agg[targetKey];
        const sources = summary.orSources || (summary.orSources = new Map());
        if (!sources.has(sourceEmpId)) sources.set(sourceEmpId, {
          empId: sourceEmpId,
          empName: String(r['ชื่อพนักงาน'] || commissionSourceRate_(empRates, sourceEmpId, ratesByKey)?.name || sourceEmpId),
          amount: 0
        });
        sources.get(sourceEmpId).amount += transferOr;
      }
    });
  }

  const rows = Object.values(agg).map(r => ({
    ...r,
    totalAmnt: round2(r.totalAmnt),
    totalComm: roundCommissionAmount_(r.totalComm),
    totalSale: r.totalSale,
    totalOr: round2(r.totalOr),
    paidComm: roundCommissionAmount_(r.paidComm),
    unpaidAmnt: round2(r.unpaidAmnt),
    unpaidComm: roundCommissionAmount_(r.unpaidComm)
  }));

  const sharedRows = getShopeeLazadaViewRows_(reportRows, visibleIds, empRates, ratesByKey,
    deletedMap, approveMap, overdueKeyMap, rows, selection, rejectedNotes);
  const sharedKeys = new Set(sharedRows.map(row => row.period + '|' + row.paidStatus));
  const sharedIds = SP_EMP_IDS.map(normalizeEmpIdKey);
  const viewRows = groupBBTechnicianCommission_(rows.filter(row => String(row.branch).trim().toUpperCase() !== 'BK' ||
    !sharedKeys.has(row.period + '|' + row.paidStatus) ||
    !sharedIds.includes(normalizeEmpIdKey(row.empId))).concat(sharedRows));

  return {
    kpi: {
      totalAmnt: round2(viewRows.reduce((s, r) => s + r.totalAmnt, 0)),
      totalComm: round2(viewRows.reduce((s, r) => s + r.totalComm, 0)),
      paidComm: round2(viewRows.reduce((s, r) => s + r.paidComm, 0)),
      unpaidComm: round2(viewRows.reduce((s, r) => s + r.unpaidComm, 0))
    },
    rows: viewRows,
    periods: [...new Set(viewRows.map(r => r.period))].sort().reverse(),
    branches: [...new Set(viewRows.map(r => r.branch))].sort(),
    empList: buildEmpList(viewRows)
  };
}

// ─── Tab 2: Report ───────────────────────────────────────────
function getReportData(sessionToken) {
  const session = getCommissionSession_(sessionToken);
  return getReportData_(getCommissionSessionIds_(session, true));
}

function getReportData_(visibleIds) {
  const approveMap = getApproveMap_();
  const allReportRows = sheetToObjects(getSheet(SHEET_REPORT));
  const rejectedNotes = rejectedCommissionCreditNotes_(allReportRows, approveMap);
  const reportRows = allReportRows.filter(row => !rejectedNotes.has(detailBillKey_(row.DocuNo, row['สาขา'])));
  const empRates = getEmpRates();
  const ratesByKey = new Map(Object.entries(empRates).map(([id, rate]) => [normalizeEmpIdKey(id), rate]));
  const overdueKeyMap = getOverdueKeyMap();
  const deletedMap = getDeletedEmpIdMap();
  // Keep each source sale under its actual salesperson. Team OR is credited
  // once to employee 0114166 through separate OR-only report rows below.
  const filtered   = filterByVisible(reportRows, visibleIds);

  const rows = [];
  const sharedIds = new Map(SP_EMP_IDS.map(id => [normalizeEmpIdKey(id), id]));

  filtered.forEach(r => {
    const empId = getEmpIdFromRow(r);
    const branch = String(r['สาขา'] || '').trim();
    const sharedId = branch.toUpperCase() === 'BK' && sharedIds.get(normalizeEmpIdKey(empId));
    if (!empId || isEmpRateDeleted(empId, deletedMap)) return;
    if (!isPaidReportRow(r, approveMap, overdueKeyMap)) return;
    const bases = commissionBases_(r);
    if (!bases.limited && !bases.regular) return;

    const sourceRate = commissionSourceRate_(empRates, empId, ratesByKey);
    const isShared = Boolean(sharedId && sourceRate && !isEmpRateDeleted(sharedId, deletedMap));
    const rate = dealerRate_(empId, detailBillPeriod_(r), sourceRate) || {
      comRate: 0, saleRate: 0, orRate: 0,
      comFactor: 0, saleFactor: 0, orFactor: 0
    };

    rows.push({
      docuNo: String(r['DocuNo'] || '').trim(),
      docuDate: formatDate(r['DocuDate']),
      customer: r['ชื่อลูกค้า'] || '',
      empId: empId,
      empName: r['ชื่อพนักงาน'] || '',
      branch: branch,
      isShopeeLazada: isShared,
      period: detailBillPeriod_(r),
      amnt: round2(bases.total),
      comRate: isShared ? 1 : rate.comRate,
      comBase: bases.total,
      comFactor: isShared ? 0.01 : rate.comFactor,
      saleRate: rate.saleRate,
      orRate: rate.orRate,
      comm: commissionAtRate_(bases, isShared ? 0.01 : rate.comFactor),
      sale: commissionAtRate_(bases, rate.saleFactor),
      // OR ของทีม 3 คนโอนไปแสดงในบรรทัด OR-only ของเพ็ญศิริด้านล่าง
      or: OR_TRANSFER_FROM_IDS.includes(empId) ? 0 : round2(bases.total * rate.orFactor)
    });
  });

  // แสดงยอด OR ของลูกทีมเป็นบรรทัดของเพ็ญศิริในหน้า Report ด้วย
  // บรรทัดนี้เก็บเฉพาะ OR (ยอดขาย/COM/SALE SUPPORT เป็น 0) เพื่อไม่ให้ยอดอื่นซ้ำ
  // ใช้ข้อมูลต้นทางทั้งหมดเมื่อผู้ใช้มีสิทธิ์เห็นผู้รับ เช่นเดียวกับ Commission summary
  const recipientVisible = !visibleIds || visibleIds.length === 0 ||
    visibleIds.includes(OR_TRANSFER_TO_ID);
  if (recipientVisible) {
    reportRows.forEach(r => {
      const sourceEmpId = getEmpIdFromRow(r);
      if (!OR_TRANSFER_FROM_IDS.includes(sourceEmpId)) return;

      if (isEmpRateDeleted(sourceEmpId, deletedMap)) return;
      if (!isPaidReportRow(r, approveMap, overdueKeyMap)) return;

      const transferOr = round2(commissionAtRate_(commissionBases_(r), TEAM_OR_RATE));
      if (!transferOr) return;

      rows.push({
        docuNo: String(r['DocuNo'] || '').trim(),
        docuDate: formatDate(r['DocuDate']),
        customer: r['ชื่อลูกค้า'] || '',
        empId: OR_TRANSFER_TO_ID,
        empName: (empRates[OR_TRANSFER_TO_ID] || {}).name || OR_TRANSFER_TO_NAME,
        branch: String(r['สาขา'] || '').trim(),
        period: detailBillPeriod_(r),
        amnt: 0,
        comRate: 0,
        comBase: 0,
        comFactor: 0,
        saleRate: 0,
        orRate: TEAM_OR_RATE * 100,
        comm: 0,
        sale: 0,
        or: transferOr
      });
    });
  }

  return {
    kpi: {
      totalAmnt: round2(rows.reduce((s, r) => s + r.amnt, 0)),
      totalComm: Number(rows.reduce((sum, row) => sum + row.comm, 0)
        .toLocaleString('en-US', {useGrouping: false, maximumFractionDigits: 2})),
      totalSale: rows.reduce((s, r) => s + r.sale, 0),
      totalOr: round2(rows.reduce((s, r) => s + r.or, 0))
    },
    rows,
    periods: [...new Set(rows.map(r => r.period))].sort().reverse(),
    branches: [...new Set(rows.map(r => r.branch))].sort(),
    empList: buildEmpList(rows)
  };
}

// ─── Tab 3: Overdue ──────────────────────────────────────────
function getOverdueData(sessionToken) {
  return getOverdueDataForSession_(getCommissionSession_(sessionToken));
}

function getOverdueDataForSession_(session) {
  const rights = getOverduePermissions_(session.empId, session.loginType);
  return getOverdueData_(rights.edit ? [] : getCommissionSessionIds_(session, true), session.loginType === 'account');
}

function getOverdueData_(visibleIds, includeBillDeliveryDates = false) {
  const overdueRows = sheetToObjects(getSheet(SHEET_OVERDUE));
  const approveMap  = getApproveMap_(includeBillDeliveryDates);
  const filtered    = filterByVisible(overdueRows, visibleIds);

  const rows = filtered.map(r => {
    const key = overdueKey_(r.DocuNo, r['สาขา']);
    const apInfo = approveMap[key] || {
      status: 'Pending',
      approvedBy: '',
      approvedDate: '',
      delivDate: '',
      remark: '',
      recpNo: '',
      recpDate: ''
    };

    return {
      docuNo:      String(r['DocuNo'] || '').trim(),
      docuDate:    formatDate(r['DocuDate']),
      custId:      r['รหัสลูกค้า'] || '',
      custName:    r['ชื่อลูกค้า'] || '',
      empId:       getEmpIdFromRow(r),
      empName:     r['ชื่อพนักงาน'] || '',
      branch:      String(r['สาขา'] || '').trim(),
      period:      detailBillPeriod_(r),
      overdue:     r['OverDue'] || '',
      overdueDays: r['OverDueDays'] || 0,
      amnt:        round2(commissionAmount_(r.CommisAmnt)),
      recpNo:      String(r['RecpNo']   || apInfo.recpNo   || ''),
      recpDate:    formatDate(r['RecpDate']) || apInfo.recpDate || '',
      status:      apInfo.status,
      approvedBy:  apInfo.approvedBy,
      approvedDate:apInfo.approvedDate,
      delivDate:   apInfo.delivDate || '',
      remark:      apInfo.remark    || ''
    };
  });

  if (includeBillDeliveryDates) {
    const missingDates = rows.filter(row => !row.delivDate);
    const deliveryDates = getDeliveryDatesByList_(missingDates.map(row => ({docNo: row.docuNo, branch: row.branch})), true);
    missingDates.forEach(row => {
      row.delivDate = deliveryDates[makeDeliveryKey(row.docuNo, row.branch)] || '';
    });
  }

  return {
    kpi: {
      total:      rows.length,
      pending:    rows.filter(r => r.status === 'Pending').length,
      approved:   rows.filter(r => r.status === 'Approved').length,
      notApprove: rows.filter(r => r.status === 'Not Approve').length
    },
    rows
  };
}

// ─── Tab 5: Detail ───────────────────────────────────────────
function getDetailData(sessionToken) {
  const session = getCommissionSession_(sessionToken);
  return getDetailData_(getCommissionSessionIds_(session, true));
}

function detailCommissionStatus_(value) {
  const status = String(value ?? '').trim();
  const key = status.replace(/\s+/g, '').replace('ค่าคอม', 'คอม');
  return {
    'คิดคอม': 'คิดคอมปกติ', 'คิดคอมปกติ': 'คิดคอมปกติ',
    'คิดคอม0.5': 'คิดคอม0.5', 'คิดคอม0.5%': 'คิดคอม0.5',
    'ไม่คิดคอม': 'ไม่คิดคอม'
  }[key] || status;
}

const DETAIL_REPORT_FIELDS = [
  ['limitedBase', ['คิดค่าคอม0.5']],
  ['regularBase', ['คิดค่าคอมปกติ']],
  ['nonCommissionable', ['ไม่คิดค่าคอม', 'ไม่คิดคอม']],
  ['net', ['ยอดสุทธิ']],
  ['discount', ['ส่วนลดทางการค้า']],
  ['taxBase', ['ฐานภาษี']],
  ['deposit', ['มัดจำ', 'ยอดมัดจำ']],
  ['commissionBase', ['CommisAmnt']]
];

function detailBillKey_(docuNo, branch) {
  return JSON.stringify([normalizeDocNo(docuNo), normalizeCompany(branch)]);
}

function detailBillPeriod_(row) {
  const value = getValueByKeys(row, ['งวดคิดคอม', 'Period'], '');
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM');
  }
  return String(value).trim();
}

function detailReportAmounts_(row) {
  return DETAIL_REPORT_FIELDS.map(([, headers]) => {
    const value = getValueByKeys(row, headers, '');
    const cleaned = String(value).trim().replace(/,/g, '').replace(/^\((.+)\)$/, '-$1');
    const number = Number(cleaned);
    return cleaned && Number.isFinite(number) ? number : null;
  });
}

function detailDate_(value) {
  const date = formatDate(value);
  return /^(?:[-–—]+|0|n\/a)$/i.test(date) ? '' : date;
}

function detailDocumentIndex_(rows, isOverdueSheet) {
  const documents = new Map();
  rows.forEach(row => {
    const docuNo = getValueByKeys(row, ['DocuNo', 'DocNo', 'เลขที่เอกสาร'], '');
    if (!normalizeDocNo(docuNo)) return;
    const key = detailBillKey_(docuNo, getValueByKeys(row, ['สาขา', 'Branch', 'BrchCode'], ''));
    if (!documents.has(key)) documents.set(key, new Map());
    const periods = documents.get(key);
    const period = detailBillPeriod_(row);
    if (!periods.has(period)) periods.set(period, {
      fields: isOverdueSheet ? null : DETAIL_REPORT_FIELDS.map(() => new Set()),
      custId: '', jobName: '', docuDate: '',
      overdueDates: new Set(), dueDates: new Set(), fullDeposit: false,
      receipts: new Map(), advanceNos: new Set(), overdueStatuses: new Set(),
      refDocuNos: new Set(), lastinvnos: new Set()
    });
    const entry = periods.get(period);
    entry.custId = entry.custId || String(getValueByKeys(row, ['รหัสลูกค้า', 'CustId', 'CustCode'], '')).trim();
    entry.jobName = entry.jobName || String(getValueByKeys(row, ['JobName'], '')).trim();
    entry.docuDate = entry.docuDate || detailDate_(getValueByKeys(row, ['DocuDate'], ''));
    if (entry.fields) {
      if (normalizeDocNo(row.RefDocuNo)) entry.refDocuNos.add(String(row.RefDocuNo).trim());
      if (normalizeDocNo(row.lastinvno)) entry.lastinvnos.add(String(row.lastinvno).trim());
      detailReportAmounts_(row).forEach((value, index) => {
        if (value !== null) entry.fields[index].add(value);
      });
    }
    const overdueDate = detailDate_(getValueByKeys(row, ['OverDueDate', 'OverdueDate'], ''));
    const dueDate = detailDate_(getValueByKeys(row, ['DueDate', 'DueDateCS'], ''));
    const recpNo = String(getValueByKeys(row, ['RecpNo'], '')).trim();
    const recpDate = formatDate(getValueByKeys(row, ['RecpDate'], ''));
    const advanceNo = String(getValueByKeys(row, ['AdvnNo'], '')).trim();
    const overdue = String(getValueByKeys(row, ['OverDue'], '')).trim();
    entry.fullDeposit = entry.fullDeposit || /^(1|true|yes|y|100%|มัดจำ 100%)$/i.test(String(row['มัดจำ 100%'] ?? '').trim());
    if (overdueDate) entry.overdueDates.add(overdueDate);
    if (dueDate) entry.dueDates.add(dueDate);
    if (recpNo || recpDate) entry.receipts.set(JSON.stringify([recpNo, recpDate]), {recpNo, recpDate});
    if (advanceNo && !/^(?:[-–—]+|0|n\/a)$/i.test(advanceNo)) entry.advanceNos.add(advanceNo);
    if (overdue && !/^(0|false|no|n|ไม่ค้างชำระ|[-–—])$/i.test(overdue)) {
      entry.overdueStatuses.add(/^(1|true|yes|y)$/i.test(overdue) ? 'ค้างชำระ' : overdue);
    }
  });
  return documents;
}

function detailDocumentForPeriod_(periods, period) {
  if (!periods) return null;
  if (periods.has(period)) return periods.get(period);
  if (periods.size !== 1) return null;
  const [onlyPeriod, entry] = periods.entries().next().value;
  return !period || !onlyPeriod ? entry : null;
}

function getDetailData_(visibleIds, target, sheets, approveMap = getApproveMap_()) {
  const readRows = sheetName => {
    if (sheets) return sheets[sheetName] || [];
    const raw=sheetToObjects(getSheet(sheetName));
    const rows=filterByVisible(raw,visibleIds);
    return target ? rows.filter(row => detailBillKey_(
      getValueByKeys(row, ['DocuNo', 'DocNo', 'เลขที่เอกสาร'], ''),
      getValueByKeys(row, ['สาขา', 'Branch', 'BrchCode'], '')) === target.key) : rows;
  };
  const detailRows = readRows(SHEET_DETAIL);
  const reportRows = readRows(SHEET_REPORT);
  const overdueRows = readRows(SHEET_OVERDUE);
  const reportByBill = detailDocumentIndex_(reportRows, false);
  const rejectedNotes = rejectedCommissionCreditNotes_(reportRows, approveMap);
  const overdueByBill = detailDocumentIndex_(overdueRows, true);
  let lineRows = detailRows;
  if (target) {
    lineRows = detailRows.filter(row => detailBillPeriod_(row) === target.period);
    if (!lineRows.length && detailRows.every(row => !detailBillPeriod_(row))) lineRows = detailRows;
  }
  // Keep the report header available even when there are no product rows for this bill.
  const headerOnly = Boolean(target && !lineRows.length);
  const billRows = headerOnly ? reportRows.filter(row => detailBillPeriod_(row) === target.period).slice(0, 1) : lineRows;

  const bills = new Map();
  billRows.forEach((row, index) => {
    const docuNo = String(getValueByKeys(row, ['DocuNo', 'DocNo', 'เลขที่เอกสาร'], '')).trim();
    const branch = String(getValueByKeys(row, ['สาขา', 'Branch', 'BrchCode'], '')).trim();
    const period = target ? target.period : detailBillPeriod_(row);
    const billKey = detailBillKey_(docuNo, branch);
    const key = JSON.stringify([billKey, period, docuNo ? null : index]);
    const docuDate = detailDate_(getValueByKeys(row, ['DocuDate', 'วันที่เอกสาร', 'วันที่'], ''));
    const custId = String(getValueByKeys(row, ['รหัสลูกค้า', 'CustId', 'CustCode', 'CustomerId'], ''));
    const custName = String(getValueByKeys(row, ['ชื่อลูกค้า', 'CustName', 'CustomerName'], ''));
    const empId = getEmpIdFromRow(row);
    const empName = String(getValueByKeys(row, ['ชื่อพนักงาน', 'EmpName'], ''));

    if (!bills.has(key)) {
      const report = docuNo ? detailDocumentForPeriod_(reportByBill.get(billKey), period) : null;
      const overdue = docuNo ? detailDocumentForPeriod_(overdueByBill.get(billKey), period) : null;
      const fields = report?.fields;
      const receipts = new Map([...(overdue?.receipts || []), ...(report?.receipts || [])]);
      const receiptList = [...receipts.values()];
      const dueDates = [report?.overdueDates, overdue?.overdueDates, report?.dueDates, overdue?.dueDates]
        .find(dates => dates?.size);
      const advanceNos = [...new Set([...(report?.advanceNos || []), ...(overdue?.advanceNos || [])])];
      const amounts = fields ? Object.fromEntries(DETAIL_REPORT_FIELDS.map(([name], i) =>
        [name, fields[i].size === 1 ? fields[i].values().next().value : null])) : null;
      const netCents = Math.round(round2(amounts?.net) * 100);
      const depositCents = Math.round(round2(amounts?.deposit) * 100);
      const overdueStatuses = overdue?.overdueStatuses.size ? overdue.overdueStatuses : report?.overdueStatuses;
      const overdueLabel = [...(overdueStatuses || [])].join(' / ') || (overdue ? 'ค้างชำระ' : '');
      const approvedOverdue = overdueLabel && isOverdueApproved_(approveMap, docuNo, branch);
      const rejectedRefDocuNo = target?.rejectedRefDocuNo || rejectedNotes.get(billKey) || '';
      const refs = report?.refDocuNos.size ? report.refDocuNos : report?.lastinvnos;
      const refDocuNo = refs?.size ? [...refs].join(' / ') : rejectedRefDocuNo;
      const exclusionRemark = rejectedRefDocuNo
        ? 'บิลขาย ' + rejectedRefDocuNo + ' ค้างชำระและไม่ได้รับอนุมัติให้จ่ายค่าคอม จึงไม่นำใบลดหนี้ ' +
          docuNo + ' มาหักค่าคอมมิชชัน'
        : '';
      bills.set(key, {
        key, docuNo, docuDate: docuDate || report?.docuDate || overdue?.docuDate || '',
        period, branch, custName, empId, empName,
        custId: custId || report?.custId || overdue?.custId || '',
        jobName: report?.jobName || overdue?.jobName || '',
        dueDate: dueDates ? [...dueDates].join(' / ') : '',
        receipts: receiptList.filter(({recpNo, recpDate}) =>
          (recpNo && recpDate) || !receiptList.some(other =>
            other.recpNo && other.recpDate &&
            (recpNo ? other.recpNo === recpNo : other.recpDate === recpDate))),
        advanceNos,
        fullDeposit: report?.fullDeposit || (advanceNos.length > 0 && netCents > 0 && depositCents === netCents),
        overdue: approvedOverdue ? 'overdue (approve)' : overdueLabel,
        amounts, refDocuNo, exclusionRemark,
        excludedComm: target?.excludedComm ?? null,
        conflictingAmounts: fields ? fields.some(values => values.size > 1) : false,
        lines: []
      });
    }

    const bill = bills.get(key);
    bill.docuDate = bill.docuDate || docuDate;
    bill.custId = bill.custId || custId;
    bill.custName = bill.custName || custName;
    bill.jobName = bill.jobName || String(getValueByKeys(row, ['JobName'], '')).trim();
    bill.empId = bill.empId || empId;
    bill.empName = bill.empName || empName;
    if (!headerOnly) bill.lines.push({
      goodCode: String(getValueByKeys(row, ['GoodCode', 'รหัสสินค้า'], '')),
      goodName: String(getValueByKeys(row, ['GoodName1', 'GoodName', 'ชื่อสินค้า'], '')),
      group: String(getValueByKeys(row, ['กลุ่มสินค้า', 'ProductGroup', 'Group'], '')),
      comStatus: bill.exclusionRemark ? 'ไม่คิดคอม' : detailCommissionStatus_(row['สถานะค่าคอม']),
      commissionBase: commissionAmount_(row.CommisAmnt),
      custName, empId, empName
    });
  });

  const rows = [...bills.values()];
  rows.forEach(bill => { bill.dueDate = bill.dueDate || bill.docuDate; });
  return {
    rows,
    periods: [...new Set(rows.map(r => r.period).filter(Boolean))].sort().reverse(),
    branches: [...new Set(rows.map(r => r.branch).filter(Boolean))].sort()
  };
}

// ─── Delivery Dates from Bills and Archive ─────────────────────
// ลำดับการใช้วันที่ส่งของ: ApproveStatus → Bills → Archive
// ทั้งสองชีต: B = docuno, E = company, U = senddate_actual
function normalizeDocNo(v) {
  return String(v || '').trim().replace(/\s+/g, '').toUpperCase();
}

function normalizeCompany(v) {
  return String(v || '').trim().replace(/\s+/g, '').toUpperCase();
}

function makeDeliveryKey(docNo, company) {
  const d = normalizeDocNo(docNo);
  const c = normalizeCompany(company);
  return d && c ? (d + '|' + c) : d;
}

function parseDeliveryRequestItem(item) {
  if (item && typeof item === 'object') {
    return {
      docNo: normalizeDocNo(item.docNo || item.docuNo || item.docno || item.DocuNo || item.DocNo),
      company: normalizeCompany(item.company || item.branch || item.saxa || item['สาขา'])
    };
  }
  return {
    docNo: normalizeDocNo(item),
    company: ''
  };
}

function readDeliveryDateMap_(targetKeys = null) {
  const ss = SpreadsheetApp.openById(BILL_SPREADSHEET_ID);
  const dates = {};
  let foundSheet = false;

  for (const sheetName of [BILL_SHEET_NAME, BILL_ARCHIVE_SHEET_NAME]) {
    if (targetKeys && [...targetKeys].every(key => dates[key])) break;

    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) continue;
    foundSheet = true;
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) continue;

    const sheetDates = Object.create(null);
    const rows = sheet.getRange(2, 2, lastRow - 1, 20).getValues();
    for (const row of rows) {
      const docNo = normalizeDocNo(row[0]);
      if (!docNo) continue;

      const company = normalizeCompany(row[3]);
      const pairKey = makeDeliveryKey(docNo, company);
      const matchPair = company && !dates[pairKey] && (!targetKeys || targetKeys.has(pairKey));
      // คีย์เลขที่บิลอย่างเดียวใช้กับการเรียกที่ไม่ได้ส่ง company
      const matchDoc = !dates[docNo] && !sheetDates[docNo] && (!targetKeys || targetKeys.has(docNo));
      if (!matchPair && !matchDoc) continue;

      const deliveryDate = formatDate(row[19]);
      if (!deliveryDate) continue;

      if (matchPair) sheetDates[pairKey] = deliveryDate;
      if (matchDoc) sheetDates[docNo] = deliveryDate;
    }
    Object.assign(dates, sheetDates);
  }

  if (!foundSheet) throw new Error('ไม่พบชีต Bills และ Archive');
  return dates;
}

function getDeliveryDatesByList_(docNos, fresh = false) {
  try {
    const targetKeys = new Set();
    for (const item of docNos || []) {
      const {docNo, company} = parseDeliveryRequestItem(item);
      if (docNo) targetKeys.add(makeDeliveryKey(docNo, company));
    }
    if (!targetKeys.size) return {};

    const cacheKey = 'BILLS_ARCHIVE_DELIV_BY_LIST_' + Utilities.base64EncodeWebSafe(
      Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify([...targetKeys].sort()))
    ).slice(0, 40);
    const cached = fresh ? null : cacheGetJson(cacheKey);
    if (cached) return cached;

    const dates = readDeliveryDateMap_(targetKeys);
    cachePutJsonSafe(cacheKey, dates, 300);
    return dates;
  } catch (e) {
    Logger.log('getDeliveryDatesByList error: ' + e.toString());
    if (fresh) throw new Error('ตรวจสอบวันที่ส่งของจากชีต Bills และ Archive ไม่สำเร็จ');
    return {};
  }
}

// สำหรับการเรียกแบบเดิม
function getDeliveryDates() {
  try {
    return readDeliveryDateMap_();
  } catch (e) {
    Logger.log('getDeliveryDates error: ' + e.toString());
    return {};
  }
}

function getIncomeHistory(sessionToken) {
  var session = getCommissionSession_(sessionToken);
  var all = ['admin', 'approver'].includes(session.loginType);
  var allowed = new Set((session.visibleIds || []).map(normalizeEmpIdKey));
  if (!all && (!allowed.size || session.loginType === 'account')) throw new Error('ไม่มีสิทธิ์ดูสรุปรายได้');
  var history = readCommissionHistory_(['งวดคิดคอม', 'รหัสพนักงาน', 'ตำแหน่ง']);
  var idx = history.idx;
  var positions = {};
  const deductions = [];
  const deductionCol = history.values[0].findIndex(v=>String(v).trim()==='หักคอมลูกค้า');
  history.values.slice(1).forEach(function (line) {
    var period = String(line[idx['งวดคิดคอม']] || '').trim();
    var raw = String(line[idx['รหัสพนักงาน']] || '').trim();
    var position = String(line[idx['ตำแหน่ง']] || '').trim();
    if (!period || !raw) return;
    if (!all && !allowed.has(normalizeEmpIdKey(raw))) return;
    var id = /^\d+$/.test(raw) ? raw.padStart(7, '0') : raw;
    var key = period + '|' + id;
    if (!positions[key]) positions[key] = position;
    const amount = deductionCol<0 ? 0 : commissionAmount_(line[deductionCol]);
    if (amount>0) deductions.push({period,empCode:id,amount});
  });
  const myAccount = [];
  for (const row of sheetToObjects(getSheet(SHEET_NTS))) {
    const empCode = String(row['รหัสพนักงาน'] || '').trim();
    if (!empCode || (!all && !allowed.has(normalizeEmpIdKey(empCode)))) continue;
    const period = detailBillPeriod_(row);
    const amount = commissionAmount_(row['Commission (ยอดรับชำระ)']);
    if (period && amount) myAccount.push({empCode, empName: row['ชื่อพนักงาน'], period, amount});
  }
  var approver = session.loginType === 'approver';
  return {
    ss: approver ? getSaleSupportSummaryData(sessionToken) : null,
    tech: approver ? getTechnicianSummaryData(sessionToken) : null,
    myAccount, positions, deductions
  };
}

// ─── Sale Support Summary ────────────────────────────────────
function getSaleSupportSummaryData(sessionToken) {
  if (getCommissionSession_(sessionToken).loginType !== 'approver')
    throw new Error('แท็บ Sale Support สำหรับ Approver เท่านั้น');
  const {values, idx} = readCommissionHistory_([
    'งวดคิดคอม', 'รหัสพนักงาน', 'ชื่อพนักงาน', 'สาขา', 'ประเภท', 'ยอดคอมสรุป', 'ยอดที่ต้องได้', 'Remark'
  ]);
  const poolOrder = ['BK|Sale Support', 'BK|Sale Support Dealer', 'PK|Sale Support', 'SM|Sale Support'];
  const rows = [];
  const employees = [];
  for (const line of values.slice(1)) {
    const get = name => String(line[idx[name]] || '').trim();
    const period = get('งวดคิดคอม'), branch = get('สาขา'), type = get('ประเภท');
    const order = poolOrder.indexOf(branch + '|' + type);
    const empCode = get('รหัสพนักงาน'), empName = get('ชื่อพนักงาน');
    if (!period || order < 0 || !empCode) continue;

    const remark = get('Remark');
    const grossAmount = parseSaleSupportAmount_(get('ยอดคอมสรุป'));
    const payableAmount = parseSaleSupportAmount_(get('ยอดที่ต้องได้'));
    const group = {period, branch, type, order, remark};
    if (empCode === type && empName === type) {
      const count = remark.match(/ผู้มีสิทธิ์\s*([0-9,]+)\s*คน/);
      const sources = parseSaleSupportSources_(remark);
      const needsRefresh = sources.some(source => isBkServicePoolSource_(source.label));
      rows.push({...group, needsRefresh, poolAmount: needsRefresh ? null : grossAmount,
        eligibleCount: count ? Number(count[1].replace(/,/g, '')) : null,
        remark: needsRefresh ? 'รอคำนวณกองกลางใหม่ใน Commission_History' : remark,
        sources: needsRefresh ? [] : sources});
    } else {
      employees.push({...group, empCode, empName, grossAmount, payableAmount, deduction:commissionAmount_(get('หักคอมลูกค้า'))});
    }
  }
  // ยอดกองกลางและยอดรายคนต้องมาจากการคำนวณชุดเดียวกัน
  const groupKey = row => row.period + '|' + row.order;
  const stalePools = new Set(rows.filter(row => row.needsRefresh).map(groupKey));
  for (const employee of employees) {
    if (!stalePools.has(groupKey(employee))) continue;
    employee.needsRefresh = true;
    employee.grossAmount = null;
    employee.payableAmount = null;
  }
  const sortByGroup = (a, b) => b.period.localeCompare(a.period) || a.order - b.order;
  rows.sort(sortByGroup);
  employees.sort((a, b) => sortByGroup(a, b) ||
    a.empName.localeCompare(b.empName, 'th') || a.empCode.localeCompare(b.empCode));
  const groups = rows.concat(employees);
  return {
    rows, employees,
    periods: [...new Set(groups.map(r => r.period))].sort((a, b) => b.localeCompare(a)),
    branches: [...new Set(groups.map(r => r.branch))].sort(),
    types: [...new Set(groups.map(r => r.type))].sort()
  };
}

function readCommissionHistory_(required) {
  const sheet = SpreadsheetApp.openById(COMMISSION_HISTORY_ID).getSheetByName('Commission_History');
  if (!sheet) throw new Error('ไม่พบชีต Commission_History');
  const values = sheet.getDataRange().getDisplayValues();
  const headers = (values[0] || []).map(header => header.trim());
  const idx = Object.fromEntries(required.map(name => [name, headers.indexOf(name)]));
  const missing = required.filter(name => idx[name] < 0);
  if (missing.length) throw new Error('Commission_History ขาดคอลัมน์: ' + missing.join(', '));
  idx['หักคอมลูกค้า']=headers.indexOf('หักคอมลูกค้า');
  return {values, idx};
}

function getTechnicianSummaryData(sessionToken) {
  if (getCommissionSession_(sessionToken).loginType !== 'approver') {
    throw new Error('แท็บ Technician สำหรับ Approver เท่านั้น');
  }
  const {values, idx} = readCommissionHistory_([
    'งวดคิดคอม', 'รหัสพนักงาน', 'ชื่อพนักงาน', 'สาขา', 'แผนก', 'ตำแหน่ง', 'ประเภท',
    'ยอดคอมสรุป', 'ยอดที่ต้องได้', 'Remark'
  ]);
  const rows = [];
  for (const line of values.slice(1)) {
    const get = name => String(line[idx[name]] ?? '').trim();
    if (get('ประเภท').toLowerCase() !== 'technician') continue;
    const period = get('งวดคิดคอม');
    const branch = get('สาขา').toUpperCase();
    const empCode = get('รหัสพนักงาน');
    if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(period) || !branch || !empCode ||
        empCode.toLowerCase() === 'technician') continue;

    const position = get('ตำแหน่ง');
    const remark = get('Remark');
    rows.push({
      period, branch, empCode,
      empName: get('ชื่อพนักงาน'),
      department: get('แผนก'), position,
      group: technicianPositionGroup_(position),
      leave: technicianLeaveFromRemark_(remark),
      grossAmount: parseSaleSupportAmount_(get('ยอดคอมสรุป')),
      deduction:commissionAmount_(get('หักคอมลูกค้า')),
      payableAmount: parseSaleSupportAmount_(get('ยอดที่ต้องได้')),
      remark
    });
  }
  rows.sort((a,b) => b.period.localeCompare(a.period) || a.branch.localeCompare(b.branch) ||
    a.empName.localeCompare(b.empName, 'th') || a.empCode.localeCompare(b.empCode));
  return {rows, periods: [...new Set(rows.map(row => row.period))],
    branches: [...new Set(rows.map(row => row.branch))].sort()};
}

function getTechnicianSourceData(sessionToken, periods) {
  if (getCommissionSession_(sessionToken).loginType !== 'approver') {
    throw new Error('แท็บ Technician สำหรับ Approver เท่านั้น');
  }
  if (!Array.isArray(periods) || periods.length < 1 || periods.length > 3 ||
      periods.some(period => !/^\d{4}-(0[1-9]|1[0-2])$/.test(period))) {
    throw new Error('งวด Technician ไม่ถูกต้อง');
  }

  const byPeriod = new Map(periods.map(period => [period, new Map()]));
  const rows = filterByVisible(sheetToObjects(getSheet(SHEET_REPORT)), []).filter(row =>
    normalizeCompany(row['สาขา']) === 'BB' && byPeriod.has(detailBillPeriod_(row))
  );
  const approveMap = getApproveMap_();
  const overdueMap = getOverdueKeyMap();
  const rejectedNotes = rejectedCommissionCreditNotes_(rows, approveMap);
  const rates = getEmpRates();
  const ratesByKey = new Map(Object.entries(rates).map(([id, rate]) => [normalizeEmpIdKey(id), rate]));
  const deleted = getDeletedEmpIdMap();

  rows.forEach(row => {
    const empCode = getEmpIdFromRow(row);
    if (!empCode || isEmpRateDeleted(empCode, deleted) ||
        rejectedNotes.has(detailBillKey_(row.DocuNo, row['สาขา'])) ||
        !isPaidReportRow(row, approveMap, overdueMap)) return;

    const rate = commissionSourceRate_(rates, empCode, ratesByKey);
    if (!rate) return;
    const amount = commissionAtRate_(commissionBases_(row), rate.comFactor);
    if (!amount) return;

    const sources = byPeriod.get(detailBillPeriod_(row));
    const key = normalizeEmpIdKey(empCode);
    if (!sources.has(key)) {
      sources.set(key, {empCode, empName: String(row['ชื่อพนักงาน'] || rate.name || '').trim(), amount: 0});
    }
    sources.get(key).amount += amount;
  });

  return Object.fromEntries([...byPeriod].map(([period, sources]) => {
    const employees = [...sources.values()].map(row => ({...row, amount: roundCommissionAmount_(row.amount)}))
      .filter(row => row.amount !== 0)
      .sort((a,b) => b.amount-a.amount || a.empCode.localeCompare(b.empCode));
    return [period, {employees, total: roundCommissionAmount_(employees.reduce((sum,row)=>sum+row.amount,0))}];
  }));
}

function technicianPositionGroup_(position) {
  const name = position.replace(/[\s.．]+/g, '');
  if (name === 'ผู้จัดการแผนกธุรการช่าง' || name === 'ผู้ช่วยผู้จัดการแผนกบริการหลังการขาย') return 'manager';
  return 'staff';
}

function technicianLeaveFromRemark_(remark) {
  const exceeded = remark.match(/ลาเกิน\s*2\s*วัน\s*\(([^)]+)\)/);
  const duration = /^(?:(?:\d+(?:\.\d+)?)\s*(?:วัน|ชั่วโมง|นาที)\s*)+/;
  if (exceeded) return exceeded[1].trim().match(duration)?.[0].trim() || '';
  const recorded = remark.match(/(?:^|[\s/])(?:จำนวนวันลา|วันลา|ลา)\s*[:：]?\s*(\d[\s\S]*)/);
  return recorded?.[1].match(duration)?.[0].trim() || '';
}

function parseSaleSupportAmount_(text) {
  if (!text) return null;
  const amount = Number(text.replace(/,/g, ''));
  return Number.isFinite(amount) ? amount : null;
}

function isBkServicePoolSource_(label) {
  return /^BK_SERVICE(?:\s|$|\()/i.test(label) ||
    /^(?:D?0?108001)$|\(D?0?108001\)$/i.test(label);
}

function parseSaleSupportSources_(remark) {
  return remark.split(/\r?\n/).map(line => line.trim())
    .filter(line => line && !/^รวมก่อนหาร\s/.test(line))
    .map(line => {
      const match = line.match(/^(.+?)\s+([+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)\s*บาท$/);
      return match
        ? {label: match[1], amount: parseSaleSupportAmount_(match[2])}
        : {label: line, amount: null};
    });
}

// ─── Export config ───────────────────────────────────────────
function getExportConfig() {
  return {
    spIds: SP_EMP_IDS,
    walIds: WAL_EMP_IDS,
    achIds: ACH_EMP_IDS,
    nameMap: EXPORT_NAME_MAP,
    spLabel: 'Shopee Lazada',
    walLabel: 'วัลยา รุ้งคีรีศักดิ์',
    achLabel: 'อัจฉรา แสนบุตรดี'
  };
}

function getDataUpdate() {
  try {
    const [headers = [], firstRow = []] = commissionExcelRowsByName_.get(SHEET_REPORT) || commissionExcelRows_(SHEET_REPORT, 2);
    const colIdx = headers.findIndex(h => String(h).trim() === 'Data Update');
    const val = firstRow[colIdx];
    if (!val) return '';
    const date = val instanceof Date ? val : new Date(val);
    return Number.isNaN(date.getTime()) ? String(val) : formatDateTime(date);
  } catch(e) { return ''; }
}

function changePassword(empId, oldPassword, newPassword) {
  const id = String(empId).trim();
  const approvers = getApprovers_();
  if (!approvers[id]) return { success: false, message: 'ไม่ใช่ Approver' };
  if (approvers[id] !== oldPassword) return { success: false, message: 'รหัสผ่านปัจจุบันไม่ถูกต้อง' };
  if (!newPassword || newPassword.length < 6) return { success: false, message: 'รหัสผ่านใหม่ต้องมีอย่างน้อย 6 ตัวอักษร' };
  const props = PropertiesService.getScriptProperties();
  const overrides = JSON.parse(props.getProperty('PW_OVERRIDES') || '{}');
  overrides[id] = newPassword;
  props.setProperty('PW_OVERRIDES', JSON.stringify(overrides));
  return { success: true, message: 'เปลี่ยนรหัสผ่านสำเร็จ' };
}

// ─── Normal User Password ─────────────────────────────────────
function getNormalPasswords_() {
  try {
    return JSON.parse(PropertiesService.getScriptProperties().getProperty('NORMAL_PW') || '{}');
  } catch(e) { return {}; }
}

function hasPassword(empId) {
  const id = String(empId).trim();
  return isUsingCustomPassword(id);
}

function setNormalPassword(empId, oldPassword, newPassword, sessionToken) {
  const session = getCommissionSession_(sessionToken);
  const id = String(empId).trim();
  if (id !== session.empId) throw new Error('เปลี่ยนรหัสผ่านได้เฉพาะบัญชีของตัวเอง');
  if (!newPassword || newPassword.length < 6)
    return { success: false, message: 'รหัสผ่านต้องมีอย่างน้อย 6 ตัวอักษร' };
  const pws = getNormalPasswords_();

  const currentPassword = getEmployeeCustomPassword_(id, pws);
  if (currentPassword && currentPassword !== oldPassword)
    return { success: false, message: 'รหัสผ่านปัจจุบันไม่ถูกต้อง' };

  pws[id] = newPassword;
  if (id === WAL_SUMMARY_EMP_ID) delete pws[WAL_EMP_IDS[0]];
  PropertiesService.getScriptProperties().setProperty('NORMAL_PW', JSON.stringify(pws));
  return { success: true, message: 'บันทึกรหัสผ่านสำเร็จ' };
}

function resetEmployeePassword(empId, sessionToken) {
  const session = getCommissionSession_(sessionToken);
  if (!['admin', 'approver'].includes(session.loginType)) throw new Error('ไม่มีสิทธิ์รีเซ็ตรหัสผ่าน');
  const id = String(empId).trim();
  if (normalizeEmpIdKey(id) === 'BB') {
    return {success: false, message: 'บัญชีกลุ่มช่างถูกปิดแล้ว'};
  }
  const pws = getNormalPasswords_();
  delete pws[id];
  if (id === WAL_SUMMARY_EMP_ID) delete pws[WAL_EMP_IDS[0]];
  PropertiesService.getScriptProperties().setProperty('NORMAL_PW', JSON.stringify(pws));
  const defaultPw = getDefaultPasswordForUser(id, 'normal');
  return { success: true, message: 'Reset สำเร็จ — รหัสเริ่มต้นของ ' + id + ' คือ ' + defaultPw };
}

function getIncentiveData(token, kind, employee, period) {
  const session = getCommissionSession_(token);
  const all = ['admin','approver'].includes(session.loginType);
  const allowed = new Set((session.visibleIds || []).map(normalizeEmpIdKey));
  if (!all && (!allowed.size || session.loginType === 'account')) throw Error('ไม่มีสิทธิ์ดู Incentive');
  const key = id => {
    const raw = normalizeEmpIdKey(id);
    return WAL_EMP_IDS.includes(raw) ? normalizeEmpIdKey(WAL_SUMMARY_EMP_ID) : raw;
  };
  const detail = kind === 'step' || kind === 'small';
  if (kind && !detail) throw Error('ประเภท Incentive ไม่ถูกต้อง');
  const file = DriveApp.getFileById('138Qp3LplJ1zz2ZiJvBqy7_qJ-dVo3VWE');
  const book = readDashboardWorkbook_(file);
  const zone = Session.getScriptTimeZone();
  function month(v) {
    if (v instanceof Date) return Utilities.formatDate(v,zone,'yyyy-MM');
    const s = String(v ?? '').trim();
    const m = s.match(/^(\d{4})[-\/](\d{1,2})(?:[-\/].*)?$/);
    return m ? m[1]+'-'+m[2].padStart(2,'0') : s;
  }
  function read(name) {
    const result = [];
    let headers, ei, pi;
    commissionExcelRows_(name, Infinity, book, (row,n) => {
      if (n === 1) {
        headers = row.map(h => String(h).trim());
        ei = headers.indexOf('รหัสพนักงาน');
        pi = headers.indexOf('งวดจ่ายจริง');
        for(const h of ['รหัสพนักงาน','ชื่อพนักงาน','งวดจ่ายจริง','งวดยอดขาย','IncentAmntPaid'])
          if(!headers.includes(h)) throw Error(name+' ขาดคอลัมน์ '+h);
        return;
      }
      if(!headers) throw Error('ไม่พบหัวตาราง '+name);
      const id = key(row[ei]);
      if(!id || (!all && !allowed.has(normalizeEmpIdKey(row[ei])))) return;
      const pay = month(row[pi]);
      if(!pay || (detail && (id !== key(employee) || pay !== period))) return;
      const obj = {};
      headers.forEach((h,i)=>{
        if(!h)return;
        const val = row[i] ?? '';
        obj[h] = i===ei ? (/^\d+$/.test(id)?id.padStart(7,'0'):id)
          : i===pi || h==='งวดยอดขาย' ? month(val)
          : val instanceof Date ? Utilities.formatDate(val,zone,h==='Data Update'?'dd/MM/yyyy HH:mm:ss':'dd/MM/yyyy') : val;
      });
      if(!detail){
        const amount = String(obj.IncentAmntPaid).replace(/,/g,'').trim();
        if(!Number.isFinite(Number(amount))) throw Error(name+' ตรวจสอบ IncentAmntPaid แถว '+n);
        obj.IncentAmntPaid = Number(amount);
      }
      result.push(obj);
    });
    if(!headers)throw Error('ไม่พบหัวตาราง '+name);
    return result;
  }
  return detail ? read(kind==='step'?'Detail_Incentive':'Detail_Smallware')
    : {step:read('Incentive'),small:read('Incentive Smallware')};
}

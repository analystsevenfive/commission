// Google Drive and Sheets adapter only. Payroll rules live in src/history.js.
const CHI = Object.freeze({
  SOURCE_ID: '1YHYf6zfw7URz8JNOdcjOwmiZQlJ1P_z_Hw0qeirNO1A',
  SOURCE_EXCEL_ID: '1Jw8p6vna7U7kb9iXkCS39-VQ5U71Pos4',
  TARGET_ID: '1COSus7hgujnwO9ygS0JsCpActFHIbWFbkwFiCEmtUeg',
  NTS_ID: '119866IqCIBpEyWwH2XbSh6_Sptugsl9M',
  NTS_SHEET: 'Commission NTS',
  INC_ID: '138Qp3LplJ1zz2ZiJvBqy7_qJ-dVo3VWE',
  HR_ID: '18Yg6R-T5PktbTfMJLYcXVpVZI4lKPJXYe6bk_PEIr7k',
  LEAVE_ID: '18Yg6R-T5PktbTfMJLYcXVpVZI4lKPJXYe6bk_PEIr7k',
  DEST: 'Commission_History',
  TZ: 'Asia/Bangkok',
  HEADER: ['งวดคิดเงินเดือน', 'ช่วงคิดเงินเดือน', 'งวดคิดคอม', 'ช่วงคิดคอม',
    'งวด Incentive', 'ช่วงคิด Incentive', 'รหัสพนักงาน', 'ชื่อพนักงาน',
    'สาขา', 'แผนก', 'ตำแหน่ง', 'ประเภท', 'ยอดคอม', 'ยอดคอม OR',
    'ยอดคอม My Account', 'Incentive', 'Incentive Smallware', 'หักคอมลูกค้า', 'ยอดคอมสรุป',
    'ยอดที่ต้องได้', 'Remark', 'Data Update', 'Date Lock', 'ประวัติหักคอมลูกค้า'],
  // Older layouts. The Worker converts them on first use.
  // X1_HEADER: the first A:X, with ยอดคอมสรุป before หักคอมลูกค้า.
  X1_HEADER: ['งวดคิดเงินเดือน', 'ช่วงคิดเงินเดือน', 'งวดคิดคอม', 'ช่วงคิดคอม',
    'งวด Incentive', 'ช่วงคิด Incentive', 'รหัสพนักงาน', 'ชื่อพนักงาน',
    'สาขา', 'แผนก', 'ตำแหน่ง', 'ประเภท', 'ยอดคอม', 'ยอดคอม OR',
    'ยอดคอม My Account', 'Incentive', 'Incentive Smallware', 'ยอดคอมสรุป', 'หักคอมลูกค้า',
    'ยอดที่ต้องได้', 'Remark', 'Data Update', 'Date Lock', 'ประวัติหักคอมลูกค้า'],
  // A:U (21) and A:W (23).
  OLD_HEADER: ['งวดคิดเงินเดือน', 'ช่วงคิดเงินเดือน', 'งวดคิดคอม', 'ช่วงคิดคอม',
    'งวด Incentive', 'ช่วงคิด Incentive', 'รหัสพนักงาน', 'ชื่อพนักงาน',
    'สาขา', 'แผนก', 'ตำแหน่ง', 'ประเภท', 'ยอดคอม', 'ยอดคอม OR',
    'ยอดคอม My Account', 'Incentive', 'ยอดคอมสรุป', 'ยอดที่ต้องได้', 'Remark',
    'Data Update', 'Date Lock', 'หักคอมลูกค้า', 'ประวัติหักคอมลูกค้า']
});
// Retire only the previous scheduled writer. Do not remove the snapshot sync.
function CHI_removeHistoryTrigger() {
  let removed=0;
  ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='CHI_runHistory')
    .forEach(t=>{ScriptApp.deleteTrigger(t);removed++;});
  console.log('Removed CHI_runHistory triggers: '+removed);
  return {success:true,removed};
}

function CHI_sources_() {
    if ([CHI.SOURCE_ID,CHI.SOURCE_EXCEL_ID,CHI.NTS_ID,CHI.INC_ID,CHI.HR_ID,CHI.LEAVE_ID].indexOf(CHI.TARGET_ID) >= 0)
      throw new Error('SAFETY STOP: เป้าหมายตรงกับไฟล์ต้นทาง');

    const workbook = CHI_commissionExcelWorkbook_();
    const sales = CHI_readCommissionExcel_(workbook, 'Report Commission', ['DocuNo','งวดคิดคอม','รหัสพนักงาน','ชื่อพนักงาน','สาขา','คิดค่าคอม0.5','คิดค่าคอมปกติ','RefDocuNo','lastinvno']);
    const overdue = CHI_readCommissionExcel_(workbook, 'Overdue', ['DocuNo','สาขา']);
    const approvals = CHI_read_(CHI.SOURCE_ID, 'ApproveStatus', ['DocuNo','สาขา','Approved']);
    const rates = CHI_read_(CHI.SOURCE_ID, 'EmpRate', ['รหัสพนักงาน','สาขา','com %','com % SALE SUPPORT','com % OR','สถานะ']);
    const nts = CHI_readNtsExcel_();
    const inc = CHI_readCombinedIncentives_();
    const hr = CHI_read_(CHI.HR_ID, 'employee', ['empcode','name','surname','orgcode','department','position','วันที่เริ่มงาน','วันทำงานสุดท้าย','วันที่พ้นสภาพ']);
    const leaves = CHI_read_(CHI.LEAVE_ID, 'ลา', ['EmpCode','LeaveTypeName','LeaveDate','HourLeave']);

    return {
      // รหัส/ชื่อพนักงานรับชำระ: ยอดคิดคอมเป็นของคนรับชำระ (src/history.js CHI_receiverRows_)
      sales:CHI_project_(sales,['DocuNo','งวดคิดคอม','รหัสพนักงาน','ชื่อพนักงาน','สาขา','คิดค่าคอม0.5','คิดค่าคอมปกติ','RefDocuNo','lastinvno','รหัสพนักงานรับชำระ','ชื่อพนักงานรับชำระ']),
      overdue:CHI_project_(overdue,['DocuNo','สาขา']),
      approvals:CHI_project_(approvals,['DocuNo','สาขา','Approved']),
      rates:CHI_project_(rates,['รหัสพนักงาน','ชื่อหนักงาน','ชื่อพนักงาน','สาขา','com %','com % SALE SUPPORT','com % OR','สถานะ']),
      nts,inc:CHI_project_(inc,['รหัสพนักงาน','งวดยอดขาย','งวดจ่ายจริง','IncentAmntPaid','Remark','แหล่ง Incentive']),
      hr:CHI_project_(hr,['empcode','name','surname','orgcode','department','position','วันที่เริ่มงาน','วันทำงานสุดท้าย','วันที่พ้นสภาพ']),
      leaves:CHI_project_(leaves,['EmpCode','LeaveTypeName','LeaveDate','HourLeave'])
    };
}
// Read the same saved Excel values as Commission Dashboard, without converting the file.
function CHI_readCombinedIncentives_() {
  const file = DriveApp.getFileById(CHI.INC_ID);
  const book = file.getMimeType() === 'application/vnd.google-apps.spreadsheet'
    ? null : CHI_commissionExcelWorkbook_(file);
  const required = ['รหัสพนักงาน','งวดยอดขาย','IncentAmntPaid'];
  const rows = [];
  for (const name of ['Incentive','Incentive Smallware']) {
    const table = book ? CHI_readCommissionExcel_(book,name,required)
                       : CHI_read_(CHI.INC_ID,name,required);
    const col = ['งวดจ่ายจริง','งวดจ่าย'].find(c=>table.header.includes(c));
    if (!col) throw new Error(name+' ต้องมีคอลัมน์ งวดจ่ายจริง หรือ งวดจ่าย');
    for (const row of table.rows) {
      rows.push({...row, 'งวดจ่ายจริง':row[col], 'แหล่ง Incentive':name});
    }
  }
  return {rows, header:[...required,'งวดจ่ายจริง','Remark','แหล่ง Incentive']};
}

function CHI_commissionExcelWorkbook_(sourceFile) {
  // Read the Excel bytes in memory. No Drive files are created or changed.
  const blob = (sourceFile || DriveApp.getFileById(CHI.SOURCE_EXCEL_ID)).getBlob();
  const entries = new Map(Utilities.unzip(blob.setContentType('application/zip'))
    .map(entry => [entry.getName(), entry]));

  const readXml = path => {
    const entry = entries.get(path);
    if (!entry) throw new Error('ไฟล์ Excel ขาดส่วนประกอบ ' + path);
    return XmlService.parse(entry.getDataAsString('UTF-8')).getRootElement();
  };
  const packageRels = readXml('_rels/.rels');
  const office = packageRels.getChildren('Relationship', packageRels.getNamespace())
    .find(rel => CHI_xlsxAttribute_(rel, 'Type').endsWith('/officeDocument'));
  if (!office) throw new Error('ไม่พบสมุดงานในไฟล์ Excel');
  const workbookPath = CHI_xlsxPartPath_('', CHI_xlsxAttribute_(office, 'Target'));
  const directory = workbookPath.slice(0, workbookPath.lastIndexOf('/') + 1);
  const rels = readXml(directory + '_rels/' + workbookPath.slice(directory.length) + '.rels');
  const parts = new Map(rels.getChildren('Relationship', rels.getNamespace())
    .filter(rel => CHI_xlsxAttribute_(rel, 'TargetMode') !== 'External')
    .map(rel => [CHI_xlsxAttribute_(rel, 'Id'), {
      type: CHI_xlsxAttribute_(rel, 'Type').split('/').pop(),
      path: CHI_xlsxPartPath_(directory, CHI_xlsxAttribute_(rel, 'Target'))
    }]));
  const workbook = readXml(workbookPath);
  const ns = workbook.getNamespace();
  const sheets = new Map();
  workbook.getChild('sheets', ns).getChildren('sheet', ns).forEach(sheet => {
    const id = sheet.getAttributes().find(attribute => attribute.getName() === 'id');
    const part = parts.get(id?.getValue());
    if (part?.type === 'worksheet') sheets.set(CHI_xlsxAttribute_(sheet, 'name'), part.path);
  });

  const sharedStrings = [...parts.values()].find(part => part.type === 'sharedStrings');
  const strings = [];
  if (sharedStrings) {
    const xml = entries.get(sharedStrings.path).getDataAsString('UTF-8');
    for (const item of xml.matchAll(/<(?:[\w.-]+:)?si\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:[\w.-]+:)?si\s*>)/g)) {
      strings.push(CHI_xlsxRichText_(item[1] || ''));
    }
  }

  const styles = [...parts.values()].find(part => part.type === 'styles');
  const dateStyles = styles ? CHI_xlsxDateStyles_(readXml(styles.path)) : [];
  const date1904 = /^(1|true)$/i.test(CHI_xlsxAttribute_(workbook.getChild('workbookPr', ns), 'date1904'));
  return {entries, sheets, strings, dateStyles, date1904, dates: new Map()};
}

function CHI_xlsxAttribute_(element, name) {
  return element?.getAttribute(name)?.getValue() || '';
}

function CHI_xlsxPartPath_(directory, target) {
  const pieces = [];
  const path = target.startsWith('/') ? target.slice(1) : directory + target;
  path.split('/').forEach(piece => {
    if (piece === '..') pieces.pop();
    else if (piece && piece !== '.') pieces.push(piece);
  });
  return pieces.join('/');
}

function CHI_xlsxDateStyles_(styles) {
  const ns = styles.getNamespace();
  const formats = new Map((styles.getChild('numFmts', ns)?.getChildren('numFmt', ns) || [])
    .map(format => [Number(CHI_xlsxAttribute_(format, 'numFmtId')), CHI_xlsxAttribute_(format, 'formatCode')]));
  return (styles.getChild('cellXfs', ns)?.getChildren('xf', ns) || []).map(xf => {
    const id = Number(CHI_xlsxAttribute_(xf, 'numFmtId'));
    if ((id >= 14 && id <= 22) || (id >= 27 && id <= 36) ||
        id === 45 || id === 47 || (id >= 50 && id <= 58)) return true;
    const code = formats.get(id) || '';
    if (/\[[hms]+\]/i.test(code)) return false;
    const tokens = code.replace(/"[^"]*"|\\.|_.|\*.|\[[^\]]*\]/g, '');
    return /[ymdhs]/i.test(tokens);
  });
}

function CHI_xlsxDecodeText_(value) {
  const entities = {amp: '&', lt: '<', gt: '>', quot: '"', apos: "'"};
  return value.replace(/&(#x[\da-f]+|#\d+|amp|lt|gt|quot|apos);/gi, (entity, key) => {
    if (key.startsWith('#x') || key.startsWith('#X')) return String.fromCodePoint(parseInt(key.slice(2), 16));
    if (key.startsWith('#')) return String.fromCodePoint(Number(key.slice(1)));
    return entities[key] ?? entity;
  }).replace(/_x([\da-f]{4})_/gi, (_, hex) => String.fromCharCode(parseInt(hex, 16)));
}

function CHI_xlsxRichText_(xml) {
  // Rich text may have phonetic annotations, which are not part of the cell value.
  const shown = xml.replace(/<(?:[\w.-]+:)?rPh\b[^>]*>[\s\S]*?<\/(?:[\w.-]+:)?rPh\s*>/g, '');
  return Array.from(shown.matchAll(/<(?:[\w.-]+:)?t\b[^>]*>([\s\S]*?)<\/(?:[\w.-]+:)?t\s*>/g),
    part => CHI_xlsxDecodeText_(part[1])).join('');
}

function CHI_xlsxCellValue_(attributes, xml, workbook) {
  const type = attributes.match(/(?:^|\s)t\s*=\s*["']([^"']+)["']/)?.[1];
  if (type === 'inlineStr') return CHI_xlsxRichText_(xml);
  const raw = xml.match(/<(?:[\w.-]+:)?v\b[^>]*>([\s\S]*?)<\/(?:[\w.-]+:)?v\s*>/)?.[1];
  if (raw === undefined || raw === '') return '';
  if (type === 's') return workbook.strings[Number(raw)] ?? '';
  if (type === 'b') return raw === '1';
  if (type === 'd') return CHI_xlsxDecodeText_(raw);
  if (type === 'e' || type === 'str') return CHI_xlsxDecodeText_(raw);

  const number = Number(raw);
  if (!Number.isFinite(number)) return CHI_xlsxDecodeText_(raw);
  const style = Number(attributes.match(/(?:^|\s)s\s*=\s*["'](\d+)["']/)?.[1] || 0);
  if (!workbook.dateStyles[style]) return number;

  if (!workbook.dates.has(number)) {
    // Excel stores a wall-clock date as serial days. Use the script time zone
    // so the existing Commission date formatter preserves the day and time.
    const base = workbook.date1904 ? Date.UTC(1904, 0, 1)
      : Date.UTC(1899, 11, number < 60 ? 31 : 30);
    const iso = new Date(base + Math.round(number * 86400000)).toISOString();
    workbook.dates.set(number, Utilities.parseDate(iso.slice(0, 23).replace('T', ' '),
      CHI.TZ, 'yyyy-MM-dd HH:mm:ss.SSS'));
  }
  return workbook.dates.get(number);
}

function CHI_commissionExcelRows_(workbook, name) {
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
      const value = CHI_xlsxCellValue_(cell[1], cell[2] || '', workbook);
      if (value !== '') row[column - 1] = value;
    }
    if (row.length) rows[rowNumber - 1] = row;
  }
  if (rows.length && !rows[0]) throw new Error('ไม่พบหัวตารางในแถวแรกของชีต ' + name);
  return rows;
}

function CHI_readCommissionExcel_(workbook,name,required) {
  const data=CHI_commissionExcelRows_(workbook,name);
  const header=(data[0]||[]).map(CHI_text_);
  const missing=required.filter(column=>!header.includes(column));
  if(missing.length) throw new Error(name+' ไม่มีคอลัมน์ '+missing.join(', '));
  const rows=data.slice(1).filter(Boolean).map(cells=>{
    const record={};
    header.forEach((column,index)=>{if(column)record[column]=cells[index]??'';});
    return record;
  });
  return {rows,header};
}

function CHI_read_(id,name,required,rawNumericColumn) {
  let book,sheet;
  try {
    book=SpreadsheetApp.openById(id);
  } catch(error) {
    throw new Error('เปิดไฟล์ต้นทางไม่ได้ ('+name+', '+id+'): '+(error&&error.message?error.message:String(error)));
  }
  try {
    sheet=book.getSheetByName(name);
  } catch(error) {
    throw new Error('เข้าถึงชีต '+name+' ไม่ได้: '+(error&&error.message?error.message:String(error)));
  }
  if (!sheet) throw new Error('ไม่พบชีต '+name+' ที่ '+id);
  const lastRow=sheet.getLastRow(),lastCol=sheet.getLastColumn();
  if(!lastRow||!lastCol) throw new Error('ชีต '+name+' ไม่มีหัวตารางหรือข้อมูล');
  let data;
  try {
    data=sheet.getRange(1,1,lastRow,lastCol).getDisplayValues();
  } catch(error) {
    throw new Error('อ่านข้อมูลชีต '+name+' ไม่ได้ ('+lastRow+' แถว x '+lastCol+' คอลัมน์): '+
      (error&&error.message?error.message:String(error)));
  }
  const header=(data[0]||[]).map(CHI_text_);
  const missing=required.filter(h=>header.indexOf(h)<0);
  if(missing.length) throw new Error(name+' ไม่มีคอลัมน์ '+missing.join(', ')+' | หัวตารางที่พบ: '+header.filter(Boolean).join(' / '));
  // อ่านตัวเลขจากผลสูตรจริง เพื่อให้รูปแบบแสดงผลในชีตไม่ตัดทศนิยม
  const rawIndex=rawNumericColumn?header.indexOf(rawNumericColumn):-1;
  const rawValues=rawIndex>=0 && lastRow>1
    ? sheet.getRange(2,rawIndex+1,lastRow-1,1).getValues()
    : [];
  const rows=data.slice(1).map((cells,i)=>{
    const record={};
    header.forEach((name,j)=>{if(name)record[name]=cells[j];});
    const raw=rawValues[i]?.[0];
    if(typeof raw==='number' && Number.isFinite(raw)){
      record.commisAmntDisplay=cells[rawIndex];
      record[rawNumericColumn]=raw;
    }
    return record;
  });
  return {rows,header};
}
/** อ่านค่าที่บันทึกใน Excel โดยตรงจาก Drive ทุกครั้งที่รัน */
function CHI_readNtsExcel_() {
  const blob=DriveApp.getFileById(CHI.NTS_ID).getBlob();
  const entries=new Map(Utilities.unzip(blob.setContentType('application/zip'))
    .map(entry=>[entry.getName(),entry]));
  const xml=path=>{
    const entry=entries.get(path);
    if(!entry)throw new Error('ไม่พบส่วนข้อมูลในไฟล์ Excel: '+path);
    return XmlService.parse(entry.getDataAsString('UTF-8')).getRootElement();
  };
  const workbook=xml('xl/workbook.xml');
  const wbNs=workbook.getNamespace();
  const sheets=workbook.getChild('sheets',wbNs).getChildren('sheet',wbNs);
  const sheet=sheets.find(item=>item.getAttribute('name').getValue()===CHI.NTS_SHEET);
  if(!sheet)throw new Error('ไม่พบชีต '+CHI.NTS_SHEET+' ในไฟล์ Excel');
  const relId=sheet.getAttributes().find(attr=>attr.getName()==='id');
  if(!relId)throw new Error('ไม่พบรหัสอ้างอิงชีต '+CHI.NTS_SHEET);
  const rels=xml('xl/_rels/workbook.xml.rels');
  const rel=rels.getChildren('Relationship',rels.getNamespace())
    .find(item=>item.getAttribute('Id').getValue()===relId.getValue());
  if(!rel)throw new Error('ไม่พบที่เก็บข้อมูลของชีต '+CHI.NTS_SHEET);

  const target=rel.getAttribute('Target').getValue();
  const worksheet=xml(target.startsWith('/')?target.slice(1):'xl/'+target);
  const ns=worksheet.getNamespace();
  const sharedPath='xl/sharedStrings.xml';
  const stringRoot=entries.has(sharedPath)?xml(sharedPath):null;
  const strings=stringRoot?stringRoot.getChildren('si',stringRoot.getNamespace())
    .map(CHI_excelText_):[];
  const data=worksheet.getChild('sheetData',ns).getChildren('row',ns);
  if(!data.length)throw new Error('ชีต '+CHI.NTS_SHEET+' ไม่มีข้อมูล');

  function cells(row){
    const out=new Map();
    row.getChildren('c',ns).forEach(cell=>{
      const ref=cell.getAttribute('r').getValue().match(/^[A-Z]+/);
      if(!ref)return;
      const type=cell.getAttribute('t');
      const kind=type?type.getValue():'';
      const value=cell.getChildText('v',ns);
      if(kind==='e')return;
      if(kind==='inlineStr'){
        const inline=cell.getChild('is',ns);
        out.set(ref[0],inline?CHI_excelText_(inline):'');
      } else if(kind==='s'){
        if(value!=null)out.set(ref[0],strings[Number(value)]||'');
      } else if(value!=null){
        out.set(ref[0],value);
      }
    });
    return out;
  }

  const columns=[...cells(data[0])].map(([col,value])=>[col,CHI_text_(value)])
    .filter(([,name])=>name);
  const header=columns.map(([,name])=>name);
  const required=['งวดคิดคอม','รหัสพนักงาน'];
  const missing=required.filter(name=>!header.includes(name));
  if(missing.length)throw new Error('Commission NTS ไม่มีคอลัมน์ '+missing.join(', '));

  const rows=data.slice(1).map(row=>{
    const values=cells(row);
    const record={};
    columns.forEach(([col,name])=>{record[name]=values.get(col)||'';});
    // รหัสพนักงานใน Excel อาจเป็นตัวเลขที่ตัดศูนย์ด้านหน้า
    const code=CHI_text_(record['รหัสพนักงาน']);
    if(/^\d{1,7}$/.test(code))record['รหัสพนักงาน']=code.padStart(7,'0');
    return record;
  });
  return {rows,header};
}

function CHI_excelText_(element){
  const ns=element.getNamespace();
  return element.getChildren().map(child=>{
    if(child.getName()==='t')return child.getText();
    if(child.getName()==='r')return child.getChildText('t',ns)||'';
    return '';
  }).join('');
}
function CHI_text_(v){return String(v==null?'':v).trim();}

// Transfer only columns used by payroll. Preserve the civil date of Excel cells.
function CHI_project_(table,fields) {
  const header=fields.filter(field=>table.header.includes(field));
  return {header,rows:table.rows.map(row=>{
    const out={};
    for(const key of header){
      const value=row[key];
      out[key]=value instanceof Date?Utilities.formatDate(value,CHI.TZ,'yyyy-MM-dd'):value;
    }
    return out;
  })};
}

function CHI_exchange_(body) {
  if(CHI.TARGET_ID!==COMMISSION_HISTORY_ID)throw Error('ตรวจสอบไฟล์ปลายทาง History');
  if(ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='CHI_runHistory') &&
     ((body.sources&&!body.preview)||body.action==='historyWrite'))throw Error('ยังมี Trigger CHI_runHistory เดิม');
  const lock=LockService.getScriptLock();
  const reading=body.action==='historyRead';
  let sources;
  if(reading && body.sources===true){
    if(!body.preview){
      lock.waitLock(20000);
      try{cfMirrorApprovalsToSheet_();SpreadsheetApp.flush();}finally{lock.releaseLock();}
    }
    sources=CHI_sources_();
  }
  lock.waitLock(20000);
  try{
    const book=SpreadsheetApp.openById(CHI.TARGET_ID);
    let sheet=book.getSheetByName(CHI.DEST);
    const values=sheet && sheet.getLastRow()?sheet.getDataRange().getValues():[];
    const [header=[],...rows]=values;
    const same=expected=>header.length===expected.length && header.every((v,i)=>v===expected[i]);
    let layout='X';
    if(values.length){
      if(same(CHI.HEADER))layout='X';
      else if(same(CHI.X1_HEADER))layout='X1';
      else if([21,23].includes(header.length) && same(CHI.OLD_HEADER.slice(0,header.length)))layout=header.length;
      else throw Error('ตรวจสอบหัวตาราง Commission_History ต้องเป็น A:X');
    }
    const revision=Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
      JSON.stringify(values),Utilities.Charset.UTF_8));
    if(reading){
      for(const row of rows){
        for(const i of [0,2,4]) if(row[i] instanceof Date)row[i]=Utilities.formatDate(row[i],CHI.TZ,'yyyy-MM');
      }
      return {rows,revision,sources,layout};
    }
    if(body.action!=='historyWrite'||body.revision!==revision)throw Error('ข้อมูลเปลี่ยนระหว่างคำนวณ กรุณาโหลดใหม่');
    const patch=body.patch;
    if(patch){
      const old=rows[patch.index];
      // cells = R:X: deduction, gross (unchanged), payable, Remark, Data Update, Date Lock, history
      if(layout!=='X'||!Number.isInteger(patch.index)||!old||old[22]||old[19]===''||
        JSON.stringify([String(old[6]),String(old[8])])!==patch.key||
        !Array.isArray(patch.cells)||patch.cells.length!==7||patch.cells[5]||patch.cells[1]!==old[18]||
        !Number.isFinite(patch.cells[0])||!Number.isFinite(patch.cells[2])||typeof patch.cells[3]!=='string')
        throw Error('ตรวจสอบแถวที่จะบันทึก');
    } else {
      if(!Array.isArray(body.rows)||!body.rows.length||body.rows.some(r=>!Array.isArray(r)||r.length!==24)||
         body.precision?.length!==body.rows.length)throw Error('ข้อมูล History ไม่ครบ');
    }
    if(!sheet)sheet=book.insertSheet(CHI.DEST);
    if(sheet.getMaxColumns()<24)sheet.insertColumnsAfter(sheet.getMaxColumns(),24-sheet.getMaxColumns());
    if(patch){
      const cells=patch.cells;
      cells[4]=new Date(cells[4]);
      sheet.getRange(patch.index+2,18,1,7).setValues([cells.map(CHI_safeCell_)]);
      sheet.getRange(patch.index+2,18).setNumberFormat('#,##0.00');
      sheet.getRange(patch.index+2,20).setNumberFormat('#,##0.00');
    } else {
      CHI_writeRows_(sheet,body.rows,body.precision,values.length);
      sheet.showColumns(23);
    }
    sheet.hideColumns(24);
    SpreadsheetApp.flush();
    return {saved:true};
  } finally {lock.releaseLock();}
}

function CHI_safeCell_(value){
  return typeof value==='string' && value.startsWith('=') ? "'"+value : value;
}

function CHI_writeRows_(sh,rows,precision,last){
  const WIDTH=24;
  const kept=rows.map(row=>{
    for(const i of [21,22]){
      if(typeof row[i]==='string' && /^\d{4}-\d\d-\d\dT.*Z$/.test(row[i]))row[i]=new Date(row[i]);
    }
    return row.map(CHI_safeCell_);
  });
  if(kept.length+1>sh.getMaxRows())sh.insertRowsAfter(sh.getMaxRows(),kept.length+1-sh.getMaxRows());
  // Preserve leading zeros: employee codes are ALWAYS plain text, even on first write.
  // Apply number format before setValues; formatting afterwards may be too late.
  sh.getRange(2,7,Math.max(1,kept.length),1).setNumberFormat('@');
  kept.forEach(r=>{r[6]=CHI_text_(r[6]);});
  sh.getRange(1,1,kept.length+1,WIDTH).setValues([CHI.HEADER,...kept]);
  if(last>kept.length+1)sh.getRange(kept.length+2,1,last-kept.length-1,WIDTH).clearContent();
  sh.getRange(1,1,1,WIDTH).setFontFamily('Sarabun').setFontWeight('bold')
    .setBackground('#23354D').setFontColor('#FFFFFF').setHorizontalAlignment('center');
  sh.setFrozenRows(1);

  if(kept.length){
    sh.getRange(2,1,kept.length,1).setNumberFormat('@');
    sh.getRange(2,3,kept.length,1).setNumberFormat('@');
    sh.getRange(2,5,kept.length,1).setNumberFormat('@');
    sh.getRange(2,7,kept.length,1).setNumberFormat('@');
    const moneyFormats=precision.map(decimals=>{
      const detailFormat=decimals===3 ? '#,##0.000' : '#,##0.00';
      return [detailFormat,'#,##0.00',detailFormat,'#,##0.00','#,##0.00','#,##0.00','#,##0.00','#,##0.00'];
    });
    sh.getRange(2,13,kept.length,8).setNumberFormats(moneyFormats);
    sh.getRange(2,22,kept.length,1).setNumberFormat('dd/mm/yyyy hh:mm:ss');
    sh.getRange(2,23,kept.length,1).setNumberFormat('dd/mm/yyyy');
    sh.getRange(2,6,kept.length,1).setWrap(true);
    sh.getRange(2,21,kept.length,1).setWrap(true);
  }
  [115,220,115,220,125,315,105,225,75,160,250,160,125,125,160,120,140,130,145,145,390]
    .forEach((w,i)=>sh.setColumnWidth(i+1,w));
}

/**
 * SEED RECEIVING SYSTEM — Google Apps Script (Backend)
 * ---------------------------------------------------
 * ชีตที่ระบบสร้างให้อัตโนมัติในสเปรดชีต:
 *   - Receiving        : ข้อมูลส่วนหัว 1 แถว ต่อ 1 Receiving No.
 *   - Receiving_Items  : รายการเมล็ดพันธุ์ หลายแถว อ้างอิงด้วย Receiving No.
 */

// ===================== ตั้งค่า (แก้ไขได้) =====================
const CONFIG = {
  SPREADSHEET_ID: '1pi7cjZ7tYREWi7DcF3SsptTXVyHn2dPYw3wP_eT3V2Q',
  // บริษัทที่เลือกรับเข้าในนามได้ (address เว้นว่างได้ — logo ว่าง = ใช้โลโก้จาก LOGOS ท้ายไฟล์ตาม code)
  COMPANIES: [
    { code: 'PULSAR', short: 'พัลซาร์', name: 'บริษัท พัลซาร์ อินเตอร์เนชั่นแนล จำกัด', address: '', logo: '' },
    { code: 'SUWANPINGKARN', short: 'สุวรรณ์พิงคาร', name: 'บริษัท สุวรรณ์พิงคาร จำกัด', address: '', logo: '' },
    { code: 'ORBI', short: 'ออร์บิ', name: 'บริษัท ออร์บิ ไบโอไซเอนซ์ จำกัด', address: '', logo: '' },
    { code: 'KENKOSODAI', short: 'เค็งโคโซได', name: 'บริษัท เค็งโคโซได อินเตอร์เนชั่นแนล จำกัด', address: '', logo: '' }
  ],
  UNITS: ['กิโลกรัม', 'กรัม', 'เมล็ด', 'ซอง'],
  NO_PREFIX: 'RCV',                         // รูปแบบเลขที่: RCV-YYMM-0001
  TIMEZONE: 'Asia/Bangkok'
};
// ==========================================================

const SHEET_HEADER = 'Receiving';
const SHEET_ITEMS = 'Receiving_Items';

const HEADER_COLS = ['Receiving No.', 'Receiving Date', 'Supplier', 'Reference No.', 'Received By',
  'Total Items', 'Total Packages', 'Total Net Weight (kg)', 'Created At', 'Updated At', 'Company', 'Receiving Type'];
const HEADER_FMT = ['@', '@', '@', '@', '@', '0', '#,##0', '#,##0.000', '@', '@', '@', '@'];

const ITEM_COLS = ['Receiving No.', 'No.', 'Crop', 'Variety', 'Product Code', 'Lot Number',
  'Package', 'Quantity', 'Net Weight (kg)', 'Remarks', 'Unit'];
const ITEM_FMT = ['@', '0', '@', '@', '@', '@', '#,##0', '#,##0.###', '#,##0.000', '@', '@'];

// ---------------------------------------------------------------
function doGet() {
  const t = HtmlService.createTemplateFromFile('Index');
  t.bootstrap = JSON.stringify(clientConfig_()).replace(/</g, '\\' + 'u003c');
  return t.evaluate()
    .setTitle('SEED RECEIVING SYSTEM')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// JSON API สำหรับหน้าเว็บที่โฮสต์ภายนอก (เช่น GitHub Pages): POST {action, args}
function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const api = {
      getInitData: getInitData, saveReceiving: saveReceiving, getHistory: getHistory,
      getReceiving: getReceiving, deleteReceiving: deleteReceiving
    };
    const fn = api[req.action];
    if (!fn) throw new Error('Unknown action: ' + req.action);
    out = { ok: true, data: fn.apply(null, req.args || []) };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function clientConfig_() {
  const logos = (typeof LOGOS !== 'undefined') ? LOGOS : {};   // LOGOS อยู่ท้ายไฟล์นี้
  return {
    companies: CONFIG.COMPANIES.map(function (c) {
      return Object.assign({}, c, { logo: c.logo || logos[c.code] || '' });
    }),
    units: CONFIG.UNITS
  };
}

// ---------------- Helpers ----------------
let _ss = null;
function ss_() {
  if (!_ss) _ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  return _ss;
}

function sheet_(name, cols) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  const cur = sh.getLastColumn() > 0 ? sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), cols.length)).getDisplayValues()[0] : [];
  if (cols.some(function (c, i) { return cur[i] !== c; })) {
    sh.getRange(1, 1, 1, cols.length).setValues([cols])
      .setFontWeight('bold').setBackground('#e6e6e6');
    sh.setFrozenRows(1);
  }
  return sh;
}

function ensureRows_(sh, neededLastRow) {
  const max = sh.getMaxRows();
  if (max < neededLastRow) sh.insertRowsAfter(max, neededLastRow - max);
}

function str_(v) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return Utilities.formatDate(v, CONFIG.TIMEZONE, 'yyyy-MM-dd');
  return String(v).trim();
}

function num_(v) {
  if (v === null || v === undefined || String(v).trim() === '') return '';
  const n = Number(String(v).replace(/,/g, ''));
  return isNaN(n) ? '' : n;
}

function nowStr_() {
  return Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
}

function nextNo_(existingNos, dateStr) {
  const prefix = CONFIG.NO_PREFIX + '-' + dateStr.slice(2, 4) + dateStr.slice(5, 7) + '-';
  let max = 0;
  existingNos.forEach(function (n) {
    if (n.indexOf(prefix) === 0) {
      const s = parseInt(n.slice(prefix.length), 10);
      if (!isNaN(s) && s > max) max = s;
    }
  });
  return prefix + String(max + 1).padStart(4, '0');
}

function deleteItems_(sh, no) {
  const last = sh.getLastRow();
  if (last < 2) return;
  ensureRows_(sh, last + 1); // กันกรณีลบแถวข้อมูลทั้งหมดจนเหลือแค่แถวหัว
  const vals = sh.getRange(2, 1, last - 1, 1).getDisplayValues();
  let i = vals.length - 1;
  while (i >= 0) {
    if (vals[i][0] === no) {
      const end = i;
      while (i >= 0 && vals[i][0] === no) i--;
      const startIdx = i + 1;
      sh.deleteRows(startIdx + 2, end - startIdx + 1);
    } else {
      i--;
    }
  }
}

function uniq_(arr) {
  const seen = {};
  const out = [];
  arr.forEach(function (v) {
    v = str_(v);
    if (v && !seen[v.toLowerCase()]) { seen[v.toLowerCase()] = 1; out.push(v); }
  });
  return out.sort(function (a, b) { return a.localeCompare(b); });
}

// ---------------- API: ข้อมูลเริ่มต้น ----------------
function getInitData() {
  const hs = sheet_(SHEET_HEADER, HEADER_COLS);
  const is = sheet_(SHEET_ITEMS, ITEM_COLS);
  let suppliers = [], receivers = [], crops = [], varieties = [];
  const varietyMap = {};

  const hl = hs.getLastRow();
  if (hl > 1) {
    const hv = hs.getRange(2, 3, hl - 1, 3).getValues(); // Supplier, Ref, Received By
    suppliers = uniq_(hv.map(function (r) { return r[0]; }));
    receivers = uniq_(hv.map(function (r) { return r[2]; }));
  }
  const il = is.getLastRow();
  if (il > 1) {
    const iv = is.getRange(2, 3, il - 1, 3).getValues(); // Crop, Variety, Product Code
    crops = uniq_(iv.map(function (r) { return r[0]; }));
    varieties = uniq_(iv.map(function (r) { return r[1]; }));
    iv.forEach(function (r) {
      const v = str_(r[1]);
      if (v) varietyMap[v.toLowerCase()] = { crop: str_(r[0]), productCode: str_(r[2]) };
    });
  }
  const cfg = clientConfig_();
  return {
    companies: cfg.companies, units: cfg.units,
    suppliers: suppliers, receivers: receivers, crops: crops, varieties: varieties,
    varietyMap: varietyMap
  };
}

// ---------------- API: บันทึก (สร้างใหม่ / แก้ไข) ----------------
function saveReceiving(p) {
  if (!p) throw new Error('ไม่พบข้อมูลที่จะบันทึก');
  const h = {
    receivingNo: str_(p.receivingNo),
    company: str_(p.company),
    receivingDate: str_(p.receivingDate),
    supplier: str_(p.supplier),
    referenceNo: str_(p.referenceNo),
    receivedBy: str_(p.receivedBy),
    receivingType: str_(p.receivingType) === 'Sample' ? 'Sample' : 'Regular'
  };
  if (!CONFIG.COMPANIES.some(function (c) { return c.name === h.company; })) throw new Error('กรุณาเลือกบริษัทที่รับเข้าในนาม');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(h.receivingDate)) throw new Error('กรุณาระบุ Receiving Date');
  if (!h.supplier) throw new Error('กรุณาระบุ Supplier');
  if (!h.receivedBy) throw new Error('กรุณาระบุ Received By');

  const items = (p.items || []).map(function (it) {
    return {
      crop: str_(it.crop), variety: str_(it.variety), productCode: str_(it.productCode),
      lotNumber: str_(it.lotNumber), package: num_(it.package), quantity: num_(it.quantity),
      unit: str_(it.unit), netWeight: num_(it.netWeight), remarks: str_(it.remarks)
    };
  }).filter(function (it) {
    return it.crop || it.variety || it.productCode || it.lotNumber || it.remarks ||
      it.package !== '' || it.quantity !== '' || it.netWeight !== '';
  });
  if (!items.length) throw new Error('กรุณาเพิ่มรายการเมล็ดพันธุ์อย่างน้อย 1 รายการ');
  items.forEach(function (it, i) {
    if (!it.crop || !it.variety) throw new Error('รายการที่ ' + (i + 1) + ': กรุณาระบุ Crop และ Variety');
    if (it.quantity !== '' && CONFIG.UNITS.indexOf(it.unit) < 0) throw new Error('รายการที่ ' + (i + 1) + ': กรุณาเลือกหน่วย');
    if (it.quantity === '') it.unit = '';
  });

  const totalPackages = items.reduce(function (s, it) { return s + (Number(it.package) || 0); }, 0);
  const totalNetWeight = Math.round(items.reduce(function (s, it) { return s + (Number(it.netWeight) || 0); }, 0) * 1000) / 1000;

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const hs = sheet_(SHEET_HEADER, HEADER_COLS);
    const is = sheet_(SHEET_ITEMS, ITEM_COLS);
    const now = nowStr_();
    const last = hs.getLastRow();
    const nos = last > 1 ? hs.getRange(2, 1, last - 1, 1).getDisplayValues().map(function (r) { return r[0]; }) : [];

    let rowNum, createdAt;
    if (h.receivingNo) {
      const idx = nos.indexOf(h.receivingNo);
      if (idx < 0) throw new Error('ไม่พบเลขที่เอกสาร ' + h.receivingNo + ' ในระบบ');
      rowNum = idx + 2;
      createdAt = hs.getRange(rowNum, 9).getDisplayValue() || now;
    } else {
      h.receivingNo = nextNo_(nos, h.receivingDate);
      rowNum = last + 1;
      createdAt = now;
    }

    const row = [h.receivingNo, h.receivingDate, h.supplier, h.referenceNo, h.receivedBy,
      items.length, totalPackages, totalNetWeight, createdAt, now, h.company, h.receivingType];
    ensureRows_(hs, rowNum);
    hs.getRange(rowNum, 1, 1, row.length).setNumberFormats([HEADER_FMT]).setValues([row]);

    // แทนที่รายการเดิมทั้งหมดของเลขที่นี้
    deleteItems_(is, h.receivingNo);
    const rows = items.map(function (it, i) {
      return [h.receivingNo, i + 1, it.crop, it.variety, it.productCode, it.lotNumber,
        it.package, it.quantity, it.netWeight, it.remarks, it.unit];
    });
    const start = is.getLastRow() + 1;
    ensureRows_(is, start + rows.length - 1);
    is.getRange(start, 1, rows.length, ITEM_COLS.length)
      .setNumberFormats(rows.map(function () { return ITEM_FMT; }))
      .setValues(rows);

    SpreadsheetApp.flush();
    return { receivingNo: h.receivingNo, updatedAt: now };
  } finally {
    lock.releaseLock();
  }
}

// ---------------- API: ประวัติ ----------------
function getHistory() {
  const hs = sheet_(SHEET_HEADER, HEADER_COLS);
  const last = hs.getLastRow();
  if (last < 2) return [];
  const v = hs.getRange(2, 1, last - 1, HEADER_COLS.length).getValues();
  return v.filter(function (r) { return str_(r[0]); }).map(function (r) {
    return {
      receivingNo: str_(r[0]), receivingDate: str_(r[1]), supplier: str_(r[2]),
      referenceNo: str_(r[3]), receivedBy: str_(r[4]),
      totalItems: Number(r[5]) || 0, totalPackages: Number(r[6]) || 0, totalNetWeight: Number(r[7]) || 0,
      createdAt: str_(r[8]), updatedAt: str_(r[9]), company: str_(r[10]),
      receivingType: str_(r[11]) || 'Regular'
    };
  }).sort(function (a, b) {
    return (b.receivingDate + b.createdAt).localeCompare(a.receivingDate + a.createdAt);
  });
}

// ---------------- API: ลบเอกสาร (ส่วนหัว + รายการทั้งหมด) ----------------
function deleteReceiving(no) {
  no = str_(no);
  if (!no) throw new Error('ไม่พบเลขที่เอกสาร');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const hs = sheet_(SHEET_HEADER, HEADER_COLS);
    const is = sheet_(SHEET_ITEMS, ITEM_COLS);
    const last = hs.getLastRow();
    const nos = last > 1 ? hs.getRange(2, 1, last - 1, 1).getDisplayValues().map(function (r) { return r[0]; }) : [];
    const idx = nos.indexOf(no);
    if (idx < 0) throw new Error('ไม่พบเอกสาร ' + no + ' ในระบบ');
    ensureRows_(hs, last + 1); // กันกรณีลบแถวข้อมูลสุดท้าย
    hs.deleteRow(idx + 2);
    deleteItems_(is, no);
    SpreadsheetApp.flush();
    return { deleted: no };
  } finally {
    lock.releaseLock();
  }
}

// ---------------- API: เปิดเอกสาร ----------------
function getReceiving(no) {
  no = str_(no);
  const hs = sheet_(SHEET_HEADER, HEADER_COLS);
  const is = sheet_(SHEET_ITEMS, ITEM_COLS);
  const hl = hs.getLastRow();
  if (hl < 2) throw new Error('ไม่พบเอกสาร ' + no);
  const hv = hs.getRange(2, 1, hl - 1, HEADER_COLS.length).getValues();
  const r = hv.find(function (x) { return str_(x[0]) === no; });
  if (!r) throw new Error('ไม่พบเอกสาร ' + no);

  const il = is.getLastRow();
  const items = il > 1 ? is.getRange(2, 1, il - 1, ITEM_COLS.length).getValues()
    .filter(function (x) { return str_(x[0]) === no; })
    .sort(function (a, b) { return (Number(a[1]) || 0) - (Number(b[1]) || 0); })
    .map(function (x) {
      return {
        crop: str_(x[2]), variety: str_(x[3]), productCode: str_(x[4]), lotNumber: str_(x[5]),
        package: x[6] === '' ? '' : Number(x[6]), quantity: x[7] === '' ? '' : Number(x[7]),
        netWeight: x[8] === '' ? '' : Number(x[8]), remarks: str_(x[9]),
        unit: str_(x[10]) || (x[7] === '' ? '' : 'เมล็ด')
      };
    }) : [];

  return {
    receivingNo: str_(r[0]), receivingDate: str_(r[1]), supplier: str_(r[2]),
    referenceNo: str_(r[3]), receivedBy: str_(r[4]), updatedAt: str_(r[9]),
    company: str_(r[10]), receivingType: str_(r[11]) || 'Regular', items: items
  };
}

/**
 * โลโก้บริษัท (JPEG 120px, base64) — ใช้บนการ์ดเลือกบริษัทและหัวเอกสารพิมพ์
 */
const LOGOS = {
  PULSAR: 'data:image/jpeg;base64,/9j/4AAQSkZJRgABAQEAYABgAAD/2wBDAAcFBgYGBQcGBgYICAcJCxIMCwoKCxcQEQ0SGxccHBoXGhkdISokHR8oIBkaJTIlKCwtLzAvHSM0ODQuNyouLy7/2wBDAQgICAsKCxYMDBYuHhoeLi4uLi4uLi4uLi4uLi4uLi4uLi4uLi4uLi4uLi4uLi4uLi4uLi4uLi4uLi4uLi4uLi7/wAARCAB4AHgDASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAECAxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq8vP09fb3+Pn6/9oADAMBAAIRAxEAPwD6RooooAKKK5rWfE0duWgsAsso4Mh5Vfp61hiMTToR5qjsJux0FxPBbRmSeVI0HdjisK78VWERK28ck5HcDav5n/CuMurme5kaa6maRhyWc8AfyArltU8Z6FYM0a3DXco6pbjcB/wLpXjLMcXi58mDpt/K7/yRDn2PSJfFt6xPlW0CD/aJY/0qD/hKNV9YP+/f/wBevGbn4jXBJFppUSr2M0hY/kMVTPxB1vORb2QHp5bf/FV1xybPKivJ2+a/QnmZ7vH4s1BT+8ht3HsCP61pWvi21cgXNtJF/tKdw/xr5/t/iLfKR9p022kHcxuyH9c1v6d470S7IS582yc/89RuT/vof1FZ1MFneFXM4uS8rS/LUOdnv9ne2l4m+1nSQdwDyPqKsV5Ja3AYJdWlwCDyksT5/Iiur0jxQ6lYdS+ZegmUcj6j+opYbOYTfJWXK/w/4Bamup2FFNjdJEWSNgyMMhgcginV7SdywooooAKKK5rxbqpgi+wQNiWQZkI/hX0/GsMTiI4em6kugm7Gf4j11rhnsrJyIAcPID9/2Ht/OuVuHkigeSKBp5FHyxKQpY+mTwKpa5rFloll9qvCSCdscafec+g/xpmga7Y67bvNZl1eMgSRSDDJnp9R718nWjisRH65ODcL2v09PT+r3MW7nF69p/jfW3Kz2qxWuflt451Cj68/MfrWJ/whfiT/AJ8F/wC/yf417JXI33jrS7K9uLOS0u2eCQxsVC4JB7c172XZ5mM4+xwdGNl0Sf8A8kI4n/hC/En/AD4L/wB/k/xo/wCEL8Sf8+C/9/k/xrr/APhYekf8+V7+S/40f8LD0j/nyvfyX/GvT/tLP/8AoHX3P/5IDjX8HeJF/wCYYzf7siH+tUrjQNctgTPpN2oHcRlh+ma9Di+IOiMcSQXsY9TGG/ka29M8RaNqThLPUIzKekb5Rj+B6/hUTz3OMOuavhtPR/ndoDx/StX1LRbjfZTvEc/PEw+Vvqp//XXqnhjxTZ64ohYC3vwMtCTw3up7/TqK19Q02w1FDHf2cM49XX5h9D1FeceKfCU2ij+1dImla2iYMRn95B6EHuPfqK5p4zLs8fs6sfZVXs9032b0v8/kwPatB1qXTJRHIWe0Y/Mndfcf4V38UiTRrLEwZGGVYdCK8C8GeI11y1MNwVXUIB+8A4Ei/wB8f1Fel+EtUMEw0+Zv3Uh/dk/wt6fQ/wA687CVq2BrvBYnS236fJ9C4y6Ha0UUV75qRXMyW1vJPIcJGpY/hXl93cPc3Et1OwDOSzE9FH+AFdn4zuTFpqW6nBnfB/3Ryf6V5H481A2HhycI2JbkiBfofvH8gfzr5/MVPF4ung4dWvvf+SMpvoebeK9ZfWtXluAx+zR5jt19EHf6nrXQfCsn+09RHY26/wDoVcLXc/Cv/kKah/17r/6FX2ec0IUMoqUqasopJfeiD06vC/En/Iw6p/18yfzr3SvC/En/ACMOqf8AXzJ/OvmuDP8AeKv+H9QMyiiiv0MAooooA9V+HetXGpWc9leSGWa12lJGOSyHjBPcgiuxZUdWjkUMjAqynoQeorgPhbYypFfak6lY5dsUZP8AFg5JHtnArt9RvYNNsZ765YLFCu4+57Ae5PFfkue0YLM508Ot2tF3aV7fP8QPFjNNoHiKV7Nvns7h1X/aUEjafYjivatPvIr6zt761Y+XMgdD3Ht9Qf5V4Lczvc3M1zL/AKyV2dvqTmvRvhfqBks7vTHbJgYSx/7rcEfn/OvqeKcvdTCRxP24WTfdP/J/mwPofRL37fpsNwT+8xtf/eHX/Giud8E3JWe5tCeGUSKPccH+lFceAr+3w8Zvfr8jeLuiLxtJu1C3izwkWfxJ/wDrV4n8VLgm5020B4VHlI9ycD+Rr2Xxh/yGf+2S/wBa8N+J2f8AhIIM9Psq4/76aubJoqpnbb6X/KxlLc42u5+Ff/IU1D/r3X/0KuGrufhX/wAhTUP+vdf/AEKvreIf+RbV9F+aJPTq871XwHf3uqXl4l/aok8zSBWVsgE5weK9Eo61+ZYDMsRgZOdB2b02uB5h/wAK61L/AKCVn/3y3+FH/CutS/6CVn/3y3+Fdfq3i3RNMZonuTcTrwYrcbiD7noPzrl7v4jTkkWelxqOxmkLH8hivqsLjeIcSuanHTu0l+YEafDm/J+fVLVR/sxsa19N+H+mW7rJfXMt4R/Bjy0P1xyfzrmZfH3iBj8htIx7Q5/mabF418UTMBDLHIfRLYN/IV11cLxDVg1KrGK8tPxUf1A9Wf8A0W2C21qXCLtSGLaox2AzgAV5/wCJ9N8Y63KDLYRx2sZzHbxTqQD6k55NVJPFfjG0i866t1SL+9NabR/Stzwb4p1LW9Tezu4LYRrC0heNSDkEAd/evKoZfjsrjLFxjTny9bt29NVr+IHnepaXqGlyJHqFpJbs4JQNj5gOuMVtfDy4MHii3TPyzxvGffjI/UVufFZR/wASp+/7wf8AoNcv4NJHinS8f89v6Gvp4Yp5hk061RJOUZbbaX/yA+gfDUvla3an+8Sh/EGioNF/5DFl/wBdlor5LIpN0ZLz/RGsNjU8ax7dShk7PFj8if8AGvEvipAVvtOusfK8TRk+4bP/ALNXv/ja3L2cFyBzE+0/Q/8A1wK8h+Ilgbzw686LmS0cS/8AAejfoc/hTwdRYXO4yltJ2/8AAlb8yJbnkVdz8K/+QpqH/Xuv/oVcNXc/Cv8A5Cmof9e6/wDoVfZcQ/8AItq+i/NEnp1eaePfE073UujWEpjgiO2eRDgyN3XPYD9TXpTNsRn/ALoLflXz4zSXE7PhnllcnAGSzE/4mvkOEsDTr151qivyWt6u+vysAz2FddoXgfUtQVZ71vsNueQHXMjD2Xt+NdV4Q8JQ6Wkd9qCLLqJGQp5WD2Hq3v27VF438VNpu7TNOf8A05h+9lHPkg9h/tH9K9nE57XxeI+p5YrvrJ7ebXl5vfotgKd/D4O8LDyntP7Q1ADPlyNvIP8Atfwr+Wa5vUPF+sXQMdrImn2/QRWi7OPduv8AKudYlmLMxZmOSSckn1NJXsYbJ6VO08Q3Vn3lr9y2X5+YDpJJJXMksjyOerOxY/ma9A+Fdqd+pXxHACQqff7x/pXnoBJAAJJ4AHUmvbvCelHSNDtrRxi4b95N/vt2/AYH4V5/FWKjQwHslvNpfJav/L5gcf8AFWUG60yAHlY3c/iQP6Vi+AIDN4qszjiIPIfwUj+ZFR+N9QXUfEd08bboocQIR0O3qfzzXR/C2wP+nam44OIIz+rf+y1Ev9hyDllo3G3zl/lcD1fw7GZNbtAP4WLfkDRWl4Kty99PckfLEm0H3P8A9YUV4OS03HD8z6v/AIBrDY62/tkvLOa1fpIpGfQ9j+deW3Nv/rrW5jyPmjkQ9+xFetVyHjDTCG/tKFeDgTAdvRv6flUZzhXOCrQ3j+X/AAAmup8va9pcuj6rPYSZKocxsf40P3T/AJ7g11Pwr/5Cmo/9e6/+hV2Hijw7b6/bRq0nkXMR/dzbc4HdSO4pvhbw5B4fglxMZ7mbHmS42jA6AD0rtxfEVDFZS6U3+9aSat5rW+3/AATI3yAwKnoRg1534C8OmLVb2+vI+bKZoIVI/jHVvwGMfWvRKQADOABnk18vhcwq4ahVow/5eWTfp/mnYDN8Q6muj6Pc35ALoNsSn+JzwB/X8K8OlkkmleaZy8rsWdj1Ynqa9m8VaDLr8Ftbrei2iicuw8vduOMDuOnP51zsfw4h/wCWuryH/cgA/ma+m4dzHLsBh3KrO05PXRvRbLb5/MDzinxRyTSrDDG8krHCogyT+Ar1W18AaHCQZ3urkjs0gUH8FH9a6Ky0/TNJhY2lrb2kYHzOAB+bH/GvSxPF+FgrUIuT+5f5/gByPg3we9lLHqerKPtC8w2/Xyz/AHm9/Qdq1vGniBNG09oYXH9oXCkRL3Qd3P8AT3qjr/jqxs1eDStt5c9PM/5ZJ+P8X4ce9eY3l1cXtzJd3czSzyHLO3f/AOt7VyYHK8XmeJWMzBWito9/K3Reur/EBttBNdXEVtboZJpWCIvck17pounR6TpVtYRkERL8zD+Jjyx/OuX8A+GmsIxq1/Htu5FxDGw5iU9z/tH9B9a9S8MaWb68E8q/6NCcnP8AE3Yf1rk4hzB5hiI4PDu8YvV93/kv8/IaVzqvDlkbHS41dcSyfvH9ie35YorVorvpU40oKEdkbpWCmuiyIyOoZGGCD0Ip1FaAee6/o0mmzGSIFrRz8rf3D6H/ABrCuPP8h/swiM+PkEudpPvjmvXZY0ljaOVA6MMFSMgiuN1nwzLCWn04GSLqYv4l+nqP1r5nH5VKnL2tFXXb+uhlKHY8Y1Lxtrel3Jtr/QoIZB0zI2GHqD0Iqp/wsa+/6BVr/wB/Gr0W+srW9ha1vrZJo+6SL0P8wa4rU/h5aSkvpl69uT/yzmG9fwPUfrXfgMZklVKOKo8ku/vNfndfj6kGf/wsa+/6BVr/AN/GqN/iLqZ+5p1mv1LH+tZ914H8QwE7LeG4X1ilHP4HFUz4V8R7sf2Pcfpj+dfQ08FkElePJ/4F/mwL1z458QzAhJ4IAf8AnlCM/mc1gX2oX9+26+vJ7g/9NHJA/DpW3b+CfEcxG6zjhHrLKox+Wa6DTvh0oIfU9R3DvHbrj/x4/wCFa/X8lwGtNwT/ALqTf3r9WB5/bQT3U6W9tC80znCogyTXpnhPwYlg6X+rBJbteY4RykR9T6t+grqNL0rTtJiMVhapCD95hyzfVjya6nSPD91fFZZw0Ft/eI+ZvoP6185mHEOJzC+HwcXGL3fV/ol/V+g0rlLStOuNTuRFECEHMkhHCj/H2r0WztYbO2S3gXbGg49T7n3os7WCzgWC3jCRr+p9T6mp6vL8vjhY3esnu/0RrGNgooor0SgooooAKKKKAKGoaTY34zcQDf8A89F4YfjXO3fhKVSTaXSsP7sowfzH+FFFcdfAYevrOOvfYTimZc2gavEebQv7owNQf2Tqn/QPuP8AviiivIrZTRg9G/w/yIcESxaFq0hwLJ193IH9a0bXwnduQbm4jiXuE+Y/4UUV00Mnw9uaV38/8rDUEdDp+g6dYkOsXmyj+OTkj6DoK1aKK9anShSjywVkWlYKKKK0AKKKKAP/2Q==',
  SUWANPINGKARN: 'data:image/jpeg;base64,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',
  ORBI: 'data:image/jpeg;base64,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',
  KENKOSODAI: 'data:image/jpeg;base64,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'
};

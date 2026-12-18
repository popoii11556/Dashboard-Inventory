/**
 * ระบบเบิกพัสดุ — Google Apps Script (Web App)
 * คลังพัสดุย่อยฮอทไลน์ กฝช.
 *
 * หน้าที่
 *   1) addRequisition  บันทึกคำขอเบิก (หลายรายการ) ลงชีต "ข้อมูลการเบิก"  → สถานะ "รอการอนุมัติพัสดุ"
 *   2) approveRequest  บันทึกเลขที่หนังสืออนุมัติ                          → "อยู่ระหว่างเตรียมพัสดุ"
 *   3) prepareRequest  อัปโหลดรูปพัสดุที่เตรียมไว้ลง Google Drive           → "รอส่งมอบ"
 *   4) deliverRequest  ชื่อผู้รับของ + รูปส่งมอบ + วันที่ (เซิร์ฟเวอร์ลงให้)  → "ส่งมอบเรียบร้อยแล้ว"
 *
 * วิธีติดตั้ง (ทำครั้งเดียว)
 *   1. เปิด Apps Script ของโปรเจกต์เดิม แล้ววางโค้ดไฟล์นี้ทับของเดิมทั้งหมด
 *   2. ตรวจ CFG.COLS ด้านล่างให้ตรงกับหัวคอลัมน์แถวที่ 1 ของชีต "ข้อมูลการเบิก"
 *   3. เลือกฟังก์ชัน authorize แล้วกด Run หนึ่งครั้ง เพื่ออนุญาตสิทธิ์ Sheets/Drive
 *   4. Deploy > Manage deployments > ไอคอนดินสอ > Version: New version > Deploy
 *      (ลิงก์ /exec เดิมใช้ต่อได้ ไม่ต้องแก้หน้าเว็บ)
 *
 * หมายเหตุ: สคริปต์เขียนข้อมูล "ตามชื่อหัวคอลัมน์" ไม่ใช่ตามตำแหน่ง และจะไม่แตะคอลัมน์
 * ที่ไม่ได้ระบุไว้ (เช่น คอลัมน์สูตร) ถ้าหาหัวคอลัมน์ที่จำเป็นไม่เจอจะหยุดและแจ้งชื่อที่ขาด
 * แทนการเขียนผิดช่อง
 */

const CFG = {
  SPREADSHEET_ID: '1WrS4_vSwPZlRpyhgDhE2_WwW5-wZrmGelnm9rAcCI4Q',
  SHEET_NAME: 'ข้อมูลการเบิก',
  TZ: 'Asia/Bangkok',

  // โฟลเดอร์เก็บรูป — เว้นว่างไว้ = สร้างโฟลเดอร์ชื่อ DRIVE_FOLDER_NAME ใน My Drive ให้อัตโนมัติ
  DRIVE_FOLDER_ID: '',
  DRIVE_FOLDER_NAME: 'รูปพัสดุ-ระบบเบิก',
  MAX_PHOTOS: 6,
  MAX_PHOTO_CHARS: 8 * 1024 * 1024, // ความยาว base64 ต่อรูป (~6 MB)

  // หัวคอลัมน์เดิมของชีต (ต้องมีครบ ยกเว้น note)
  COLS: {
    year:  'ประจำปี',
    month: 'เดือน',
    dept:  'สังกัดที่ขอเบิก',
    item:  'รายการที่ขอเบิก',
    req:   'จำนวนที่ขอเบิก',
    given: 'จำนวนที่ให้เบิกได้',
    note:  'หมายเหตุ',          // ถ้าไม่พบชื่อนี้ จะใช้คอลัมน์ H
  },
  NOTE_FALLBACK_COL: 8,

  // สังกัด admin (ผคฮ.): ไม่ต้องมีเลขอนุมัติ, ต้องมีหมายเหตุ, ระบบรันเลขหนังสือให้ เช่น "ผคฮ. 001/2569"
  // ตรวจจากคำนี้ในชื่อสังกัด
  ADMIN_DEPT: 'ผคฮ.',
  MAX_PDF_CHARS: 8 * 1024 * 1024,

  // คอลัมน์เสริม — ถ้ายังไม่มี สคริปต์จะสร้างต่อท้ายแถวหัวตารางให้เอง
  NEW: {
    reqNo:      'เลขที่คำขอ',
    bookNo:     'เลขที่หนังสือผู้ขอเบิก',
    pdf:        'ไฟล์ใบเบิก (PDF)',   // วางไว้ถัดจากเลขที่หนังสือผู้ขอเบิก
    approvalNo: 'เลขที่หนังสืออนุมัติ',
    status:     'สถานะการเบิก',
    createdAt:  'วันที่ขอเบิก',
    prepPhotos: 'รูปเตรียมพัสดุ',
    receiver:   'ชื่อผู้รับพัสดุ',
    delivPhotos:'รูปส่งมอบพัสดุ',
    delivAt:    'วันที่ส่งมอบ',
  },

  // คอลัมน์เดิมที่ไม่บังคับ (ถ้าหัวคอลัมน์ตรงกับรูปแบบนี้จะเขียนให้ ถ้าไม่พบจะข้าม)
  OPTIONAL: { budget: /งบ/, parcelCode: /รหัสพัสดุ/ },
};

const ST = {
  WAIT_APPROVE: 'รอการอนุมัติพัสดุ',
  PREPARING:    'อยู่ระหว่างเตรียมพัสดุ',
  WAIT_DELIVER: 'รอส่งมอบ',
  DONE:         'ส่งมอบเรียบร้อยแล้ว',
};

// ---------------------------------------------------------------- entry points
function doPost(e) {
  let p;
  try { p = JSON.parse(e.postData.contents); }
  catch (err) { return out_({ ok: false, error: 'อ่านข้อมูลที่ส่งมาไม่ได้' }); }
  return out_(handle_(p));
}

// รองรับลิงก์แบบเดิม ?data={...} (ใช้กับคำขอเบิกที่ไม่มีรูป)
function doGet(e) {
  const raw = e && e.parameter && e.parameter.data;
  if (!raw) return out_({ ok: true, service: 'requisition', time: new Date().toISOString() });
  let p;
  try { p = JSON.parse(raw); }
  catch (err) { return out_({ ok: false, error: 'อ่านข้อมูลที่ส่งมาไม่ได้' }); }
  return out_(handle_(p));
}

// รันครั้งเดียวจากหน้า Apps Script เพื่อให้ระบบขออนุญาตสิทธิ์
function authorize() {
  openSheet_();
  getFolder_();
  Logger.log('อนุญาตสิทธิ์เรียบร้อย');
}

// ---------------------------------------------------------------- dispatcher
function handle_(p) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
  } catch (err) {
    return { ok: false, error: 'ระบบกำลังบันทึกคำขออื่นอยู่ กรุณาลองใหม่อีกครั้ง' };
  }
  try {
    switch (p && p.action) {
      case 'addRequisition': return addRequisition_(p);
      case 'approveRequest': return approveRequest_(p);
      case 'prepareRequest': return prepareRequest_(p);
      case 'deliverRequest': return deliverRequest_(p);
      case 'attachPdf':      return attachPdf_(p);
      case 'adminLogin': case 'adminList': case 'adminSave': case 'adminAdd': case 'adminLog': return adminAction_(p);
      case 'recvList': case 'recvAdd': case 'recvEdit': case 'recvDel': case 'recvEditPo': case 'recvUpdatePo': case 'recvDelPo': return recvAction_(p);
      default: return { ok: false, error: 'ไม่รู้จักคำสั่ง: ' + (p && p.action) };
    }
  } catch (err) {
    return { ok: false, error: String((err && err.message) || err) };
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------- actions
function addRequisition_(p) {
  const reqNo = cleanId_(p.reqNo);
  if (!reqNo) return { ok: false, error: 'ไม่มีเลขที่คำขอ' };
  const rows = Array.isArray(p.rows) ? p.rows : [];
  if (!rows.length || rows.length > 200) return { ok: false, error: 'จำนวนรายการไม่ถูกต้อง' };

  const note = text_(p.note, 500);
  // ผคฮ. = admin: ไม่ต้องมีเลขหนังสือ/เลขอนุมัติ แต่ต้องมีหมายเหตุ
  const isAdmin = String(rows[0] && rows[0].dept || '').indexOf(CFG.ADMIN_DEPT) >= 0;
  let bookNo = '';
  if (isAdmin) {
    if (!note) return { ok: false, error: 'สังกัด ' + CFG.ADMIN_DEPT + ' ต้องระบุหมายเหตุทุกครั้ง' };
  } else {
    bookNo = text_(p.bookNo, 120);
    if (!bookNo) return { ok: false, error: 'กรุณาระบุเลขที่หนังสือ' };
  }

  const c = ctx_();
  // กันบันทึกซ้ำ (กดซ้ำ / ส่งซ้ำ) — เลขที่คำขอเดิมจะไม่ถูกเพิ่มอีก
  const dup = findRows_(c, reqNo);
  if (dup.length) {
    return { ok: true, duplicate: true, reqNo: reqNo, rows: 0, bookNo: String(c.sheet.getRange(dup[0], c.col.bookNo).getValue()) };
  }
  if (isAdmin) bookNo = nextAdminNo_(c);

  const clean = rows.map(function (r) {
    const req = intVal_(r.req), given = intVal_(r.given);
    const item = text_(r.item, 200);
    if (!item) throw new Error('มีรายการที่ไม่ระบุชื่อพัสดุ');
    if (req < 1) throw new Error('จำนวนที่ขอเบิกต้องไม่น้อยกว่า 1: ' + item);
    if (given < 0 || given > req) throw new Error('จำนวนที่จ่ายได้ไม่ถูกต้อง: ' + item);
    return {
      year: intVal_(r.year), month: text_(r.month, 30), dept: text_(r.dept, 200),
      item: item, req: req, given: given,
      budget: text_(r.budget, 100), parcelCode: text_(r.parcelCode, 100),
    };
  });

  const n = clean.length;
  const start = lastDataRow_(c) + 1;
  const need = start + n - 1 - c.sheet.getMaxRows();
  if (need > 0) c.sheet.insertRowsAfter(c.sheet.getMaxRows(), need);

  const now = nowText_();
  function put(key, fn) {
    const col = c.col[key];
    if (!col) return;
    c.sheet.getRange(start, col, n, 1).setValues(clean.map(function (r, i) { return [fn(r, i)]; }));
  }
  put('year',  function (r) { return r.year; });
  put('month', function (r) { return r.month; });
  put('dept',  function (r) { return r.dept; });
  put('item',  function (r) { return r.item; });
  put('req',   function (r) { return r.req; });
  put('given', function (r) { return r.given; });
  put('note',  function () { return note; });
  put('budget',     function (r) { return r.budget; });
  put('parcelCode', function (r) { return r.parcelCode; });
  put('reqNo',      function () { return reqNo; });
  put('bookNo',     function () { return bookNo; });
  put('status',     function () { return isAdmin ? ST.PREPARING : ST.WAIT_APPROVE; });
  put('createdAt',  function () { return now; });
  SpreadsheetApp.flush();
  return { ok: true, reqNo: reqNo, rows: n, bookNo: bookNo, admin: isAdmin, status: isAdmin ? ST.PREPARING : ST.WAIT_APPROVE };
}

// เลขหนังสือ ผคฮ. รันตามจำนวนครั้ง เริ่ม 001 ใหม่ทุกปี พ.ศ. เช่น "ผคฮ. 001/2569"
function nextAdminNo_(c) {
  const year = Number(Utilities.formatDate(new Date(), CFG.TZ, 'yyyy')) + 543;
  const last = lastDataRow_(c);
  let max = 0;
  if (last >= 2) {
    const re = /^ผคฮ\.\s*(\d+)\/(\d{4})\s*$/;
    c.sheet.getRange(2, c.col.bookNo, last - 1, 1).getValues().forEach(function (v) {
      const m = re.exec(String(v[0]).trim());
      if (m && Number(m[2]) === year && Number(m[1]) > max) max = Number(m[1]);
    });
  }
  return CFG.ADMIN_DEPT + ' ' + String(max + 1).padStart(3, '0') + '/' + year;
}

// แนบไฟล์ PDF ใบเบิก (สร้างจากหน้าเว็บ) เก็บใน Drive แล้วลงลิงก์ในชีต — แนบได้ครั้งเดียว กันทับหลักฐาน
function attachPdf_(p) {
  const reqNo = cleanId_(p.reqNo);
  const c = ctx_();
  const rows = reqNo ? findRows_(c, reqNo) : [];
  if (!rows.length) return { ok: false, error: 'ไม่พบคำขอ' };
  const cur = String(c.sheet.getRange(rows[0], c.col.pdf).getValue()).trim();
  if (cur) return { ok: true, duplicate: true, url: cur };
  const data = String(p.data || '');
  if (!data || data.length > CFG.MAX_PDF_CHARS) return { ok: false, error: 'ไฟล์ PDF ว่างหรือใหญ่เกินไป' };
  const bytes = Utilities.base64Decode(data);
  if (!(bytes.length > 4 && bytes[0] === 37 && bytes[1] === 80 && bytes[2] === 68 && bytes[3] === 70)) return { ok: false, error: 'ไฟล์ที่ส่งมาไม่ใช่ PDF' };
  const bookNo = String(c.sheet.getRange(rows[0], c.col.bookNo).getValue()).trim();
  const name = (bookNo.replace(/[\\\/:*?"<>|]+/g, '-') || reqNo) + '_ใบเบิก.pdf';
  const file = getFolder_().createFile(Utilities.newBlob(bytes, 'application/pdf', name));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const url = file.getUrl();
  rows.forEach(function (r) { c.sheet.getRange(r, c.col.pdf).setValue(url); });
  SpreadsheetApp.flush();
  return { ok: true, url: url };
}

function approveRequest_(p) {
  const approvalNo = text_(p.approvalNo, 120);
  if (!approvalNo) return { ok: false, error: 'กรุณาระบุเลขที่หนังสืออนุมัติ' };
  const c = ctx_();
  const rows = needRequest_(c, p.reqNo, ST.WAIT_APPROVE);
  rows.forEach(function (r) {
    c.sheet.getRange(r, c.col.approvalNo).setValue(approvalNo);
    c.sheet.getRange(r, c.col.status).setValue(ST.PREPARING);
  });
  SpreadsheetApp.flush();
  return { ok: true, reqNo: cleanId_(p.reqNo), status: ST.PREPARING };
}

function prepareRequest_(p) {
  const c = ctx_();
  const rows = needRequest_(c, p.reqNo, ST.PREPARING);
  const urls = photosOrNone_(c, rows, p, 'เตรียมพัสดุ');
  rows.forEach(function (r) {
    c.sheet.getRange(r, c.col.prepPhotos).setValue(urls.join('\n'));
    c.sheet.getRange(r, c.col.status).setValue(ST.WAIT_DELIVER);
  });
  SpreadsheetApp.flush();
  return { ok: true, reqNo: cleanId_(p.reqNo), status: ST.WAIT_DELIVER, photos: urls.length };
}

function deliverRequest_(p) {
  const receiver = text_(p.receiver, 200);
  if (!receiver) return { ok: false, error: 'กรุณาระบุชื่อผู้มารับพัสดุ' };
  const c = ctx_();
  const rows = needRequest_(c, p.reqNo, ST.WAIT_DELIVER);
  const urls = photosOrNone_(c, rows, p, 'ส่งมอบ');
  const when = nowText_(); // วันที่ส่งมอบ เซิร์ฟเวอร์เป็นคนลง — แก้ได้ที่ชีตเท่านั้น
  rows.forEach(function (r) {
    c.sheet.getRange(r, c.col.receiver).setValue(receiver);
    c.sheet.getRange(r, c.col.delivPhotos).setValue(urls.join('\n'));
    c.sheet.getRange(r, c.col.delivAt).setValue(when);
    c.sheet.getRange(r, c.col.status).setValue(ST.DONE);
  });
  SpreadsheetApp.flush();
  return { ok: true, reqNo: cleanId_(p.reqNo), status: ST.DONE, deliveredAt: when, photos: urls.length };
}

// ---------------------------------------------------------------- sheet helpers
function openSheet_() {
  const ss = CFG.SPREADSHEET_ID
    ? SpreadsheetApp.openById(CFG.SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(CFG.SHEET_NAME) || ss.getSheets()[0];
  if (!sh) throw new Error('ไม่พบชีต ' + CFG.SHEET_NAME);
  return sh;
}

// อ่านหัวตาราง จับคู่คอลัมน์ตามชื่อ และสร้างคอลัมน์เสริมที่ยังไม่มี
function ctx_() {
  const sheet = openSheet_();
  const width = Math.max(sheet.getLastColumn(), 1);
  let header = sheet.getRange(1, 1, 1, width).getValues()[0].map(function (h) { return String(h).trim(); });
  while (header.length && header[header.length - 1] === '') header.pop();

  const need = ['year', 'month', 'dept', 'item', 'req', 'given'].filter(function (k) { return header.indexOf(CFG.COLS[k]) < 0; });
  if (need.length) throw new Error('ไม่พบหัวคอลัมน์ในชีต: ' + need.map(function (k) { return CFG.COLS[k]; }).join(', ') + ' (ตรวจ CFG.COLS)');

  // สร้างคอลัมน์เสริมที่ยังไม่มี (ต่อท้าย) — ยกเว้นไฟล์ PDF ที่แทรกไว้ถัดจากเลขที่หนังสือ
  Object.keys(CFG.NEW).forEach(function (k) {
    if (k === 'pdf') return;
    if (header.indexOf(CFG.NEW[k]) < 0) {
      header.push(CFG.NEW[k]);
      sheet.getRange(1, header.length).setValue(CFG.NEW[k]);
    }
  });
  if (header.indexOf(CFG.NEW.pdf) < 0) {
    const bi = header.indexOf(CFG.NEW.bookNo);
    sheet.insertColumnAfter(bi + 1);
    header.splice(bi + 1, 0, CFG.NEW.pdf);
    sheet.getRange(1, bi + 2).setValue(CFG.NEW.pdf);
  }

  const col = {};
  const missing = [];
  ['year', 'month', 'dept', 'item', 'req', 'given'].forEach(function (k) {
    const i = header.indexOf(CFG.COLS[k]);
    if (i < 0) missing.push(CFG.COLS[k]); else col[k] = i + 1;
  });
  if (missing.length) throw new Error('ไม่พบหัวคอลัมน์ในชีต: ' + missing.join(', ') + ' (ตรวจ CFG.COLS)');

  const ni = header.indexOf(CFG.COLS.note);
  col.note = ni >= 0 ? ni + 1 : CFG.NOTE_FALLBACK_COL;

  Object.keys(CFG.OPTIONAL).forEach(function (k) {
    for (let i = 0; i < header.length; i++) {
      if (CFG.OPTIONAL[k].test(header[i])) { col[k] = i + 1; break; }
    }
  });
  Object.keys(CFG.NEW).forEach(function (k) { col[k] = header.indexOf(CFG.NEW[k]) + 1; });
  return { sheet: sheet, col: col };
}

function lastDataRow_(c) {
  const max = c.sheet.getMaxRows();
  const vals = c.sheet.getRange(1, c.col.item, max, 1).getValues();
  for (let i = vals.length - 1; i >= 1; i--) {
    if (String(vals[i][0]).trim() !== '') return i + 1;
  }
  return 1;
}

function findRows_(c, reqNo) {
  const last = lastDataRow_(c);
  if (last < 2) return [];
  const vals = c.sheet.getRange(2, c.col.reqNo, last - 1, 1).getValues();
  const rows = [];
  vals.forEach(function (v, i) { if (String(v[0]).trim() === reqNo) rows.push(i + 2); });
  return rows;
}

// ตรวจว่ามีคำขอนี้ และอยู่ในสถานะที่เลื่อนต่อได้ — คืนเลขแถวทั้งหมดของคำขอ
function needRequest_(c, rawReqNo, expectedStatus) {
  const reqNo = cleanId_(rawReqNo);
  if (!reqNo) throw new Error('ไม่มีเลขที่คำขอ');
  const rows = findRows_(c, reqNo);
  if (!rows.length) throw new Error('ไม่พบคำขอ ' + reqNo);
  const cur = String(c.sheet.getRange(rows[0], c.col.status).getValue()).trim();
  if (cur !== expectedStatus) {
    throw new Error('คำขอ ' + reqNo + ' อยู่ในสถานะ "' + cur + '" ไม่สามารถดำเนินการขั้นนี้ได้');
  }
  return rows;
}

// ---------------------------------------------------------------- photos
// ผคฮ. เท่านั้นที่ติ๊ก "ไม่อัปโหลดรูป" ได้ (p.noPhotos = true) — สังกัดอื่นยังบังคับแนบรูปเหมือนเดิม
function photosOrNone_(c, rows, p, step) {
  if (p.noPhotos === true) {
    const dept = String(c.sheet.getRange(rows[0], c.col.dept).getValue() || '');
    if (dept.indexOf(CFG.ADMIN_DEPT) < 0) throw new Error('เฉพาะสังกัด ' + CFG.ADMIN_DEPT + ' เท่านั้นที่ไม่ต้องแนบรูปได้');
    return [];
  }
  return savePhotos_(cleanId_(p.reqNo), step, checkPhotos_(p.photos));
}

function checkPhotos_(photos) {
  if (!Array.isArray(photos) || !photos.length) throw new Error('กรุณาแนบรูปภาพอย่างน้อย 1 รูป');
  if (photos.length > CFG.MAX_PHOTOS) throw new Error('แนบรูปได้ไม่เกิน ' + CFG.MAX_PHOTOS + ' รูป');
  return photos.map(function (ph) {
    const mime = String(ph && ph.mime || '');
    if (!/^image\/(jpeg|png|webp)$/.test(mime)) throw new Error('รองรับเฉพาะไฟล์รูป JPG / PNG / WEBP');
    const data = String(ph.data || '');
    if (!data || data.length > CFG.MAX_PHOTO_CHARS) throw new Error('ไฟล์รูปว่างหรือใหญ่เกินไป');
    return { mime: mime, data: data };
  });
}

function getFolder_() {
  if (CFG.DRIVE_FOLDER_ID) return DriveApp.getFolderById(CFG.DRIVE_FOLDER_ID);
  const it = DriveApp.getFoldersByName(CFG.DRIVE_FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(CFG.DRIVE_FOLDER_NAME);
}

function savePhotos_(reqNo, step, photos) {
  const folder = getFolder_();
  return photos.map(function (ph, i) {
    const ext = ph.mime === 'image/png' ? 'png' : ph.mime === 'image/webp' ? 'webp' : 'jpg';
    const blob = Utilities.newBlob(Utilities.base64Decode(ph.data), ph.mime, reqNo + '_' + step + '_' + (i + 1) + '.' + ext);
    const file = folder.createFile(blob);
    // ให้เปิดดูรูปจากลิงก์ได้ (หน้าเว็บแสดงรูปย่อจากลิงก์นี้) — ไม่ได้เปิดให้ค้นหาเจอ
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
  });
}

// ---------------------------------------------------------------- utils
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function cleanId_(v) {
  const s = String(v == null ? '' : v).trim();
  return /^[A-Za-z0-9\-]{3,40}$/.test(s) ? s : '';
}

function intVal_(v) {
  const n = Math.floor(Number(v));
  return isFinite(n) ? n : 0;
}

// ตัดความยาว และกันค่าที่ขึ้นต้นด้วย = + - @ ถูกตีเป็นสูตรในชีต
function text_(v, max) {
  let s = String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim();
  if (s.length > max) s = s.slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

// "12/10/2569 16:05" (พ.ศ.) เป็นข้อความ — กัน Sheets แปลงเป็นวันที่เอง
function nowText_() {
  const d = new Date();
  const dm = Utilities.formatDate(d, CFG.TZ, 'd/M');
  const y = Number(Utilities.formatDate(d, CFG.TZ, 'yyyy')) + 543;
  const t = Utilities.formatDate(d, CFG.TZ, 'HH:mm');
  return "'" + dm + '/' + y + ' ' + t;
}


// ================================================================ ADMIN: ตั้งค่าข้อมูลพัสดุ
// ใช้จากปุ่ม "⚙️ ตั้งค่า" บนแดชบอร์ด — แก้ชีต "แสดงยอดพัสดุ" โดยไม่แตะคอลัมน์สูตร
//   ตั้งรหัสผ่านที่ Project Settings > Script properties > เพิ่มชื่อ ADMIN_PASSWORD (ไม่ใส่รหัสไว้ในโค้ด)
//   ไม่แตะ: จำนวนคงเหลือ / ยอดของที่ถูกเบิก / จัดซื้อ (เป็นสูตร) — แก้ได้เฉพาะในชีตเท่านั้น
const ADM = {
  INV_SHEET: 'แสดงยอดพัสดุ',
  HEADER_ROW: 2,
  FIRST_ROW: 3,
  COLS: {
    no: 'ลำดับ', item: 'รายการ', photo: 'รูปภาพ', safe: 'เกณฑ์จัดซื้อ', full: 'จำนวนทั้งหมด',
    per: 'จำนวนให้เบิก/ครั้ง', rem: 'จำนวนคงเหลือ', issued: 'ยอดของที่ถูกเบิก', bought: 'จัดซื้อ',
    budget: 'งบที่ใช้ซื้อ', type: 'ประเภท', code: 'รหัสพัสดุ',
  },
  NEW: { formOpen: 'เปิดให้ฟอร์มขอ', off: 'เลิกใช้' },   // สร้างต่อท้ายแถวหัวตารางให้เองถ้ายังไม่มี
  YES: 'ใช่',
  LOG_SHEET: 'ประวัติการแก้ไข',
  BUDGETS: ['อะไหล่', 'อุปกรณ์ช่าง', 'อุปกรณ์ PPE'],
  // เปลี่ยนชื่อพัสดุ → เปลี่ยนในแท็บเหล่านี้ด้วย (ชื่อต้องตรงกันทุกที่ ยอดเบิก/จัดซื้อถึงจะผูกกัน)
  RENAME_TARGETS: [
    { sheet: 'ข้อมูลการเบิก', header: 'รายการที่ขอเบิก' },
    { sheet: 'ข้อมูลจัดซื้อ', header: 'รายการที่ขอเบิก' },
    { sheet: 'รายการพัสดุ',   header: 'รายการ' },
  ],
  // ตั้งต้นช่อง "เปิดให้ฟอร์มขอ" ครั้งแรกที่สร้างคอลัมน์ = 62 รายการที่สังกัดทั่วไปขอได้
  FORM_DEFAULT: ["Clamp Stick Head", "Clamp Stick Jaw", "Clamp Stick Handle", "นกล็อค Clamp Stick", "ไกล็อค Clamp Stick", "Clamp Stick Lock Bar (ราง Clamp Stick)", "ปลอกดำรองราง Clamp Stick", "ปลอกรัดแส้ Clamp Stick ขนาด 2 นิ้ว", "ปลอกรัดแส้ Clamp Stick ขนาด 12 นิ้ว", "Adjusting Screw For Clamp Stick (สั้น)", "Adjusting Screw For Clamp Stick (ยาว)", "Pole Hanger", "หมวกปิดด้ามขนาด 1 1/4 นิ้ว (32 mm.)", "Epoxy Rod", "Wire Cutter Joint For Al or ACSR", "Plate For Wire Cutter Head", "Stop Lock Ratchet Cutter", "Spring Use For Ratchet Cutter", "ล้อรองด้ามบังคับ Ratchet Cutter", "หัว cutter สาย SAC", "หัวข้อต่อ Ratchet Cutter / Ratchet cutter joint", "Wire Cutter Head For ACSR (SAP)", "Universal Pole Head ขนาด 1-1/4 นิ้ว (32 mm.)", "Universal Pole Head ขนาด 1-1/2 นิ้ว (38 mm.)", "C - Clamp", "Tie Stick Head (Fixed Prong)", "Tie Stick Head (Rotary Blade)", "Tie Stick Head (Rotary Prong Head)", "แผ่นปิดปาก Roller Link Stick", "แหวนรองสปริง Saddle", "นกล็อค Saddle", "มือหมุน Saddle", "Insulated Hanger Head", "Insulated Hanger Bar", "Spliced Disconnect Stick Joint ใหญ่ (Type A)", "Spliced Disconnect Stick Joint เล็ก (Type B)", "Spliced Disconnect Stick Head", "Point Disconnected Head", "Coil Spring", "ลูกเบี้ยว", "มือหมุน Hoist", "Release Lever", "Actuating Spring (สปริงก้ามปูเล็ก)", "สปริงดีด (สปริงก้ามปูใหญ่)", "ชุดบังคับสปริง", "คานบังคับลูกเบี้ยว", "Epoxy Bond Patching Kit", "Gloss Restorer", "Wiping Cloth", "Insulator Cover Hanger", "หมวกปิดด้าม ขนาด 1 1/2 นิ้ว (38 mm.)", "Snap Pin", "เกลียวปรับปาก Wire Holding", "น็อตล็อค Wire holding", "สลักแท่งอลูมิเนียม (แท่ง ALU)", "สลักเกลียวทองเหลืองหัว Taper ขนาด 1/4 \" X 1/2\"", "Hot Stick Bank Pole ขนาด 38.10 ม.ม.", "Blade For PIC Stripper (SAP)", "Blade For Cable Stripper (SAP)", "Hot Stick Bank Pole ขนาด 38.10 ม.ม. (SAP)", "Conductive Gloves (SAP)", "Conductive Sock (SAP)"],
  FAIL_LIMIT: 5,        // กรอกรหัสผิดเกินกี่ครั้งใน 10 นาทีถึงล็อก
};

function adminAction_(p) {
  admAuth_(p);
  switch (p.action) {
    case 'adminLogin': return { ok: true };
    case 'adminList':  return admList_();
    case 'adminSave':  return admSave_(p);
    case 'adminAdd':   return admAdd_(p);
    case 'adminLog':   return admLog_();
  }
  return { ok: false, error: 'ไม่รู้จักคำสั่ง: ' + p.action };
}

function admAuth_(p) {
  const real = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!real) throw new Error('ยังไม่ได้ตั้งรหัสผ่าน admin — ไปที่ Project Settings > Script properties แล้วเพิ่ม ADMIN_PASSWORD');
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('adm_fail') || 0);
  if (fails >= ADM.FAIL_LIMIT) throw new Error('กรอกรหัสผิดหลายครั้ง ระบบล็อกชั่วคราว 10 นาที');
  if (String(p.password == null ? '' : p.password) !== String(real)) {
    cache.put('adm_fail', String(fails + 1), 600);
    throw new Error('รหัสผ่านไม่ถูกต้อง');
  }
  cache.remove('adm_fail');
}

function admSS_() {
  return CFG.SPREADSHEET_ID ? SpreadsheetApp.openById(CFG.SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

// อ่านหัวตารางชีตแสดงยอดพัสดุ (แถว 2) จับคู่ตามชื่อ + สร้างคอลัมน์ "เปิดให้ฟอร์มขอ"/"เลิกใช้" ถ้ายังไม่มี
function admCtx_() {
  const sh = admSS_().getSheetByName(ADM.INV_SHEET);
  if (!sh) throw new Error('ไม่พบชีต ' + ADM.INV_SHEET);
  const width = Math.max(sh.getLastColumn(), 12);
  let header = sh.getRange(ADM.HEADER_ROW, 1, 1, width).getValues()[0].map(function (h) { return String(h).trim(); });
  while (header.length && header[header.length - 1] === '') header.pop();

  const col = {}, missing = [];
  Object.keys(ADM.COLS).forEach(function (k) {
    const i = header.indexOf(ADM.COLS[k]);
    if (i < 0) missing.push(ADM.COLS[k]); else col[k] = i + 1;
  });
  if (missing.length) throw new Error('ไม่พบหัวคอลัมน์ในชีต ' + ADM.INV_SHEET + ': ' + missing.join(', '));

  const created = [];
  Object.keys(ADM.NEW).forEach(function (k) {
    let i = header.indexOf(ADM.NEW[k]);
    if (i < 0) {
      // หาคอลัมน์ว่างจริง (ไม่ทับหมายเหตุที่มีคนพิมพ์ไว้ด้านขวาของตาราง)
      i = header.length;
      const lr = Math.max(sh.getLastRow(), ADM.HEADER_ROW);
      while (true) {
        const colVals = sh.getRange(1, i + 1, lr, 1).getValues();
        if (colVals.every(function (r) { return String(r[0]).trim() === ''; })) break;
        i++;
      }
      while (header.length < i) header.push('');
      header.push(ADM.NEW[k]);
      sh.getRange(ADM.HEADER_ROW, i + 1).setValue(ADM.NEW[k]);
      created.push(k);
    }
    col[k] = i + 1;
  });

  // แถวสุดท้ายที่มีชื่อรายการ
  const last = sh.getLastRow();
  let lastItem = ADM.FIRST_ROW - 1;
  if (last >= ADM.FIRST_ROW) {
    const names = sh.getRange(ADM.FIRST_ROW, col.item, last - ADM.FIRST_ROW + 1, 1).getValues();
    for (let i = 0; i < names.length; i++) if (String(names[i][0]).trim() !== '') lastItem = ADM.FIRST_ROW + i;
  }

  // สร้างคอลัมน์ใหม่ครั้งแรก → ตั้งต้น "เปิดให้ฟอร์มขอ" ตาม 62 รายการ
  if (created.indexOf('formOpen') >= 0 && lastItem >= ADM.FIRST_ROW) {
    const n = lastItem - ADM.FIRST_ROW + 1;
    const names2 = sh.getRange(ADM.FIRST_ROW, col.item, n, 1).getValues();
    const def = {}; ADM.FORM_DEFAULT.forEach(function (x) { def[admNorm_(x)] = 1; });
    sh.getRange(ADM.FIRST_ROW, col.formOpen, n, 1).setValues(names2.map(function (r) { return [def[admNorm_(r[0])] ? ADM.YES : '']; }));
  }
  return { sh: sh, col: col, lastItem: lastItem, width: header.length };
}

function admNorm_(s) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim().toLowerCase(); }
function admYes_(v) { const s = String(v == null ? '' : v).trim().toLowerCase(); return s !== '' && s !== 'false' && s !== 'ไม่' && s !== '0' && s !== 'no'; }
function admNum_(v) { const n = Number(v); return isFinite(n) ? n : 0; }

function admList_() {
  const c = admCtx_();
  const n = c.lastItem - ADM.FIRST_ROW + 1;
  const items = [];
  if (n > 0) {
    const rng = c.sh.getRange(ADM.FIRST_ROW, 1, n, c.width);
    const vals = rng.getValues();
    const safeF = c.sh.getRange(ADM.FIRST_ROW, c.col.safe, n, 1).getFormulas();
    for (let i = 0; i < n; i++) {
      const r = vals[i], g = function (k) { return r[c.col[k] - 1]; };
      const name = String(g('item')).trim();
      if (!name) continue;
      items.push({
        row: ADM.FIRST_ROW + i, no: g('no'), item: name,
        photo: String(g('photo') || ''),
        safe: admNum_(g('safe')), safeAuto: /^=\s*E\d+\s*\/\s*2\s*$/i.test(String(safeF[i][0] || '').replace(/\$/g, '')),
        full: admNum_(g('full')), per: g('per') === '' || g('per') == null ? null : admNum_(g('per')),
        rem: admNum_(g('rem')), issued: admNum_(g('issued')), bought: admNum_(g('bought')),
        budget: String(g('budget') || '').trim(), type: String(g('type') || '').trim(), code: String(g('code') || '').trim(),
        formOpen: admYes_(g('formOpen')), off: admYes_(g('off')),
      });
    }
  }
  const types = {}; items.forEach(function (x) { if (x.type) types[x.type] = 1; });
  return { ok: true, items: items, types: Object.keys(types).sort(), budgets: ADM.BUDGETS };
}

function admCheckData_(d, isNew) {
  const out = {};
  out.item = text_(d.item, 120);
  if (!out.item) throw new Error('กรุณาใส่ชื่อรายการ');
  out.type = text_(d.type, 80).replace(/^ประเภท\s*/, '');
  if (!out.type) throw new Error('กรุณาเลือกหรือใส่ประเภท');
  out.budget = text_(d.budget, 30);
  if (ADM.BUDGETS.indexOf(out.budget) < 0) throw new Error('งบที่ใช้ซื้อต้องเป็น: ' + ADM.BUDGETS.join(' / '));
  out.code = text_(d.code, 60);
  const full = Number(d.full), safe = Number(d.safe);
  if (!isFinite(full) || full < 0) throw new Error('จำนวนทั้งหมดไม่ถูกต้อง');
  out.full = Math.round(full);
  out.safeAuto = d.safeAuto === true;
  if (!out.safeAuto) {
    if (!isFinite(safe) || safe < 0) throw new Error('เกณฑ์จัดซื้อไม่ถูกต้อง');
    out.safe = Math.round(safe);
  }
  if (d.per === '' || d.per == null) out.per = null;
  else { const per = Number(d.per); if (!isFinite(per) || per < 0) throw new Error('จำนวนให้เบิก/ครั้งไม่ถูกต้อง'); out.per = Math.round(per); }
  out.formOpen = d.formOpen === true;
  out.off = d.off === true;
  if (isNew) {
    const op = Number(d.opening);
    if (!isFinite(op) || op < 0) throw new Error('ยอดตั้งต้น (คงเหลือเริ่มต้น) ไม่ถูกต้อง');
    out.opening = Math.round(op);
  }
  return out;
}

function admSave_(p) {
  const c = admCtx_();
  const row = Math.floor(Number(p.row));
  if (!(row >= ADM.FIRST_ROW && row <= c.lastItem)) throw new Error('ไม่พบแถวรายการที่แก้ไข');
  const old = String(c.sh.getRange(row, c.col.item).getValue()).trim();
  if (old !== String(p.origItem || '').trim()) throw new Error('รายการนี้ถูกแก้ไขหรือย้ายตำแหน่งแล้ว กรุณารีเฟรชหน้าตั้งค่าแล้วลองใหม่');
  const d = admCheckData_(p.data || {}, false);
  const sh = c.sh, ch = [];
  const cell = function (k) { return sh.getRange(row, c.col[k]); };

  // ชื่อ (เปลี่ยนทุกแท็บ)
  if (admNorm_(d.item) !== admNorm_(old) || d.item !== old) {
    const items = admList_().items;
    items.forEach(function (x) { if (x.row !== row && admNorm_(x.item) === admNorm_(d.item)) throw new Error('มีพัสดุชื่อ "' + d.item + '" อยู่แล้ว'); });
    const counts = admRename_(old, d.item);
    cell('item').setValue(d.item);
    ch.push('เปลี่ยนชื่อ "' + old + '" → "' + d.item + '" (ประวัติเบิก ' + counts['ข้อมูลการเบิก'] + ' แถว, จัดซื้อ ' + counts['ข้อมูลจัดซื้อ'] + ' แถว)');
  }

  const cur = admList_().items.filter(function (x) { return x.row === row; })[0];
  const same = function (a, b) { return String(a) === String(b); };
  if (cur.type !== d.type) { cell('type').setValue(d.type); ch.push('ประเภท ' + cur.type + ' → ' + d.type); }
  if (cur.budget !== d.budget) { cell('budget').setValue(d.budget); ch.push('งบ ' + cur.budget + ' → ' + d.budget); }
  if (cur.code !== d.code) { cell('code').setValue(d.code); ch.push('รหัสพัสดุ ' + (cur.code || '-') + ' → ' + (d.code || '-')); }
  if (cur.full !== d.full) { cell('full').setValue(d.full); ch.push('จำนวนทั้งหมด ' + cur.full + ' → ' + d.full); }
  if (d.safeAuto) {
    if (!cur.safeAuto) { cell('safe').setFormula('=E' + row + '/2'); ch.push('เกณฑ์จัดซื้อ → คำนวณอัตโนมัติ (ครึ่งหนึ่งของจำนวนทั้งหมด)'); }
  } else if (cur.safeAuto || cur.safe !== d.safe) {
    cell('safe').setValue(d.safe); ch.push('เกณฑ์จัดซื้อ ' + (cur.safeAuto ? 'อัตโนมัติ' : cur.safe) + ' → ' + d.safe + ' (กรอกเอง)');
  }
  if ((cur.per == null ? null : cur.per) !== d.per) {
    if (d.per == null) cell('per').clearContent(); else cell('per').setValue(d.per);
    ch.push('เบิกได้/ครั้ง ' + (cur.per == null ? 'ไม่จำกัด' : cur.per) + ' → ' + (d.per == null ? 'ไม่จำกัด' : d.per));
  }
  if (cur.formOpen !== d.formOpen) { if (d.formOpen) cell('formOpen').setValue(ADM.YES); else cell('formOpen').clearContent(); ch.push('สิทธิ์การเบิก: ' + (d.formOpen ? '12 เขต + ส่วนกลาง' : 'ส่วนกลางเท่านั้น')); }
  if (cur.off !== d.off) { if (d.off) cell('off').setValue(ADM.YES); else cell('off').clearContent(); ch.push(d.off ? 'ติ๊ก เลิกใช้' : 'ยกเลิก เลิกใช้ (กลับมาใช้งาน)'); }

  if (ch.length) admLogAdd_(d.item, ch.join(' · '));
  SpreadsheetApp.flush();
  return { ok: true, changed: ch.length, changes: ch };
}

function admAdd_(p) {
  const c = admCtx_();
  const d = admCheckData_(p.data || {}, true);
  admList_().items.forEach(function (x) { if (admNorm_(x.item) === admNorm_(d.item)) throw new Error('มีพัสดุชื่อ "' + d.item + '" อยู่แล้ว'); });
  const sh = c.sh, src = c.lastItem, row = c.lastItem + 1;
  if (src < ADM.FIRST_ROW) throw new Error('ไม่พบแถวตัวอย่างสำหรับคัดลอกสูตร');
  // คัดลอก "รูปแบบ" จากแถวล่างสุด แล้วใส่สูตรยอดของที่ถูกเบิก/จัดซื้อเอง (ไม่ใช้ copyTo กับสูตร เพราะ Sheets จะเลื่อนช่วงอ้างอิงลงทีละแถว)
  sh.getRange(src, 1, 1, c.width).copyTo(sh.getRange(row, 1, 1, c.width), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  ['issued', 'bought'].forEach(function (k) {
    const f = String(sh.getRange(src, c.col[k]).getFormula() || '');
    if (!f) throw new Error('ไม่พบสูตรต้นแบบของคอลัมน์ ' + ADM.COLS[k] + ' ในแถว ' + src);
    sh.getRange(row, c.col[k]).setFormula(f.replace(/(\$?[A-Z]{1,2}\$?)(\d+)/g, function (m, l, n) { return Number(n) === src ? l + row : m; }));
  });
  const no = Number(sh.getRange(src, c.col.no).getValue());
  sh.getRange(row, c.col.no).setValue(isFinite(no) ? no + 1 : row - ADM.FIRST_ROW + 1);
  sh.getRange(row, c.col.item).setValue(d.item);
  sh.getRange(row, c.col.photo).clearContent();
  if (d.safeAuto) sh.getRange(row, c.col.safe).setFormula('=E' + row + '/2'); else sh.getRange(row, c.col.safe).setValue(d.safe);
  sh.getRange(row, c.col.full).setValue(d.full);
  if (d.per == null) sh.getRange(row, c.col.per).clearContent(); else sh.getRange(row, c.col.per).setValue(d.per);
  const colL = function (k) { return admColLetter_(c.col[k]); };
  sh.getRange(row, c.col.rem).setFormula('=' + d.opening + '-' + colL('issued') + row + '+' + colL('bought') + row);
  sh.getRange(row, c.col.budget).setValue(d.budget);
  sh.getRange(row, c.col.type).setValue(d.type);
  sh.getRange(row, c.col.code).setValue(d.code);
  if (d.formOpen) sh.getRange(row, c.col.formOpen).setValue(ADM.YES); else sh.getRange(row, c.col.formOpen).clearContent();
  if (d.off) sh.getRange(row, c.col.off).setValue(ADM.YES); else sh.getRange(row, c.col.off).clearContent();

  // เพิ่มชื่อในแท็บ "รายการพัสดุ" (ลำดับ/รายการ/ราคาต่อชิ้น) ด้วย ถ้าไม่มีชื่อนี้
  const lst = admFindCol_('รายการพัสดุ', 'รายการ');
  if (lst) {
    const vals = lst.sh.getRange(lst.firstRow, lst.col, Math.max(lst.sh.getLastRow() - lst.firstRow + 1, 1), 1).getValues();
    let lastIdx = -1, exists = false;
    vals.forEach(function (r, i) { if (String(r[0]).trim() !== '') lastIdx = i; if (admNorm_(r[0]) === admNorm_(d.item)) exists = true; });
    if (!exists && lastIdx >= 0) {
      const lr = lst.firstRow + lastIdx;
      lst.sh.getRange(lr, 1, 1, Math.max(lst.col + 1, 5)).copyTo(lst.sh.getRange(lr + 1, 1, 1, Math.max(lst.col + 1, 5)), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      lst.sh.getRange(lr + 1, lst.col).setValue(d.item);
      const noC = lst.col - 1;
      if (noC >= 1) { const pv = Number(lst.sh.getRange(lr, noC).getValue()); lst.sh.getRange(lr + 1, noC).setValue(isFinite(pv) ? pv + 1 : lastIdx + 2); }
    }
  }
  admLogAdd_(d.item, 'เพิ่มพัสดุใหม่ (ยอดตั้งต้น ' + d.opening + ', ทั้งหมด ' + d.full + ')');
  SpreadsheetApp.flush();
  return { ok: true, row: row };
}

function admColLetter_(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }

// หาคอลัมน์ตามชื่อหัวตารางใน 3 แถวแรกของชีต
function admFindCol_(sheetName, header) {
  const sh = admSS_().getSheetByName(sheetName);
  if (!sh) return null;
  const w = Math.max(sh.getLastColumn(), 1);
  for (let r = 1; r <= 3; r++) {
    const h = sh.getRange(r, 1, 1, w).getValues()[0];
    for (let i = 0; i < h.length; i++) if (String(h[i]).replace(/\s+/g, ' ').trim() === header) return { sh: sh, col: i + 1, firstRow: r + 1 };
  }
  return null;
}

// เปลี่ยนชื่อพัสดุในแท็บอื่น (ตรงทั้งข้อความหลังตัดช่องว่าง) — คืนจำนวนแถวที่เปลี่ยนแต่ละแท็บ
function admRename_(oldName, newName) {
  const counts = {};
  const key = admNorm_(oldName);
  ADM.RENAME_TARGETS.forEach(function (t) {
    counts[t.sheet] = 0;
    const f = admFindCol_(t.sheet, t.header);
    if (!f) return;
    const n = f.sh.getLastRow() - f.firstRow + 1;
    if (n <= 0) return;
    const rng = f.sh.getRange(f.firstRow, f.col, n, 1);
    const vals = rng.getValues();
    let hit = 0;
    for (let i = 0; i < n; i++) if (typeof vals[i][0] === 'string' && admNorm_(vals[i][0]) === key) { vals[i][0] = newName; hit++; }
    if (hit) rng.setValues(vals);
    counts[t.sheet] = hit;
  });
  return counts;
}

function admLogSheet_() {
  const ss = admSS_();
  let sh = ss.getSheetByName(ADM.LOG_SHEET);
  if (!sh) { sh = ss.insertSheet(ADM.LOG_SHEET); sh.getRange(1, 1, 1, 3).setValues([['เวลา', 'รายการ', 'สิ่งที่เปลี่ยน']]); }
  return sh;
}
function admLogAdd_(item, what) {
  const sh = admLogSheet_();
  const t = Utilities.formatDate(new Date(), CFG.TZ, 'dd/MM/') + (Number(Utilities.formatDate(new Date(), CFG.TZ, 'yyyy')) + 543) + Utilities.formatDate(new Date(), CFG.TZ, ' HH:mm');
  sh.insertRowAfter(1);
  sh.getRange(2, 1).setNumberFormat('@');          // เก็บเวลาเป็นข้อความ กัน Sheets แปลงเป็นวันที่
  sh.getRange(2, 1, 1, 3).setValues([[t, item, what]]);
}
function admLog_() {
  const sh = admLogSheet_();
  const n = Math.min(sh.getLastRow() - 1, 300);
  const rows = n > 0 ? sh.getRange(2, 1, n, 3).getValues() : [];
  return { ok: true, log: rows.map(function (r) { return { t: String(r[0]).replace(/^'/, ''), item: String(r[1]), what: String(r[2]) }; }) };
}


// ================================================================ รับพัสดุเข้าคลัง (บันทึกการซื้อ)
// เพิ่มแถวในชีต "ข้อมูลจัดซื้อ" → ยอดคงเหลือในชีตแสดงยอดพัสดุเพิ่มเองจากสูตร SUMIF เดิม (ไม่แตะคอลัมน์สูตร)
// คอลัมน์ใหม่ (สร้างต่อท้ายตารางให้เองครั้งแรก): เลขที่ PO / ชื่อรายการจัดซื้อ / วันที่รับเข้าคลัง
//   - 1 PO = 1 งบ และเลข PO ซ้ำกันไม่ได้ (10 หลักตัวเลข)
//   - ใช้รหัส admin เดียวกับปุ่ม ⚙️ ตั้งค่า (ADMIN_PASSWORD) — ดูประวัติ (recvList) ไม่ต้องใช้รหัส
const RCV = {
  SHEET: 'ข้อมูลจัดซื้อ',
  HEADER_ROW: 2,
  FIRST_ROW: 3,
  COLS: { year: 'ประจำปี', month: 'เดือน', item: 'รายการที่ขอเบิก', qty: 'จำนวน', type: 'ประเภท', budget: 'งบที่ใช้จัดซื้อ' },
  NEW: { po: 'เลขที่ PO', title: 'ชื่อรายการจัดซื้อ', date: 'วันที่รับเข้าคลัง' },
  MONTHS: ['มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน', 'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'],
  MAX_ROWS: 300,
};

function recvAction_(p) {
  if (p.action === 'recvList') return recvList_();
  admAuth_(p);
  switch (p.action) {
    case 'recvAdd':  return recvAdd_(p);
    case 'recvEdit': return recvEdit_(p);
    case 'recvDel':  return recvDel_(p);
    case 'recvEditPo': return recvEditPo_(p);
    case 'recvUpdatePo': return recvUpdatePo_(p);
    case 'recvDelPo': return recvDelPo_(p);
  }
  return { ok: false, error: 'ไม่รู้จักคำสั่ง: ' + p.action };
}

function recvHead_(h) { return String(h == null ? '' : h).replace(/\s+/g, ' ').trim(); }

// หาคอลัมน์ตามชื่อหัวตาราง (แถว 2) + สร้างคอลัมน์ใหม่ต่อท้ายถ้ายังไม่มี
function recvCtx_(create) {
  const sh = admSS_().getSheetByName(RCV.SHEET);
  if (!sh) throw new Error('ไม่พบชีต ' + RCV.SHEET);
  const width = Math.max(sh.getLastColumn(), 6);
  const header = sh.getRange(RCV.HEADER_ROW, 1, 1, width).getValues()[0].map(recvHead_);
  const col = {};
  Object.keys(RCV.COLS).forEach(function (k) {
    const want = RCV.COLS[k];
    let i = header.indexOf(want);
    if (i < 0) for (let j = 0; j < header.length; j++) if (header[j].indexOf(want) === 0) { i = j; break; }   // "เดือน (อ้างอิงเดือนที่เขตทำขอ)"
    if (i < 0) throw new Error('ไม่พบหัวคอลัมน์ "' + want + '" ในชีต ' + RCV.SHEET);
    col[k] = i + 1;
  });
  let next = header.length;
  while (next > 0 && header[next - 1] === '') next--;
  Object.keys(RCV.NEW).forEach(function (k) {
    let i = header.indexOf(RCV.NEW[k]);
    if (i < 0) {
      if (!create) { col[k] = 0; return; }
      i = next++;
      sh.getRange(RCV.HEADER_ROW, i + 1).setValue(RCV.NEW[k]);
      sh.getRange(RCV.HEADER_ROW, i + 1).setFontWeight('bold');
    }
    col[k] = i + 1;
  });
  return { sh: sh, col: col };
}

function recvLastRow_(c) {
  const last = c.sh.getLastRow();
  if (last < RCV.FIRST_ROW) return RCV.FIRST_ROW - 1;
  const v = c.sh.getRange(RCV.FIRST_ROW, c.col.item, last - RCV.FIRST_ROW + 1, 1).getValues();
  let r = RCV.FIRST_ROW - 1;
  for (let i = 0; i < v.length; i++) if (String(v[i][0]).trim() !== '') r = RCV.FIRST_ROW + i;
  return r;
}

// ปีในชีตอาจเป็น 2568 / "พ.ศ. 2568" / 2025 → ส่งกลับเป็น พ.ศ. 4 หลัก (0 = ไม่มีปี)
function recvYear_(v) {
  if (v instanceof Date) return Number(Utilities.formatDate(v, CFG.TZ, 'yyyy')) + 543;
  const m = String(v == null ? '' : v).match(/\d{4}/);
  if (!m) return 0;
  const y = Number(m[0]);
  return y < 2400 ? y + 543 : y;
}

// ลบบันทึกใน "ประวัติการแก้ไข" ที่เกี่ยวกับ PO นี้ (itemName ว่าง = ทั้ง PO)
function recvLogPurge_(po, itemName) {
  const sh = admSS_().getSheetByName(ADM.LOG_SHEET);
  if (!sh) return 0;
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const esc = String(po).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const re = new RegExp('PO ' + esc + '(?![0-9A-Za-z])');
  const vals = sh.getRange(2, 1, last - 1, 3).getValues();
  let del = 0;
  for (let i = vals.length - 1; i >= 0; i--) {          // ลบจากล่างขึ้นบน
    const it = String(vals[i][1]), what = String(vals[i][2]);
    const hit = itemName ? (admNorm_(it) === admNorm_(itemName) && re.test(what)) : (it === 'PO ' + po || re.test(what));
    if (hit) { sh.deleteRow(i + 2); del++; }
  }
  return del;
}

function recvDateStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, CFG.TZ, 'yyyy-MM-dd');
  const s = String(v == null ? '' : v).trim();
  return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : '';
}

// อ่านแถวประวัติการซื้อ — แถวที่บันทึกผ่านระบบนี้มีเลข PO; แถวเก่าก่อนมีระบบ (ไม่มี PO) ส่งกลับด้วยเป็นแบบอ่านอย่างเดียว (legacy)
function recvRows_(c) {
  const last = recvLastRow_(c);
  const n = last - RCV.FIRST_ROW + 1;
  if (n <= 0) return [];
  const cols = [c.col.year, c.col.month, c.col.item, c.col.qty, c.col.budget, c.col.po, c.col.title, c.col.date].filter(function (x) { return x > 0; });
  const width = Math.max.apply(null, cols);
  const vals = c.sh.getRange(RCV.FIRST_ROW, 1, n, width).getValues();
  const get = function (r, k) { return c.col[k] > 0 ? r[c.col[k] - 1] : ''; };
  const out = [];
  let carryY = 0, carryM = '';
  for (let i = 0; i < n; i++) {
    const r = vals[i];
    const name = String(get(r, 'item')).trim();
    if (!name) continue;
    const po = String(get(r, 'po') == null ? '' : get(r, 'po')).trim();
    const date = recvDateStr_(get(r, 'date'));
    let month = String(get(r, 'month') || '').replace(/\s+/g, ' ').trim();
    let year = recvYear_(get(r, 'year'));
    if (!po) {   // แถวเก่า: ปี/เดือนที่เว้นว่าง (เซลล์รวม) ให้ใช้ค่าของแถวบนต่อลงมา
      if (year) carryY = year; else year = carryY;
      if (month) carryM = month; else month = carryM;
    }
    let sk = date;
    if (!sk) { const mi = RCV.MONTHS.indexOf(month) + 1; sk = (year ? year - 543 : 0) + '-' + (mi < 10 ? '0' : '') + mi + '-00'; }
    out.push({ row: RCV.FIRST_ROW + i, po: po, legacy: !po, title: String(get(r, 'title') || '').trim(), date: date,
               y: year, mo: month, sk: sk, b: String(get(r, 'budget') || '').trim(), n: name, q: admNum_(get(r, 'qty')) });
  }
  return out;
}

function recvList_() {
  const c = recvCtx_(false);
  return { ok: true, rows: recvRows_(c) };
}

function recvAdd_(p) {
  const groups = Array.isArray(p.groups) ? p.groups : [];
  if (!groups.length || groups.length > 10) throw new Error('จำนวนงบไม่ถูกต้อง');
  const inv = admList_().items;
  const byName = {};
  inv.forEach(function (x) { byName[admNorm_(x.item)] = x; });

  // พัสดุใหม่ที่ซื้อครั้งแรก: ตรวจก่อน (ยังไม่สร้าง) แล้วสร้างหลังตรวจข้อมูลอื่นผ่านหมด กันค้างครึ่งทาง
  const newList = [];
  (Array.isArray(p.newItems) ? p.newItems : []).slice(0, 30).forEach(function (n) {
    const nm = text_(n.name, 120), bd = text_(n.budget, 30), ty = text_(n.type, 80).replace(/^ประเภท\s*/, '');
    if (!nm) throw new Error('พัสดุใหม่: กรุณาใส่ชื่อ');
    if (!ty) throw new Error('พัสดุใหม่ "' + nm + '": กรุณาใส่ประเภท');
    if (ADM.BUDGETS.indexOf(bd) < 0) throw new Error('พัสดุใหม่ "' + nm + '": งบไม่ถูกต้อง');
    if (byName[admNorm_(nm)]) throw new Error('มีพัสดุชื่อ "' + nm + '" อยู่แล้ว');
    const stub = { item: nm, budget: bd, isNew: true, type: ty, formOpen: n.formOpen === true };
    byName[admNorm_(nm)] = stub; newList.push(stub);
  });

  const c = recvCtx_(true);
  const used = {};
  recvRows_(c).forEach(function (r) { if (r.po) used[r.po] = 1; });

  const out = [];   // แถวที่จะเขียน
  let total = 0;
  groups.forEach(function (g) {
    const po = String(g.po == null ? '' : g.po).trim();
    if (!/^\d{10}$/.test(po)) throw new Error('เลข PO ต้องเป็นตัวเลข 10 หลัก: ' + po);
    if (used[po]) throw new Error('เลข PO ' + po + ' ถูกใช้แล้ว (1 PO ใช้ได้ 1 งบ และห้ามซ้ำ)');
    used[po] = 1;
    const budget = text_(g.budget, 30);
    if (ADM.BUDGETS.indexOf(budget) < 0) throw new Error('งบไม่ถูกต้อง: ' + budget);
    const title = text_(g.title, 120);
    if (!title) throw new Error('กรุณาใส่ชื่อรายการจัดซื้อของ PO ' + po);
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(g.date || ''));
    if (!m || Number(m[2]) < 1 || Number(m[2]) > 12 || Number(m[3]) < 1 || Number(m[3]) > 31) throw new Error('วันที่ไม่ถูกต้อง (PO ' + po + ')');
    const items = Array.isArray(g.items) ? g.items : [];
    if (!items.length) throw new Error('PO ' + po + ' ไม่มีรายการพัสดุ');
    const seen = {};
    items.forEach(function (it) {
      const x = byName[admNorm_(it.name)];
      if (!x) throw new Error('ไม่พบพัสดุ: ' + it.name);
      if (x.budget !== budget) throw new Error('"' + x.item + '" ไม่ใช่พัสดุงบ' + budget);
      if (seen[x.item]) throw new Error('"' + x.item + '" ซ้ำใน PO ' + po);
      seen[x.item] = 1;
      const q = Number(it.qty);
      if (!isFinite(q) || q < 1 || q > 1000000 || Math.round(q) !== q) throw new Error('จำนวนของ "' + x.item + '" ไม่ถูกต้อง');
      out.push({ g: g, po: po, title: title, date: g.date, y: Number(m[1]) + 543, mo: RCV.MONTHS[Number(m[2]) - 1], x: x, q: q, budget: budget });
      total++;
    });
  });
  if (total > RCV.MAX_ROWS) throw new Error('รายการมากเกินไป (สูงสุด ' + RCV.MAX_ROWS + ' แถวต่อครั้ง)');

  const usedNew = {};
  out.forEach(function (o) { if (o.x.isNew) usedNew[o.x.item] = o.x; });
  Object.keys(usedNew).forEach(function (k) {   // สร้างพัสดุใหม่ในชีต "แสดงยอดพัสดุ" (ยอดตั้งต้น 0 · เกณฑ์/จำนวนทั้งหมด 0 แก้ต่อในตั้งค่า)
    const x = usedNew[k];
    admAdd_({ data: { item: x.item, type: x.type, budget: x.budget, code: '', full: 0, safe: 0, per: '', opening: 0, formOpen: x.formOpen, off: false } });
  });

  const start = recvLastRow_(c) + 1;
  const width = Math.max(c.col.year, c.col.month, c.col.item, c.col.qty, c.col.type, c.col.budget, c.col.po, c.col.title, c.col.date);
  const rows = out.map(function (o) {
    const row = new Array(width).fill('');
    row[c.col.year - 1] = o.y; row[c.col.month - 1] = o.mo; row[c.col.item - 1] = o.x.item; row[c.col.qty - 1] = o.q;
    row[c.col.budget - 1] = o.budget; row[c.col.po - 1] = o.po; row[c.col.title - 1] = o.title; row[c.col.date - 1] = o.date;
    return row;
  });
  c.sh.getRange(start, c.col.po, rows.length, 1).setNumberFormat('@');      // PO เป็นข้อความ กันเลขนำหน้า 0 หาย
  c.sh.getRange(start, c.col.date, rows.length, 1).setNumberFormat('@');
  c.sh.getRange(start, 1, rows.length, width).setValues(rows);
  out.forEach(function (o) { admLogAdd_(o.x.item, 'รับพัสดุเข้าคลัง +' + o.q + ' (PO ' + o.po + ' · ' + o.title + ' · งบ' + o.budget + ')'); });
  return { ok: true, added: rows.length };
}

function recvRowCheck_(c, row) {
  row = Number(row);
  if (!(row >= RCV.FIRST_ROW) || row > recvLastRow_(c)) throw new Error('ไม่พบรายการนี้');
  const r = c.sh.getRange(row, 1, 1, Math.max(c.col.po, c.col.item, c.col.qty, c.col.title)).getValues()[0];
  const po = String(r[c.col.po - 1] || '').trim();
  if (!po) throw new Error('รายการนี้ไม่ได้บันทึกผ่านระบบ แก้ไขในชีตเองเท่านั้น');
  return { row: row, po: po, name: String(r[c.col.item - 1]).trim(), qty: admNum_(r[c.col.qty - 1]), title: String(r[c.col.title - 1] || '') };
}

function recvEdit_(p) {
  const c = recvCtx_(false);
  if (!c.col.po) throw new Error('ยังไม่มีรายการที่บันทึกผ่านระบบ');
  const cur = recvRowCheck_(c, p.row);
  if (admNorm_(cur.name) !== admNorm_(p.name)) throw new Error('ข้อมูลในชีตเปลี่ยนไปแล้ว กรุณารีเฟรชแล้วลองใหม่');
  const q = Number(p.qty);
  if (!isFinite(q) || q < 1 || q > 1000000 || Math.round(q) !== q) throw new Error('จำนวนไม่ถูกต้อง');
  c.sh.getRange(cur.row, c.col.qty).setValue(q);
  admLogAdd_(cur.name, 'แก้จำนวนรับเข้า ' + cur.qty + ' → ' + q + ' (PO ' + cur.po + ')');
  return { ok: true };
}

function recvDel_(p) {
  const c = recvCtx_(false);
  if (!c.col.po) throw new Error('ยังไม่มีรายการที่บันทึกผ่านระบบ');
  const cur = recvRowCheck_(c, p.row);
  if (admNorm_(cur.name) !== admNorm_(p.name)) throw new Error('ข้อมูลในชีตเปลี่ยนไปแล้ว กรุณารีเฟรชแล้วลองใหม่');
  const width = Math.max(c.col.po, c.col.title, c.col.date, c.col.budget, c.col.qty);
  c.sh.getRange(cur.row, 1, 1, width).clearContent();    // ล้างเนื้อหาแถวนั้น (ไม่ลบแถว เพื่อไม่ให้ช่วงสูตร SUMIF เลื่อน)
  recvLogPurge_(cur.po, cur.name);                       // ลบประวัติของรายการนี้ออกด้วย (กรอกผิดแล้วลบ)
  return { ok: true };
}

// แก้เลข PO (กรณีลงเลขผิด) — เปลี่ยนทุกแถวที่ใช้เลข PO เดิม; เลขใหม่ต้องเป็นเลข 10 หลักและไม่ซ้ำกับ PO อื่น
function recvEditPo_(p) {
  const c = recvCtx_(false);
  if (!c.col.po) throw new Error('ยังไม่มีรายการที่บันทึกผ่านระบบ');
  const oldPo = String(p.oldPo == null ? '' : p.oldPo).trim(), newPo = String(p.newPo == null ? '' : p.newPo).trim();
  if (!/^\d{10}$/.test(newPo)) throw new Error('เลข PO ต้องเป็นตัวเลข 10 หลัก');
  if (!oldPo) throw new Error('ไม่พบเลข PO เดิม');
  if (oldPo === newPo) throw new Error('เลข PO ใหม่เหมือนเลขเดิม');
  const rows = recvRows_(c);
  const mine = rows.filter(function (r) { return r.po === oldPo; });
  if (!mine.length) throw new Error('ไม่พบ PO ' + oldPo + ' (ข้อมูลอาจเปลี่ยนไปแล้ว กรุณารีเฟรช)');
  if (rows.some(function (r) { return r.po === newPo; })) throw new Error('เลข PO ' + newPo + ' ถูกใช้แล้ว (1 PO ใช้ได้ 1 งบ และห้ามซ้ำ)');
  mine.forEach(function (r) { c.sh.getRange(r.row, c.col.po).setNumberFormat('@').setValue(newPo); });
  admLogAdd_('PO ' + oldPo, 'แก้เลข PO ' + oldPo + ' → ' + newPo + ' (' + mine.length + ' รายการ · ' + (mine[0].title || mine[0].b) + ')');
  return { ok: true, changed: mine.length };
}

// แก้ไข PO ทั้งใบในครั้งเดียว: เลข PO / ชื่อรายการ / วันที่ / งบ / พัสดุ (แก้ชื่อ-จำนวน, เพิ่ม, ลบ)
//   p = { oldPo, po, title, date, budget, items: [{ row (มีถ้าเป็นแถวเดิม), name, qty }] }
//   ตรวจทุกอย่างก่อนเขียน — ถ้าไม่ผ่านจะไม่แก้ชีตเลย; แถวที่ถูกเอาออกจะล้างเนื้อหา (ไม่ลบแถว เพื่อไม่ให้ช่วงสูตร SUMIF เลื่อน)
function recvUpdatePo_(p) {
  const c = recvCtx_(false);
  if (!c.col.po) throw new Error('ยังไม่มีรายการที่บันทึกผ่านระบบ');
  const oldPo = String(p.oldPo == null ? '' : p.oldPo).trim();
  const rows = recvRows_(c);
  const mine = rows.filter(function (r) { return r.po === oldPo; });
  if (!oldPo || !mine.length) throw new Error('ไม่พบ PO ' + oldPo + ' (ข้อมูลอาจเปลี่ยนไปแล้ว กรุณารีเฟรช)');
  const newPo = String(p.po == null ? '' : p.po).trim();
  if (!/^\d{10}$/.test(newPo)) throw new Error('เลข PO ต้องเป็นตัวเลข 10 หลัก');
  if (newPo !== oldPo && rows.some(function (r) { return r.po === newPo; })) throw new Error('เลข PO ' + newPo + ' ถูกใช้แล้ว (1 PO ใช้ได้ 1 งบ และห้ามซ้ำ)');
  const budget = text_(p.budget, 30);
  if (ADM.BUDGETS.indexOf(budget) < 0) throw new Error('งบไม่ถูกต้อง: ' + budget);
  const title = text_(p.title, 120);
  if (!title) throw new Error('กรุณาใส่ชื่อรายการจัดซื้อ');
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(p.date || ''));
  if (!m || Number(m[2]) < 1 || Number(m[2]) > 12 || Number(m[3]) < 1 || Number(m[3]) > 31) throw new Error('วันที่ไม่ถูกต้อง');
  const items = Array.isArray(p.items) ? p.items : [];
  if (!items.length) throw new Error('PO ต้องมีพัสดุอย่างน้อย 1 รายการ (ถ้าต้องการลบทั้ง PO ให้ใช้ปุ่มลบ PO)');
  if (items.length > 200) throw new Error('รายการมากเกินไป');

  const inv = admList_().items, byName = {};
  inv.forEach(function (x) { byName[admNorm_(x.item)] = x; });
  const mineByRow = {}; mine.forEach(function (r) { mineByRow[r.row] = r; });
  const seenName = {}, seenRow = {}, keep = [], add = [];
  items.forEach(function (it) {
    const x = byName[admNorm_(it.name)];
    if (!x) throw new Error('ไม่พบพัสดุ: ' + it.name);
    if (x.budget !== budget) throw new Error('"' + x.item + '" ไม่ใช่พัสดุงบ' + budget);
    if (seenName[x.item]) throw new Error('"' + x.item + '" ซ้ำใน PO นี้');
    seenName[x.item] = 1;
    const q = Number(it.qty);
    if (!isFinite(q) || q < 1 || q > 1000000 || Math.round(q) !== q) throw new Error('จำนวนของ "' + x.item + '" ไม่ถูกต้อง');
    if (it.row != null && it.row !== '') {
      const rw = Number(it.row);
      if (!mineByRow[rw]) throw new Error('แถวข้อมูลไม่ตรงกับ PO นี้ กรุณารีเฟรชแล้วลองใหม่');
      if (seenRow[rw]) throw new Error('แถวซ้ำ กรุณารีเฟรชแล้วลองใหม่');
      seenRow[rw] = 1; keep.push({ row: rw, x: x, q: q, old: mineByRow[rw] });
    } else add.push({ x: x, q: q });
  });
  const drop = mine.filter(function (r) { return !seenRow[r.row]; });

  // ---- สรุปสิ่งที่เปลี่ยน (ไว้บันทึกประวัติ)
  const first = mine[0], ch = [];
  if (newPo !== oldPo) ch.push('PO ' + oldPo + ' → ' + newPo);
  if (title !== first.title) ch.push('ชื่อ "' + first.title + '" → "' + title + '"');
  if (p.date !== first.date) ch.push('วันที่ ' + first.date + ' → ' + p.date);
  if (budget !== first.b) ch.push('งบ' + first.b + ' → งบ' + budget);
  keep.forEach(function (k) {
    if (admNorm_(k.old.n) !== admNorm_(k.x.item)) ch.push('"' + k.old.n + '" → "' + k.x.item + '" ×' + k.q);
    else if (k.old.q !== k.q) ch.push(k.x.item + ' ' + k.old.q + ' → ' + k.q);
  });
  add.forEach(function (a) { ch.push('เพิ่ม ' + a.x.item + ' ×' + a.q); });
  drop.forEach(function (d) { ch.push('ลบ ' + d.n + ' ×' + d.q); });
  if (!ch.length) return { ok: true, changed: 0, note: 'ไม่มีอะไรเปลี่ยน' };

  // ---- เขียน
  const year = Number(m[1]) + 543, month = RCV.MONTHS[Number(m[2]) - 1];
  const width = Math.max(c.col.year, c.col.month, c.col.item, c.col.qty, c.col.type, c.col.budget, c.col.po, c.col.title, c.col.date);
  const fill = function (row, x, q) {
    row[c.col.year - 1] = year; row[c.col.month - 1] = month; row[c.col.item - 1] = x.item; row[c.col.qty - 1] = q;
    row[c.col.budget - 1] = budget; row[c.col.po - 1] = newPo; row[c.col.title - 1] = title; row[c.col.date - 1] = p.date;
  };
  keep.forEach(function (k) {
    const rng = c.sh.getRange(k.row, 1, 1, width);
    const row = rng.getValues()[0];
    fill(row, k.x, k.q);
    c.sh.getRange(k.row, c.col.po).setNumberFormat('@'); c.sh.getRange(k.row, c.col.date).setNumberFormat('@');
    rng.setValues([row]);
  });
  drop.forEach(function (d) { c.sh.getRange(d.row, 1, 1, width).clearContent(); });
  if (add.length) {
    const start = recvLastRow_(c) + 1;
    const out = add.map(function (a) { const row = new Array(width).fill(''); fill(row, a.x, a.q); return row; });
    c.sh.getRange(start, c.col.po, out.length, 1).setNumberFormat('@');
    c.sh.getRange(start, c.col.date, out.length, 1).setNumberFormat('@');
    c.sh.getRange(start, 1, out.length, width).setValues(out);
  }
  admLogAdd_('PO ' + newPo, 'แก้ไข PO: ' + ch.join(' | '));
  return { ok: true, changed: ch.length };
}

// ลบทั้ง PO (กรณีลงข้อมูลผิดทั้งใบ) — ล้างเนื้อหาทุกแถวของ PO นั้น
function recvDelPo_(p) {
  const c = recvCtx_(false);
  if (!c.col.po) throw new Error('ยังไม่มีรายการที่บันทึกผ่านระบบ');
  const po = String(p.po == null ? '' : p.po).trim();
  const mine = recvRows_(c).filter(function (r) { return r.po === po; });
  if (!po || !mine.length) throw new Error('ไม่พบ PO ' + po + ' (ข้อมูลอาจเปลี่ยนไปแล้ว กรุณารีเฟรช)');
  const width = Math.max(c.col.po, c.col.title, c.col.date, c.col.budget, c.col.qty, c.col.year, c.col.month);
  mine.forEach(function (r) { c.sh.getRange(r.row, 1, 1, width).clearContent(); });
  recvLogPurge_(po, '');                                 // ลบประวัติของ PO นี้ออกด้วย
  return { ok: true, deleted: mine.length };
}

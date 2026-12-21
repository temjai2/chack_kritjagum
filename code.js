/**
 * ระบบเช็คชื่อกิจกรรมกีฬาสี - Google Apps Script Backend
 * หมายเหตุ: ควรบันทึกเป็นไฟล์ Code.gs ใน Google Apps Script (ไม่ใช่ .json)
 * ผู้จัดทำหน้าเว็บ: ครูปานเทพ รัตนอัมพร | Com&IT NEWs
 * Timezone: Asia/Bangkok
 */
const CONFIG = {
  SPREADSHEET_ID: 'ใส่_SPREADSHEET_ID_ของคุณ', // ควรตั้งค่าใน Script Properties แทนการฝังไว้ใน Public GitHub
  SHEET_NAME: 'รายชื่อนักศึกษา',
  LOG_SHEET_NAME: 'ประวัติการเช็คชื่อ',
  TIMEZONE: 'Asia/Bangkok',
  ADMIN_USER: 'admin',
  ADMIN_PASSWORD: 'CHANGE_ME_BEFORE_DEPLOY', // เปลี่ยนรหัสผ่านก่อนใช้งานจริง
  SESSION_SECONDS: 21600
};

const HEADERS = [
  'รหัสนักศึกษา', 'คำนำหน้า', 'ชื่อ', 'นามสกุล', 'ระดับชั้น',
  'สาขาวิชา', 'ชั้นปี', 'ห้อง', 'สี', 'สถานะ', 'วันที่ลงทะเบียน',
  'เวลาเช็คชื่อ', 'ผู้บันทึก'
];
const LOG_HEADERS = ['วันเวลา', 'รหัสนักศึกษา', 'ชื่อ-นามสกุล', 'สี', 'สถานะเดิม', 'สถานะใหม่', 'ผู้ดำเนินการ'];
const COLORS = ['แดง', 'เหลือง', 'เขียว', 'ฟ้า'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('ระบบเช็คชื่อกิจกรรมกีฬาสี')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** รับคำขอจากหน้าเว็บ index.html บน GitHub Pages ผ่าน fetch() */
function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = body.action;
    let result = { success: false, message: 'ไม่รู้จักคำสั่ง (Unknown action)' };

    if (action === 'getHealth') {
      result = getHealth();
    } else if (action === 'registerStudent') {
      result = registerStudent(body.form);
    } else if (action === 'adminLogin') {
      result = adminLogin(body.username, body.password);
    } else if (action === 'adminLogout') {
      result = adminLogout(body.token);
    } else if (action === 'getDashboardData' || action === 'getDashboard') {
      result = getDashboard(body.token);
    } else if (action === 'updateStatus' || action === 'updateAttendance') {
      result = updateAttendance(body.token, body.studentId, body.status);
    } else if (action === 'deleteStudent') {
      result = deleteStudent(body.token, body.studentId);
    }

    return jsonResponse_(result);
  } catch (err) {
    const msg = err.message || 'เกิดข้อผิดพลาดฝั่งเซิร์ฟเวอร์';
    const unauthorized = msg.includes('เซสชันหมดอายุ') || msg.includes('ไม่มีสิทธิ์');
    return jsonResponse_({ success: false, unauthorized: unauthorized, message: msg });
  }
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/** เรียกใช้ครั้งแรกจาก Apps Script เพื่อเตรียมชีตและหัวตาราง */
function setupSheets() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(CONFIG.SHEET_NAME);
  if (sheet.getLastRow() === 0) sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  styleHeader_(sheet, HEADERS.length);
  sheet.setFrozenRows(1);
  sheet.getRange('A:A').setNumberFormat('@');

  let logSheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
  if (!logSheet) logSheet = ss.insertSheet(CONFIG.LOG_SHEET_NAME);
  if (logSheet.getLastRow() === 0) logSheet.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS]);
  styleHeader_(logSheet, LOG_HEADERS.length);
  logSheet.setFrozenRows(1);
  return { success: true, message: 'เตรียม Google Sheets เรียบร้อยแล้ว', spreadsheetUrl: ss.getUrl() };
}

function styleHeader_(sheet, width) {
  sheet.getRange(1, 1, 1, width)
    .setBackground('#172554').setFontColor('#ffffff').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(1, 34);
  sheet.autoResizeColumns(1, width);
}

function getHealth() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    return { success: true, status: 'online', spreadsheet: ss.getName(), time: now_() };
  } catch (err) {
    return { success: false, status: 'offline', message: err.message };
  }
}

function registerStudent(form) {
  const lock = LockService.getScriptLock();
  try {
    validateStudent_(form);
    lock.waitLock(15000);
    const sheet = getMainSheet_();
    const id = String(form.studentId).trim();
    const values = sheet.getDataRange().getValues();
    for (let i = 1; i < values.length; i++) {
      if (String(values[i][0]).trim() === id) {
        return { success: false, message: 'รหัสนักศึกษานี้ลงทะเบียนแล้ว ไม่สามารถลงทะเบียนซ้ำได้' };
      }
    }
    const timestamp = new Date();
    const fullName = `${form.prefix}${form.firstName} ${form.lastName}`;
    sheet.appendRow([
      id, form.prefix, form.firstName.trim(), form.lastName.trim(), form.level,
      form.major, String(form.year), String(form.room), form.color, 'ไม่มา',
      Utilities.formatDate(timestamp, CONFIG.TIMEZONE, 'dd/MM/yyyy'), '', ''
    ]);
    return { success: true, message: `ลงทะเบียนเข้าสี${form.color}สำเร็จ`, student: { id, fullName, color: form.color } };
  } catch (err) {
    return { success: false, message: err.message || 'ไม่สามารถบันทึกข้อมูลได้' };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function validateStudent_(f) {
  if (!f) throw new Error('ไม่พบข้อมูลแบบฟอร์ม');
  const id = String(f.studentId || '').trim();
  if (!/^\d{11}$/.test(id)) throw new Error('รหัสนักศึกษาต้องเป็นตัวเลข 11 หลัก');
  ['prefix', 'firstName', 'lastName', 'level', 'major', 'year', 'room', 'color'].forEach(k => {
    if (!String(f[k] || '').trim()) throw new Error('กรุณากรอกข้อมูลให้ครบทุกช่อง');
  });
  if (!['นาย', 'นางสาว'].includes(f.prefix)) throw new Error('คำนำหน้าชื่อไม่ถูกต้อง');
  if (!['ปวช.', 'ปวส.'].includes(f.level)) throw new Error('ระดับชั้นไม่ถูกต้อง');
  if (!COLORS.includes(f.color)) throw new Error('สีไม่ถูกต้อง');
  const majors = getMajors_(f.level);
  if (!majors.includes(f.major)) throw new Error('สาขาวิชาไม่ถูกต้อง');
  const years = f.level === 'ปวช.' ? ['1', '2', '3'] : ['1', '2'];
  if (!years.includes(String(f.year))) throw new Error('ชั้นปีไม่ถูกต้อง');
  if (!['1', '2', '3', '4', '5'].includes(String(f.room))) throw new Error('ห้องไม่ถูกต้อง');
}

function getMajors_(level) {
  const vocational = [
    'การบัญชี', 'การตลาด', 'ธุรกิจค้าปลีก', 'การจัดการสำนักงานดิจิทัล',
    'คหกรรมศาสตร์', 'การโรงแรม', 'โลจิสติกส์', 'อาหารและโภชนาการ',
    'วิจิตรศิลป์', 'การออกแบบ', 'การถ่ายภาพและมัลติมีเดีย', 'ดิจิทัลกราฟิก',
    'แฟชั่นและสิ่งทอ', 'เทคโนโลยีสารสนเทศ', 'เทคโนโลยีธุรกิจดิจิทัล'
  ];
  const highVocational = [
    'การบัญชี', 'การตลาด', 'การจัดการธุรกิจค้าปลีก', 'การจัดการสำนักงานดิจิทัล',
    'การบริหารงานคหกรรมศาสตร์', 'การโรงแรม', 'การจัดการโลจิสติกส์และซัพพลายเชน',
    'อาหารและโภชนาการ', 'วิจิตรศิลป์', 'การออกแบบ', 'การถ่ายภาพและมัลติมีเดีย',
    'ดิจิทัลกราฟิก', 'เทคโนโลยีแฟชั่นและสิ่งทอ', 'เทคโนโลยีธุรกิจดิจิทัล'
  ];
  return level === 'ปวช.' ? vocational : highVocational;
}

function adminLogin(username, password) {
  if (String(username) !== CONFIG.ADMIN_USER || String(password) !== CONFIG.ADMIN_PASSWORD) {
    return { success: false, message: 'ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง' };
  }
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('admin_' + token, '1', CONFIG.SESSION_SECONDS);
  return { success: true, token: token, expiresIn: CONFIG.SESSION_SECONDS };
}

function adminLogout(token) {
  if (token) CacheService.getScriptCache().remove('admin_' + token);
  return { success: true };
}

function requireAdmin_(token) {
  if (!token || CacheService.getScriptCache().get('admin_' + token) !== '1') {
    throw new Error('เซสชันหมดอายุหรือไม่มีสิทธิ์ กรุณาเข้าสู่ระบบใหม่');
  }
}

function getDashboard(token) {
  requireAdmin_(token);
  const sheet = getMainSheet_();
  const values = sheet.getDataRange().getValues();
  const students = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[0]) continue;
    const attendanceTime = formatCellDateTime_(r[11]);
    students.push({
      row: i + 1,
      studentId: String(r[0]),
      prefix: String(r[1] || ''),
      firstName: String(r[2] || ''),
      lastName: String(r[3] || ''),
      level: String(r[4] || ''),
      major: String(r[5] || ''),
      year: String(r[6] || ''),
      room: String(r[7] || ''),
      color: String(r[8] || ''),
      status: String(r[9] || 'ไม่มา'),
      registeredDate: formatCellDate_(r[10]),
      attendanceTime: attendanceTime,
      timestamp: attendanceTime, // เผื่อรองรับฟิลด์ timestamp ในตารางหน้าเว็บ
      updatedBy: String(r[12] || '')
    });
  }
  students.sort((a, b) => a.studentId.localeCompare(b.studentId));
  return { success: true, students: students, summary: buildSummary_(students), generatedAt: now_() };
}

function buildSummary_(students) {
  const total = students.length;
  let present = 0;
  let absent = 0;
  const byColor = {};
  const byMajor = {};
  COLORS.forEach(c => { byColor[c] = 0; });

  students.forEach(s => {
    const isPresent = s.status === 'มา';
    if (isPresent) present++; else absent++;
    byColor[s.color] = (byColor[s.color] || 0) + 1;
    const key = s.major || 'ไม่ระบุ';
    byMajor[key] = (byMajor[key] || 0) + 1;
  });

  const rate = total > 0 ? Math.round((present / total) * 100) : 0;
  return { total, present, absent, rate, byColor, byMajor };
}

function updateAttendance(token, studentId, status) {
  requireAdmin_(token);
  if (!['มา', 'ไม่มา'].includes(status)) throw new Error('สถานะไม่ถูกต้อง');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = getMainSheet_();
    const last = sheet.getLastRow();
    if (last < 2) throw new Error('ยังไม่มีข้อมูลนักศึกษา');
    const ids = sheet.getRange(2, 1, last - 1, 1).getDisplayValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]).trim() === String(studentId).trim()) {
        const row = i + 2;
        const oldStatus = String(sheet.getRange(row, 10).getValue() || 'ไม่มา');
        const stamp = new Date();
        const timeText = Utilities.formatDate(stamp, CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm:ss');
        sheet.getRange(row, 10).setValue(status);
        sheet.getRange(row, 12).setValue(timeText);
        sheet.getRange(row, 13).setValue('admin');
        getLogSheet_().appendRow([
          timeText,
          String(studentId),
          `${sheet.getRange(row, 2).getValue()}${sheet.getRange(row, 3).getValue()} ${sheet.getRange(row, 4).getValue()}`,
          sheet.getRange(row, 9).getValue(),
          oldStatus,
          status,
          'admin'
        ]);
        return { success: true, message: 'อัปเดตสถานะเรียบร้อย', attendanceTime: timeText };
      }
    }
    throw new Error('ไม่พบรหัสนักศึกษานี้');
  } finally {
    lock.releaseLock();
  }
}

function deleteStudent(token, studentId) {
  requireAdmin_(token);
  const sheet = getMainSheet_();
  const values = sheet.getDataRange().getDisplayValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === String(studentId).trim()) {
      sheet.deleteRow(i + 1);
      return { success: true, message: 'ลบข้อมูลเรียบร้อยแล้ว' };
    }
  }
  throw new Error('ไม่พบข้อมูลนักศึกษา');
}

function getMainSheet_() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_NAME);
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    styleHeader_(sheet, HEADERS.length);
  }
  return sheet;
}

function getLogSheet_() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  let sheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.LOG_SHEET_NAME);
    sheet.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS]);
    styleHeader_(sheet, LOG_HEADERS.length);
  }
  return sheet;
}

function now_() { return Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss'); }
function formatCellDate_(v) {
  if (!v) return '';
  return v instanceof Date ? Utilities.formatDate(v, CONFIG.TIMEZONE, 'dd/MM/yyyy') : String(v);
}
function formatCellDateTime_(v) {
  if (!v) return '';
  return v instanceof Date ? Utilities.formatDate(v, CONFIG.TIMEZONE, 'dd/MM/yyyy HH:mm:ss') : String(v);
}

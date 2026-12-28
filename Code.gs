// ==========================================
// Web App Entrypoints (JSON API + Optional HTML)
// ==========================================
const API_ROUTES_ = {
  ping: function () { return { success: true, status: 'ok', message: 'ILS API Ready' }; },
  setupDatabase: setupDatabase,
  getSchoolSettings: getSchoolSettings,
  getLogoDataUrl: getLogoDataUrl,
  saveSchoolSettings: saveSchoolSettings,
  loginStaff: loginStaff,
  loginMember: loginMember,
  getTodayVisitStats: getTodayVisitStats,
  recordVisit: recordVisit,
  getOpacData: getOpacData,
  saveTitle: saveTitle,
  deleteTitle: deleteTitle,
  importTitlesBatch: importTitlesBatch,
  saveCopy: saveCopy,
  saveCopiesBatch: saveCopiesBatch,
  getMembersData: getMembersData,
  saveMember: saveMember,
  deleteMember: deleteMember,
  importMembersBatch: importMembersBatch,
  saveMemberType: saveMemberType,
  deleteMemberType: deleteMemberType,
  getCirculationData: getCirculationData,
  borrowBook: borrowBook,
  returnBook: returnBook,
  renewBook: renewBook,
  createReservation: createReservation,
  getFinesData: getFinesData,
  updateFineStatus: updateFineStatus,
  getStocktakingSummary: getStocktakingSummary,
  getDashboardData: getDashboardData,
  getSettingsAndAdminData: getSettingsAndAdminData,
  addHoliday: addHoliday,
  deleteHoliday: deleteHoliday,
  addStaffUser: addStaffUser,
  exportReportCSV: exportReportCSV
};

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action).trim() : '';
  if (action) {
    const fn = API_ROUTES_[action];
    if (!fn) return jsonResponse_({ success: false, message: 'ไม่พบ API action: ' + action });
    try {
      if (action !== 'ping' && action !== 'setupDatabase') ensureDatabaseReady_();
      const args = e.parameter.args ? JSON.parse(e.parameter.args) : [];
      return jsonResponse_(fn.apply(null, Array.isArray(args) ? args : []));
    } catch (err) {
      return jsonResponse_({ success: false, message: err.message || String(err) });
    }
  }

  // Fallback: if HTML file exists inside GAS project, serve it; otherwise return API status JSON
  const htmlCandidates = ['index', 'Index'];
  for (let i = 0; i < htmlCandidates.length; i++) {
    try {
      return HtmlService.createTemplateFromFile(htmlCandidates[i])
        .evaluate()
        .setTitle('ระบบบริหารจัดการห้องสมุดโรงเรียนตำรวจตระเวนชายแดนบ้านเมืองทอง')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
        .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
    } catch (_) {}
  }

  return jsonResponse_({
    success: true,
    status: 'ok',
    message: 'ระบบบริหารจัดการห้องสมุดโรงเรียนตำรวจตระเวนชายแดนบ้านเมืองทอง API พร้อมใช้งาน'
  });
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const action = String((body && body.action) || '').trim();
    const args = Array.isArray(body && body.args) ? body.args : [];

    const fn = API_ROUTES_[action];
    if (!fn) {
      return jsonResponse_({ success: false, message: 'ไม่พบคำสั่ง API: ' + action });
    }
    if (action !== 'ping' && action !== 'setupDatabase') ensureDatabaseReady_();
    const result = fn.apply(null, args);
    return jsonResponse_(result);
  } catch (err) {
    return jsonResponse_({ success: false, message: err.message || String(err) });
  }
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function makeUniqueId_(prefix) {
  const now = new Date();
  const tz = Session.getScriptTimeZone() || 'Asia/Bangkok';
  const rand = Math.floor(Math.random() * 90 + 10);
  return prefix + Utilities.formatDate(now, tz, 'yyyyMMddHHmmss') + rand;
}

let _ssCache = null;
let _sheetCache = {};
let _sheetDataCache = {};

function getSs_() {
  if (!_ssCache) _ssCache = SpreadsheetApp.getActiveSpreadsheet();
  return _ssCache;
}

function invalidateSheetCache_(name) {
  if (!name) {
    _sheetDataCache = {};
    return;
  }
  const thaiName = resolveSheetName_(name);
  delete _sheetDataCache[thaiName];
  delete _sheetDataCache[String(name || '').trim()];
}

// ==========================================
// ชื่อแผ่นงาน (Sheet Tabs) ภาษาไทย
// ==========================================
const SHEET_NAMES_ = {
  Titles: 'หนังสือ',
  Copies: 'ทะเบียนเล่ม',
  MemberTypes: 'ประเภทสมาชิก',
  Members: 'สมาชิก',
  Transactions: 'ยืมคืน',
  Reservations: 'การจอง',
  Fines: 'ค่าปรับ',
  Users: 'เจ้าหน้าที่',
  Settings: 'ตั้งค่า',
  Holidays: 'วันหยุด',
  AuditLogs: 'ประวัติการใช้งาน',
  Visits: 'เข้าออกห้องสมุด'
};

const SHEET_HEADERS_ = {
  Titles: [
    'title_id', 'title', 'author', 'isbn', 'ddc_code', 'call_number',
    'category', 'publisher', 'publish_year', 'edition', 'description', 'created_at'
  ],
  Copies: [
    'copy_id', 'title_id', 'shelf_location', 'price', 'status', 'created_at'
  ],
  MemberTypes: [
    'member_type_id', 'type_name', 'max_books', 'loan_days', 'fine_per_day', 'max_renewals'
  ],
  Members: [
    'member_id', 'full_name', 'department_or_role', 'member_type_id',
    'email', 'phone', 'card_expiry_date', 'status', 'created_at'
  ],
  Transactions: [
    'tx_id', 'copy_id', 'title_id', 'member_id', 'borrow_date', 'due_date',
    'return_date', 'renew_count', 'status', 'staff_id'
  ],
  Reservations: [
    'res_id', 'title_id', 'member_id', 'res_date', 'assigned_copy_id', 'status', 'notified_at'
  ],
  Fines: [
    'fine_id', 'tx_id', 'member_id', 'reason', 'amount', 'status', 'note', 'paid_date', 'staff_id'
  ],
  Users: [
    'user_id', 'username', 'password_hash', 'full_name', 'role', 'status'
  ],
  Settings: ['key', 'value', 'updated_at'],
  Holidays: ['holiday_date', 'holiday_name'],
  AuditLogs: ['timestamp', 'user_id', 'action', 'detail'],
  Visits: ['visit_id', 'member_id', 'member_name', 'action', 'visit_date', 'visit_time', 'timestamp']
};

function resolveSheetName_(name) {
  const key = String(name || '').trim();
  return SHEET_NAMES_[key] || key;
}

function resolveSheetHeaders_(name, explicitHeaders) {
  if (explicitHeaders && explicitHeaders.length) return explicitHeaders;
  const key = String(name || '').trim();
  if (SHEET_HEADERS_[key]) return SHEET_HEADERS_[key];
  const matchedKey = Object.keys(SHEET_NAMES_).find(k => SHEET_NAMES_[k] === key);
  return matchedKey ? SHEET_HEADERS_[matchedKey] : null;
}

function formatHeaderRow_(sh, colCount) {
  try {
    if (!colCount || colCount < 1) return;
    const range = sh.getRange(1, 1, 1, colCount);
    range.setFontWeight('bold');
    range.setBackground('#E0F2FE');
    range.setFontColor('#0369A1');
    sh.setFrozenRows(1);
  } catch (_) {}
}

function getOrCreateSheet_(name, headers, skipHeaderCheck) {
  const ss = getSs_();
  const key = String(name || '').trim();
  const thaiName = resolveSheetName_(key);
  if (_sheetCache[thaiName]) return _sheetCache[thaiName];

  const resolvedHeaders = resolveSheetHeaders_(key, headers);
  let sh = ss.getSheetByName(thaiName);
  let isNew = false;

  if (!sh && key !== thaiName) {
    const legacySh = ss.getSheetByName(key);
    if (legacySh) {
      legacySh.setName(thaiName);
      sh = legacySh;
    }
  }
  if (!sh) {
    sh = ss.insertSheet(thaiName);
    isNew = true;
  }

  if (resolvedHeaders && resolvedHeaders.length && (isNew || !skipHeaderCheck)) {
    if (isNew || sh.getLastRow() === 0) {
      sh.appendRow(resolvedHeaders);
      formatHeaderRow_(sh, resolvedHeaders.length);
    } else if (!skipHeaderCheck) {
      const firstRow = sh.getRange(1, 1, 1, resolvedHeaders.length).getValues()[0];
      const hasHeader = resolvedHeaders.some((h, idx) => String(firstRow[idx] || '').trim() === h);
      if (!hasHeader && sh.getLastRow() === 1 && firstRow.every(v => !v)) {
        sh.getRange(1, 1, 1, resolvedHeaders.length).setValues([resolvedHeaders]);
        formatHeaderRow_(sh, resolvedHeaders.length);
      }
    }
  }

  _sheetCache[thaiName] = sh;
  return sh;
}

function ensureDatabaseReady_() {
  try {
    const cache = CacheService.getScriptCache();
    if (cache && cache.get('ils_db_ready_v1') === '1') return;

    const props = PropertiesService.getScriptProperties();
    if (props && props.getProperty('ils_db_ready_v1') === '1') {
      if (cache) cache.put('ils_db_ready_v1', '1', 21600);
      return;
    }

    setupDatabase();
  } catch (_) {
    setupDatabase();
  }
}

function toIsoDate_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, 'Asia/Bangkok', 'yyyy-MM-dd');
  }
  const s = String(val).trim();
  const m = s.match(/^(\d{4}-\d{2}-\d{2})/);
  return m ? m[1] : s;
}

function getSheetObjects_(sheetName, headers) {
  const thaiName = resolveSheetName_(sheetName);
  if (_sheetDataCache[thaiName]) return _sheetDataCache[thaiName];

  const sh = getOrCreateSheet_(sheetName, headers, true);
  const values = sh.getDataRange().getValues();
  if (!values || values.length < 2) {
    _sheetDataCache[thaiName] = [];
    return [];
  }

  const rawHeaders = values[0].map(h => String(h || '').trim());
  const rows = [];
  for (let idx = 1; idx < values.length; idx++) {
    const r = values[idx];
    const obj = { _rowIndex: idx + 1 };
    for (let cIdx = 0; cIdx < rawHeaders.length; cIdx++) {
      const h = rawHeaders[cIdx];
      if (h) obj[h] = r[cIdx];
    }
    rows.push(obj);
  }
  _sheetDataCache[thaiName] = rows;
  return rows;
}

function writeAuditLog_(userId, action, detail) {
  try {
    const sh = getOrCreateSheet_('AuditLogs', null, true);
    const ts = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
    sh.appendRow([ts, userId || 'GUEST', action || '', detail || '']);
    invalidateSheetCache_('AuditLogs');
  } catch (_) {}
}

function hashPassword_(plain) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(plain || ''));
  return digest.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
}

function setupDatabase() {
  Object.keys(SHEET_HEADERS_).forEach(key => {
    getOrCreateSheet_(key, SHEET_HEADERS_[key]);
  });

  const mtSh = getOrCreateSheet_('MemberTypes');
  if (mtSh.getLastRow() < 2) {
    mtSh.appendRow(['MT01', 'นักเรียน / นักศึกษา', 10, 14, 5, 2]);
    mtSh.appendRow(['MT02', 'อาจารย์ / บุคลากร', 20, 30, 5, 3]);
  }

  const uSh = getOrCreateSheet_('Users');
  if (uSh.getLastRow() < 2) {
    uSh.appendRow(['U001', 'admin', hashPassword_('admin1234'), 'ผู้ดูแลระบบ', 'Admin', 'Active']);
  }

  const mSh = getOrCreateSheet_('Members');
  if (mSh.getLastRow() < 2) {
    mSh.appendRow(['M0001', 'สมชาย ตัวอย่าง', 'ชั้น ม.4/1', 'MT01', '', '', '2028-03-31', 'Active', toIsoDate_(new Date())]);
  }

  ensureSettingsSheet_();
  try {
    const props = PropertiesService.getScriptProperties();
    if (props) props.setProperty('ils_db_ready_v1', '1');
    const cache = CacheService.getScriptCache();
    if (cache) cache.put('ils_db_ready_v1', '1', 21600);
  } catch (_) {}
  invalidateSheetCache_();
  return { success: true, message: 'สร้างและตรวจสอบโครงสร้างฐานข้อมูลทั้ง 12 ชีต (ชื่อภาษาไทย) เรียบร้อย' };
}

// ==========================================
// Settings & School Branding
// ==========================================
function ensureSettingsSheet_() {
  const sh = getOrCreateSheet_('Settings', ['key', 'value', 'updated_at']);
  const defaults = {
    school_name: 'ระบบบริหารจัดการห้องสมุดโรงเรียนตำรวจตระเวนชายแดนบ้านเมืองทอง',
    school_subtitle: 'Ban Mueang Thong Border Patrol Police School Library Management System',
    logo_url: '',
    logo_file_id: ''
  };
  const lastRow = sh.getLastRow();
  const existing = {};
  if (lastRow >= 2) {
    const rows = sh.getRange(2, 1, lastRow - 1, 2).getValues();
    rows.forEach(r => {
      const k = String(r[0] || '').trim();
      if (k) existing[k] = String(r[1] || '');
    });
  }
  const now = new Date().toISOString();
  Object.keys(defaults).forEach(k => {
    if (!(k in existing)) {
      sh.appendRow([k, defaults[k], now]);
      existing[k] = defaults[k];
    }
  });
  return { sh, values: existing };
}

function getSchoolSettings() {
  try {
    const cache = CacheService.getScriptCache();
    if (cache) {
      const cached = cache.get('ils_school_settings_v1');
      if (cached) {
        try { return { success: true, settings: JSON.parse(cached) }; } catch (_) {}
      }
    }
    const { values } = ensureSettingsSheet_();
    const settings = {
      school_name: values.school_name || 'ระบบบริหารจัดการห้องสมุดโรงเรียนตำรวจตระเวนชายแดนบ้านเมืองทอง',
      school_subtitle: values.school_subtitle || 'Ban Mueang Thong Border Patrol Police School Library Management System',
      logo_url: values.logo_url || '',
      logo_file_id: values.logo_file_id || ''
    };
    if (cache) {
      try { cache.put('ils_school_settings_v1', JSON.stringify(settings), 300); } catch (_) {}
    }
    return { success: true, settings };
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

function getLogoDataUrl(fileId) {
  try {
    const id = String(fileId || '').trim();
    if (!id) return { success: false, dataUrl: '' };
    const file = DriveApp.getFileById(id);
    const blob = file.getBlob();
    const base64 = Utilities.base64Encode(blob.getBytes());
    const mime = blob.getContentType() || 'image/png';
    return { success: true, dataUrl: `data:${mime};base64,${base64}` };
  } catch (err) {
    return { success: false, dataUrl: '', message: err.message || String(err) };
  }
}

function saveSchoolSettings(payload, userId) {
  return withLock_(function () {
    try {
      const { sh, values } = ensureSettingsSheet_();
      const schoolName = String((payload && payload.school_name) || '').trim();
      const schoolSubtitle = String((payload && payload.school_subtitle) || '').trim();
      let logoUrl = String((payload && payload.logo_url) || '').trim();
      let logoFileId = String((payload && payload.logo_file_id) || values.logo_file_id || '').trim();

      if (!schoolName) {
        return { success: false, message: 'กรุณาระบุชื่อโรงเรียน / หน่วยงาน' };
      }

      if (payload && payload.logo_base64 && payload.logo_filename) {
        const match = String(payload.logo_base64).match(/^data:([^;]+);base64,(.+)$/);
        if (match) {
          const mimeType = match[1];
          const bytes = Utilities.base64Decode(match[2]);
          const blob = Utilities.newBlob(bytes, mimeType, payload.logo_filename);
          const folderName = 'ILS_Logos';
          const folders = DriveApp.getFoldersByName(folderName);
          const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
          const file = folder.createFile(blob);
          file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
          logoFileId = file.getId();
          logoUrl = 'https://lh3.googleusercontent.com/d/' + logoFileId;
        }
      }

      const updates = {
        school_name: schoolName,
        school_subtitle: schoolSubtitle,
        logo_url: logoUrl,
        logo_file_id: logoFileId
      };

      const lastRow = sh.getLastRow();
      const keyRowMap = {};
      if (lastRow >= 2) {
        const keys = sh.getRange(2, 1, lastRow - 1, 1).getValues();
        keys.forEach((r, i) => {
          const k = String(r[0] || '').trim();
          if (k) keyRowMap[k] = i + 2;
        });
      }

      const now = new Date().toISOString();
      Object.keys(updates).forEach(k => {
        if (keyRowMap[k]) {
          sh.getRange(keyRowMap[k], 2, 1, 2).setValues([[updates[k], now]]);
        } else {
          sh.appendRow([k, updates[k], now]);
        }
      });

      writeAuditLog_(userId || 'STAFF', 'UPDATE_SCHOOL_SETTINGS', schoolName);
      try {
        const cache = CacheService.getScriptCache();
        if (cache) cache.remove('ils_school_settings_v1');
      } catch (_) {}
      return { success: true, message: 'บันทึกชื่อโรงเรียนและโลโก้ลงชีต ตั้งค่า เรียบร้อย', settings: updates };
    } catch (err) {
      return { success: false, message: err.message || String(err) };
    }
  });
}

// ==========================================
// Authentication
// ==========================================
function loginStaff(username, password) {
  try {
    const users = getSheetObjects_('Users');
    const hash = hashPassword_(password);
    const u = users.find(x =>
      String(x.username || '').trim().toLowerCase() === String(username || '').trim().toLowerCase() &&
      String(x.password_hash || '').trim() === hash &&
      String(x.status || 'Active') === 'Active'
    );
    if (!u) return { success: false, message: 'ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง' };
    writeAuditLog_(u.user_id, 'LOGIN_STAFF', u.username);
    return {
      success: true,
      user: { user_id: u.user_id, username: u.username, full_name: u.full_name, role: u.role }
    };
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

function loginMember(memberId) {
  try {
    const members = getSheetObjects_('Members');
    const key = String(memberId || '').trim();
    const m = members.find(x => String(x.member_id || '').trim() === key);
    if (!m) return { success: false, message: 'ไม่พบรหัสสมาชิกนี้ในระบบ' };
    if (String(m.status || '') !== 'Active') return { success: false, message: `สถานะสมาชิก: ${m.status}` };
    return { success: true, member: m };
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

// ==========================================
// Visitor Check-in / Check-out
// ==========================================
function summarizeDailyVisits_(rows) {
  const canonicalById = {};
  const canonicalByName = {};
  const inSet = new Set();
  const outSet = new Set();
  const lastAction = {};
  let nextSeq = 0;

  (rows || []).forEach(v => {
    const id = String(v.member_id || '').trim().toLowerCase();
    const name = String(v.member_name || '').trim().toLowerCase();
    const hasSpecificName = name && name !== 'ผู้มาเยือน';
    const act = String(v.action || '').toUpperCase();

    let key = (id && canonicalById[id]) || (hasSpecificName && canonicalByName[name]) || '';
    if (!key) {
      if (id) key = 'id:' + id;
      else if (hasSpecificName) key = 'name:' + name;
      else key = 'anon:' + (++nextSeq);
    }
    if (id) canonicalById[id] = key;
    if (hasSpecificName) canonicalByName[name] = key;

    if (act === 'IN') {
      inSet.add(key);
      lastAction[key] = 'IN';
    } else if (act === 'OUT') {
      outSet.add(key);
      lastAction[key] = 'OUT';
    }
  });

  let insideNow = 0;
  Object.keys(lastAction).forEach(k => {
    if (lastAction[k] === 'IN') insideNow++;
  });

  return {
    uniqueIn: inSet.size,
    uniqueOut: outSet.size,
    insideNow
  };
}

function getTodayVisitStats() {
  try {
    const tz = 'Asia/Bangkok';
    const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    const visits = getSheetObjects_('Visits', ['visit_id', 'member_id', 'member_name', 'action', 'visit_date', 'visit_time', 'timestamp']);

    const todayRows = visits.filter(v => toIsoDate_(v.visit_date) === today);
    const summary = summarizeDailyVisits_(todayRows);

    return {
      success: true,
      today_date: today,
      total_today: summary.uniqueIn,
      total_out_today: summary.uniqueOut,
      currently_inside: summary.insideNow
    };
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

function recordVisit(memberId, action) {
  return withLock_(function () {
    try {
      const cleanId = String(memberId || '').trim();
      const requested = String(action || 'AUTO').toUpperCase();
      if (!cleanId) return { success: false, message: 'กรุณากรอกรหัสสมาชิก หรือรหัสประจำตัว' };

      const members = getSheetObjects_('Members');
      const found = members.find(m => String(m.member_id || '').trim() === cleanId);
      const memberName = found ? found.full_name : 'ผู้มาเยือน';

      const sh = getOrCreateSheet_('Visits', ['visit_id', 'member_id', 'member_name', 'action', 'visit_date', 'visit_time', 'timestamp']);
      const now = new Date();
      const tz = 'Asia/Bangkok';
      const visitDate = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
      const visitTime = Utilities.formatDate(now, tz, 'HH:mm:ss');

      // ตรวจสอบสถานะล่าสุดของวันนี้สำหรับรหัสนี้: ไม่มี หรือ OUT -> IN, ถ้า IN -> OUT
      const visits = getSheetObjects_('Visits', ['visit_id', 'member_id', 'member_name', 'action', 'visit_date', 'visit_time', 'timestamp']);
      let lastActionToday = '';
      for (let i = visits.length - 1; i >= 0; i--) {
        const v = visits[i];
        if (String(v.member_id || '').trim() === cleanId && toIsoDate_(v.visit_date) === visitDate) {
          lastActionToday = String(v.action || '').toUpperCase();
          break;
        }
      }
      const resolvedAction = (requested === 'IN' || requested === 'OUT')
        ? requested
        : (lastActionToday === 'IN' ? 'OUT' : 'IN');

      const visitId = makeUniqueId_('V');
      sh.appendRow([visitId, cleanId, memberName, resolvedAction, visitDate, visitTime, now.toISOString()]);
      visits.push({
        visit_id: visitId,
        member_id: cleanId,
        member_name: memberName,
        action: resolvedAction,
        visit_date: visitDate,
        visit_time: visitTime
      });
      const todayRows = visits.filter(v => toIsoDate_(v.visit_date) === visitDate);
      const summary = summarizeDailyVisits_(todayRows);

      return {
        success: true,
        action: resolvedAction,
        member_id: cleanId,
        member_name: memberName,
        visit_time: visitTime,
        message: resolvedAction === 'OUT'
          ? `บันทึกการลงชื่อออก: ${memberName} (${cleanId}) เวลา ${visitTime}`
          : `บันทึกการลงชื่อเข้า: ${memberName} (${cleanId}) เวลา ${visitTime}`,
        stats: {
          success: true,
          today_date: visitDate,
          total_today: summary.uniqueIn,
          total_out_today: summary.uniqueOut,
          currently_inside: summary.insideNow
        }
      };
    } catch (err) {
      return { success: false, message: err.message || String(err) };
    }
  });
}

// ==========================================
// OPAC & Cataloging
// ==========================================
function getOpacData() {
  try {
    const titles = getSheetObjects_('Titles');
    const copies = getSheetObjects_('Copies');
    const copyMap = {};
    copies.forEach(c => {
      const tid = String(c.title_id || '').trim();
      if (!copyMap[tid]) copyMap[tid] = [];
      copyMap[tid].push({
        copy_id: String(c.copy_id || '').trim(),
        shelf_location: String(c.shelf_location || '').trim(),
        price: c.price || 0,
        status: String(c.status || 'Available').trim()
      });
    });

    const data = titles.map(t => {
      const tid = String(t.title_id || '').trim();
      const tCopies = copyMap[tid] || [];
      const avail = tCopies.filter(c => c.status === 'Available').length;
      const locs = [...new Set(tCopies.map(c => c.shelf_location).filter(Boolean))].join(', ') || '-';
      return {
        title_id: tid,
        title: String(t.title || ''),
        author: String(t.author || ''),
        isbn: String(t.isbn || ''),
        ddc_code: String(t.ddc_code || ''),
        call_number: String(t.call_number || ''),
        category: String(t.category || ''),
        publisher: String(t.publisher || ''),
        publish_year: String(t.publish_year || ''),
        edition: String(t.edition || ''),
        description: String(t.description || ''),
        total_copies: tCopies.length,
        available_copies: avail,
        locations: locs,
        copies: tCopies
      };
    });

    return { success: true, data };
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

function saveTitle(payload, userId) {
  return withLock_(function () {
    try {
      const title = String((payload && payload.title) || '').trim();
      const author = String((payload && payload.author) || '').trim();
      if (!title || !author) return { success: false, message: 'กรุณากรอกชื่อเรื่องและผู้แต่ง' };

      const sh = getOrCreateSheet_('Titles', [
        'title_id', 'title', 'author', 'isbn', 'ddc_code', 'call_number',
        'category', 'publisher', 'publish_year', 'edition', 'description', 'created_at'
      ]);
      const titles = getSheetObjects_('Titles');
      const existingId = String((payload && payload.title_id) || '').trim();

      if (existingId) {
        const found = titles.find(t => String(t.title_id || '').trim() === existingId);
        if (found) {
          sh.getRange(found._rowIndex, 2, 1, 10).setValues([[
            title, author, payload.isbn || '', payload.ddc_code || '', payload.call_number || '',
            payload.category || '', payload.publisher || '', payload.publish_year || '',
            payload.edition || '', payload.description || ''
          ]]);
          writeAuditLog_(userId || 'STAFF', 'UPDATE_TITLE', existingId);
          return { success: true, message: 'อัปเดตข้อมูลหนังสือเรียบร้อย' };
        }
      }

      const maxNum = titles.reduce((acc, t) => {
        const m = String(t.title_id || '').match(/^T(\d+)$/);
        return m ? Math.max(acc, parseInt(m[1], 10)) : acc;
      }, 0);
      const newId = 'T' + ('0000' + (maxNum + 1)).slice(-4);
      const today = toIsoDate_(new Date());
      sh.appendRow([
        newId, title, author, payload.isbn || '', payload.ddc_code || '', payload.call_number || '',
        payload.category || '', payload.publisher || '', payload.publish_year || '',
        payload.edition || '', payload.description || '', today
      ]);

      const rawQty = payload && payload.initial_copies !== undefined && payload.initial_copies !== ''
        ? parseInt(payload.initial_copies, 10)
        : 0;
      const qty = isNaN(rawQty) ? 0 : Math.max(0, Math.min(100, rawQty));

      if (qty > 0) {
        const copySh = getOrCreateSheet_('Copies');
        const copies = getSheetObjects_('Copies');
        const existingSet = new Set(copies.map(c => String(c.copy_id || '').trim()));
        const shelf = String((payload && payload.shelf_location) || '').trim();
        const price = Number((payload && payload.price) || 0);
        const newRows = [];
        for (let i = 0; i < qty; i++) {
          let copyId;
          do {
            copyId = 'BC' + Math.floor(10000 + Math.random() * 89999);
          } while (existingSet.has(copyId));
          existingSet.add(copyId);
          newRows.push([copyId, newId, shelf, price, 'Available', today]);
        }
        copySh.getRange(copySh.getLastRow() + 1, 1, newRows.length, 6).setValues(newRows);
      }

      writeAuditLog_(userId || 'STAFF', 'CREATE_TITLE', `${newId}: ${title}${qty > 0 ? ` (${qty} เล่ม)` : ''}`);
      return {
        success: true,
        message: qty > 0
          ? `เพิ่มหนังสือ ${newId} พร้อมสร้างเล่มย่อย ${qty} เล่มเรียบร้อย`
          : `เพิ่มหนังสือ ${newId} เรียบร้อย (สามารถเพิ่มเล่มย่อยได้ในปุ่ม "เล่มย่อย")`
      };
    } catch (err) {
      return { success: false, message: err.message || String(err) };
    }
  });
}

function importTitlesBatch(rows, mode, userId) {
  return withLock_(function () {
    try {
      if (!Array.isArray(rows) || rows.length === 0) {
        return { success: false, message: 'ไม่พบข้อมูลหนังสือสำหรับนำเข้า' };
      }

      const importMode = String(mode || 'skip').toLowerCase() === 'update' ? 'update' : 'skip';
      const titleSh = getOrCreateSheet_('Titles');
      const existingTitles = getSheetObjects_('Titles');
      const copySh = getOrCreateSheet_('Copies');
      const existingCopies = getSheetObjects_('Copies');

      const existingMap = {};
      let maxNum = 0;
      existingTitles.forEach(t => {
        const key = `${String(t.title || '').trim().toLowerCase()}||${String(t.author || '').trim().toLowerCase()}`;
        if (key !== '||') existingMap[key] = t;
        const m = String(t.title_id || '').match(/^T(\d+)$/);
        if (m) maxNum = Math.max(maxNum, parseInt(m[1], 10));
      });

      const existingCopyIds = new Set(existingCopies.map(c => String(c.copy_id || '').trim()));
      const today = toIsoDate_(new Date());
      const newTitleRows = [];
      const newCopyRows = [];
      const seenInBatch = new Set();
      let added = 0;
      let updated = 0;
      let skipped = 0;
      let copiesAdded = 0;

      rows.forEach(item => {
        const title = String((item && item.title) || '').trim();
        const author = String((item && item.author) || '').trim();
        if (!title || !author) {
          skipped++;
          return;
        }
        const dupKey = `${title.toLowerCase()}||${author.toLowerCase()}`;
        if (seenInBatch.has(dupKey)) {
          skipped++;
          return;
        }
        seenInBatch.add(dupKey);

        const isbn = String((item && item.isbn) || '').trim();
        const ddc = String((item && item.ddc_code) || '').trim();
        const callNo = String((item && item.call_number) || '').trim();
        const cat = String((item && item.category) || '').trim();
        const pub = String((item && item.publisher) || '').trim();
        const year = String((item && item.publish_year) || '').trim();
        const ed = String((item && item.edition) || '').trim();
        const desc = String((item && item.description) || '').trim();
        const rawQty = item && item.initial_copies !== undefined && item.initial_copies !== ''
          ? parseInt(item.initial_copies, 10)
          : 0;
        const qty = isNaN(rawQty) ? 0 : Math.max(0, Math.min(100, rawQty));
        const shelf = String((item && item.shelf_location) || '').trim();
        const price = Number((item && item.price) || 0) || 0;

        if (existingMap[dupKey]) {
          if (importMode === 'update') {
            const found = existingMap[dupKey];
            titleSh.getRange(found._rowIndex, 2, 1, 10).setValues([[
              title, author, isbn, ddc, callNo, cat, pub, year, ed, desc
            ]]);
            updated++;
          } else {
            skipped++;
          }
          return;
        }

        maxNum++;
        const newId = 'T' + ('0000' + maxNum).slice(-4);
        newTitleRows.push([newId, title, author, isbn, ddc, callNo, cat, pub, year, ed, desc, today]);
        added++;

        for (let i = 0; i < qty; i++) {
          let copyId;
          do {
            copyId = 'BC' + Math.floor(10000 + Math.random() * 89999);
          } while (existingCopyIds.has(copyId));
          existingCopyIds.add(copyId);
          newCopyRows.push([copyId, newId, shelf, price, 'Available', today]);
          copiesAdded++;
        }
      });

      if (newTitleRows.length > 0) {
        titleSh.getRange(titleSh.getLastRow() + 1, 1, newTitleRows.length, 12).setValues(newTitleRows);
      }
      if (newCopyRows.length > 0) {
        copySh.getRange(copySh.getLastRow() + 1, 1, newCopyRows.length, 6).setValues(newCopyRows);
      }

      writeAuditLog_(
        userId || 'STAFF',
        'IMPORT_TITLES',
        `เพิ่มเรื่องใหม่ ${added} (สร้างเล่ม ${copiesAdded}), อัปเดต ${updated}, ข้าม ${skipped}`
      );

      return {
        success: true,
        added,
        updated,
        skipped,
        copies_added: copiesAdded,
        message: `นำเข้าหนังสือสำเร็จ: เพิ่มใหม่ ${added} เรื่อง` +
          (copiesAdded > 0 ? ` (${copiesAdded} เล่ม)` : '') +
          (updated > 0 ? `, อัปเดต ${updated} เรื่อง` : '') +
          (skipped > 0 ? `, ข้าม ${skipped} รายการ` : '')
      };
    } catch (err) {
      return { success: false, message: err.message || String(err) };
    }
  });
}

function deleteTitle(titleId, userId) {
  return withLock_(function () {
    try {
      const tid = String(titleId || '').trim();
      const txs = getSheetObjects_('Transactions');
      const hasActiveBorrow = txs.some(
        t => String(t.title_id || '').trim() === tid && String(t.status || '').trim() === 'Borrowed'
      );
      if (hasActiveBorrow) {
        return { success: false, message: 'ไม่สามารถลบได้ เนื่องจากมีเล่มย่อยของหนังสือเรื่องนี้กำลังถูกยืมอยู่' };
      }
      const sh = getOrCreateSheet_('Titles');
      const titles = getSheetObjects_('Titles');
      const found = titles.find(t => String(t.title_id || '').trim() === tid);
      if (!found) return { success: false, message: 'ไม่พบข้อมูลหนังสือ' };
      sh.deleteRow(found._rowIndex);
      writeAuditLog_(userId || 'STAFF', 'DELETE_TITLE', tid);
      return { success: true, message: 'ลบข้อมูลหนังสือเรียบร้อย' };
    } catch (err) {
      return { success: false, message: err.message || String(err) };
    }
  });
}

function saveCopy(payload, userId) {
  return saveCopiesBatch(payload, 1, userId);
}

function saveCopiesBatch(payload, qty, userId) {
  return withLock_(function () {
    try {
      const titleId = String((payload && payload.title_id) || '').trim();
      if (!titleId) return { success: false, message: 'ไม่พบรหัสเรื่อง' };

      const sh = getOrCreateSheet_('Copies', [
        'copy_id', 'title_id', 'shelf_location', 'price', 'status', 'created_at'
      ]);
      const copies = getSheetObjects_('Copies');
      const customCopyId = String((payload && payload.copy_id) || '').trim();
      const count = customCopyId ? 1 : Math.max(1, Math.min(100, parseInt(qty || 1, 10) || 1));

      if (customCopyId) {
        const found = copies.find(c => String(c.copy_id || '').trim() === customCopyId);
        if (found) {
          sh.getRange(found._rowIndex, 2, 1, 4).setValues([[
            titleId, payload.shelf_location || '', Number(payload.price || 0), payload.status || 'Available'
          ]]);
          writeAuditLog_(userId || 'STAFF', 'UPDATE_COPY', customCopyId);
          return { success: true, message: `อัปเดตเล่ม ${customCopyId} เรียบร้อย` };
        }
      }

      const existingSet = new Set(copies.map(c => String(c.copy_id || '').trim()));
      const today = toIsoDate_(new Date());
      const newRows = [];
      const createdIds = [];

      for (let i = 0; i < count; i++) {
        let copyId = customCopyId;
        if (!copyId) {
          do {
            copyId = 'BC' + Math.floor(10000 + Math.random() * 89999);
          } while (existingSet.has(copyId));
        }
        existingSet.add(copyId);
        createdIds.push(copyId);
        newRows.push([
          copyId,
          titleId,
          payload.shelf_location || '',
          Number(payload.price || 0),
          payload.status || 'Available',
          today
        ]);
      }

      sh.getRange(sh.getLastRow() + 1, 1, newRows.length, 6).setValues(newRows);
      writeAuditLog_(userId || 'STAFF', 'CREATE_COPY', `${createdIds.join(', ')} (${titleId})`);
      return {
        success: true,
        created_ids: createdIds,
        message: count === 1
          ? `เพิ่มเล่ม ${createdIds[0]} เรียบร้อย`
          : `เพิ่มเล่มหนังสือเรียบร้อย (${count} เล่ม)`
      };
    } catch (err) {
      return { success: false, message: err.message || String(err) };
    }
  });
}

// ==========================================
// Members
// ==========================================
function getMembersData() {
  try {
    const members = getSheetObjects_('Members');
    const types = getSheetObjects_('MemberTypes');
    const txs = getSheetObjects_('Transactions');
    const fines = getSheetObjects_('Fines');

    const typeMap = {};
    types.forEach(t => { typeMap[String(t.member_type_id || '').trim()] = t; });

    const enriched = members.map(m => {
      const mid = String(m.member_id || '').trim();
      const tObj = typeMap[String(m.member_type_id || '').trim()] || {};
      const activeBorrows = txs.filter(t => String(t.member_id || '').trim() === mid && String(t.status || '') === 'Borrowed').length;
      const unpaidFines = fines
        .filter(f => String(f.member_id || '').trim() === mid && String(f.status || '') === 'Unpaid')
        .reduce((sum, f) => sum + Number(f.amount || 0), 0);

      return {
        member_id: mid,
        full_name: String(m.full_name || ''),
        department_or_role: String(m.department_or_role || ''),
        member_type_id: String(m.member_type_id || ''),
        type_name: String(tObj.type_name || m.member_type_id || ''),
        email: String(m.email || ''),
        phone: String(m.phone || ''),
        card_expiry_date: toIsoDate_(m.card_expiry_date),
        status: String(m.status || 'Active'),
        active_borrows: activeBorrows,
        unpaid_fines: unpaidFines
      };
    });

    return { success: true, members: enriched, types };
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

function saveMember(payload, userId) {
  return withLock_(function () {
    try {
      const memberId = String((payload && payload.member_id) || '').trim();
      const fullName = String((payload && payload.full_name) || '').trim();
      const isEdit = Boolean(payload && payload.is_edit);

      if (!memberId) return { success: false, message: 'กรุณาระบุรหัสนักเรียน / รหัสสมาชิก' };
      if (!fullName) return { success: false, message: 'กรุณากรอกชื่อ-นามสกุล' };

      const sh = getOrCreateSheet_('Members', [
        'member_id', 'full_name', 'department_or_role', 'member_type_id',
        'email', 'phone', 'card_expiry_date', 'status', 'created_at'
      ]);
      const members = getSheetObjects_('Members');
      const found = members.find(m => String(m.member_id || '').trim() === memberId);

      if (isEdit) {
        if (!found) return { success: false, message: 'ไม่พบข้อมูลสมาชิกที่ต้องการแก้ไข' };
        sh.getRange(found._rowIndex, 2, 1, 7).setValues([[
          fullName, payload.department_or_role || '', payload.member_type_id || 'MT01',
          payload.email || '', payload.phone || '', payload.card_expiry_date || '', payload.status || 'Active'
        ]]);
        writeAuditLog_(userId || 'STAFF', 'UPDATE_MEMBER', memberId);
        return { success: true, message: `อัปเดตข้อมูลสมาชิก ${memberId} เรียบร้อย` };
      }

      if (found) {
        return { success: false, message: `รหัสสมาชิก ${memberId} มีอยู่ในระบบแล้ว` };
      }

      sh.appendRow([
        memberId, fullName, payload.department_or_role || '', payload.member_type_id || 'MT01',
        payload.email || '', payload.phone || '', payload.card_expiry_date || '', payload.status || 'Active',
        toIsoDate_(new Date())
      ]);
      writeAuditLog_(userId || 'STAFF', 'CREATE_MEMBER', `${memberId}: ${fullName}`);
      return { success: true, message: `เพิ่มสมาชิก ${memberId} เรียบร้อย` };
    } catch (err) {
      return { success: false, message: err.message || String(err) };
    }
  });
}

function deleteMember(memberId, userId) {
  return withLock_(function () {
    try {
      const mid = String(memberId || '').trim();
      if (!mid) return { success: false, message: 'ไม่พบรหัสสมาชิกที่ต้องการลบ' };

      const txs = getSheetObjects_('Transactions');
      const hasActiveBorrow = txs.some(
        t => String(t.member_id || '').trim() === mid && String(t.status || '').trim() === 'Borrowed'
      );
      if (hasActiveBorrow) {
        return { success: false, message: 'ไม่สามารถลบได้ เนื่องจากสมาชิกยังมีรายการยืมหนังสือค้าง' };
      }

      const fines = getSheetObjects_('Fines');
      const hasUnpaidFine = fines.some(
        f => String(f.member_id || '').trim() === mid && String(f.status || '').trim() === 'Unpaid'
      );
      if (hasUnpaidFine) {
        return { success: false, message: 'ไม่สามารถลบได้ เนื่องจากสมาชิกยังมีค่าปรับค้างชำระ' };
      }

      const sh = getOrCreateSheet_('Members', [
        'member_id', 'full_name', 'department_or_role', 'member_type_id',
        'email', 'phone', 'card_expiry_date', 'status', 'created_at'
      ]);
      const members = getSheetObjects_('Members');
      const found = members.find(m => String(m.member_id || '').trim() === mid);
      if (!found) return { success: false, message: 'ไม่พบข้อมูลสมาชิกในชีต สมาชิก' };

      sh.deleteRow(found._rowIndex);
      writeAuditLog_(userId || 'STAFF', 'DELETE_MEMBER', `${mid}: ${found.full_name || ''}`);
      return { success: true, message: `ลบสมาชิก ${mid} ออกจากระบบและชีตเรียบร้อย` };
    } catch (err) {
      return { success: false, message: err.message || String(err) };
    }
  });
}

function importMembersBatch(rows, mode, userId) {
  return withLock_(function () {
    try {
      if (!Array.isArray(rows) || rows.length === 0) {
        return { success: false, message: 'ไม่พบข้อมูลสมาชิกสำหรับนำเข้า' };
      }

      const importMode = String(mode || 'skip').toLowerCase() === 'update' ? 'update' : 'skip';
      const sh = getOrCreateSheet_('Members');
      const existingMembers = getSheetObjects_('Members');
      const types = getSheetObjects_('MemberTypes');

      const existingMap = {};
      existingMembers.forEach(m => {
        const key = String(m.member_id || '').trim();
        if (key) existingMap[key] = m._rowIndex;
      });

      const typeById = {};
      const typeByName = {};
      types.forEach(t => {
        const tid = String(t.member_type_id || '').trim();
        const tname = String(t.type_name || '').trim().toLowerCase();
        if (tid) typeById[tid.toLowerCase()] = tid;
        if (tname) typeByName[tname] = tid;
      });
      const defaultTypeId = (types[0] && String(types[0].member_type_id || '').trim()) || 'MT01';

      const resolveTypeId = (val) => {
        const raw = String(val || '').trim().toLowerCase();
        if (!raw) return defaultTypeId;
        if (typeById[raw]) return typeById[raw];
        if (typeByName[raw]) return typeByName[raw];
        // Partial Thai match (e.g. "นักเรียน", "ครู", "อาจารย์")
        const partial = Object.keys(typeByName).find(n => n.indexOf(raw) !== -1 || raw.indexOf(n) !== -1);
        return partial ? typeByName[partial] : defaultTypeId;
      };

      const today = toIsoDate_(new Date());
      const newRows = [];
      const seenInBatch = new Set();
      let added = 0;
      let updated = 0;
      let skipped = 0;

      rows.forEach(item => {
        const memberId = String((item && item.member_id) || '').trim();
        const fullName = String((item && item.full_name) || '').trim();
        if (!memberId || !fullName || seenInBatch.has(memberId)) {
          skipped++;
          return;
        }
        seenInBatch.add(memberId);

        const dept = String((item && item.department_or_role) || '').trim();
        const typeId = resolveTypeId(item && item.member_type_id);
        const email = String((item && item.email) || '').trim();
        const phone = String((item && item.phone) || '').trim();
        const expiry = toIsoDate_(item && item.card_expiry_date);
        const rawStatus = String((item && item.status) || 'Active').trim();
        const status = (rawStatus === 'Suspended' || rawStatus === 'Expired') ? rawStatus : 'Active';

        if (existingMap[memberId]) {
          if (importMode === 'update') {
            sh.getRange(existingMap[memberId], 2, 1, 7).setValues([[
              fullName, dept, typeId, email, phone, expiry, status
            ]]);
            updated++;
          } else {
            skipped++;
          }
        } else {
          newRows.push([memberId, fullName, dept, typeId, email, phone, expiry, status, today]);
          added++;
        }
      });

      if (newRows.length > 0) {
        sh.getRange(sh.getLastRow() + 1, 1, newRows.length, 9).setValues(newRows);
      }

      writeAuditLog_(
        userId || 'STAFF',
        'IMPORT_MEMBERS',
        `เพิ่ม ${added}, อัปเดต ${updated}, ข้าม ${skipped} รายการ`
      );

      return {
        success: true,
        added,
        updated,
        skipped,
        message: `นำเข้าข้อมูลสำเร็จ: เพิ่มใหม่ ${added} คน` +
          (updated > 0 ? `, อัปเดต ${updated} คน` : '') +
          (skipped > 0 ? `, ข้าม ${skipped} รายการ` : '')
      };
    } catch (err) {
      return { success: false, message: err.message || String(err) };
    }
  });
}

function saveMemberType(payload, userId) {
  return withLock_(function () {
    try {
      const typeName = String((payload && payload.type_name) || '').trim();
      if (!typeName) return { success: false, message: 'กรุณากรอกชื่อประเภทสมาชิก' };

      const maxBooks = Math.max(1, parseInt(payload.max_books, 10) || 1);
      const loanDays = Math.max(1, parseInt(payload.loan_days, 10) || 1);
      const finePerDay = Math.max(0, Number(payload.fine_per_day) || 0);
      const maxRenewals = Math.max(0, parseInt(payload.max_renewals, 10) || 0);
      const isEdit = Boolean(payload && payload.is_edit);

      const sh = getOrCreateSheet_('MemberTypes');
      const types = getSheetObjects_('MemberTypes');
      let typeId = String((payload && payload.member_type_id) || '').trim();

      if (isEdit) {
        const found = types.find(t => String(t.member_type_id || '').trim() === typeId);
        if (!found) return { success: false, message: 'ไม่พบประเภทสมาชิกที่ต้องการแก้ไข' };
        sh.getRange(found._rowIndex, 2, 1, 5).setValues([[
          typeName, maxBooks, loanDays, finePerDay, maxRenewals
        ]]);
        writeAuditLog_(userId || 'STAFF', 'UPDATE_MEMBER_TYPE', `${typeId}: ${typeName}`);
        return { success: true, message: `อัปเดตประเภทสมาชิก ${typeId} (${typeName}) เรียบร้อย` };
      }

      if (!typeId) {
        const maxNum = types.reduce((acc, t) => {
          const m = String(t.member_type_id || '').match(/^MT(\d+)$/i);
          return m ? Math.max(acc, parseInt(m[1], 10)) : acc;
        }, 0);
        typeId = 'MT' + ('00' + (maxNum + 1)).slice(-2);
      } else {
        const dup = types.find(t => String(t.member_type_id || '').trim().toLowerCase() === typeId.toLowerCase());
        if (dup) return { success: false, message: `รหัสประเภทสมาชิก ${typeId} มีอยู่ในระบบแล้ว` };
      }

      sh.appendRow([typeId, typeName, maxBooks, loanDays, finePerDay, maxRenewals]);
      writeAuditLog_(userId || 'STAFF', 'CREATE_MEMBER_TYPE', `${typeId}: ${typeName}`);
      return { success: true, message: `เพิ่มประเภทสมาชิก ${typeId} (${typeName}) เรียบร้อย` };
    } catch (err) {
      return { success: false, message: err.message || String(err) };
    }
  });
}

function deleteMemberType(typeId, userId) {
  return withLock_(function () {
    try {
      const tid = String(typeId || '').trim();
      if (!tid) return { success: false, message: 'ไม่พบรหัสประเภทสมาชิกที่ต้องการลบ' };

      const members = getSheetObjects_('Members');
      const usedCount = members.filter(m => String(m.member_type_id || '').trim() === tid).length;
      if (usedCount > 0) {
        return {
          success: false,
          message: `ไม่สามารถลบได้ เนื่องจากมีสมาชิกใช้งานประเภทนี้อยู่ ${usedCount} คน`
        };
      }

      const sh = getOrCreateSheet_('MemberTypes');
      const types = getSheetObjects_('MemberTypes');
      const found = types.find(t => String(t.member_type_id || '').trim() === tid);
      if (!found) return { success: false, message: 'ไม่พบประเภทสมาชิกในระบบ' };

      sh.deleteRow(found._rowIndex);
      writeAuditLog_(userId || 'STAFF', 'DELETE_MEMBER_TYPE', `${tid}: ${found.type_name || ''}`);
      return { success: true, message: `ลบประเภทสมาชิก ${tid} เรียบร้อย` };
    } catch (err) {
      return { success: false, message: err.message || String(err) };
    }
  });
}

// ==========================================
// Circulation
// ==========================================
function getCirculationData() {
  try {
    const txs = getSheetObjects_('Transactions');
    const resList = getSheetObjects_('Reservations');
    const titles = getSheetObjects_('Titles');
    const members = getSheetObjects_('Members');

    const titleMap = {};
    titles.forEach(t => { titleMap[String(t.title_id || '').trim()] = String(t.title || ''); });
    const memberMap = {};
    members.forEach(m => { memberMap[String(m.member_id || '').trim()] = String(m.full_name || ''); });

    const activeTxs = txs
      .filter(t => String(t.status || '') === 'Borrowed')
      .map(t => ({
        tx_id: t.tx_id,
        copy_id: t.copy_id,
        title_id: t.title_id,
        book_title: titleMap[String(t.title_id || '').trim()] || t.title_id,
        member_id: t.member_id,
        member_name: memberMap[String(t.member_id || '').trim()] || t.member_id,
        borrow_date: toIsoDate_(t.borrow_date),
        due_date: toIsoDate_(t.due_date),
        renew_count: Number(t.renew_count || 0),
        status: t.status
      }));

    const reservations = resList.map(r => ({
      res_id: r.res_id,
      title_id: r.title_id,
      book_title: titleMap[String(r.title_id || '').trim()] || r.title_id,
      member_id: r.member_id,
      member_name: memberMap[String(r.member_id || '').trim()] || r.member_id,
      res_date: toIsoDate_(r.res_date),
      assigned_copy_id: r.assigned_copy_id || '',
      status: r.status
    }));

    return { success: true, active_txs: activeTxs, reservations };
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

function borrowBook(memberId, copyId, staffId) {
  return withLock_(function () {
    try {
      const mid = String(memberId || '').trim();
      const cid = String(copyId || '').trim();
      const members = getSheetObjects_('Members');
      const types = getSheetObjects_('MemberTypes');
      const copiesSh = getOrCreateSheet_('Copies');
      const copies = getSheetObjects_('Copies');
      const txsSh = getOrCreateSheet_('Transactions');
      const txs = getSheetObjects_('Transactions');

      const member = members.find(m => String(m.member_id || '').trim() === mid);
      if (!member) return { success: false, message: 'ไม่พบรหัสสมาชิกนี้' };
      if (String(member.status || '') !== 'Active') return { success: false, message: `สมาชิกสถานะ ${member.status}` };

      const copy = copies.find(c => String(c.copy_id || '').trim() === cid);
      if (!copy) return { success: false, message: 'ไม่พบรหัสเล่มหนังสือนี้' };
      if (String(copy.status || '') !== 'Available') return { success: false, message: `เล่มนี้สถานะ ${copy.status} ไม่พร้อมให้ยืม` };

      const tObj = types.find(t => String(t.member_type_id || '').trim() === String(member.member_type_id || '').trim()) || { max_books: 5, loan_days: 14 };
      const activeCount = txs.filter(t => String(t.member_id || '').trim() === mid && String(t.status || '') === 'Borrowed').length;
      if (activeCount >= Number(tObj.max_books || 5)) {
        return { success: false, message: `สมาชิกยืมครบโควตาสูงสุดแล้ว (${tObj.max_books} เล่ม)` };
      }

      const now = new Date();
      const due = new Date(now.getTime() + Number(tObj.loan_days || 14) * 86400000);
      const txId = makeUniqueId_('TX');

      txsSh.appendRow([txId, cid, copy.title_id, mid, toIsoDate_(now), toIsoDate_(due), '', 0, 'Borrowed', staffId || 'STAFF']);
      copiesSh.getRange(copy._rowIndex, 5).setValue('Borrowed');

      writeAuditLog_(staffId || 'STAFF', 'BORROW', `${mid} -> ${cid}`);
      return { success: true, message: `บันทึกการยืมสำเร็จ (${txId}) กำหนดคืน ${toIsoDate_(due)}` };
    } catch (err) {
      return { success: false, message: err.message || String(err) };
    }
  });
}

function returnBook(copyId, staffId) {
  return withLock_(function () {
    try {
      const cid = String(copyId || '').trim();
      const copiesSh = getOrCreateSheet_('Copies');
      const copies = getSheetObjects_('Copies');
      const txsSh = getOrCreateSheet_('Transactions');
      const txs = getSheetObjects_('Transactions');
      const members = getSheetObjects_('Members');
      const types = getSheetObjects_('MemberTypes');
      const holidays = getSheetObjects_('Holidays').map(h => toIsoDate_(h.holiday_date));
      const finesSh = getOrCreateSheet_('Fines');
      const resSh = getOrCreateSheet_('Reservations');
      const resList = getSheetObjects_('Reservations');

      const copy = copies.find(c => String(c.copy_id || '').trim() === cid);
      if (!copy) return { success: false, message: 'ไม่พบรหัสเล่มหนังสือนี้' };

      const tx = txs.find(t => String(t.copy_id || '').trim() === cid && String(t.status || '') === 'Borrowed');
      if (!tx) return { success: false, message: 'ไม่พบรายการยืมค้างของเล่มนี้' };

      const now = new Date();
      const todayIso = toIsoDate_(now);
      const dueIso = toIsoDate_(tx.due_date);

      txsSh.getRange(tx._rowIndex, 7).setValue(todayIso);
      txsSh.getRange(tx._rowIndex, 9).setValue('Returned');

      let fineMsg = '';
      if (todayIso > dueIso) {
        const start = new Date(dueIso + 'T00:00:00');
        const end = new Date(todayIso + 'T00:00:00');
        let overdueDays = 0;
        for (let d = new Date(start.getTime() + 86400000); d <= end; d = new Date(d.getTime() + 86400000)) {
          const iso = toIsoDate_(d);
          if (holidays.indexOf(iso) === -1) overdueDays++;
        }
        if (overdueDays > 0) {
          const member = members.find(m => String(m.member_id || '').trim() === String(tx.member_id || '').trim()) || {};
          const tObj = types.find(t => String(t.member_type_id || '').trim() === String(member.member_type_id || '').trim()) || { fine_per_day: 5 };
          const amount = overdueDays * Number(tObj.fine_per_day || 5);
          const fineId = makeUniqueId_('F');
          finesSh.appendRow([fineId, tx.tx_id, tx.member_id, 'เกินกำหนดคืน', amount, 'Unpaid', `เกิน ${overdueDays} วัน`, '', staffId || 'STAFF']);
          fineMsg = ` (เกิดค่าปรับ ${amount} บาท)`;
        }
      }

      let reservationAlert = '';
      const waitingRes = resList.find(r => String(r.title_id || '').trim() === String(copy.title_id || '').trim() && String(r.status || '') === 'Waiting');
      if (waitingRes) {
        resSh.getRange(waitingRes._rowIndex, 5).setValue(cid);
        resSh.getRange(waitingRes._rowIndex, 6).setValue('Ready');
        resSh.getRange(waitingRes._rowIndex, 7).setValue(todayIso);
        copiesSh.getRange(copy._rowIndex, 5).setValue('Reserved');
        reservationAlert = `เล่ม ${cid} ถูกจัดสรรให้ผู้จอง ${waitingRes.member_id} (รหัสจอง ${waitingRes.res_id})`;
      } else {
        copiesSh.getRange(copy._rowIndex, 5).setValue('Available');
      }

      writeAuditLog_(staffId || 'STAFF', 'RETURN', `${cid} (${tx.tx_id})`);
      return { success: true, message: `รับคืนเล่ม ${cid} เรียบร้อย${fineMsg}`, reservation_alert: reservationAlert };
    } catch (err) {
      return { success: false, message: err.message || String(err) };
    }
  });
}

function renewBook(txId, staffId) {
  return withLock_(function () {
    try {
      const txsSh = getOrCreateSheet_('Transactions');
      const txs = getSheetObjects_('Transactions');
      const members = getSheetObjects_('Members');
      const types = getSheetObjects_('MemberTypes');

      const tx = txs.find(t => String(t.tx_id || '').trim() === String(txId || '').trim() && String(t.status || '') === 'Borrowed');
      if (!tx) return { success: false, message: 'ไม่พบรายการยืมที่ต้องการยืมต่อ' };

      const member = members.find(m => String(m.member_id || '').trim() === String(tx.member_id || '').trim()) || {};
      const tObj = types.find(t => String(t.member_type_id || '').trim() === String(member.member_type_id || '').trim()) || { max_renewals: 2, loan_days: 14 };
      const count = Number(tx.renew_count || 0);
      if (count >= Number(tObj.max_renewals || 2)) {
        return { success: false, message: 'ยืมต่อครบจำนวนครั้งสูงสุดแล้ว' };
      }

      const baseDue = new Date((toIsoDate_(tx.due_date) || toIsoDate_(new Date())) + 'T00:00:00');
      const newDue = new Date(baseDue.getTime() + Number(tObj.loan_days || 14) * 86400000);
      txsSh.getRange(tx._rowIndex, 6).setValue(toIsoDate_(newDue));
      txsSh.getRange(tx._rowIndex, 8).setValue(count + 1);

      writeAuditLog_(staffId || 'STAFF', 'RENEW', txId);
      return { success: true, message: `ยืมต่อสำเร็จ กำหนดคืนใหม่ ${toIsoDate_(newDue)}` };
    } catch (err) {
      return { success: false, message: err.message || String(err) };
    }
  });
}

function createReservation(memberId, titleId) {
  return withLock_(function () {
    try {
      const sh = getOrCreateSheet_('Reservations', ['res_id', 'title_id', 'member_id', 'res_date', 'assigned_copy_id', 'status', 'notified_at']);
      const now = new Date();
      const resId = makeUniqueId_('R');
      sh.appendRow([resId, titleId, memberId, toIsoDate_(now), '', 'Waiting', '']);
      return { success: true, message: `จองหนังสือสำเร็จ (รหัสจอง ${resId})` };
    } catch (err) {
      return { success: false, message: err.message || String(err) };
    }
  });
}

// ==========================================
// Fines
// ==========================================
function getFinesData() {
  try {
    const fines = getSheetObjects_('Fines');
    const members = getSheetObjects_('Members');
    const memberMap = {};
    members.forEach(m => { memberMap[String(m.member_id || '').trim()] = String(m.full_name || ''); });

    return {
      success: true,
      fines: fines.map(f => ({
        fine_id: f.fine_id,
        tx_id: f.tx_id,
        member_id: f.member_id,
        member_name: memberMap[String(f.member_id || '').trim()] || f.member_id,
        reason: f.reason,
        amount: Number(f.amount || 0),
        status: f.status,
        note: f.note || '',
        paid_date: toIsoDate_(f.paid_date)
      }))
    };
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

function updateFineStatus(fineId, status, note, staffId) {
  return withLock_(function () {
    try {
      const sh = getOrCreateSheet_('Fines');
      const fines = getSheetObjects_('Fines');
      const found = fines.find(f => String(f.fine_id || '').trim() === String(fineId || '').trim());
      if (!found) return { success: false, message: 'ไม่พบรายการค่าปรับ' };

      sh.getRange(found._rowIndex, 6).setValue(status);
      if (note) sh.getRange(found._rowIndex, 7).setValue(note);
      if (status === 'Paid') sh.getRange(found._rowIndex, 8).setValue(toIsoDate_(new Date()));
      sh.getRange(found._rowIndex, 9).setValue(staffId || 'STAFF');

      writeAuditLog_(staffId || 'STAFF', 'UPDATE_FINE', `${fineId} -> ${status}`);
      return { success: true, message: 'อัปเดตสถานะค่าปรับเรียบร้อย' };
    } catch (err) {
      return { success: false, message: err.message || String(err) };
    }
  });
}

// ==========================================
// Stocktaking
// ==========================================
function getStocktakingSummary(scannedIds) {
  try {
    const set = new Set((scannedIds || []).map(x => String(x || '').trim()).filter(Boolean));
    const copies = getSheetObjects_('Copies');
    const titles = getSheetObjects_('Titles');
    const titleMap = {};
    titles.forEach(t => { titleMap[String(t.title_id || '').trim()] = String(t.title || ''); });

    const matched = [];
    const mismatch = [];
    const missing = [];

    copies.forEach(c => {
      const cid = String(c.copy_id || '').trim();
      const item = { copy_id: cid, title: titleMap[String(c.title_id || '').trim()] || c.title_id, status: c.status };
      const isScanned = set.has(cid);
      if (isScanned && c.status === 'Available') matched.push(item);
      else if (isScanned && c.status !== 'Available') mismatch.push(item);
      else if (!isScanned && c.status === 'Available') missing.push(item);
    });

    return { success: true, matched, mismatch, missing };
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

// ==========================================
// Dashboard
// ==========================================
function getDashboardData() {
  try {
    const titles = getSheetObjects_('Titles');
    const copies = getSheetObjects_('Copies');
    const txs = getSheetObjects_('Transactions');
    const fines = getSheetObjects_('Fines');
    const members = getSheetObjects_('Members');
    const visits = getSheetObjects_('Visits');

    const memberMap = {};
    members.forEach(m => { memberMap[String(m.member_id || '').trim()] = String(m.full_name || ''); });
    const titleMap = {};
    titles.forEach(t => { titleMap[String(t.title_id || '').trim()] = String(t.title || ''); });

    const tz = 'Asia/Bangkok';
    const now = new Date();
    const todayIso = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
    const yearStr = Utilities.formatDate(now, tz, 'yyyy');
    const monthStr = Utilities.formatDate(now, tz, 'yyyy-MM');

    const dayOfWeek = (now.getDay() + 6) % 7;
    const weekStartDate = new Date(now.getTime() - dayOfWeek * 86400000);
    const weekStartIso = Utilities.formatDate(weekStartDate, tz, 'yyyy-MM-dd');

    // จัดกลุ่มรายการเข้า-ออกตามวัน แล้วนับคนซ้ำ (รหัสเดิมหรือชื่อเดิม) ในวันเดียวกันแค่ 1 ครั้ง
    const visitsByDay = {};
    visits.forEach(v => {
      const d = toIsoDate_(v.visit_date);
      if (!d) return;
      if (!visitsByDay[d]) visitsByDay[d] = [];
      visitsByDay[d].push(v);
    });

    let dailyIn = 0, dailyOut = 0, insideNow = 0, weeklyIn = 0, monthlyIn = 0, yearlyIn = 0;
    const visitMonthMap = {};

    Object.keys(visitsByDay).forEach(d => {
      const sum = summarizeDailyVisits_(visitsByDay[d]);
      if (d === todayIso) {
        dailyIn = sum.uniqueIn;
        dailyOut = sum.uniqueOut;
        insideNow = sum.insideNow;
      }
      if (d >= weekStartIso && d <= todayIso) weeklyIn += sum.uniqueIn;
      if (d.indexOf(monthStr) === 0) monthlyIn += sum.uniqueIn;
      if (d.indexOf(yearStr) === 0) yearlyIn += sum.uniqueIn;
      const ym = d.slice(0, 7);
      if (ym) visitMonthMap[ym] = (visitMonthMap[ym] || 0) + sum.uniqueIn;
    });

    const monthlyTrend = Object.keys(visitMonthMap).sort().slice(-6).map(m => ({ month: m, count: visitMonthMap[m] }));

    const overdueList = [];
    const borrowMonthMap = {};
    const popularMap = {};

    txs.forEach(t => {
      const tid = String(t.title_id || '').trim();
      popularMap[tid] = (popularMap[tid] || 0) + 1;
      const bd = toIsoDate_(t.borrow_date).slice(0, 7);
      if (bd) borrowMonthMap[bd] = (borrowMonthMap[bd] || 0) + 1;

      if (String(t.status || '') === 'Borrowed') {
        const due = toIsoDate_(t.due_date);
        if (due && due < todayIso) {
          const days = Math.max(1, Math.round((new Date(todayIso + 'T00:00:00') - new Date(due + 'T00:00:00')) / 86400000));
          overdueList.push({
            tx_id: t.tx_id,
            book_title: titleMap[tid] || tid,
            member_name: memberMap[String(t.member_id || '').trim()] || t.member_id,
            due_date: due,
            overdue_days: days
          });
        }
      }
    });

    const popular = Object.keys(popularMap)
      .map(tid => ({ title: titleMap[tid] || tid, count: popularMap[tid] }))
      .sort((a, b) => b.count - a.count)
      .slice(0, 5);

    const chart = Object.keys(borrowMonthMap).sort().slice(-6).map(m => ({ month: m, count: borrowMonthMap[m] }));
    const unpaidFines = fines.filter(f => String(f.status || '') === 'Unpaid').reduce((s, f) => s + Number(f.amount || 0), 0);

    const visitLogs = visits
      .filter(v => String(v.action || '').toUpperCase() === 'IN')
      .map(v => {
        const mid = String(v.member_id || '').trim();
        let vt = v.visit_time;
        if (Object.prototype.toString.call(vt) === '[object Date]' && !isNaN(vt.getTime())) {
          vt = Utilities.formatDate(vt, tz, 'HH:mm:ss');
        }
        return {
          member_id: mid,
          member_name: String(v.member_name || '').trim() || memberMap[mid] || 'ผู้มาเยือน',
          visit_date: toIsoDate_(v.visit_date),
          visit_time: String(vt || '').trim()
        };
      })
      .filter(v => v.visit_date);

    return {
      success: true,
      stats: {
        total_titles: titles.length,
        total_copies: copies.length,
        available: copies.filter(c => String(c.status || '') === 'Available').length,
        borrowed: copies.filter(c => String(c.status || '') === 'Borrowed').length,
        overdue: overdueList.length,
        unpaid_fines: unpaidFines
      },
      visit_overview: {
        today_date: todayIso,
        daily_in: dailyIn,
        daily_out: dailyOut,
        inside_now: insideNow,
        weekly_in: weeklyIn,
        monthly_in: monthlyIn,
        yearly_in: yearlyIn,
        week_start: weekStartIso,
        month_label: monthStr,
        year_label: yearStr,
        monthly_trend: monthlyTrend
      },
      visit_logs: visitLogs,
      popular,
      overdue_list: overdueList,
      chart
    };
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

// ==========================================
// Settings, Holidays, Staff, Audit & CSV
// ==========================================
function getSettingsAndAdminData() {
  try {
    const holidays = getSheetObjects_('Holidays', ['holiday_date', 'holiday_name']).map(h => ({
      _rowIndex: h._rowIndex,
      holiday_date: toIsoDate_(h.holiday_date),
      holiday_name: h.holiday_name
    }));
    const users = getSheetObjects_('Users').map(u => ({
      user_id: u.user_id, username: u.username, full_name: u.full_name, role: u.role, status: u.status
    }));
    const logs = getSheetObjects_('AuditLogs').slice(-50).reverse();
    return { success: true, holidays, users, logs };
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

function addHoliday(dateStr, name, userId) {
  return withLock_(function () {
    try {
      const iso = toIsoDate_(dateStr);
      const cleanName = String(name || '').trim();
      if (!iso || !cleanName) return { success: false, message: 'กรุณากรอกวันที่และชื่อวันหยุด' };
      const sh = getOrCreateSheet_('Holidays', ['holiday_date', 'holiday_name']);
      sh.appendRow([iso, cleanName]);
      writeAuditLog_(userId || 'STAFF', 'ADD_HOLIDAY', `${iso}: ${cleanName}`);
      return { success: true, message: 'เพิ่มวันหยุดเรียบร้อย' };
    } catch (err) {
      return { success: false, message: err.message || String(err) };
    }
  });
}

function deleteHoliday(rowIndex, userId) {
  return withLock_(function () {
    try {
      const sh = getOrCreateSheet_('Holidays');
      sh.deleteRow(Number(rowIndex));
      writeAuditLog_(userId || 'STAFF', 'DELETE_HOLIDAY', String(rowIndex));
      return { success: true, message: 'ลบวันหยุดเรียบร้อย' };
    } catch (err) {
      return { success: false, message: err.message || String(err) };
    }
  });
}

function addStaffUser(payload, userId) {
  return withLock_(function () {
    try {
      const username = String((payload && payload.username) || '').trim();
      const password = String((payload && payload.password) || '');
      const fullName = String((payload && payload.full_name) || '').trim();
      if (!username || !password) return { success: false, message: 'กรุณากรอก Username และ Password' };

      const sh = getOrCreateSheet_('Users', ['user_id', 'username', 'password_hash', 'full_name', 'role', 'status']);
      const users = getSheetObjects_('Users');
      const dup = users.some(u => String(u.username || '').trim().toLowerCase() === username.toLowerCase());
      if (dup) return { success: false, message: `มีชื่อผู้ใช้ "${username}" อยู่ในระบบแล้ว` };

      const maxNum = users.reduce((acc, u) => {
        const m = String(u.user_id || '').match(/^U(\d+)$/);
        return m ? Math.max(acc, parseInt(m[1], 10)) : acc;
      }, 0);
      const newId = 'U' + ('000' + (maxNum + 1)).slice(-3);

      sh.appendRow([newId, username, hashPassword_(password), fullName || username, (payload && payload.role) || 'Librarian', 'Active']);
      writeAuditLog_(userId || 'STAFF', 'ADD_STAFF', username);
      return { success: true, message: 'เพิ่มบัญชีเจ้าหน้าที่เรียบร้อย' };
    } catch (err) {
      return { success: false, message: err.message || String(err) };
    }
  });
}

function exportReportCSV(sheetName) {
  try {
    const resolvedName = resolveSheetName_(sheetName);
    const sh = getSs_().getSheetByName(resolvedName) || getSs_().getSheetByName(sheetName);
    if (!sh) return { success: false, message: 'ไม่พบชีต ' + resolvedName };
    const values = sh.getDataRange().getValues();
    const csv = '\uFEFF' + values.map(row => row.map(cell => {
      let val = cell;
      if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
        val = toIsoDate_(val);
      }
      const s = String(val === null || val === undefined ? '' : val).replace(/"/g, '""');
      return `"${s}"`;
    }).join(',')).join('\r\n');
    return { success: true, filename: `${resolvedName}_${toIsoDate_(new Date())}.csv`, csv };
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}
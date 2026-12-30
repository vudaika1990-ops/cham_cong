/**
 * =========================================================================
 * HỆ THỐNG QUẢN LÝ CHẤM CÔNG & TÍNH LƯƠNG - GOOGLE APPS SCRIPT BACKEND
 * Cơ sở dữ liệu: Google Sheets (tự động khởi tạo các sheet & dữ liệu mẫu)
 * Kiến trúc: REST JSON API (doPost) cho Cloudflare Pages + Web App fallback
 * =========================================================================
 */

const SHEET_NAMES = {
  EMPLOYEES: 'Employees',
  ATTENDANCE: 'Attendance',
  ADJUSTMENTS: 'Adjustments',
  PAYROLL_LOCKS: 'PayrollLocks',
  USERS: 'Users',
  SETTINGS: 'Settings',
};

const SCHEMA_HEADERS = {
  [SHEET_NAMES.EMPLOYEES]: [
    'id', 'emp_code', 'full_name', 'department', 'position', 'phone',
    'base_salary', 'allowance', 'advance_limit', 'start_date', 'is_active',
    'notes', 'created_at', 'updated_at', 'device_user_id',
  ],
  [SHEET_NAMES.ATTENDANCE]: [
    'id', 'emp_id', 'emp_code', 'emp_name', 'work_date', 'status',
    'work_units', 'overtime_hours', 'late_minutes', 'early_minutes',
    'note', 'recorded_by', 'updated_at',
  ],
  [SHEET_NAMES.ADJUSTMENTS]: [
    'id', 'emp_id', 'emp_code', 'emp_name', 'adj_date', 'month_key',
    'adj_type', 'amount', 'reason', 'recorded_by', 'created_at',
  ],
  [SHEET_NAMES.PAYROLL_LOCKS]: [
    'month_key', 'is_locked', 'locked_by', 'locked_at', 'note',
  ],
  [SHEET_NAMES.USERS]: [
    'id', 'username', 'password', 'full_name', 'role', 'emp_id',
    'is_active', 'created_at',
  ],
  [SHEET_NAMES.SETTINGS]: ['key', 'value'],
};

let _SPREADSHEET_CACHE = null;
let _SHEET_MEM = {};

function doGet() {
  return ContentService
    .createTextOutput(JSON.stringify({
      ok: true,
      app: 'Hệ Thống Quản Lý Chấm Công & Lương',
      version: '1.0.0',
      timestamp: nowIso_(),
    }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const req = JSON.parse(raw);
    const action = String(req.action || '');
    const args = Array.isArray(req.args) ? req.args : [];

    const handlers = {
      loginUser: () => loginUser(args[0], args[1]),
      getInitialAppData: () => getInitialAppData(args[0], args[1]),
      saveEmployee: () => saveEmployee(args[0], args[1]),
      deleteEmployeeById: () => deleteEmployeeById(args[0], args[1]),
      saveAttendanceEntry: () => saveAttendanceEntry(args[0], args[1]),
      saveDailyAttendanceBatch: () => saveDailyAttendanceBatch(args[0], args[1]),
      importDeviceAttendance: () => importDeviceAttendance(args[0], args[1]),
      deleteAttendanceById: () => deleteAttendanceById(args[0], args[1]),
      saveAdjustment: () => saveAdjustment(args[0], args[1]),
      deleteAdjustmentById: () => deleteAdjustmentById(args[0], args[1]),
      togglePayrollLock: () => togglePayrollLock(args[0], args[1]),
      saveSettings: () => saveSettings(args[0], args[1]),
      saveUser: () => saveUser(args[0], args[1]),
      deleteUserById: () => deleteUserById(args[0], args[1]),
      resetToCleanDatabase: () => resetToCleanDatabase(args[0]),
    };

    if (!handlers[action]) {
      throw new Error('Hành động API không hợp lệ: ' + action);
    }

    _SHEET_MEM = {};
    const result = handlers[action]();
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, data: result }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({
        ok: false,
        error: err && err.message ? err.message : String(err),
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ==========================================
// HELPERS & LOCKING
// ==========================================
function getSpreadsheet_() {
  if (_SPREADSHEET_CACHE) return _SPREADSHEET_CACHE;
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('SPREADSHEET_ID');
  let ss = null;
  if (savedId) {
    try {
      ss = SpreadsheetApp.openById(savedId);
    } catch (e) {
      ss = null;
    }
  }
  if (!ss) {
    try {
      ss = SpreadsheetApp.getActiveSpreadsheet();
    } catch (e) {
      ss = null;
    }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('CSDL_ChamCong_Luong');
    props.setProperty('SPREADSHEET_ID', ss.getId());
  } else if (!savedId) {
    props.setProperty('SPREADSHEET_ID', ss.getId());
  }
  _SPREADSHEET_CACHE = ss;
  return ss;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function nowIso_() {
  return Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', "yyyy-MM-dd'T'HH:mm:ss");
}

function todayIso_() {
  return Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd');
}

function currentMonthKey_() {
  return Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM');
}

function ensureSheet_(name) {
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName(name);
  const headers = SCHEMA_HEADERS[name];
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  } else if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  } else if (sh.getLastColumn() < headers.length) {
    const startCol = sh.getLastColumn() + 1;
    const missing = headers.slice(sh.getLastColumn());
    sh.getRange(1, startCol, 1, missing.length).setValues([missing]);
  }
  return sh;
}

function readAll_(name) {
  if (_SHEET_MEM[name]) return _SHEET_MEM[name];
  const sh = ensureSheet_(name);
  const lastRow = sh.getLastRow();
  const headers = SCHEMA_HEADERS[name];
  if (lastRow < 2) {
    _SHEET_MEM[name] = [];
    return [];
  }
  const values = sh.getRange(2, 1, lastRow - 1, headers.length).getValues();
  const rows = values.map((row, idx) => {
    const obj = { _rowIndex: idx + 2 };
    headers.forEach((h, cIdx) => {
      let val = row[cIdx];
      if (val instanceof Date) {
        if (h === 'work_date' || h === 'adj_date' || h === 'start_date') {
          val = Utilities.formatDate(val, 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd');
        } else if (h === 'month_key') {
          val = Utilities.formatDate(val, 'Asia/Ho_Chi_Minh', 'yyyy-MM');
        } else {
          val = Utilities.formatDate(val, 'Asia/Ho_Chi_Minh', "yyyy-MM-dd'T'HH:mm:ss");
        }
      }
      obj[h] = val;
    });
    if (name === SHEET_NAMES.EMPLOYEES) {
      const ph = String(obj.phone !== undefined ? obj.phone : '').trim();
      obj.phone = /^[1-9]\d{8}$/.test(ph) ? ('0' + ph) : ph;
    }
    return obj;
  });
  _SHEET_MEM[name] = rows;
  return rows;
}

function appendObject_(name, obj) {
  const sh = ensureSheet_(name);
  const headers = SCHEMA_HEADERS[name];
  const row = headers.map(h => (obj[h] !== undefined && obj[h] !== null ? obj[h] : ''));
  const nextRow = sh.getLastRow() + 1;
  const phoneIdx = headers.indexOf('phone');
  if (phoneIdx >= 0) {
    sh.getRange(nextRow, phoneIdx + 1).setNumberFormat('@');
  }
  sh.getRange(nextRow, 1, 1, headers.length).setValues([row]);
  delete _SHEET_MEM[name];
}

function updateRowById_(name, idVal, patch, idField) {
  const keyField = idField || 'id';
  const sh = ensureSheet_(name);
  const headers = SCHEMA_HEADERS[name];
  const rows = readAll_(name);
  const target = rows.find(r => String(r[keyField]) === String(idVal));
  if (!target) throw new Error('Không tìm thấy bản ghi #' + idVal + ' trong ' + name);
  const rowValues = headers.map(h => (patch[h] !== undefined ? patch[h] : target[h]));
  const phoneIdx = headers.indexOf('phone');
  if (phoneIdx >= 0) {
    sh.getRange(target._rowIndex, phoneIdx + 1).setNumberFormat('@');
  }
  sh.getRange(target._rowIndex, 1, 1, headers.length).setValues([rowValues]);
  delete _SHEET_MEM[name];
}

function deleteRowsWhere_(name, predicate) {
  const sh = ensureSheet_(name);
  const rows = readAll_(name);
  const toDelete = rows.filter(predicate).sort((a, b) => b._rowIndex - a._rowIndex);
  toDelete.forEach(r => sh.deleteRow(r._rowIndex));
  if (toDelete.length > 0) delete _SHEET_MEM[name];
  return toDelete.length;
}

function nextId_(rows) {
  if (!rows || rows.length === 0) return 1;
  return Math.max(...rows.map(r => Number(r.id) || 0)) + 1;
}

// ==========================================
// SETTINGS & INITIAL SEEDING
// ==========================================
function getSettingsMap_() {
  const rows = readAll_(SHEET_NAMES.SETTINGS);
  const map = {};
  rows.forEach(r => { map[String(r.key)] = String(r.value !== undefined ? r.value : ''); });
  if (!map.company_name) map.company_name = 'Chấm Công & Lương Pro';
  if (!map.standard_work_days || !Number.isFinite(Number(map.standard_work_days))) map.standard_work_days = '26';
  if (!map.work_hours_per_day || !Number.isFinite(Number(map.work_hours_per_day))) map.work_hours_per_day = '8';
  if (!map.overtime_rate || !Number.isFinite(Number(map.overtime_rate))) map.overtime_rate = '1.5';
  if (!map.late_penalty_default || !Number.isFinite(Number(map.late_penalty_default))) map.late_penalty_default = '0';
  if (map.enable_payroll === undefined || map.enable_payroll === '') map.enable_payroll = '0';
  if (!map.shift_start || !/^\d{2}:\d{2}$/.test(map.shift_start)) map.shift_start = '07:30';
  if (!map.shift_end || !/^\d{2}:\d{2}$/.test(map.shift_end)) map.shift_end = '17:00';
  if (!map.grace_minutes || !Number.isFinite(Number(map.grace_minutes))) map.grace_minutes = '5';
  if (!map.ot_threshold_minutes || !Number.isFinite(Number(map.ot_threshold_minutes))) map.ot_threshold_minutes = '30';
  return map;
}

function setSettingValue_(key, value) {
  const sh = ensureSheet_(SHEET_NAMES.SETTINGS);
  const rows = readAll_(SHEET_NAMES.SETTINGS);
  const existing = rows.find(r => String(r.key) === String(key));
  if (existing) {
    const cell = sh.getRange(existing._rowIndex, 2);
    cell.setNumberFormat('@');
    cell.setValue(String(value));
  } else {
    const nextRow = sh.getLastRow() + 1;
    sh.getRange(nextRow, 1, 1, 2).setNumberFormat('@').setValues([[String(key), String(value)]]);
  }
  delete _SHEET_MEM[SHEET_NAMES.SETTINGS];
}

function ensureUsersSeeded_() {
  const cache = CacheService.getScriptCache();
  if (cache.get('cc_users_ok') === '1') return;
  const users = readAll_(SHEET_NAMES.USERS);
  if (users.length === 0) {
    const now = nowIso_();
    appendObject_(SHEET_NAMES.USERS, {
      id: 1,
      username: 'admin',
      password: '123',
      full_name: 'Quản trị viên (Admin)',
      role: 'admin',
      emp_id: '',
      is_active: 1,
      created_at: now,
    });
    appendObject_(SHEET_NAMES.USERS, {
      id: 2,
      username: 'quanly',
      password: '123',
      full_name: 'Quản lý ca',
      role: 'manager',
      emp_id: '',
      is_active: 1,
      created_at: now,
    });
  }
  cache.put('cc_users_ok', '1', 600);
}

function ensureDatabaseInitialized_() {
  const cache = CacheService.getScriptCache();
  if (cache.get('cc_db_ok') === '1') return;
  ensureUsersSeeded_();
  const settings = readAll_(SHEET_NAMES.SETTINGS);
  if (settings.length === 0) {
    setSettingValue_('company_name', 'ĐL Phương Duy — Chấm Công');
    setSettingValue_('standard_work_days', '26');
    setSettingValue_('work_hours_per_day', '8');
    setSettingValue_('overtime_rate', '1.5');
    setSettingValue_('late_penalty_default', '0');
    setSettingValue_('enable_payroll', '0');
    setSettingValue_('sample_seeded', '1');

    // Seed 5 nhân viên mẫu để test ngay
    const now = nowIso_();
    const today = todayIso_();
    const samples = [
      { code: 'NV001', name: 'Nguyễn Văn An', dept: 'Kho & Giao hàng', pos: 'Tài xế giao bia', phone: '0901234501', sal: 10500000, allow: 800000, adv: 3000000 },
      { code: 'NV002', name: 'Trần Minh Tuấn', dept: 'Kho & Giao hàng', pos: 'Phụ xe / Bốc xếp', phone: '0901234502', sal: 8500000, allow: 500000, adv: 2500000 },
      { code: 'NV003', name: 'Lê Thị Thu Hà', dept: 'Kế toán & Bán hàng', pos: 'Kế toán kho', phone: '0901234503', sal: 9500000, allow: 600000, adv: 3000000 },
      { code: 'NV004', name: 'Phạm Hoàng Nam', dept: 'Kho & Giao hàng', pos: 'Thủ kho', phone: '0901234504', sal: 9000000, allow: 500000, adv: 2500000 },
      { code: 'NV005', name: 'Võ Thị Mai', dept: 'Kế toán & Bán hàng', pos: 'Nhân viên bán hàng', phone: '0901234505', sal: 7800000, allow: 400000, adv: 2000000 },
    ];
    samples.forEach((s, idx) => {
      appendObject_(SHEET_NAMES.EMPLOYEES, {
        id: idx + 1,
        emp_code: s.code,
        full_name: s.name,
        department: s.dept,
        position: s.pos,
        phone: s.phone,
        base_salary: s.sal,
        allowance: s.allow,
        advance_limit: s.adv,
        start_date: today,
        is_active: 1,
        notes: 'Dữ liệu mẫu khởi tạo',
        created_at: now,
        updated_at: now,
      });
    });
  }
  cache.put('cc_db_ok', '1', 600);
}

// ==========================================
// AUTHENTICATION & AUTHORIZATION
// ==========================================
function authenticateUser_(auth) {
  ensureUsersSeeded_();
  if (!auth || !auth.username || auth.password === undefined) return null;
  const uname = String(auth.username).trim().toLowerCase();
  const pwd = String(auth.password);
  const users = readAll_(SHEET_NAMES.USERS);
  const found = users.find(u =>
    String(u.username).trim().toLowerCase() === uname &&
    String(u.password) === pwd &&
    Number(u.is_active) === 1
  );
  if (!found) return null;
  return {
    id: Number(found.id),
    username: String(found.username),
    full_name: String(found.full_name || found.username),
    role: String(found.role || 'staff'),
    emp_id: found.emp_id ? Number(found.emp_id) : null,
  };
}

function requireUser_(auth) {
  const user = authenticateUser_(auth);
  if (!user) throw new Error('Phiên đăng nhập không hợp lệ hoặc đã hết hạn.');
  return user;
}

function requireManagerOrAdmin_(auth) {
  const user = requireUser_(auth);
  if (user.role !== 'admin' && user.role !== 'manager') {
    throw new Error('Chỉ Quản trị viên hoặc Quản lý mới có quyền thực hiện thao tác này.');
  }
  return user;
}

function requireAdmin_(auth) {
  const user = requireUser_(auth);
  if (user.role !== 'admin') {
    throw new Error('Chỉ Quản trị viên (Admin) mới có quyền thực hiện thao tác này.');
  }
  return user;
}

function loginUser(username, password) {
  ensureDatabaseInitialized_();
  const user = authenticateUser_({ username, password });
  if (!user) throw new Error('Tên đăng nhập hoặc mật khẩu không đúng.');
  return { user };
}

// ==========================================
// PAYROLL & SUMMARY COMPUTATION
// ==========================================
function statusDefaultUnits_(status) {
  switch (status) {
    case 'full': return 1;
    case 'late': return 1;
    case 'half': return 0.5;
    case 'paid_leave': return 1;
    case 'unpaid_leave': return 0;
    case 'absent': return 0;
    default: return 0;
  }
}

function checkMonthUnlocked_(monthKey, actionDesc) {
  const locks = readAll_(SHEET_NAMES.PAYROLL_LOCKS);
  const lockRow = locks.find(l => String(l.month_key) === String(monthKey));
  if (lockRow && Number(lockRow.is_locked) === 1) {
    throw new Error('Tháng ' + monthKey + ' đã được CHỐT CÔNG & KHÓA SỔ. Không thể ' + actionDesc + '.');
  }
}

function computeMonthlyPayroll_(monthKey, employees, attendanceRows, adjustmentRows, settings) {
  const stdDays = Math.max(1, Number(settings.standard_work_days || 26));
  const hoursPerDay = Math.max(1, Number(settings.work_hours_per_day || 8));
  const otRate = Math.max(1, Number(settings.overtime_rate || 1.5));

  const monthAtt = attendanceRows.filter(a => String(a.work_date || '').startsWith(monthKey));
  const monthAdj = adjustmentRows.filter(a => String(a.month_key || '') === monthKey);

  return employees.map(emp => {
    const eid = Number(emp.id);
    const eAtt = monthAtt.filter(a => Number(a.emp_id) === eid);
    const eAdj = monthAdj.filter(a => Number(a.emp_id) === eid);

    let fullDays = 0;
    let halfDays = 0;
    let paidLeaveDays = 0;
    let unpaidLeaveDays = 0;
    let absentDays = 0;
    let lateCount = 0;
    let totalWorkUnits = 0;
    let totalOtHours = 0;
    let totalLateMinutes = 0;

    eAtt.forEach(a => {
      const st = String(a.status || 'full');
      const units = Number(a.work_units !== undefined && a.work_units !== '' ? a.work_units : statusDefaultUnits_(st));
      totalWorkUnits += units;
      totalOtHours += Number(a.overtime_hours || 0);
      totalLateMinutes += Number(a.late_minutes || 0);
      if (st === 'full') fullDays += 1;
      else if (st === 'half') halfDays += 1;
      else if (st === 'paid_leave') paidLeaveDays += 1;
      else if (st === 'unpaid_leave') unpaidLeaveDays += 1;
      else if (st === 'absent') absentDays += 1;
      else if (st === 'late') lateCount += 1;
    });

    let bonus = 0;
    let extraAllowance = 0;
    let penalty = 0;
    let advance = 0;

    eAdj.forEach(adj => {
      const amt = Math.max(0, Number(adj.amount || 0));
      if (adj.adj_type === 'bonus') bonus += amt;
      else if (adj.adj_type === 'allowance') extraAllowance += amt;
      else if (adj.adj_type === 'penalty') penalty += amt;
      else if (adj.adj_type === 'advance') advance += amt;
    });

    const baseSalary = Math.max(0, Number(emp.base_salary || 0));
    const fixedAllowance = Math.max(0, Number(emp.allowance || 0));
    const dailyWage = baseSalary / stdDays;
    const hourlyWage = dailyWage / hoursPerDay;

    const workSalary = Math.round(dailyWage * totalWorkUnits);
    const otSalary = Math.round(hourlyWage * otRate * totalOtHours);
    const grossSalary = workSalary + otSalary + fixedAllowance + extraAllowance + bonus;
    const netSalary = grossSalary - penalty - advance;

    return {
      emp_id: eid,
      emp_code: String(emp.emp_code),
      full_name: String(emp.full_name),
      department: String(emp.department || ''),
      position: String(emp.position || ''),
      base_salary: baseSalary,
      fixed_allowance: fixedAllowance,
      full_days: fullDays,
      half_days: halfDays,
      paid_leave_days: paidLeaveDays,
      unpaid_leave_days: unpaidLeaveDays,
      absent_days: absentDays,
      late_count: lateCount,
      total_late_minutes: totalLateMinutes,
      total_work_units: Math.round(totalWorkUnits * 100) / 100,
      total_ot_hours: Math.round(totalOtHours * 100) / 100,
      work_salary: workSalary,
      ot_salary: otSalary,
      extra_allowance: extraAllowance,
      bonus,
      penalty,
      advance,
      gross_salary: grossSalary,
      net_salary: netSalary,
    };
  });
}

// ==========================================
// INITIAL BOOTSTRAP PAYLOAD
// ==========================================
function getInitialAppData(auth, monthParam) {
  ensureDatabaseInitialized_();
  const user = authenticateUser_(auth);
  if (!user) return { auth_required: true };

  const monthKey = /^\d{4}-\d{2}$/.test(String(monthParam || '')) ? String(monthParam) : currentMonthKey_();
  const settings = getSettingsMap_();

  let employees = readAll_(SHEET_NAMES.EMPLOYEES)
    .sort((a, b) => String(a.emp_code).localeCompare(String(b.emp_code)));

  let attendance = readAll_(SHEET_NAMES.ATTENDANCE)
    .filter(a => String(a.work_date || '').startsWith(monthKey))
    .sort((a, b) => String(b.work_date).localeCompare(String(a.work_date)) || Number(a.emp_id) - Number(b.emp_id));

  let adjustments = readAll_(SHEET_NAMES.ADJUSTMENTS)
    .filter(a => String(a.month_key || '') === monthKey)
    .sort((a, b) => String(b.adj_date).localeCompare(String(a.adj_date)) || Number(b.id) - Number(a.id));

  if (user.role === 'staff') {
    const targetEmpId = Number(user.emp_id || -1);
    employees = employees.filter(e => Number(e.id) === targetEmpId);
    attendance = attendance.filter(a => Number(a.emp_id) === targetEmpId);
    adjustments = adjustments.filter(a => Number(a.emp_id) === targetEmpId);
  }

  const payroll = computeMonthlyPayroll_(
    monthKey,
    employees.filter(e =>
      Number(e.is_active) === 1 ||
      attendance.some(a => Number(a.emp_id) === Number(e.id)) ||
      adjustments.some(a => Number(a.emp_id) === Number(e.id))
    ),
    attendance,
    adjustments,
    settings
  );

  const lockRow = readAll_(SHEET_NAMES.PAYROLL_LOCKS).find(l => String(l.month_key) === monthKey);
  const isMonthLocked = Boolean(lockRow && Number(lockRow.is_locked) === 1);

  const users = user.role === 'admin'
    ? readAll_(SHEET_NAMES.USERS).map(u => ({
        id: Number(u.id),
        username: u.username,
        full_name: u.full_name,
        role: u.role,
        emp_id: u.emp_id ? Number(u.emp_id) : null,
        is_active: Number(u.is_active),
      }))
    : [];

  return {
    auth_required: false,
    user,
    month_key: monthKey,
    is_month_locked: isMonthLocked,
    settings,
    employees,
    attendance,
    adjustments,
    payroll,
    users,
    server_time: nowIso_(),
  };
}

// ==========================================
// EMPLOYEE CRUD
// ==========================================
function saveEmployee(payload, auth) {
  return withLock_(() => {
    requireManagerOrAdmin_(auth);
    const code = String(payload.emp_code || '').trim().toUpperCase();
    const name = String(payload.full_name || '').trim();
    if (!code) throw new Error('Mã nhân viên không được để trống.');
    if (!name) throw new Error('Họ tên nhân viên không được để trống.');

    const baseSalary = Math.max(0, Number(payload.base_salary || 0));
    const allowance = Math.max(0, Number(payload.allowance || 0));
    const advanceLimit = Math.max(0, Number(payload.advance_limit || 0));
    if (!Number.isFinite(baseSalary) || !Number.isFinite(allowance) || !Number.isFinite(advanceLimit)) {
      throw new Error('Số tiền lương / phụ cấp / hạn mức không hợp lệ.');
    }

    const employees = readAll_(SHEET_NAMES.EMPLOYEES);
    const now = nowIso_();
    const id = payload.id ? Number(payload.id) : null;

    const dup = employees.find(e => String(e.emp_code).toUpperCase() === code && Number(e.id) !== Number(id || 0));
    if (dup) throw new Error('Mã nhân viên "' + code + '" đã tồn tại.');

    if (id) {
      updateRowById_(SHEET_NAMES.EMPLOYEES, id, {
        emp_code: code,
        full_name: name,
        department: String(payload.department || '').trim(),
        position: String(payload.position || '').trim(),
        phone: String(payload.phone || '').trim(),
        base_salary: baseSalary,
        allowance,
        advance_limit: advanceLimit,
        start_date: String(payload.start_date || todayIso_()),
        is_active: payload.is_active !== undefined ? (Number(payload.is_active) ? 1 : 0) : 1,
        notes: String(payload.notes || '').trim(),
        device_user_id: String(payload.device_user_id || '').trim(),
        updated_at: now,
      });
      return { id, message: 'Đã cập nhật hồ sơ nhân viên ' + name };
    }

    const newId = nextId_(employees);
    appendObject_(SHEET_NAMES.EMPLOYEES, {
      id: newId,
      emp_code: code,
      full_name: name,
      department: String(payload.department || '').trim(),
      position: String(payload.position || '').trim(),
      phone: String(payload.phone || '').trim(),
      base_salary: baseSalary,
      allowance,
      advance_limit: advanceLimit,
      start_date: String(payload.start_date || todayIso_()),
      is_active: 1,
      notes: String(payload.notes || '').trim(),
      device_user_id: String(payload.device_user_id || '').trim(),
      created_at: now,
      updated_at: now,
    });
    return { id: newId, message: 'Đã thêm nhân viên ' + name };
  });
}

function deleteEmployeeById(empId, auth) {
  return withLock_(() => {
    requireAdmin_(auth);
    const id = Number(empId);
    const hasAtt = readAll_(SHEET_NAMES.ATTENDANCE).some(a => Number(a.emp_id) === id);
    const hasAdj = readAll_(SHEET_NAMES.ADJUSTMENTS).some(a => Number(a.emp_id) === id);
    if (hasAtt || hasAdj) {
      throw new Error('Nhân viên đã có dữ liệu chấm công hoặc thưởng/phạt. Vui lòng chuyển sang "Ngừng hoạt động" thay vì xóa.');
    }
    const deleted = deleteRowsWhere_(SHEET_NAMES.EMPLOYEES, e => Number(e.id) === id);
    if (!deleted) throw new Error('Không tìm thấy nhân viên cần xóa.');
    return { message: 'Đã xóa nhân viên khỏi danh sách.' };
  });
}

// ==========================================
// ATTENDANCE (QUẢN LÝ CHẤM CÔNG TẬP TRUNG)
// ==========================================
function saveAttendanceEntry(payload, auth) {
  return withLock_(() => {
    const actor = requireManagerOrAdmin_(auth);
    const empId = Number(payload.emp_id);
    const workDate = String(payload.work_date || todayIso_());
    if (!/^\d{4}-\d{2}-\d{2}$/.test(workDate)) throw new Error('Ngày chấm công không hợp lệ.');
    const monthKey = workDate.slice(0, 7);
    checkMonthUnlocked_(monthKey, 'chỉnh sửa chấm công');

    const emp = readAll_(SHEET_NAMES.EMPLOYEES).find(e => Number(e.id) === empId);
    if (!emp) throw new Error('Không tìm thấy nhân viên #' + empId);

    const status = String(payload.status || 'full');
    const validStatuses = ['full', 'half', 'late', 'paid_leave', 'unpaid_leave', 'absent'];
    if (!validStatuses.includes(status)) throw new Error('Trạng thái chấm công không hợp lệ.');

    const workUnits = payload.work_units !== undefined && payload.work_units !== ''
      ? Math.max(0, Math.min(2, Number(payload.work_units)))
      : statusDefaultUnits_(status);
    const otHours = Math.max(0, Math.min(16, Number(payload.overtime_hours || 0)));
    const lateMins = Math.max(0, Math.round(Number(payload.late_minutes || 0)));
    const earlyMins = Math.max(0, Math.round(Number(payload.early_minutes || 0)));

    if (!Number.isFinite(workUnits) || !Number.isFinite(otHours)) {
      throw new Error('Số công hoặc giờ tăng ca không hợp lệ.');
    }

    const allAtt = readAll_(SHEET_NAMES.ATTENDANCE);
    const existing = allAtt.find(a => Number(a.emp_id) === empId && String(a.work_date) === workDate);
    const now = nowIso_();

    if (existing) {
      updateRowById_(SHEET_NAMES.ATTENDANCE, existing.id, {
        emp_code: emp.emp_code,
        emp_name: emp.full_name,
        status,
        work_units: workUnits,
        overtime_hours: otHours,
        late_minutes: lateMins,
        early_minutes: earlyMins,
        note: String(payload.note || '').trim(),
        recorded_by: actor.username,
        updated_at: now,
      });
      return { id: existing.id, message: 'Đã cập nhật chấm công ngày ' + workDate };
    }

    const newId = nextId_(allAtt);
    appendObject_(SHEET_NAMES.ATTENDANCE, {
      id: newId,
      emp_id: empId,
      emp_code: emp.emp_code,
      emp_name: emp.full_name,
      work_date: workDate,
      status,
      work_units: workUnits,
      overtime_hours: otHours,
      late_minutes: lateMins,
      early_minutes: earlyMins,
      note: String(payload.note || '').trim(),
      recorded_by: actor.username,
      updated_at: now,
    });
    return { id: newId, message: 'Đã lưu chấm công ngày ' + workDate };
  });
}

function saveDailyAttendanceBatch(payload, auth) {
  return withLock_(() => {
    const actor = requireManagerOrAdmin_(auth);
    const workDate = String(payload.work_date || todayIso_());
    if (!/^\d{4}-\d{2}-\d{2}$/.test(workDate)) throw new Error('Ngày chấm công không hợp lệ.');
    const monthKey = workDate.slice(0, 7);
    checkMonthUnlocked_(monthKey, 'chấm công hàng loạt');

    const entries = Array.isArray(payload.entries) ? payload.entries : [];
    if (entries.length === 0) throw new Error('Không có dữ liệu chấm công để lưu.');

    const employees = readAll_(SHEET_NAMES.EMPLOYEES);
    const allAtt = readAll_(SHEET_NAMES.ATTENDANCE);
    const sh = ensureSheet_(SHEET_NAMES.ATTENDANCE);
    const headers = SCHEMA_HEADERS[SHEET_NAMES.ATTENDANCE];
    const now = nowIso_();
    let nextId = nextId_(allAtt);
    let updatedCount = 0;
    let createdCount = 0;
    const toAppend = [];

    entries.forEach(item => {
      const empId = Number(item.emp_id);
      const emp = employees.find(e => Number(e.id) === empId);
      if (!emp) return;

      const status = String(item.status || 'full');
      if (!['full', 'half', 'late', 'paid_leave', 'unpaid_leave', 'absent'].includes(status)) return;
      const workUnits = item.work_units !== undefined && item.work_units !== ''
        ? Math.max(0, Math.min(2, Number(item.work_units)))
        : statusDefaultUnits_(status);
      const otHours = Math.max(0, Math.min(16, Number(item.overtime_hours || 0)));
      const lateMins = Math.max(0, Math.round(Number(item.late_minutes || 0)));
      const earlyMins = Math.max(0, Math.round(Number(item.early_minutes || 0)));
      const note = String(item.note || '').trim();

      const existing = allAtt.find(a => Number(a.emp_id) === empId && String(a.work_date) === workDate);
      if (existing) {
        const patch = {
          id: existing.id,
          emp_id: empId,
          emp_code: emp.emp_code,
          emp_name: emp.full_name,
          work_date: workDate,
          status,
          work_units: workUnits,
          overtime_hours: otHours,
          late_minutes: lateMins,
          early_minutes: earlyMins,
          note,
          recorded_by: actor.username,
          updated_at: now,
        };
        sh.getRange(existing._rowIndex, 1, 1, headers.length).setValues([headers.map(h => patch[h])]);
        updatedCount += 1;
      } else {
        const rowObj = {
          id: nextId++,
          emp_id: empId,
          emp_code: emp.emp_code,
          emp_name: emp.full_name,
          work_date: workDate,
          status,
          work_units: workUnits,
          overtime_hours: otHours,
          late_minutes: lateMins,
          early_minutes: earlyMins,
          note,
          recorded_by: actor.username,
          updated_at: now,
        };
        toAppend.push(headers.map(h => rowObj[h]));
        createdCount += 1;
      }
    });

    if (toAppend.length > 0) {
      sh.getRange(sh.getLastRow() + 1, 1, toAppend.length, headers.length).setValues(toAppend);
    }
    delete _SHEET_MEM[SHEET_NAMES.ATTENDANCE];

    return {
      created: createdCount,
      updated: updatedCount,
      message: 'Đã lưu bảng chấm công ngày ' + workDate + ' (' + (createdCount + updatedCount) + ' nhân viên).',
    };
  });
}

function importDeviceAttendance(payload, auth) {
  return withLock_(() => {
    const actor = requireManagerOrAdmin_(auth);
    const rows = Array.isArray(payload && payload.rows) ? payload.rows : [];
    if (rows.length === 0) throw new Error('Không có dữ liệu hợp lệ từ file máy chấm công.');
    const overwrite = Boolean(payload && payload.overwrite_existing);

    const monthKeys = [...new Set(rows.map(r => String(r.work_date || '').slice(0, 7)).filter(m => /^\d{4}-\d{2}$/.test(m)))];
    monthKeys.forEach(mk => checkMonthUnlocked_(mk, 'nhập dữ liệu từ máy chấm công'));

    const employees = readAll_(SHEET_NAMES.EMPLOYEES);
    const allAtt = readAll_(SHEET_NAMES.ATTENDANCE);
    const sh = ensureSheet_(SHEET_NAMES.ATTENDANCE);
    const headers = SCHEMA_HEADERS[SHEET_NAMES.ATTENDANCE];
    const now = nowIso_();
    let nextId = nextId_(allAtt);

    const norm = (s) => String(s || '').trim().toLowerCase();
    const findEmp = (r) => {
      const devId = norm(r.device_id);
      const code = norm(r.emp_code);
      const fname = norm(r.full_name);
      if (devId) {
        const byDev = employees.find(e => norm(e.device_user_id) === devId || norm(e.emp_code) === devId);
        if (byDev) return byDev;
      }
      if (code) {
        const byCode = employees.find(e => norm(e.emp_code) === code || norm(e.device_user_id) === code);
        if (byCode) return byCode;
      }
      if (fname) {
        const byName = employees.find(e => norm(e.full_name) === fname);
        if (byName) return byName;
      }
      return null;
    };

    let created = 0, updated = 0, skipped = 0, unmatched = 0;
    const toAppend = [];

    rows.forEach(item => {
      const workDate = String(item.work_date || '');
      if (!/^\d{4}-\d{2}-\d{2}$/.test(workDate)) return;
      const emp = findEmp(item);
      if (!emp) { unmatched += 1; return; }

      const status = ['full', 'half', 'late', 'paid_leave', 'unpaid_leave', 'absent'].includes(String(item.status))
        ? String(item.status) : 'full';
      const workUnits = item.work_units !== undefined && item.work_units !== ''
        ? Math.max(0, Math.min(2, Number(item.work_units)))
        : statusDefaultUnits_(status);
      const otHours = Math.max(0, Math.min(16, Number(item.overtime_hours || 0)));
      const lateMins = Math.max(0, Math.round(Number(item.late_minutes || 0)));
      const note = String(item.note || '').trim();

      const existing = allAtt.find(a => Number(a.emp_id) === Number(emp.id) && String(a.work_date) === workDate);
      if (existing) {
        if (!overwrite) { skipped += 1; return; }
        const patch = {
          id: existing.id,
          emp_id: Number(emp.id),
          emp_code: emp.emp_code,
          emp_name: emp.full_name,
          work_date: workDate,
          status,
          work_units: workUnits,
          overtime_hours: otHours,
          late_minutes: lateMins,
          early_minutes: 0,
          note,
          recorded_by: actor.username + ' (MCC)',
          updated_at: now,
        };
        sh.getRange(existing._rowIndex, 1, 1, headers.length).setValues([headers.map(h => patch[h])]);
        updated += 1;
      } else {
        const rowObj = {
          id: nextId++,
          emp_id: Number(emp.id),
          emp_code: emp.emp_code,
          emp_name: emp.full_name,
          work_date: workDate,
          status,
          work_units: workUnits,
          overtime_hours: otHours,
          late_minutes: lateMins,
          early_minutes: 0,
          note,
          recorded_by: actor.username + ' (MCC)',
          updated_at: now,
        };
        toAppend.push(headers.map(h => rowObj[h]));
        created += 1;
      }
    });

    if (toAppend.length > 0) {
      sh.getRange(sh.getLastRow() + 1, 1, toAppend.length, headers.length).setValues(toAppend);
    }
    delete _SHEET_MEM[SHEET_NAMES.ATTENDANCE];

    return {
      created,
      updated,
      skipped,
      unmatched,
      message: 'Đã nhập từ máy chấm công: +' + created + ' mới, ' + updated + ' cập nhật' + (skipped ? ', ' + skipped + ' bỏ qua (đã có)' : '') + (unmatched ? ', ' + unmatched + ' chưa khớp NV' : '') + '.',
    };
  });
}

function deleteAttendanceById(attId, auth) {
  return withLock_(() => {
    requireManagerOrAdmin_(auth);
    const id = Number(attId);
    const target = readAll_(SHEET_NAMES.ATTENDANCE).find(a => Number(a.id) === id);
    if (!target) throw new Error('Không tìm thấy dòng chấm công.');
    checkMonthUnlocked_(String(target.work_date || '').slice(0, 7), 'xóa chấm công');
    deleteRowsWhere_(SHEET_NAMES.ATTENDANCE, a => Number(a.id) === id);
    return { message: 'Đã xóa bản ghi chấm công.' };
  });
}

// ==========================================
// ADJUSTMENTS (THƯỞNG / PHẠT / TẠM ỨNG / PHỤ CẤP)
// ==========================================
function saveAdjustment(payload, auth) {
  return withLock_(() => {
    const actor = requireManagerOrAdmin_(auth);
    const empId = Number(payload.emp_id);
    const emp = readAll_(SHEET_NAMES.EMPLOYEES).find(e => Number(e.id) === empId);
    if (!emp) throw new Error('Vui lòng chọn nhân viên hợp lệ.');

    const adjDate = String(payload.adj_date || todayIso_());
    if (!/^\d{4}-\d{2}-\d{2}$/.test(adjDate)) throw new Error('Ngày phát sinh không hợp lệ.');
    const monthKey = String(payload.month_key || adjDate.slice(0, 7));
    checkMonthUnlocked_(monthKey, 'thêm hoặc sửa thưởng/phạt/tạm ứng');

    const adjType = String(payload.adj_type || 'bonus');
    if (!['bonus', 'penalty', 'advance', 'allowance'].includes(adjType)) {
      throw new Error('Loại điều chỉnh lương không hợp lệ.');
    }

    const amount = Math.round(Number(payload.amount || 0));
    if (!Number.isFinite(amount) || amount <= 0) {
      throw new Error('Số tiền phải lớn hơn 0.');
    }

    const allAdj = readAll_(SHEET_NAMES.ADJUSTMENTS);
    const id = payload.id ? Number(payload.id) : null;

    if (adjType === 'advance' && Number(emp.advance_limit || 0) > 0) {
      const existingAdvance = allAdj
        .filter(a => Number(a.emp_id) === empId && String(a.month_key) === monthKey && a.adj_type === 'advance' && Number(a.id) !== Number(id || 0))
        .reduce((s, a) => s + Number(a.amount || 0), 0);
      if (existingAdvance + amount > Number(emp.advance_limit)) {
        throw new Error('Vượt hạn mức tạm ứng tháng của ' + emp.full_name + ' (Hạn mức: ' + emp.advance_limit.toLocaleString('vi-VN') + ' đ).');
      }
    }

    if (id) {
      updateRowById_(SHEET_NAMES.ADJUSTMENTS, id, {
        emp_id: empId,
        emp_code: emp.emp_code,
        emp_name: emp.full_name,
        adj_date: adjDate,
        month_key: monthKey,
        adj_type: adjType,
        amount,
        reason: String(payload.reason || '').trim(),
        recorded_by: actor.username,
      });
      return { id, message: 'Đã cập nhật khoản điều chỉnh lương.' };
    }

    const newId = nextId_(allAdj);
    appendObject_(SHEET_NAMES.ADJUSTMENTS, {
      id: newId,
      emp_id: empId,
      emp_code: emp.emp_code,
      emp_name: emp.full_name,
      adj_date: adjDate,
      month_key: monthKey,
      adj_type: adjType,
      amount,
      reason: String(payload.reason || '').trim(),
      recorded_by: actor.username,
      created_at: nowIso_(),
    });
    return { id: newId, message: 'Đã lưu khoản điều chỉnh lương.' };
  });
}

function deleteAdjustmentById(adjId, auth) {
  return withLock_(() => {
    requireManagerOrAdmin_(auth);
    const id = Number(adjId);
    const target = readAll_(SHEET_NAMES.ADJUSTMENTS).find(a => Number(a.id) === id);
    if (!target) throw new Error('Không tìm thấy khoản điều chỉnh.');
    checkMonthUnlocked_(String(target.month_key || ''), 'xóa khoản điều chỉnh lương');
    deleteRowsWhere_(SHEET_NAMES.ADJUSTMENTS, a => Number(a.id) === id);
    return { message: 'Đã xóa khoản điều chỉnh lương.' };
  });
}

// ==========================================
// PAYROLL LOCK, SETTINGS, USERS & RESET
// ==========================================
function togglePayrollLock(payload, auth) {
  return withLock_(() => {
    const admin = requireAdmin_(auth);
    const monthKey = String(payload.month_key || currentMonthKey_());
    const lock = payload.is_locked ? 1 : 0;
    const locks = readAll_(SHEET_NAMES.PAYROLL_LOCKS);
    const existing = locks.find(l => String(l.month_key) === monthKey);
    const now = nowIso_();

    if (existing) {
      updateRowById_(SHEET_NAMES.PAYROLL_LOCKS, monthKey, {
        is_locked: lock,
        locked_by: admin.username,
        locked_at: now,
        note: String(payload.note || ''),
      }, 'month_key');
    } else {
      appendObject_(SHEET_NAMES.PAYROLL_LOCKS, {
        month_key: monthKey,
        is_locked: lock,
        locked_by: admin.username,
        locked_at: now,
        note: String(payload.note || ''),
      });
    }
    return {
      is_locked: Boolean(lock),
      message: lock ? 'Đã CHỐT CÔNG & KHÓA SỔ tháng ' + monthKey : 'Đã mở khóa bảng công tháng ' + monthKey,
    };
  });
}

function saveSettings(payload, auth) {
  return withLock_(() => {
    requireAdmin_(auth);
    if (payload.company_name !== undefined) setSettingValue_('company_name', String(payload.company_name).trim() || 'ĐL Phương Duy — Chấm Công');
    if (payload.standard_work_days !== undefined) {
      const d = Math.max(1, Math.min(31, Number(payload.standard_work_days || 26)));
      setSettingValue_('standard_work_days', String(d));
    }
    if (payload.work_hours_per_day !== undefined) {
      const h = Math.max(1, Math.min(24, Number(payload.work_hours_per_day || 8)));
      setSettingValue_('work_hours_per_day', String(h));
    }
    if (payload.overtime_rate !== undefined) {
      const r = Math.max(1, Math.min(5, Number(payload.overtime_rate || 1.5)));
      setSettingValue_('overtime_rate', String(r));
    }
    if (payload.late_penalty_default !== undefined) {
      const p = Math.max(0, Number(payload.late_penalty_default || 0));
      setSettingValue_('late_penalty_default', String(p));
    }
    if (payload.enable_payroll !== undefined) {
      setSettingValue_('enable_payroll', payload.enable_payroll ? '1' : '0');
    }
    if (payload.shift_start !== undefined && /^\d{2}:\d{2}$/.test(String(payload.shift_start).trim())) {
      setSettingValue_('shift_start', String(payload.shift_start).trim());
    }
    if (payload.shift_end !== undefined && /^\d{2}:\d{2}$/.test(String(payload.shift_end).trim())) {
      setSettingValue_('shift_end', String(payload.shift_end).trim());
    }
    if (payload.grace_minutes !== undefined) {
      setSettingValue_('grace_minutes', String(Math.max(0, Math.min(120, Math.round(Number(payload.grace_minutes || 0))))));
    }
    if (payload.ot_threshold_minutes !== undefined) {
      setSettingValue_('ot_threshold_minutes', String(Math.max(0, Math.min(240, Math.round(Number(payload.ot_threshold_minutes || 0))))));
    }
    return { settings: getSettingsMap_(), message: 'Đã lưu cấu hình chấm công!' };
  });
}

function saveUser(payload, auth) {
  return withLock_(() => {
    const currentAdmin = requireAdmin_(auth);
    const uname = String(payload.username || '').trim().toLowerCase();
    const fullName = String(payload.full_name || '').trim();
    const role = ['admin', 'manager', 'staff'].includes(payload.role) ? payload.role : 'manager';
    if (!uname) throw new Error('Tên đăng nhập không được để trống.');

    const users = readAll_(SHEET_NAMES.USERS);
    const id = payload.id ? Number(payload.id) : null;
    const dup = users.find(u => String(u.username).toLowerCase() === uname && Number(u.id) !== Number(id || 0));
    if (dup) throw new Error('Tên đăng nhập "' + uname + '" đã tồn tại.');

    if (id) {
      const existing = users.find(u => Number(u.id) === id);
      if (!existing) throw new Error('Không tìm thấy tài khoản.');
      if (Number(currentAdmin.id) === id && role !== 'admin') {
        throw new Error('Không thể tự hạ quyền tài khoản Admin đang đăng nhập.');
      }
      updateRowById_(SHEET_NAMES.USERS, id, {
        username: uname,
        password: payload.password ? String(payload.password) : existing.password,
        full_name: fullName || uname,
        role,
        emp_id: payload.emp_id ? Number(payload.emp_id) : '',
        is_active: payload.is_active !== undefined ? (Number(payload.is_active) ? 1 : 0) : 1,
      });
      return { id, message: 'Đã cập nhật tài khoản ' + uname };
    }

    if (!payload.password) throw new Error('Vui lòng nhập mật khẩu cho tài khoản mới.');
    const newId = nextId_(users);
    appendObject_(SHEET_NAMES.USERS, {
      id: newId,
      username: uname,
      password: String(payload.password),
      full_name: fullName || uname,
      role,
      emp_id: payload.emp_id ? Number(payload.emp_id) : '',
      is_active: 1,
      created_at: nowIso_(),
    });
    return { id: newId, message: 'Đã tạo tài khoản ' + uname };
  });
}

function deleteUserById(userId, auth) {
  return withLock_(() => {
    const admin = requireAdmin_(auth);
    const id = Number(userId);
    if (Number(admin.id) === id) throw new Error('Không thể tự xóa tài khoản Admin đang đăng nhập.');
    const deleted = deleteRowsWhere_(SHEET_NAMES.USERS, u => Number(u.id) === id);
    if (!deleted) throw new Error('Không tìm thấy tài khoản cần xóa.');
    return { message: 'Đã xóa tài khoản.' };
  });
}

function resetToCleanDatabase(options) {
  return withLock_(() => {
    const admin = requireAdmin_(options && options.auth ? options.auth : null);
    const confirmPassword = String(options && options.confirm_password !== undefined ? options.confirm_password : '');
    const userRow = readAll_(SHEET_NAMES.USERS).find(u => Number(u.id) === Number(admin.id));
    if (!confirmPassword || !userRow || confirmPassword !== String(userRow.password || '')) {
      throw new Error('Mật khẩu xác thực không đúng. Vui lòng nhập đúng mật khẩu Admin!');
    }

    const ss = getSpreadsheet_();
    const backupName = ss.getName() + '_Backup_' + Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyyMMdd_HHmmss');
    try {
      DriveApp.getFileById(ss.getId()).makeCopy(backupName);
    } catch (e) {}

    const clearSheet = (name) => {
      const sh = ensureSheet_(name);
      if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
    };

    clearSheet(SHEET_NAMES.ATTENDANCE);
    clearSheet(SHEET_NAMES.ADJUSTMENTS);
    clearSheet(SHEET_NAMES.PAYROLL_LOCKS);
    if (!options.keep_employees) {
      clearSheet(SHEET_NAMES.EMPLOYEES);
    }

    _SHEET_MEM = {};
    try {
      CacheService.getScriptCache().removeAll(['cc_db_ok', 'cc_users_ok']);
    } catch (e) {}
    return { message: 'Đã làm sạch dữ liệu chấm công & lương thành công!' };
  });
}

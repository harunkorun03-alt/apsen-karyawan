/**
 * ATTENDX PRO TERMINAL — BACKEND GOOGLE APPS SCRIPT (FIXED SAVE & EDIT)
 * Database: Google Sheets (Auto-Setup & Text-Safe Formatting)
 * Email: Gmail / MailApp Otomatis
 */

const PROP_SHEET_ID = 'ATTENDX_SPREADSHEET_ID';

function doGet(e) {
  ensureDatabaseReady();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('AttendX Pro Terminal — Sistem Absensi Digital')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// =========================================================================
// 1. INISIALISASI & KONEKSI DATABASE GOOGLE SHEETS
// =========================================================================
function getAppSpreadsheet() {
  const props = PropertiesService.getScriptProperties();
  let ssId = props.getProperty(PROP_SHEET_ID);
  let ss = null;

  if (ssId) {
    try {
      ss = SpreadsheetApp.openById(ssId);
    } catch (err) {
      ss = null;
    }
  }

  if (!ss) {
    try {
      ss = SpreadsheetApp.getActiveSpreadsheet();
    } catch (err) {
      ss = null;
    }
  }

  if (!ss) {
    ss = SpreadsheetApp.create('Database_AttendX_Pro_Terminal');
    props.setProperty(PROP_SHEET_ID, ss.getId());
  } else if (!ssId) {
    props.setProperty(PROP_SHEET_ID, ss.getId());
  }

  return ss;
}

function ensureDatabaseReady() {
  const ss = getAppSpreadsheet();

  // 1. Sheet Users
  let userSheet = ss.getSheetByName('Users');
  if (!userSheet) {
    userSheet = ss.insertSheet('Users');
    writeRowsAsText(userSheet, 1, [
      ['Username', 'Password', 'NamaLengkap', 'Role', 'Aktif'],
      ['admin', 'admin123', 'Administrator HRD', 'ADMIN', 'YA'],
      ['satpam', 'pos123', 'Petugas Pos Utama', 'OPERATOR', 'YA']
    ]);
    styleHeaderRow(userSheet, 5);
  }

  // 2. Sheet Employees
  let empSheet = ss.getSheetByName('Employees');
  if (!empSheet) {
    empSheet = ss.insertSheet('Employees');
    writeRowsAsText(empSheet, 1, [
      ['NIP', 'Nama', 'Jabatan', 'Departemen', 'ShiftDefault', 'Email'],
      ['EMP-001', 'Budi Santoso', 'Operator Produksi', 'Manufaktur', 'S1', 'budi.santoso@gmail.com'],
      ['EMP-002', 'Siti Rahmawati', 'Quality Control', 'QC & Lab', 'S2', 'siti.rahma@gmail.com'],
      ['EMP-003', 'Ahmad Fauzi', 'Kepala Regu Malam', 'Logistik', 'S3', 'ahmad.fauzi@gmail.com'],
      ['EMP-004', 'Dewi Lestari', 'Staff Administrasi', 'HR & Umum', 'S4', 'dewi.lestari@gmail.com']
    ]);
    styleHeaderRow(empSheet, 6);
  }

  // 3. Sheet Attendance
  let attSheet = ss.getSheetByName('Attendance');
  if (!attSheet) {
    attSheet = ss.insertSheet('Attendance');
    writeRowsAsText(attSheet, 1, [
      ['ID', 'Tanggal', 'NIP', 'Nama', 'Jabatan', 'Email', 'ShiftCode', 'JamMasuk', 'JamPulang', 'Status', 'TelatMenit']
    ]);
    styleHeaderRow(attSheet, 11);
  }

  // 4. Sheet Settings
  let setSheet = ss.getSheetByName('Settings');
  if (!setSheet) {
    setSheet = ss.insertSheet('Settings');
    const defaultShifts = {
      S1: { code: 'S1', name: 'Shift 1 (Pagi)', start: '07:00', end: '15:00', tolerance: 10, color: 'blue' },
      S2: { code: 'S2', name: 'Shift 2 (Siang)', start: '15:00', end: '23:00', tolerance: 10, color: 'amber' },
      S3: { code: 'S3', name: 'Shift 3 (Malam)', start: '23:00', end: '07:00', tolerance: 10, color: 'purple' },
      S4: { code: 'S4', name: 'Shift 4 (Reguler)', start: '08:00', end: '17:00', tolerance: 15, color: 'emerald' }
    };
    writeRowsAsText(setSheet, 1, [
      ['Key', 'Value'],
      ['companyName', 'PT Maju Nusantara Sejahtera'],
      ['hrdEmail', Session.getActiveUser().getEmail() || 'hrd.personalia@gmail.com'],
      ['shifts', JSON.stringify(defaultShifts)]
    ]);
    styleHeaderRow(setSheet, 2);
  }

  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > 1 && defaultSheet.getLastRow() === 0) {
    ss.deleteSheet(defaultSheet);
  }

  return ss;
}

/**
 * Menulis baris ke Google Sheets sebagai Plain Text (@) agar jam/tanggal/NIP tidak terkonversi otomatis
 */
function writeRowsAsText(sheet, startRow, rows2D) {
  if (!rows2D || rows2D.length === 0) return;
  const numRows = rows2D.length;
  const numCols = rows2D[0].length;
  const stringRows = rows2D.map(r => r.map(cell => (cell === null || cell === undefined) ? '' : String(cell)));
  const range = sheet.getRange(startRow, 1, numRows, numCols);
  range.setNumberFormat('@');
  range.setValues(stringRows);
}

function styleHeaderRow(sheet, numCols) {
  const range = sheet.getRange(1, 1, 1, numCols);
  range.setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
  sheet.setFrozenRows(1);
}

// =========================================================================
// 2. AUTENTIKASI LOGIN & MANAJEMEN AKUN (SIMPAN & EDIT)
// =========================================================================
function loginUser(username, password) {
  try {
    const ss = ensureDatabaseReady();
    const rows = ss.getSheetByName('Users').getDataRange().getDisplayValues();
    const cleanUser = String(username || '').trim().toLowerCase();
    const cleanPass = String(password || '').trim();

    for (let i = 1; i < rows.length; i++) {
      const rowUser = String(rows[i][0]).trim().toLowerCase();
      const rowPass = String(rows[i][1]).trim();
      const rowName = String(rows[i][2]).trim();
      const rowRole = String(rows[i][3]).trim().toUpperCase();
      const rowActive = String(rows[i][4]).trim().toUpperCase();

      if (rowUser === cleanUser && rowPass === cleanPass) {
        if (rowActive !== 'YA') {
          return { success: false, message: 'Akun ini dinonaktifkan oleh Admin HRD.' };
        }
        return {
          success: true,
          user: {
            username: String(rows[i][0]).trim(),
            name: rowName,
            role: rowRole
          }
        };
      }
    }
    return { success: false, message: 'Username atau Password salah!' };
  } catch (e) {
    return { success: false, message: 'Terjadi kesalahan server: ' + e.message };
  }
}

function getUsersList(ss) {
  const db = ss || ensureDatabaseReady();
  const rows = db.getSheetByName('Users').getDataRange().getDisplayValues();
  const list = [];
  for (let i = 1; i < rows.length; i++) {
    if (!rows[i][0]) continue;
    list.push({
      username: String(rows[i][0]).trim(),
      name: String(rows[i][2]).trim(),
      role: String(rows[i][3]).trim().toUpperCase(),
      active: String(rows[i][4]).trim().toUpperCase()
    });
  }
  return list;
}

function saveUserAccount(userObj) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = ensureDatabaseReady();
    const sheet = ss.getSheetByName('Users');
    const rows = sheet.getDataRange().getDisplayValues();

    const uname = String(userObj.username || '').trim();
    const newPass = String(userObj.password || '').trim();
    const fullName = String(userObj.name || uname).trim();
    const role = String(userObj.role || 'OPERATOR').trim().toUpperCase();
    const isEdit = Boolean(userObj.isEdit);

    if (!uname) {
      return { success: false, message: 'Username wajib diisi.' };
    }

    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).trim().toLowerCase() === uname.toLowerCase()) {
        if (!isEdit) {
          return { success: false, message: 'Username "' + uname + '" sudah digunakan! Klik Edit pada tabel untuk mengubah akun ini.' };
        }
        const finalPass = newPass ? newPass : String(rows[i][1]).trim();
        writeRowsAsText(sheet, i + 1, [[uname, finalPass, fullName, role, 'YA']]);
        return { success: true, message: 'Perubahan akun "' + uname + '" berhasil disimpan.', users: getUsersList(ss) };
      }
    }

    if (!newPass) {
      return { success: false, message: 'Password wajib diisi untuk akun baru.' };
    }

    writeRowsAsText(sheet, sheet.getLastRow() + 1, [[uname, newPass, fullName, role, 'YA']]);
    return { success: true, message: 'Akun baru "' + uname + '" berhasil disimpan.', users: getUsersList(ss) };
  } catch (err) {
    return { success: false, message: 'Gagal menyimpan akun: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

function deleteUserAccount(username) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = ensureDatabaseReady();
    const sheet = ss.getSheetByName('Users');
    const rows = sheet.getDataRange().getDisplayValues();

    let adminCount = 0;
    let targetRow = -1;
    let targetRole = '';

    for (let i = 1; i < rows.length; i++) {
      const rRole = String(rows[i][3]).trim().toUpperCase();
      if (rRole === 'ADMIN') adminCount++;
      if (String(rows[i][0]).trim().toLowerCase() === String(username).trim().toLowerCase()) {
        targetRow = i + 1;
        targetRole = rRole;
      }
    }

    if (targetRow === -1) return { success: false, message: 'Akun tidak ditemukan.' };
    if (targetRole === 'ADMIN' && adminCount <= 1) {
      return { success: false, message: 'Minimal harus tersisa 1 akun ADMIN aktif!' };
    }

    sheet.deleteRow(targetRow);
    return { success: true, message: 'Akun berhasil dihapus.', users: getUsersList(ss) };
  } finally {
    lock.releaseLock();
  }
}

// =========================================================================
// 3. PENGAMBILAN DATA & PENGATURAN (SIMPAN PENGATURAN)
// =========================================================================
function getSettingsFromSheet(ss) {
  const db = ss || ensureDatabaseReady();
  const setRows = db.getSheetByName('Settings').getDataRange().getDisplayValues();
  const settings = {
    companyName: 'PT Maju Nusantara Sejahtera',
    hrdEmail: 'hrd.personalia@gmail.com',
    spreadsheetUrl: db.getUrl(),
    shifts: {
      S1: { code: 'S1', name: 'Shift 1 (Pagi)', start: '07:00', end: '15:00', tolerance: 10, color: 'blue' },
      S2: { code: 'S2', name: 'Shift 2 (Siang)', start: '15:00', end: '23:00', tolerance: 10, color: 'amber' },
      S3: { code: 'S3', name: 'Shift 3 (Malam)', start: '23:00', end: '07:00', tolerance: 10, color: 'purple' },
      S4: { code: 'S4', name: 'Shift 4 (Reguler)', start: '08:00', end: '17:00', tolerance: 15, color: 'emerald' }
    }
  };
  for (let i = 1; i < setRows.length; i++) {
    const k = String(setRows[i][0]).trim();
    const v = String(setRows[i][1]).trim();
    if (k === 'companyName' && v) settings.companyName = v;
    if (k === 'hrdEmail' && v) settings.hrdEmail = v;
    if (k === 'shifts' && v) {
      try { settings.shifts = JSON.parse(v); } catch (e) {}
    }
  }
  return settings;
}

function getEmployeesFromSheet(ss) {
  const db = ss || ensureDatabaseReady();
  const empRows = db.getSheetByName('Employees').getDataRange().getDisplayValues();
  const employees = [];
  for (let i = 1; i < empRows.length; i++) {
    if (!empRows[i][0]) continue;
    employees.push({
      id: String(empRows[i][0]).trim(),
      name: String(empRows[i][1]).trim(),
      role: String(empRows[i][2]).trim(),
      dept: String(empRows[i][3]).trim(),
      shift: String(empRows[i][4]).trim() || 'S1',
      email: String(empRows[i][5]).trim()
    });
  }
  return employees;
}

function getAttendanceFromSheet(ss) {
  const db = ss || ensureDatabaseReady();
  const attRows = db.getSheetByName('Attendance').getDataRange().getDisplayValues();
  const attendanceRecords = [];
  for (let i = 1; i < attRows.length; i++) {
    if (!attRows[i][0]) continue;
    attendanceRecords.push({
      id: String(attRows[i][0]).trim(),
      date: String(attRows[i][1]).trim(),
      empId: String(attRows[i][2]).trim(),
      empName: String(attRows[i][3]).trim(),
      empRole: String(attRows[i][4]).trim(),
      empEmail: String(attRows[i][5]).trim(),
      shiftCode: String(attRows[i][6]).trim(),
      timeIn: String(attRows[i][7]).trim(),
      timeOut: String(attRows[i][8]).trim(),
      status: String(attRows[i][9]).trim(),
      lateMinutes: Number(attRows[i][10]) || 0
    });
  }
  attendanceRecords.reverse();
  return attendanceRecords;
}

function getInitialData() {
  const ss = ensureDatabaseReady();
  return {
    settings: getSettingsFromSheet(ss),
    employees: getEmployeesFromSheet(ss),
    attendanceRecords: getAttendanceFromSheet(ss),
    users: getUsersList(ss)
  };
}

function saveSystemSettings(newSettings) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = ensureDatabaseReady();
    const sheet = ss.getSheetByName('Settings');
    sheet.clearContents();
    writeRowsAsText(sheet, 1, [
      ['Key', 'Value'],
      ['companyName', String(newSettings.companyName || '').trim()],
      ['hrdEmail', String(newSettings.hrdEmail || '').trim()],
      ['shifts', JSON.stringify(newSettings.shifts)]
    ]);
    styleHeaderRow(sheet, 2);
    return { success: true, settings: getSettingsFromSheet(ss) };
  } catch (err) {
    return { success: false, message: 'Gagal menyimpan pengaturan: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

// =========================================================================
// 4. PROSES SCAN ABSENSI (TERMASUK SHIFT 3 LINTAS TENGAH MALAM)
// =========================================================================
function recordAttendanceScan(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const ss = ensureDatabaseReady();
    const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
    const settings = getSettingsFromSheet(ss);
    const employees = getEmployeesFromSheet(ss);
    const scannedCode = String(payload.scannedCode || '').trim();

    const emp = employees.find(e => e.id.toLowerCase() === scannedCode.toLowerCase());
    if (!emp) {
      return { success: false, message: 'Kartu / NIP "' + scannedCode + '" tidak terdaftar di database!' };
    }

    const now = new Date();
    const dateStr = payload.dateStr || Utilities.formatDate(now, tz, 'yyyy-MM-dd');
    const timeStr = Utilities.formatDate(now, tz, 'HH:mm:ss');
    const currentHHMM = timeStr.slice(0, 5);

    const parts = dateStr.split('-').map(Number);
    const prevDateObj = new Date(parts[0], parts[1] - 1, parts[2] - 1);
    const yesterdayStr = Utilities.formatDate(prevDateObj, tz, 'yyyy-MM-dd');

    let shiftCode = emp.shift || 'S1';
    if (payload.overrideShift === 'TIME_AUTO') {
      const mins = now.getHours() * 60 + now.getMinutes();
      if (mins >= 360 && mins <= 870) shiftCode = 'S1';
      else if (mins > 870 && mins <= 1350) shiftCode = 'S2';
      else shiftCode = 'S3';
    } else if (payload.overrideShift && payload.overrideShift !== 'AUTO') {
      shiftCode = payload.overrideShift;
    }

    const shiftCfg = settings.shifts[shiftCode] || settings.shifts.S1;
    const attSheet = ss.getSheetByName('Attendance');
    const attRows = attSheet.getDataRange().getDisplayValues();

    let matchedRowIndex = -1;
    let matchedRecord = null;

    for (let i = attRows.length - 1; i >= 1; i--) {
      const rDate = String(attRows[i][1]).trim();
      const rEmpId = String(attRows[i][2]).trim();
      const rShift = String(attRows[i][6]).trim();
      const rTimeOut = String(attRows[i][8]).trim();

      if (rEmpId.toLowerCase() === emp.id.toLowerCase() && !rTimeOut) {
        if (rDate === dateStr && rShift === shiftCode) {
          matchedRowIndex = i + 1;
          matchedRecord = rowToAttendanceObj(attRows[i]);
          break;
        }
        if (rDate === yesterdayStr && rShift === 'S3') {
          matchedRowIndex = i + 1;
          matchedRecord = rowToAttendanceObj(attRows[i]);
          break;
        }
      }
    }

    if (matchedRowIndex !== -1 && matchedRecord) {
      const cell = attSheet.getRange(matchedRowIndex, 9);
      cell.setNumberFormat('@');
      cell.setValue(timeStr);
      matchedRecord.timeOut = timeStr;
      return {
        success: true,
        actionLabel: 'ABSEN PULANG',
        record: matchedRecord,
        attendanceRecords: getAttendanceFromSheet(ss)
      };
    } else {
      const lateMins = calculateLateMinutesServer(currentHHMM, shiftCfg.start, shiftCfg.tolerance);
      const statusText = lateMins > 0 ? 'Terlambat' : 'Tepat Waktu';
      const newRec = {
        id: 'REC-' + now.getTime(),
        date: dateStr,
        empId: emp.id,
        empName: emp.name,
        empRole: emp.role + ' • ' + emp.dept,
        empEmail: emp.email,
        shiftCode: shiftCode,
        timeIn: timeStr,
        timeOut: '',
        status: statusText,
        lateMinutes: lateMins
      };

      writeRowsAsText(attSheet, attSheet.getLastRow() + 1, [[
        newRec.id,
        newRec.date,
        newRec.empId,
        newRec.empName,
        newRec.empRole,
        newRec.empEmail,
        newRec.shiftCode,
        newRec.timeIn,
        newRec.timeOut,
        newRec.status,
        String(newRec.lateMinutes)
      ]]);

      return {
        success: true,
        actionLabel: 'ABSEN MASUK',
        record: newRec,
        attendanceRecords: getAttendanceFromSheet(ss)
      };
    }
  } catch (err) {
    return { success: false, message: 'Gagal mencatat absensi: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

function rowToAttendanceObj(row) {
  return {
    id: String(row[0]).trim(),
    date: String(row[1]).trim(),
    empId: String(row[2]).trim(),
    empName: String(row[3]).trim(),
    empRole: String(row[4]).trim(),
    empEmail: String(row[5]).trim(),
    shiftCode: String(row[6]).trim(),
    timeIn: String(row[7]).trim(),
    timeOut: String(row[8]).trim(),
    status: String(row[9]).trim(),
    lateMinutes: Number(row[10]) || 0
  };
}

function calculateLateMinutesServer(actualHHMM, startHHMM, toleranceMins) {
  const [ah, am] = actualHHMM.split(':').map(Number);
  const [sh, sm] = startHHMM.split(':').map(Number);
  if (isNaN(ah) || isNaN(am) || isNaN(sh) || isNaN(sm)) return 0;

  let actualTotal = ah * 60 + am;
  let startTotal = sh * 60 + sm;

  if (startTotal >= 1200 && actualTotal < 360) {
    actualTotal += 1440;
  }
  const diff = actualTotal - startTotal;
  return diff > Number(toleranceMins) ? diff : 0;
}

function normalizeTimeString(raw) {
  const s = String(raw || '').trim();
  if (!s) return '';
  const match = s.match(/^([01]?\d|2[0-3]):([0-5]\d)(?::([0-5]\d))?$/);
  if (!match) return null;
  const hh = match[1].padStart(2, '0');
  const mm = match[2].padStart(2, '0');
  const ss = (match[3] || '00').padStart(2, '0');
  return `${hh}:${mm}:${ss}`;
}

// =========================================================================
// 5. KOREKSI / EDIT ABSENSI & SIMPAN / EDIT KARYAWAN
// =========================================================================
function updateAttendanceRecord(editPayload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = ensureDatabaseReady();
    const settings = getSettingsFromSheet(ss);
    const sheet = ss.getSheetByName('Attendance');
    const rows = sheet.getDataRange().getDisplayValues();

    const recId = String(editPayload.id || '').trim();
    const newDate = String(editPayload.date || '').trim();
    const newShift = String(editPayload.shiftCode || 'S1').trim();
    const normIn = normalizeTimeString(editPayload.timeIn);
    const normOut = normalizeTimeString(editPayload.timeOut);

    if (!normIn) {
      return { success: false, message: 'Format Jam Masuk tidak valid! Gunakan format HH:MM atau HH:MM:SS (contoh: 07:05:00).' };
    }
    if (normOut === null) {
      return { success: false, message: 'Format Jam Pulang tidak valid! Kosongkan atau gunakan format HH:MM:SS (contoh: 15:00:00).' };
    }
    if (!/^\d{4}-\d{2}-\d{2}$/.test(newDate)) {
      return { success: false, message: 'Tanggal tidak valid!' };
    }

    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).trim() === recId) {
        const shiftCfg = settings.shifts[newShift] || settings.shifts.S1;
        const lateMins = calculateLateMinutesServer(normIn.slice(0, 5), shiftCfg.start, shiftCfg.tolerance);
        const statusText = lateMins > 0 ? 'Terlambat' : 'Tepat Waktu';

        // Update Tanggal (Kolom 2)
        const dateRange = sheet.getRange(i + 1, 2);
        dateRange.setNumberFormat('@');
        dateRange.setValue(newDate);

        // Update ShiftCode, JamMasuk, JamPulang, Status, TelatMenit (Kolom 7-11)
        const detailRange = sheet.getRange(i + 1, 7, 1, 5);
        detailRange.setNumberFormat('@');
        detailRange.setValues([[newShift, normIn, normOut, statusText, String(lateMins)]]);

        return {
          success: true,
          message: 'Koreksi absensi berhasil disimpan.',
          attendanceRecords: getAttendanceFromSheet(ss)
        };
      }
    }
    return { success: false, message: 'Data absensi tidak ditemukan di Google Sheets.' };
  } catch (err) {
    return { success: false, message: 'Gagal menyimpan koreksi: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

function deleteAttendanceRecord(recId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = ensureDatabaseReady();
    const sheet = ss.getSheetByName('Attendance');
    const rows = sheet.getDataRange().getDisplayValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).trim() === String(recId).trim()) {
        sheet.deleteRow(i + 1);
        return { success: true, attendanceRecords: getAttendanceFromSheet(ss) };
      }
    }
    return { success: false, message: 'Data absensi tidak ditemukan.' };
  } finally {
    lock.releaseLock();
  }
}

function saveEmployee(empObj, isEdit, originalNip) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = ensureDatabaseReady();
    const sheet = ss.getSheetByName('Employees');
    const rows = sheet.getDataRange().getDisplayValues();

    const cleanId = String(empObj.id || '').trim().toUpperCase();
    const cleanOrigId = String(originalNip || cleanId).trim().toUpperCase();
    const cleanName = String(empObj.name || '').trim();
    const cleanRole = String(empObj.role || '').trim();
    const cleanDept = String(empObj.dept || '').trim();
    const cleanShift = String(empObj.shift || 'S1').trim();
    const cleanEmail = String(empObj.email || '').trim();

    if (!cleanId || !cleanName) {
      return { success: false, message: 'NIP dan Nama Karyawan wajib diisi.' };
    }

    let editRowIndex = -1;
    for (let i = 1; i < rows.length; i++) {
      const rowId = String(rows[i][0]).trim().toUpperCase();
      if (isEdit && rowId === cleanOrigId) {
        editRowIndex = i + 1;
      } else if (rowId === cleanId) {
        return { success: false, message: 'NIP "' + cleanId + '" sudah digunakan oleh karyawan lain!' };
      }
    }

    if (isEdit) {
      if (editRowIndex === -1) {
        return { success: false, message: 'Data karyawan lama (' + cleanOrigId + ') tidak ditemukan.' };
      }
      writeRowsAsText(sheet, editRowIndex, [[cleanId, cleanName, cleanRole, cleanDept, cleanShift, cleanEmail]]);
      return {
        success: true,
        message: 'Perubahan data ' + cleanName + ' berhasil disimpan.',
        employees: getEmployeesFromSheet(ss)
      };
    }

    writeRowsAsText(sheet, sheet.getLastRow() + 1, [[cleanId, cleanName, cleanRole, cleanDept, cleanShift, cleanEmail]]);
    return {
      success: true,
      message: 'Karyawan baru ' + cleanName + ' (' + cleanId + ') berhasil disimpan.',
      employees: getEmployeesFromSheet(ss)
    };
  } catch (err) {
    return { success: false, message: 'Gagal menyimpan data karyawan: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

function deleteEmployee(empId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = ensureDatabaseReady();
    const sheet = ss.getSheetByName('Employees');
    const rows = sheet.getDataRange().getDisplayValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).trim().toUpperCase() === String(empId).trim().toUpperCase()) {
        sheet.deleteRow(i + 1);
        return { success: true, employees: getEmployeesFromSheet(ss) };
      }
    }
    return { success: false, message: 'Karyawan tidak ditemukan.' };
  } finally {
    lock.releaseLock();
  }
}

// =========================================================================
// 6. PENGIRIMAN EMAIL GMAIL OTOMATIS DARI SERVER APPS SCRIPT
// =========================================================================
function sendIndividualProofEmail(recId) {
  const ss = ensureDatabaseReady();
  const settings = getSettingsFromSheet(ss);
  const records = getAttendanceFromSheet(ss);
  const rec = records.find(r => r.id === recId);

  if (!rec) return { success: false, message: 'Catatan absensi tidak ditemukan.' };
  if (!rec.empEmail) return { success: false, message: 'Email karyawan belum diisi.' };

  const s = settings.shifts[rec.shiftCode] || settings.shifts.S1;
  const durasi = calcDurationServer(rec.timeIn, rec.timeOut);
  const statusLabel = rec.status === 'Terlambat' ? 'Terlambat (' + rec.lateMinutes + ' menit)' : 'Tepat Waktu';
  const statusColor = rec.status === 'Terlambat' ? '#dc2626' : '#059669';

  const subject = '[Bukti Absensi Digital] ' + rec.empName + ' (' + rec.empId + ') - ' + rec.date;
  const htmlBody = `
    <div style="font-family: Arial, sans-serif; max-width: 560px; margin: auto; border: 1px solid #e2e8f0; border-radius: 12px; overflow: hidden;">
      <div style="background: #0f172a; color: #ffffff; padding: 20px;">
        <h2 style="margin: 0; font-size: 18px;">${settings.companyName}</h2>
        <p style="margin: 4px 0 0; font-size: 12px; color: #94a3b8;">Bukti Pencatatan Absensi Digital Otomatis</p>
      </div>
      <div style="padding: 20px; background: #ffffff;">
        <p style="font-size: 14px; color: #334155;">Halo <strong>${rec.empName}</strong>, berikut rincian absensi Anda:</p>
        <table style="width: 100%; border-collapse: collapse; font-size: 13px; margin-top: 12px;">
          <tr><td style="padding: 8px; border-bottom: 1px solid #f1f5f9; color: #64748b;">NIP / ID</td><td style="padding: 8px; border-bottom: 1px solid #f1f5f9; font-weight: bold;">${rec.empId}</td></tr>
          <tr><td style="padding: 8px; border-bottom: 1px solid #f1f5f9; color: #64748b;">Tanggal</td><td style="padding: 8px; border-bottom: 1px solid #f1f5f9; font-weight: bold;">${rec.date}</td></tr>
          <tr><td style="padding: 8px; border-bottom: 1px solid #f1f5f9; color: #64748b;">Shift Kerja</td><td style="padding: 8px; border-bottom: 1px solid #f1f5f9; font-weight: bold;">${s.name} (${s.start} - ${s.end})</td></tr>
          <tr><td style="padding: 8px; border-bottom: 1px solid #f1f5f9; color: #64748b;">Jam Masuk</td><td style="padding: 8px; border-bottom: 1px solid #f1f5f9; font-weight: bold;">${rec.timeIn || '-'}</td></tr>
          <tr><td style="padding: 8px; border-bottom: 1px solid #f1f5f9; color: #64748b;">Jam Pulang</td><td style="padding: 8px; border-bottom: 1px solid #f1f5f9; font-weight: bold;">${rec.timeOut || 'Belum Absen Pulang'}</td></tr>
          <tr><td style="padding: 8px; border-bottom: 1px solid #f1f5f9; color: #64748b;">Durasi Kerja</td><td style="padding: 8px; border-bottom: 1px solid #f1f5f9; font-weight: bold;">${durasi}</td></tr>
          <tr><td style="padding: 8px; color: #64748b;">Status</td><td style="padding: 8px; font-weight: bold; color: ${statusColor};">${statusLabel}</td></tr>
        </table>
      </div>
      <div style="background: #f8fafc; padding: 12px 20px; font-size: 11px; color: #64748b; text-align: center;">
        Dikirim otomatis oleh AttendX Pro Terminal • Google Apps Script
      </div>
    </div>
  `;

  MailApp.sendEmail({
    to: rec.empEmail,
    subject: subject,
    htmlBody: htmlBody
  });

  return { success: true, message: 'Bukti absensi berhasil dikirim ke ' + rec.empEmail };
}

function sendRecapEmailToHrd(filterParams) {
  const ss = ensureDatabaseReady();
  const settings = getSettingsFromSheet(ss);
  const allRecords = getAttendanceFromSheet(ss);
  const hrdEmail = settings.hrdEmail;
  if (!hrdEmail) return { success: false, message: 'Email tujuan HRD belum diatur.' };

  const records = allRecords.filter(rec => {
    const matchFrom = !filterParams.dateFrom || rec.date >= filterParams.dateFrom;
    const matchTo = !filterParams.dateTo || rec.date <= filterParams.dateTo;
    const matchShift = !filterParams.shift || filterParams.shift === 'ALL' || rec.shiftCode === filterParams.shift;
    let matchStatus = true;
    if (filterParams.status === 'Tepat Waktu') matchStatus = rec.status === 'Tepat Waktu';
    else if (filterParams.status === 'Terlambat') matchStatus = rec.status === 'Terlambat';
    else if (filterParams.status === 'Belum Pulang') matchStatus = !rec.timeOut;
    return matchFrom && matchTo && matchShift && matchStatus;
  });

  const periodLabel = (filterParams.dateFrom || filterParams.dateTo)
    ? (filterParams.dateFrom || 'Awal') + ' s/d ' + (filterParams.dateTo || 'Akhir')
    : 'Semua Periode';

  const rowsHtml = records.slice(0, 300).map((r, idx) => {
    const s = settings.shifts[r.shiftCode] || settings.shifts.S1;
    const st = r.status === 'Terlambat' ? 'Telat (' + r.lateMinutes + ' mnt)' : 'Tepat Waktu';
    const stColor = r.status === 'Terlambat' ? '#dc2626' : '#059669';
    return `
      <tr style="border-bottom: 1px solid #e2e8f0;">
        <td style="padding: 8px; text-align: center;">${idx + 1}</td>
        <td style="padding: 8px;">${r.date}</td>
        <td style="padding: 8px; font-weight: bold;">${r.empId}</td>
        <td style="padding: 8px;">${r.empName}</td>
        <td style="padding: 8px;">${s.name}</td>
        <td style="padding: 8px; text-align: center;">${r.timeIn || '-'}</td>
        <td style="padding: 8px; text-align: center;">${r.timeOut || '-'}</td>
        <td style="padding: 8px; text-align: center;">${calcDurationServer(r.timeIn, r.timeOut)}</td>
        <td style="padding: 8px; font-weight: bold; color: ${stColor};">${st}</td>
      </tr>
    `;
  }).join('');

  const subject = '[Rekap Absensi] ' + settings.companyName + ' (' + periodLabel + ')';
  const htmlBody = `
    <div style="font-family: Arial, sans-serif; color: #0f172a;">
      <div style="background: #0f172a; color: #ffffff; padding: 18px 22px; border-radius: 10px 10px 0 0;">
        <h2 style="margin: 0; font-size: 18px;">LAPORAN REKAPITULASI ABSENSI KARYAWAN</h2>
        <p style="margin: 4px 0 0; font-size: 12px; color: #cbd5e1;">${settings.companyName} • Periode: ${periodLabel} • Total Data: ${records.length}</p>
      </div>
      <table style="width: 100%; border-collapse: collapse; font-size: 12px; border: 1px solid #cbd5e1;">
        <thead>
          <tr style="background: #f1f5f9; text-align: left; border-bottom: 2px solid #cbd5e1;">
            <th style="padding: 8px; text-align: center;">No</th>
            <th style="padding: 8px;">Tanggal</th>
            <th style="padding: 8px;">NIP</th>
            <th style="padding: 8px;">Nama Karyawan</th>
            <th style="padding: 8px;">Shift</th>
            <th style="padding: 8px; text-align: center;">Masuk</th>
            <th style="padding: 8px; text-align: center;">Pulang</th>
            <th style="padding: 8px; text-align: center;">Durasi</th>
            <th style="padding: 8px;">Status</th>
          </tr>
        </thead>
        <tbody>
          ${rowsHtml || '<tr><td colspan="9" style="padding: 16px; text-align: center;">Tidak ada data absensi pada filter ini.</td></tr>'}
        </tbody>
      </table>
      <p style="font-size: 11px; color: #64748b; margin-top: 12px;">
        Catatan: Tabel lengkap tersimpan otomatis di Google Sheets: <a href="${settings.spreadsheetUrl}">Buka Database Spreadsheet</a>
      </p>
    </div>
  `;

  MailApp.sendEmail({
    to: hrdEmail,
    subject: subject,
    htmlBody: htmlBody
  });

  return { success: true, message: 'Rekap tabel (' + records.length + ' data) terkirim ke ' + hrdEmail };
}

function calcDurationServer(timeIn, timeOut) {
  if (!timeIn || !timeOut) return '-';
  const [ih, im] = timeIn.split(':').map(Number);
  const [oh, om] = timeOut.split(':').map(Number);
  if (isNaN(ih) || isNaN(im) || isNaN(oh) || isNaN(om)) return '-';
  let inM = ih * 60 + im;
  let outM = oh * 60 + om;
  if (outM < inM) outM += 1440;
  const diff = outM - inM;
  return Math.floor(diff / 60) + 'j ' + (diff % 60) + 'm';
}

// =========================================================================
// 7. SIMULASI 1 TAHUN & RESTORE JSON KE GOOGLE SHEETS
// =========================================================================
function generateSimulationYearServer(year) {
  const ss = ensureDatabaseReady();
  const tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  const settings = getSettingsFromSheet(ss);
  const employees = getEmployeesFromSheet(ss);
  const records = getAttendanceFromSheet(ss);
  const attSheet = ss.getSheetByName('Attendance');

  const y = Number(year) || new Date().getFullYear();
  const startDate = new Date(y, 0, 1);
  const endDate = new Date(y, 11, 31);
  const existingKeys = new Set(records.map(r => r.date + '_' + r.empId));
  const rowsToAppend = [];
  let counter = 1;

  for (let d = new Date(startDate); d <= endDate; d.setDate(d.getDate() + 7)) {
    const dateISO = Utilities.formatDate(d, tz, 'yyyy-MM-dd');
    employees.forEach((emp, idx) => {
      if (existingKeys.has(dateISO + '_' + emp.id)) return;
      const shiftCode = emp.shift || 'S1';
      const s = settings.shifts[shiftCode] || settings.shifts.S1;
      const isLate = ((counter + idx) % 4 === 0);
      const lateMins = isLate ? (6 + ((counter * 3 + idx * 5) % 20)) : 0;

      const [sh, sm] = s.start.split(':').map(Number);
      const baseMins = sh * 60 + sm + (isLate ? lateMins : -4);
      const normMins = ((baseMins % 1440) + 1440) % 1440;
      const timeIn = String(Math.floor(normMins / 60)).padStart(2, '0') + ':' + String(normMins % 60).padStart(2, '0') + ':00';
      const timeOut = ((counter + idx) % 6 !== 0) ? (s.end + ':00') : '';

      rowsToAppend.push([
        'SIM-' + y + '-' + counter + '-' + idx,
        dateISO,
        emp.id,
        emp.name,
        emp.role + ' • ' + emp.dept,
        emp.email,
        shiftCode,
        timeIn,
        timeOut,
        isLate ? 'Terlambat' : 'Tepat Waktu',
        String(lateMins)
      ]);
    });
    counter++;
  }

  if (rowsToAppend.length > 0) {
    writeRowsAsText(attSheet, attSheet.getLastRow() + 1, rowsToAppend);
  }
  return { success: true, count: rowsToAppend.length };
}

function importBackupToServer(payload) {
  const ss = ensureDatabaseReady();
  if (payload.settings) saveSystemSettings(payload.settings);

  if (Array.isArray(payload.employees)) {
    const empSheet = ss.getSheetByName('Employees');
    empSheet.clearContents();
    const empRows = [['NIP', 'Nama', 'Jabatan', 'Departemen', 'ShiftDefault', 'Email']];
    payload.employees.forEach(e => empRows.push([e.id, e.name, e.role, e.dept, e.shift, e.email]));
    writeRowsAsText(empSheet, 1, empRows);
    styleHeaderRow(empSheet, 6);
  }

  if (Array.isArray(payload.attendanceRecords)) {
    const attSheet = ss.getSheetByName('Attendance');
    attSheet.clearContents();
    const attRows = [['ID', 'Tanggal', 'NIP', 'Nama', 'Jabatan', 'Email', 'ShiftCode', 'JamMasuk', 'JamPulang', 'Status', 'TelatMenit']];
    payload.attendanceRecords.slice().reverse().forEach(r => {
      attRows.push([r.id, r.date, r.empId, r.empName, r.empRole, r.empEmail, r.shiftCode, r.timeIn, r.timeOut, r.status, String(r.lateMinutes || 0)]);
    });
    writeRowsAsText(attSheet, 1, attRows);
    styleHeaderRow(attSheet, 11);
  }
  return { success: true };
}
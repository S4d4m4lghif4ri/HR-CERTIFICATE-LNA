// ============================================================
// HR CERTIFICATION MONITORING SYSTEM
// Code.gs — Complete Backend (Single Spreadsheet)
// Spreadsheet: HR_CERTIFICATION_DB
// Sheets: EMPLOYEE | CERTIFICATION | SETTINGS |
//         Assesment 1 | Assesment 2 | Assesment Internal 3 | Uji Kompetensi
// ============================================================

const SPREADSHEET_NAME = 'HR_CERTIFICATION_DB';
const SHEET_EMPLOYEE   = 'EMPLOYEE';
const SHEET_CERT       = 'CERTIFICATION';
const SHEET_SETTINGS   = 'SETTINGS';

// ── Entry Point ──────────────────────────────────────────────
function doGet(e) {
  return HtmlService
    .createTemplateFromFile('index')
    .evaluate()
    .setTitle('HR Certification Monitoring System')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ── HTML Include ─────────────────────────────────────────────
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ── Spreadsheet Access ───────────────────────────────────────
function getSpreadsheet() {
  const files = DriveApp.getFilesByName(SPREADSHEET_NAME);
  if (!files.hasNext()) throw new Error('Spreadsheet not found: ' + SPREADSHEET_NAME);
  return SpreadsheetApp.open(files.next());
}

function getSheet(name) {
  const sheet = getSpreadsheet().getSheetByName(name);
  if (!sheet) throw new Error('Sheet not found: ' + name);
  return sheet;
}

// ── Settings ─────────────────────────────────────────────────
function getSetting(key) {
  try {
    const sheet = getSheet(SHEET_SETTINGS);
    const data  = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === key) return data[i][1];
    }
  } catch(e) {}
  return null;
}

// ── Cert Status ───────────────────────────────────────────────
function calculateCertificationStatus(expireDate) {
  if (!expireDate) return 'Unknown';
  const today    = new Date(); today.setHours(0,0,0,0);
  const expire   = new Date(expireDate);
  const diffDays = Math.ceil((expire - today) / 86400000);
  if (diffDays < 0)   return 'Expired';
  if (diffDays <= 90) return 'Expiring Soon';
  return 'Active';
}

// ============================================================
// EMPLOYEE
// ============================================================
function getEmployees() {
  try {
    const data = getSheet(SHEET_EMPLOYEE).getDataRange().getValues();
    return data.slice(1).filter(r => r[0]).map(r => ({
      id: r[0], name: r[1], division: r[2], position: r[3], status: r[4]
    }));
  } catch(e) { return { error: e.message }; }
}

function addEmployee(payload) {
  try {
    const sheet  = getSheet(SHEET_EMPLOYEE);
    const data   = sheet.getDataRange().getValues();
    const lastId = data.length > 1
      ? (parseInt(String(data[data.length-1][0]).replace('EMP','')) || 0) : 0;
    const newId  = 'EMP' + String(lastId + 1).padStart(3,'0');
    sheet.appendRow([newId, payload.name, payload.division, payload.position, payload.status || 'Active']);
    return { success: true, id: newId };
  } catch(e) { return { error: e.message }; }
}

// ============================================================
// CERTIFICATION
// ============================================================
function getCertifications() {
  try {
    const certData = getSheet(SHEET_CERT).getDataRange().getValues();
    const empData  = getSheet(SHEET_EMPLOYEE).getDataRange().getValues();
    const empMap   = {};
    empData.slice(1).forEach(r => { empMap[r[0]] = { name:r[1], division:r[2], position:r[3] }; });
    const tz = Session.getScriptTimeZone();
    return certData.slice(1).filter(r => r[0]).map(r => {
      const emp = empMap[r[1]] || {};
      return {
        id:         r[0],
        employeeId: r[1],
        employee:   emp.name     || 'Unknown',
        division:   emp.division || 'Unknown',
        position:   emp.position || 'Unknown',
        certName:   r[2],
        certNumber: r[3],
        issueDate:  r[4] ? Utilities.formatDate(new Date(r[4]), tz, 'yyyy-MM-dd') : '',
        expireDate: r[5] ? Utilities.formatDate(new Date(r[5]), tz, 'yyyy-MM-dd') : '',
        fileUrl:    r[6] || '',
        status:     calculateCertificationStatus(r[5])
      };
    });
  } catch(e) { return { error: e.message }; }
}

function addCertification(payload) {
  try {
    const sheet  = getSheet(SHEET_CERT);
    const data   = sheet.getDataRange().getValues();
    const lastId = data.length > 1
      ? (parseInt(String(data[data.length-1][0]).replace('CERT','')) || 0) : 0;
    const newId  = 'CERT' + String(lastId + 1).padStart(3,'0');
    sheet.appendRow([newId, payload.employeeId, payload.certName, payload.certNumber,
                     payload.issueDate, payload.expireDate, payload.fileUrl || '']);
    return { success: true, id: newId };
  } catch(e) { return { error: e.message }; }
}

// ── File Upload ──────────────────────────────────────────────
function uploadCertificateFile(fileData, fileName, mimeType) {
  try {
    const folderId = getSetting('DRIVE_FOLDER_ID');
    const folder   = folderId ? DriveApp.getFolderById(folderId) : DriveApp.getRootFolder();
    const blob     = Utilities.newBlob(Utilities.base64Decode(fileData), mimeType, fileName);
    const file     = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return { success: true, url: file.getUrl(), fileId: file.getId() };
  } catch(e) { return { error: e.message }; }
}

// ============================================================
// DASHBOARD
// ============================================================
function getDashboardStats() {
  try {
    const certs = getCertifications();
    if (certs.error) throw new Error(certs.error);

    const total        = certs.length;
    const active       = certs.filter(c => c.status === 'Active').length;
    const expiringSoon = certs.filter(c => c.status === 'Expiring Soon').length;
    const expired      = certs.filter(c => c.status === 'Expired').length;

    const divisionMap = {}, certTypeMap = {};
    certs.forEach(c => {
      divisionMap[c.division] = (divisionMap[c.division] || 0) + 1;
      certTypeMap[c.certName] = (certTypeMap[c.certName]  || 0) + 1;
    });

    const timeline = {};
    const now = new Date();
    for (let i = 0; i < 12; i++) {
      const d   = new Date(now.getFullYear(), now.getMonth() + i, 1);
      const key = Utilities.formatDate(d, Session.getScriptTimeZone(), 'MMM yyyy');
      timeline[key] = 0;
    }
    certs.forEach(c => {
      if (!c.expireDate) return;
      const key = Utilities.formatDate(new Date(c.expireDate), Session.getScriptTimeZone(), 'MMM yyyy');
      if (key in timeline) timeline[key]++;
    });

    const recent = [...certs].sort((a,b) => new Date(b.issueDate)-new Date(a.issueDate)).slice(0,10);

    return { summary:{total,active,expiringSoon,expired}, byDivision:divisionMap,
             byCertType:certTypeMap, timeline, recent };
  } catch(e) { return { error: e.message }; }
}

// ============================================================
// ASSESSMENT — reads from same spreadsheet
// Sheet names must match exactly (note: "Assesment" not "Assessment")
// ============================================================
function getAssessmentData(sheetKey) {
  try {
    const map = {
      assesment1: 'Assesment 1',
      assesment2: 'Assesment 2',
      assesment3: 'Assesment Internal 3'
    };
    const sheetName = map[sheetKey];
    if (!sheetName) throw new Error('Unknown key: ' + sheetKey);

    const sheet = getSheet(sheetName);
    const data  = sheet.getDataRange().getValues();
    const rows  = [];
    const tz    = Session.getScriptTimeZone();

    // Row 1=header, Row 2=sub-header, Row 3=dummy, Row 4+ = data
    for (let i = 3; i < data.length; i++) {
      const r = data[i];
      if (!r[3] || String(r[3]).trim() === '' || String(r[3]).trim() === 'd') continue;
      const tanggal = r[1];
      rows.push({
        no:      r[0] || (i - 2),
        tanggal: tanggal instanceof Date
          ? Utilities.formatDate(tanggal, tz, 'dd MMM yyyy')
          : (tanggal ? String(tanggal) : ''),
        nid:     String(r[2]  || '').trim(),
        nama:    String(r[3]  || '').trim(),
        fungsi:  String(r[4]  || '').trim(),
        bidang:  String(r[5]  || '').trim(),
        judul:   String(r[6]  || '').trim(),
        a1k1: toNum(r[7]),  a1k2: toNum(r[8]),  a1k3: toNum(r[9]),
        a1k4: toNum(r[10]), a1k5: toNum(r[11]), rataA1: toNum(r[12]),
        a2k1: toNum(r[13]), a2k2: toNum(r[14]), a2k3: toNum(r[15]),
        a2k4: toNum(r[16]), a2k5: toNum(r[17]), rataA2: toNum(r[18]),
        nilai:      toNum(r[19]),
        keterangan: String(r[20] || '').trim()
      });
    }
    return { success: true, data: rows, sheet: sheetName };
  } catch(e) { return { error: e.message }; }
}

function getUjiKompetensiData() {
  try {
    const sheet = getSheet('Uji Kompetensi');
    const data  = sheet.getDataRange().getValues();
    const rows  = [];
    for (let i = 1; i < data.length; i++) {
      const r = data[i];
      if (!r[1] || String(r[1]).trim() === '') continue;
      const nilai = toNum(r[4]);
      let   ket   = String(r[5] || '').trim();
      if (!ket || ket.startsWith('=')) ket = nilai >= 70 ? 'KOMPETEN' : 'TIDAK KOMPETEN';
      rows.push({
        no: r[0] || i,
        nama:    String(r[1] || '').trim(),
        jabatan: String(r[2] || '').trim(),
        bidang:  String(r[3] || '').trim(),
        nilai,
        keterangan: ket
      });
    }
    return { success: true, data: rows };
  } catch(e) { return { error: e.message }; }
}

function getAssessmentStats() {
  try {
    const result = {};
    ['assesment1','assesment2','assesment3'].forEach(k => {
      const res = getAssessmentData(k);
      if (res.error) { result[k] = { error: res.error }; return; }
      const d = res.data;
      result[k] = {
        total:         d.length,
        kompeten:      d.filter(r => r.keterangan === 'KOMPETEN').length,
        cukupKompeten: d.filter(r => r.keterangan === 'CUKUP KOMPETEN').length,
        belumKompeten: d.filter(r => r.keterangan === 'BELUM KOMPETEN').length,
        avgNilai:      d.length ? (d.reduce((s,r) => s + r.nilai, 0) / d.length).toFixed(2) : 0
      };
    });
    const uk = getUjiKompetensiData();
    if (!uk.error) {
      const d = uk.data;
      result.ujiKompetensi = {
        total:         d.length,
        kompeten:      d.filter(r => r.keterangan === 'KOMPETEN').length,
        tidakKompeten: d.filter(r => r.keterangan === 'TIDAK KOMPETEN').length,
        avgNilai:      d.length ? (d.reduce((s,r) => s + r.nilai, 0) / d.length).toFixed(1) : 0
      };
    }
    return { success: true, stats: result };
  } catch(e) { return { error: e.message }; }
}

// ── Helper ───────────────────────────────────────────────────
function toNum(v) {
  const n = parseFloat(v);
  return isNaN(n) ? 0 : n;
}

// ============================================================
// SEED DEMO DATA
// ============================================================
function seedDemoData() {
  try {
    const ss = getSpreadsheet();
    const ensureSheet = (name, headers) => {
      let s = ss.getSheetByName(name);
      if (!s) s = ss.insertSheet(name);
      s.clearContents();
      s.appendRow(headers);
      return s;
    };

    const empSheet = ensureSheet(SHEET_EMPLOYEE, ['ID','NAME','DIVISION','POSITION','STATUS']);
    [['EMP001','Andi Pratama','Maintenance','Technician','Active'],
     ['EMP002','Budi Santoso','Operation','Operator','Active'],
     ['EMP003','Citra Dewi','Safety','Safety Officer','Active'],
     ['EMP004','Dani Kurniawan','Engineering','Engineer','Active'],
     ['EMP005','Eka Putri','HR','HR Specialist','Active'],
     ['EMP006','Fahri Rahman','Maintenance','Senior Technician','Active'],
     ['EMP007','Gita Wulandari','Operation','Supervisor','Active'],
     ['EMP008','Hendra Wijaya','Safety','HSE Manager','Active']
    ].forEach(r => empSheet.appendRow(r));

    const certSheet = ensureSheet(SHEET_CERT,
      ['ID','EMPLOYEE_ID','CERTIFICATE_NAME','CERTIFICATE_NUMBER','ISSUE_DATE','EXPIRE_DATE','FILE_URL']);
    [['CERT001','EMP001','K3 Electrical','K3-2023-001','2023-01-15','2026-01-15',''],
     ['CERT002','EMP001','Forklift Operator','FO-2022-045','2022-03-10','2025-03-10',''],
     ['CERT003','EMP002','K3 General','K3G-2023-088','2023-05-20','2026-05-20',''],
     ['CERT004','EMP002','Operator SIO','SIO-2022-112','2022-06-01','2025-06-01',''],
     ['CERT005','EMP003','K3 Umum','K3U-2023-056','2023-02-14','2026-02-14',''],
     ['CERT006','EMP003','First Aid','FA-2023-033','2023-07-08','2024-07-08',''],
     ['CERT007','EMP004','Welding','WLD-2022-091','2022-11-22','2025-11-22',''],
     ['CERT008','EMP004','K3 Electrical','K3E-2023-078','2023-09-15','2026-09-15',''],
     ['CERT009','EMP005','HR Certification','HR-2023-015','2023-03-30','2026-03-30',''],
     ['CERT010','EMP006','K3 Electrical','K3E-2021-044','2021-08-12','2024-08-12',''],
     ['CERT011','EMP007','Supervisor K3','SK3-2022-007','2022-12-05','2025-12-05',''],
     ['CERT012','EMP008','HSE Manager','HSE-2022-003','2022-04-18','2025-04-18','']
    ].forEach(r => certSheet.appendRow(r));

    const setSheet = ensureSheet(SHEET_SETTINGS, ['KEY','VALUE']);
    setSheet.appendRow(['DRIVE_FOLDER_ID','']);

    return { success: true, message: 'Demo data seeded.' };
  } catch(e) { return { error: e.message }; }
}

// ============================================================
// EMPLOYEE PROFILE — Individual Dashboard
// Matches assessment by employee NAME (cross-sheet lookup)
// ============================================================
function getEmployeeProfile(employeeId, employeeName) {
  try {
    const ss   = getSpreadsheet();
    const tz   = Session.getScriptTimeZone();
    const name = String(employeeName || '').trim().toUpperCase();

    // ── Certifications ─────────────────────────────────────────
    let certs = [];
    try {
      const certData = getSheet(SHEET_CERT).getDataRange().getValues();
      certs = certData.slice(1).filter(r => r[0] && String(r[1]).trim() === employeeId).map(r => ({
        id:         r[0],
        certName:   String(r[2] || '').trim(),
        certNumber: String(r[3] || '').trim(),
        issueDate:  r[4] ? Utilities.formatDate(new Date(r[4]), tz, 'dd MMM yyyy') : '',
        expireDate: r[5] ? Utilities.formatDate(new Date(r[5]), tz, 'dd MMM yyyy') : '',
        expireDateRaw: r[5] ? Utilities.formatDate(new Date(r[5]), tz, 'yyyy-MM-dd') : '',
        fileUrl:    r[6] || '',
        status:     calculateCertificationStatus(r[5])
      }));
    } catch(e) {}

    // ── Assessment helper: search by name ──────────────────────
    const searchAssessSheet = (sheetName, dataStartRow) => {
      try {
        const sheet = ss.getSheetByName(sheetName);
        if (!sheet) return null;
        const data = sheet.getDataRange().getValues();
        for (let i = dataStartRow; i < data.length; i++) {
          const r = data[i];
          if (!r[3]) continue;
          if (String(r[3]).trim().toUpperCase() === name) {
            const tanggal = r[1];
            return {
              tanggal: tanggal instanceof Date
                ? Utilities.formatDate(tanggal, tz, 'dd MMM yyyy')
                : String(tanggal || ''),
              nid:     String(r[2]  || '').trim(),
              fungsi:  String(r[4]  || '').trim(),
              bidang:  String(r[5]  || '').trim(),
              judul:   String(r[6]  || '').trim(),
              a1k1: toNum(r[7]),  a1k2: toNum(r[8]),  a1k3: toNum(r[9]),
              a1k4: toNum(r[10]), a1k5: toNum(r[11]), rataA1: toNum(r[12]),
              a2k1: toNum(r[13]), a2k2: toNum(r[14]), a2k3: toNum(r[15]),
              a2k4: toNum(r[16]), a2k5: toNum(r[17]), rataA2: toNum(r[18]),
              nilai:      toNum(r[19]),
              keterangan: String(r[20] || '').trim()
            };
          }
        }
      } catch(e) {}
      return null;
    };

    const a1 = searchAssessSheet('Assesment 1',          3);
    const a2 = searchAssessSheet('Assesment 2',          3);
    const a3 = searchAssessSheet('Assesment Internal 3', 3);

    // ── Uji Kompetensi ─────────────────────────────────────────
    let uk = null;
    try {
      const ukSheet = ss.getSheetByName('Uji Kompetensi');
      if (ukSheet) {
        const data = ukSheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
          const r = data[i];
          if (!r[1]) continue;
          if (String(r[1]).trim().toUpperCase() === name) {
            const nilai = toNum(r[4]);
            let   ket   = String(r[5] || '').trim();
            if (!ket || ket.startsWith('=')) ket = nilai >= 70 ? 'KOMPETEN' : 'TIDAK KOMPETEN';
            uk = { jabatan:String(r[2]||'').trim(), bidang:String(r[3]||'').trim(), nilai, keterangan:ket };
            break;
          }
        }
      }
    } catch(e) {}

    // ── Progress summary ───────────────────────────────────────
    const assessments = [
      { label:'Assessment 1',          data:a1 },
      { label:'Assessment 2',          data:a2 },
      { label:'Assessment Internal 3', data:a3 }
    ];
    const completed    = assessments.filter(a => a.data !== null).length;
    const allNilai     = assessments.filter(a=>a.data).map(a=>a.data.nilai);
    const avgAssessment = allNilai.length
      ? (allNilai.reduce((s,v)=>s+v,0)/allNilai.length).toFixed(2) : null;

    // Cert stats
    const certActive       = certs.filter(c => c.status === 'Active').length;
    const certExpiringSoon = certs.filter(c => c.status === 'Expiring Soon').length;
    const certExpired      = certs.filter(c => c.status === 'Expired').length;

    return {
      success: true,
      profile: {
        employeeId,
        name: employeeName,
        // Summary numbers
        certTotal:        certs.length,
        certActive,
        certExpiringSoon,
        certExpired,
        assessCompleted:  completed,
        assessTotal:      3,
        avgAssessment,
        ujiKompetensi:    uk,
        // Detail data
        certifications:   certs,
        assesment1:       a1,
        assesment2:       a2,
        assesment3:       a3
      }
    };
  } catch(e) { return { error: e.message }; }
}

// ============================================================
// AUTH MODULE
// Sheet: USERS  → USERNAME | PASSWORD_HASH | ROLE | EMPLOYEE_ID | DISPLAY_NAME | STATUS
// Roles: admin | management | employee
// ============================================================
const SHEET_USERS = 'USERS';

// ── Simple hash (XOR+base64 — lightweight for GAS env) ───────
function hashPassword(plain) {
  const salt   = 'HR_CERT_SALT_2024';
  const combo  = plain + salt;
  const bytes  = [];
  for (let i = 0; i < combo.length; i++) {
    bytes.push(combo.charCodeAt(i) ^ salt.charCodeAt(i % salt.length));
  }
  return Utilities.base64Encode(bytes);
}

// ── Login ─────────────────────────────────────────────────────
function loginUser(username, password) {
  try {
    // Check if USERS sheet exists and has data
    const ss2 = getSpreadsheet();
    const sheet = ss2.getSheetByName(SHEET_USERS);
    if (!sheet) {
      return { error: 'SETUP_REQUIRED', message: 'Sheet USERS belum ada. Jalankan Setup Pertama.' };
    }
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) {
      return { error: 'SETUP_REQUIRED', message: 'Belum ada user terdaftar. Jalankan Setup Pertama.' };
    }
    // Row 1 = headers, data from row 2
    const uname = String(username || '').trim().toLowerCase();
    const phash = hashPassword(String(password || ''));

    for (let i = 1; i < data.length; i++) {
      const r = data[i];
      if (!r[0]) continue;
      const rowUser   = String(r[0]).trim().toLowerCase();
      const rowHash   = String(r[1]).trim();
      const rowRole   = String(r[2]).trim().toLowerCase();
      const rowEmpId  = String(r[3] || '').trim();
      const rowName   = String(r[4] || '').trim();
      const rowStatus = String(r[5] || '').trim().toLowerCase();

      if (rowUser === uname && rowHash === phash) {
        if (rowStatus !== 'active') {
          return { error: 'Akun tidak aktif. Hubungi administrator.' };
        }
        // Create session token
        const token = Utilities.base64Encode(
          Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
            username + Date.now() + Math.random()));
        // Store in Script Properties (expires via cleanup)
        const props = PropertiesService.getScriptProperties();
        props.setProperty('SESSION_' + token, JSON.stringify({
          username: uname, role: rowRole,
          employeeId: rowEmpId, displayName: rowName,
          loginTime: new Date().toISOString()
        }));
        return {
          success: true,
          token,
          user: {
            username:    rowName || uname,
            role:        rowRole,
            employeeId:  rowEmpId,
            displayName: rowName
          }
        };
      }
    }
    return { error: 'Username atau password salah.' };
  } catch(e) { return { error: e.message }; }
}

// ── Logout ────────────────────────────────────────────────────
function logoutUser(token) {
  try {
    if (token) PropertiesService.getScriptProperties().deleteProperty('SESSION_' + token);
    return { success: true };
  } catch(e) { return { success: true }; }
}

// ── Validate session ──────────────────────────────────────────
function validateSession(token) {
  try {
    if (!token) return { valid: false };
    const val = PropertiesService.getScriptProperties().getProperty('SESSION_' + token);
    if (!val) return { valid: false };
    const s = JSON.parse(val);
    return { valid: true, user: { username:s.username, role:s.role, employeeId:s.employeeId, displayName:s.displayName } };
  } catch(e) { return { valid: false }; }
}

// ── Get all users (admin only) ────────────────────────────────
function getUsers() {
  try {
    const data = getSheet(SHEET_USERS).getDataRange().getValues();
    return data.slice(1).filter(r => r[0]).map(r => ({
      username:    String(r[0]).trim(),
      role:        String(r[2]).trim(),
      employeeId:  String(r[3] || '').trim(),
      displayName: String(r[4] || '').trim(),
      status:      String(r[5] || 'active').trim()
    }));
  } catch(e) { return { error: e.message }; }
}

// ── Add / Update user ─────────────────────────────────────────
function addUser(payload) {
  try {
    const sheet = getSheet(SHEET_USERS);
    const data  = sheet.getDataRange().getValues();
    const uname = String(payload.username || '').trim().toLowerCase();
    // Check duplicate
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim().toLowerCase() === uname) {
        return { error: 'Username sudah digunakan.' };
      }
    }
    sheet.appendRow([
      uname,
      hashPassword(String(payload.password || '')),
      String(payload.role || 'employee').toLowerCase(),
      String(payload.employeeId || ''),
      String(payload.displayName || payload.username),
      'active'
    ]);
    return { success: true };
  } catch(e) { return { error: e.message }; }
}

// ── Change password ───────────────────────────────────────────
function changePassword(username, oldPassword, newPassword) {
  try {
    const sheet = getSheet(SHEET_USERS);
    const data  = sheet.getDataRange().getValues();
    const uname = String(username || '').trim().toLowerCase();
    const oldH  = hashPassword(String(oldPassword || ''));
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim().toLowerCase() === uname && String(data[i][1]).trim() === oldH) {
        sheet.getRange(i+1, 2).setValue(hashPassword(String(newPassword || '')));
        return { success: true };
      }
    }
    return { error: 'Password lama tidak sesuai.' };
  } catch(e) { return { error: e.message }; }
}

// ── Seed default users ────────────────────────────────────────
function seedUsersData() {
  try {
    const ss = getSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_USERS);
    if (!sheet) sheet = ss.insertSheet(SHEET_USERS);
    sheet.clearContents();
    sheet.appendRow(['USERNAME','PASSWORD_HASH','ROLE','EMPLOYEE_ID','DISPLAY_NAME','STATUS']);
    const defaults = [
      ['admin',      'admin123',   'admin',      '',      'Administrator'],
      ['manajemen',  'manajemen1', 'management', '',      'Tim Manajemen'],
      ['karyawan1',  'karyawan1',  'employee',   'EMP001','Andi Pratama'],
      ['karyawan2',  'karyawan2',  'employee',   'EMP002','Budi Santoso'],
    ];
    defaults.forEach(([u,p,r,eid,name]) => {
      sheet.appendRow([u, hashPassword(p), r, eid, name, 'active']);
    });
    return { success: true, message: 'Default users created.' };
  } catch(e) { return { error: e.message }; }
}

// ── Get script URL (for redirect after login) ─────────────────
function getScriptUrl() {
  return ScriptApp.getService().getUrl();
}

// ── Check setup status (called on login screen) ───────────────
function checkSetupStatus() {
  try {
    const ss = getSpreadsheet();
    const usersSheet = ss.getSheetByName(SHEET_USERS);
    if (!usersSheet) return { needsSetup: true, reason: 'Sheet USERS belum ada.' };
    const data = usersSheet.getDataRange().getValues();
    if (data.length <= 1) return { needsSetup: true, reason: 'Belum ada user terdaftar.' };
    return { needsSetup: false, userCount: data.length - 1 };
  } catch(e) {
    return { needsSetup: true, reason: e.message };
  }
}
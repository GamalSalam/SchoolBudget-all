/**
 * ============================================================
 *  ميزانية المدارس (متعدد المشرفين - SchoolBudget-all) — Code.gs
 * ============================================================
 * ملاحظات الإعداد المهمة قبل النشر:
 *  1) ضع معرّف مجلد Google Drive الخاص بمشروع SchoolBudget-all في FOLDER_ID بالأسفل.
 *     (هو الجزء الموجود في رابط المجلد بعد /folders/ )
 *  2) لا تستخدم معرّف مجلد المشروع الآخر حتى تبقى قاعدة بيانات المعلمين والمدارس مستقلة.
 *  3) انشر المشروع عبر:
 *     Deploy -> Manage deployments -> Edit -> New version -> Deploy
 *     (Execute as: Me | Who has access: Anyone)
 */

const FOLDER_ID = '1hxNkqO6s-DfmfVL2PQEMXBim0_TSsAdZ'; // مجلد Google Drive الخاص بـ SchoolBudget-all
const TEMPLATE_FILE_ID = ''; // اختياري: معرّف قالب ثابت داخل المجلد
const MAX_PDF_BYTES = 10 * 1024 * 1024; // الحد الأقصى لملف PDF: 10 ميجابايت

const GRADES_SHEET_NAME = 'Grades';
const GRADES_HEADERS = ['الصف', 'عدد الفصول', 'عدد الحصص'];

// ملفات التخزين السحابي المستقلة داخل مجلد FOLDER_ID
// (لا تظهر في قائمة المدارس لأن listSchools تقرأ ملفات Google Sheets فقط)
const STORE_FILES = {
  teachers: 'قاعدة بيانات المعلمين - النسخة السحابية.json',
  supervisor: 'صفحة مدارس المشرفين.json'
};

// ---------------------------------------------------------------
// نقاط الدخول الرئيسية (doGet / doPost)
// ---------------------------------------------------------------
function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'listSchools';
  try {
    if (action === 'listSchools') {
      return jsonResponse(listSchools());
    }
    if (action === 'getSchoolData') {
      const fileId = e.parameter && e.parameter.fileId;
      if (!fileId) throw new Error('معامل fileId مفقود');
      return jsonResponse(getSchoolData(fileId));
    }
    if (action === 'getTeachersDb') {
      return jsonResponse(getTeachersDb());
    }
    if (action === 'getSupervisorPage') {
      return jsonResponse(getSupervisorPage());
    }
    return jsonResponse({ error: 'إجراء غير معروف: ' + action });
  } catch (err) {
    logError_(err);
    return jsonResponse({ error: friendlyError_(err) });
  }
}

function doPost(e) {
  let payload;
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error('لا توجد بيانات في الطلب');
    }
    payload = JSON.parse(e.postData.contents);
  } catch (err) {
    logError_(err);
    return jsonResponse({ error: 'بيانات الطلب غير صالحة: ' + err.message });
  }
  try {
    const action = payload.action;
    if (action === 'saveSchoolData') {
      return jsonResponse(
        saveSchoolData(payload.fileId, payload.info, payload.grades, payload.teachers, payload.cadreSummary)
      );
    }
    if (action === 'createSchool') {
      return jsonResponse(
        createNewSchool(payload.templateFileId, payload.schoolName, payload.supervisor || '')
      );
    }
    if (action === 'uploadTeacherPdf') {
      return jsonResponse(uploadTeacherPdf(payload));
    }
    if (action === 'deleteSchool') {
      return jsonResponse(deleteSchool(payload.fileId));
    }
    if (action === 'saveTeachersDb') {
      return jsonResponse(saveTeachersDb(payload));
    }
    if (action === 'saveSupervisorPage') {
      return jsonResponse(saveSupervisorPage(payload));
    }
    return jsonResponse({ error: 'إجراء POST غير معروف: ' + action });
  } catch (err) {
    logError_(err);
    return jsonResponse({ error: friendlyError_(err) });
  }
}

// ---------------------------------------------------------------
// أدوات عامة
// ---------------------------------------------------------------
function getAppFolder_() {
  if (!FOLDER_ID || FOLDER_ID === 'PUT_YOUR_FOLDER_ID_HERE') {
    throw new Error('يرجى وضع معرّف مجلد Google Drive في الثابت FOLDER_ID داخل Code.gs ثم إعادة النشر.');
  }
  return DriveApp.getFolderById(FOLDER_ID);
}

function jsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function logError_(err) {
  console.error(err && err.stack ? err.stack : String(err));
}

function friendlyError_(err) {
  const msg = String((err && err.message) || err || 'خطأ غير معروف');
  if (/not found|Cannot find|does not exist/i.test(msg)) return 'الملف غير موجود أو تم حذفه من السحابة';
  if (/permission|access|authorized/i.test(msg)) return 'لا توجد صلاحية للوصول إلى هذا الملف';
  if (/quota|rate limit|too many/i.test(msg)) return 'تم تجاوز حد الاستخدام المؤقت — حاول بعد قليل';
  return msg;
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

function columnToLetter_(col) {
  let letter = '';
  let c = col;
  while (c > 0) {
    const rem = (c - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    c = Math.floor((c - 1) / 26);
  }
  return letter;
}

function sumFormula_(colIdx0, totalRowNum) {
  const L = columnToLetter_(colIdx0 + 1);
  return `=SUM(${L}2:${L}${totalRowNum - 1})`;
}

// ---------------------------------------------------------------
// بيان الفصول والحصص (عدد صفوف ديناميكي: إضافة / حذف)
// ---------------------------------------------------------------
function readGrades_(ss, infoSheet) {
  const sheet = ss.getSheetByName(GRADES_SHEET_NAME);
  if (sheet && sheet.getLastRow() >= 2) {
    const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues();
    const rows = values
      .map((r) => ({
        grade: String(r[0] || '').trim(),
        classes: Number(r[1] || 0),
        periods: Number(r[2] || 0)
      }))
      .filter((r) => r.grade || r.classes || r.periods);
    if (rows.length) return rows;
  }
  const values = infoSheet.getRange('A10:C15').getValues();
  return values
    .map((r) => ({
      grade: String(r[0] || '').trim(),
      classes: Number(r[1] || 0),
      periods: Number(r[2] || 0)
    }))
    .filter((r) => r.grade || r.classes || r.periods);
}

function writeGrades_(ss, infoSheet, grades) {
  const list = (grades || []).map((g, i) => ({
    grade: String((g && g.grade) || '').trim() || `الصف ${i + 1}`,
    classes: Number((g && g.classes) || 0),
    periods: Number((g && g.periods) || 0)
  }));
  let sheet = ss.getSheetByName(GRADES_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(GRADES_SHEET_NAME);
  }
  const lastRow = sheet.getLastRow();
  const lastCol = Math.max(sheet.getLastColumn(), GRADES_HEADERS.length);
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, lastCol).clearContent();
  }
  sheet.getRange(1, 1, 1, GRADES_HEADERS.length).setValues([GRADES_HEADERS]).setFontWeight('bold');
  if (list.length) {
    sheet.getRange(2, 1, list.length, 3).setValues(
      list.map((g) => [g.grade, g.classes, g.periods])
    );
  }
  // مزامنة أول 6 صفوف في النطاق الثابت للتوافق مع القوالب القديمة
  const mirror = [];
  for (let i = 0; i < 6; i++) {
    const g = list[i];
    mirror.push(g ? [g.grade, g.classes, g.periods] : ['', '', '']);
  }
  infoSheet.getRange('A10:C15').setValues(mirror);
}

// ---------------------------------------------------------------
// التحقق الأمني: الملف داخل مجلد التطبيق
// ---------------------------------------------------------------
function assertSchoolFile_(fileId) {
  getAppFolder_(); // يتأكد من ضبط FOLDER_ID
  let file;
  try {
    file = DriveApp.getFileById(String(fileId));
  } catch (_) {
    throw new Error('الملف غير موجود أو ليس لديك صلاحية الوصول إليه');
  }
  if (file.isTrashed()) {
    throw new Error('الملف محذوف');
  }
  if (!isInsideAppFolder_(file)) {
    throw new Error('الملف خارج مجلد الميزانية — تم رفض العملية');
  }
  return file;
}

function isInsideAppFolder_(file) {
  const seen = {};
  const queue = [];
  const parents = file.getParents();
  while (parents.hasNext()) queue.push(parents.next());
  while (queue.length) {
    const folder = queue.shift();
    const id = folder.getId();
    if (seen[id]) continue;
    seen[id] = true;
    if (id === FOLDER_ID) return true;
    const ps = folder.getParents();
    while (ps.hasNext()) queue.push(ps.next());
  }
  return false;
}

function assertPdfBytes_(bytes) {
  const probeLen = Math.min(bytes.length, 1024);
  let head = '';
  for (let i = 0; i < probeLen; i++) head += String.fromCharCode(bytes[i]);
  if (head.indexOf('%PDF') === -1) {
    throw new Error('الملف المرسل ليس ملف PDF صالح');
  }
}

// ---------------------------------------------------------------
// إدارة المجلدات وأسماء الملفات
// ---------------------------------------------------------------
function sanitizeDriveName_(name, fallback) {
  const cleaned = String(name || fallback || '')
    .replace(/[\\/:*?"<>|#%]/g, '_')
    .replace(/\s+/g, ' ')
    .trim();
  return cleaned || fallback || 'item';
}

function firstActiveFolder_(parentFolder, name) {
  const it = parentFolder.getFoldersByName(name);
  while (it.hasNext()) {
    const f = it.next();
    if (!f.isTrashed()) return f;
  }
  return null;
}

function getOrCreateSchoolFolder_(parentFolder, schoolName, fileId) {
  const safeSchool = sanitizeDriveName_(schoolName, 'مدرسة');
  const suffix = fileId ? String(fileId).slice(-6) : '';
  const targetName = suffix ? `${safeSchool}_${suffix}` : safeSchool;
  const existing = firstActiveFolder_(parentFolder, targetName);
  if (existing) return existing;
  const legacy = firstActiveFolder_(parentFolder, safeSchool);
  if (legacy) return legacy;
  return parentFolder.createFolder(targetName);
}

// ---------------------------------------------------------------
// ضمان وجود أعمدة «ندب» و PDF في ورقة Teachers
// ---------------------------------------------------------------
function ensurePdfColumnsWithFormat_(sheet, minRows) {
  const rowCount = Math.max(2, sheet.getLastRow(), minRows || 2);
  let headers = sheet.getRange(1, 1, 1, Math.max(1, sheet.getLastColumn())).getValues()[0];
  const needed = ['ندب', 'رابط PDF', 'معرّف PDF'];
  needed.forEach((colName) => {
    if (headers.indexOf(colName) === -1) {
      const prevCol = sheet.getLastColumn();
      const newCol = prevCol + 1;
      sheet.getRange(1, newCol).setValue(colName);
      if (prevCol >= 1) {
        sheet.getRange(1, prevCol, rowCount, 1)
          .copyFormatToRange(sheet, newCol, newCol, 1, rowCount);
      }
      headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    }
  });
  return headers;
}

function savePdfLinkToSheet_(fileId, teacherCode, teacherName, pdfUrl, pdfFileId) {
  if (!fileId) return;
  try {
    const ss = SpreadsheetApp.openById(fileId);
    const teachersSheet = ss.getSheetByName('Teachers');
    if (!teachersSheet) return;
    const lastRow = teachersSheet.getLastRow();
    if (lastRow < 2) return;
    const headers = ensurePdfColumnsWithFormat_(teachersSheet, lastRow);
    const urlCol = headers.indexOf('رابط PDF') + 1;
    const idCol = headers.indexOf('معرّف PDF') + 1;
    const codeCol = headers.indexOf('كود المعلم');
    const nameCol = headers.indexOf('الاسم');
    if (urlCol <= 0 || idCol <= 0) return;

    const values = teachersSheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
    const targetCode = String(teacherCode || '').trim();
    const targetName = String(teacherName || '').trim();

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      if (String(row[0] || '').includes('المجموع')) continue;
      const rowCode = codeCol >= 0 ? String(row[codeCol] || '').trim() : '';
      const rowName = nameCol >= 0 ? String(row[nameCol] || '').trim() : '';
      if ((targetCode && rowCode && rowCode === targetCode) || (targetName && rowName && rowName === targetName)) {
        const sheetRow = i + 2;
        teachersSheet.getRange(sheetRow, urlCol).setValue(pdfUrl);
        teachersSheet.getRange(sheetRow, idCol).setValue(pdfFileId);
        break;
      }
    }
  } catch (_) {}
}

// ---------------------------------------------------------------
// رفع PDF حالة المعلم
// ---------------------------------------------------------------
function uploadTeacherPdf(payload) {
  const fileId = payload.fileId || '';
  if (!fileId) throw new Error('fileId مفقود — احفظ المدرسة على السحابة أولاً');
  assertSchoolFile_(fileId);

  const base64 = String(payload.base64Data || '');
  if (!base64) throw new Error('لم يتم إرسال أي ملف');
  let bytes;
  try {
    bytes = Utilities.base64Decode(base64);
  } catch (_) {
    throw new Error('بيانات الملف غير صالحة');
  }
  if (!bytes.length) throw new Error('ملف PDF فارغ');
  if (bytes.length > MAX_PDF_BYTES) {
    throw new Error('حجم الملف يتجاوز الحد المسموح (10 ميجابايت)');
  }
  assertPdfBytes_(bytes);

  let schoolName = payload.schoolName || '';
  if (!schoolName) {
    try { schoolName = SpreadsheetApp.openById(fileId).getName(); } catch (_) { schoolName = fileId; }
  }

  return withLock_(function () {
    const rootFolder = getAppFolder_();
    const schoolFolder = getOrCreateSchoolFolder_(rootFolder, schoolName, fileId);
    const safeTeacher = sanitizeDriveName_(payload.teacherName, 'معلم');
    const codePart = payload.teacherCode ? sanitizeDriveName_(payload.teacherCode, '') + '_' : '';
    const fileName = `${codePart}${safeTeacher}_بيان_حالة.pdf`;

    const blob = Utilities.newBlob(bytes, 'application/pdf', fileName);
    const file = schoolFolder.createFile(blob);

    const oldFiles = schoolFolder.getFilesByName(fileName);
    while (oldFiles.hasNext()) {
      const old = oldFiles.next();
      if (old.getId() !== file.getId()) old.setTrashed(true);
    }

    const pdfUrl = file.getUrl();
    const pdfFileId = file.getId();
    savePdfLinkToSheet_(fileId, payload.teacherCode, payload.teacherName, pdfUrl, pdfFileId);

    return {
      success: true,
      fileId: pdfFileId,
      url: pdfUrl,
      folderId: schoolFolder.getId(),
      folderName: schoolFolder.getName(),
      folderUrl: schoolFolder.getUrl(),
      fileName: file.getName()
    };
  });
}

// ---------------------------------------------------------------
// قائمة المدارس (مع دعم اسم الموجه لكل مدرسة)
// ---------------------------------------------------------------
function cleanSupervisor_(val) {
  return String(val || '').trim().replace(/^SUPERVISOR:\s*/i, '').trim();
}

function extractSupervisorFromFile_(file) {
  const desc = cleanSupervisor_(file.getDescription());
  if (desc) return desc;
  try {
    const ss = SpreadsheetApp.openById(file.getId());
    const infoSheet = ss.getSheetByName('School_Info');
    if (infoSheet) {
      const rows = infoSheet.getRange('A2:B8').getValues();
      for (let i = 0; i < rows.length; i++) {
        if (String(rows[i][0] || '').trim() === 'اسم الموجه') {
          const name = cleanSupervisor_(rows[i][1]);
          if (name) {
            try { file.setDescription(name); } catch (_) {}
          }
          return name;
        }
      }
      const metaSup = cleanSupervisor_(infoSheet.getRange('D20').getValue());
      if (metaSup) return metaSup;
    }
  } catch (_) {}
  return '';
}

function listSchools() {
  const folder = getAppFolder_();
  const files = folder.getFilesByType(MimeType.GOOGLE_SHEETS);
  const schools = [];
  while (files.hasNext()) {
    const f = files.next();
    if (f.isTrashed()) continue;
    schools.push({
      id: f.getId(),
      name: f.getName(),
      supervisor: extractSupervisorFromFile_(f),
      url: f.getUrl(),
      lastUpdated: f.getLastUpdated()
    });
  }
  return { schools };
}

function deleteSchool(fileId) {
  if (!fileId) throw new Error('fileId مفقود');
  const file = assertSchoolFile_(fileId);
  return withLock_(function () {
    const suffix = String(fileId).slice(-6);
    const safeSchool = sanitizeDriveName_(file.getName(), 'مدرسة');
    const rootFolder = getAppFolder_();
    const folders = rootFolder.getFolders();
    const toTrash = [];
    while (folders.hasNext()) {
      const f = folders.next();
      if (f.isTrashed()) continue;
      const fname = f.getName();
      if (fname.endsWith('_' + suffix) || fname === safeSchool) {
        toTrash.push(f);
      }
    }
    toTrash.forEach((f) => f.setTrashed(true));
    file.setTrashed(true);
    return { success: true, id: fileId, trashedFolders: toTrash.length };
  });
}

function getSchoolData(fileId) {
  const file = assertSchoolFile_(fileId);
  const ss = SpreadsheetApp.openById(fileId);
  const infoSheet = ss.getSheetByName('School_Info');
  const teachersSheet = ss.getSheetByName('Teachers');
  const quotasSheet = ss.getSheetByName('Quotas_Ref');
  if (!infoSheet || !teachersSheet) {
    throw new Error('بنية الملف غير صحيحة: توجد أوراق School_Info / Teachers');
  }

  const metaRange = infoSheet.getRange('A2:B8').getValues();
  const info = {};
  metaRange.forEach((row) => { if (row[0]) info[row[0]] = row[1]; });

  const supervisor = cleanSupervisor_(info['اسم الموجه'] || infoSheet.getRange('D20').getValue() || file.getDescription() || '');
  if (supervisor) info['اسم الموجه'] = supervisor;

  const grades = readGrades_(ss, infoSheet);
  const summaryRange = infoSheet.getRange('A19:B28').getValues();
  const summary = {};
  summaryRange.forEach((r) => { if (r[0]) summary[r[0]] = r[1]; });

  const rawCadreJson = infoSheet.getRange('D19').getValue();
  let cadreSummary = {};
  if (rawCadreJson) {
    try { cadreSummary = JSON.parse(String(rawCadreJson)); } catch (_) { cadreSummary = {}; }
  }

  const tValues = teachersSheet.getDataRange().getValues();
  const headers = tValues[0];
  const teachers = [];
  for (let i = 1; i < tValues.length; i++) {
    if (!tValues[i][1] || String(tValues[i][0]).includes('المجموع')) continue;
    const obj = {};
    headers.forEach((h, idx) => { obj[h] = tValues[i][idx]; });
    teachers.push(obj);
  }

  const quotas = quotasSheet ? quotasSheet.getDataRange().getValues() : [];
  return { info, supervisor, grades, summary, cadreSummary, teachers, quotas };
}

function saveSchoolData(fileId, info, grades, teachers, cadreSummary) {
  const file = assertSchoolFile_(fileId);
  return withLock_(function () {
    const ss = SpreadsheetApp.openById(fileId);
    const infoSheet = ss.getSheetByName('School_Info');
    const teachersSheet = ss.getSheetByName('Teachers');
    if (!infoSheet || !teachersSheet) {
      throw new Error('بنية الملف غير صحيحة: توجد أوراق School_Info / Teachers');
    }

    if (info) {
      const keys = infoSheet.getRange('A2:A8').getValues();
      const current = infoSheet.getRange('B2:B8').getValues();
      const next = keys.map((row, idx) =>
        (row[0] && info[row[0]] !== undefined) ? [info[row[0]]] : current[idx]
      );
      infoSheet.getRange('B2:B8').setValues(next);

      // حفظ اسم الموجه في D20 ووصف الملف لتسريع listSchools
      if (info['اسم الموجه'] !== undefined) {
        const supName = String(info['اسم الموجه'] || '').trim();
        infoSheet.getRange('D20').setValue(supName);
        try { file.setDescription(supName); } catch (_) {}
      }

      const newName = String(info['اسم المدرسة'] || '').trim();
      if (newName && ss.getName() !== newName) {
        try { ss.rename(newName); } catch (_) {}
      }
    }

    if (grades) {
      writeGrades_(ss, infoSheet, grades);
    }

    if (cadreSummary) {
      infoSheet.getRange('D19').setValue(JSON.stringify(cadreSummary));
    }

    if (teachers) {
      const headers = ensurePdfColumnsWithFormat_(teachersSheet, teachers.length + 2);
      const lastRow = teachersSheet.getLastRow();
      if (lastRow > 1) {
        teachersSheet.getRange(2, 1, lastRow - 1, headers.length).clearContent();
      }
      if (teachers.length) {
        const quotaCol = headers.indexOf('النصاب');
        const assignedCol = headers.indexOf('الحصص المسندة');
        const rows = teachers.map((t, idx) => {
          const rowNum = idx + 2;
          return headers.map((h, colIdx) => {
            if (colIdx === 0) return idx + 1;
            if (h === 'النصاب') {
              return `=IFERROR(INDEX(Quotas_Ref!$B$2:$G$4, MATCH(School_Info!$B$6, Quotas_Ref!$A$2:$A$4, 0), MATCH(C${rowNum}, Quotas_Ref!$B$1:$G$1, 0)), "")`;
            }
            return t[h] !== undefined ? t[h] : '';
          });
        });

        const totalRowNum = teachers.length + 2;
        const total = headers.map(() => '');
        total[0] = 'المجموع';
        if (quotaCol >= 0) total[quotaCol] = sumFormula_(quotaCol, totalRowNum);
        if (assignedCol >= 0) total[assignedCol] = sumFormula_(assignedCol, totalRowNum);
        rows.push(total);

        teachersSheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
      }
    }

    return { success: true };
  });
}

function createNewSchool(templateFileId, schoolName, supervisor) {
  const name = sanitizeDriveName_(schoolName, 'مدرسة');
  const supName = String(supervisor || '').trim();
  const templateId = templateFileId || TEMPLATE_FILE_ID;
  if (!templateId) throw new Error('لم يتم تحديد ملف قالب');
  assertSchoolFile_(templateId);

  return withLock_(function () {
    const folder = getAppFolder_();
    const template = DriveApp.getFileById(templateId);
    const copy = template.makeCopy(name, folder);
    if (supName) {
      try { copy.setDescription(supName); } catch (_) {}
    }
    try {
      const ss = SpreadsheetApp.openById(copy.getId());
      const infoSheet = ss.getSheetByName('School_Info');
      if (infoSheet) {
        infoSheet.getRange('B4').setValue(name);
        if (supName) infoSheet.getRange('D20').setValue(supName);
      }
    } catch (err) {
      logError_(err);
    }
    return { id: copy.getId(), name: copy.getName(), supervisor: supName, url: copy.getUrl() };
  });
}

// ---------------------------------------------------------------
// مخزن مستقل: قاعدة بيانات المعلمين + قوائم مدارس المشرفين
// ---------------------------------------------------------------
function getStoreFile_(key) {
  const fileName = STORE_FILES[key];
  if (!fileName) throw new Error('مخزن غير معروف: ' + key);
  const folder = getAppFolder_();
  const files = folder.getFilesByName(fileName);
  while (files.hasNext()) {
    const f = files.next();
    if (!f.isTrashed()) return f;
  }
  return null;
}

function readStore_(key) {
  const file = getStoreFile_(key);
  if (!file) return {};
  try {
    return JSON.parse(file.getBlob().getDataAsString('UTF-8')) || {};
  } catch (_) {
    return {};
  }
}

function writeStore_(key, obj) {
  const fileName = STORE_FILES[key];
  const json = JSON.stringify(obj);
  return withLock_(function () {
    const folder = getAppFolder_();
    let file = getStoreFile_(key);
    if (!file) {
      file = folder.createFile(fileName, json, 'application/json');
    } else {
      file.setContent(json);
    }
    return { id: file.getId(), size: json.length };
  });
}

function getTeachersDb() {
  const stored = readStore_('teachers');
  const hasList = Array.isArray(stored.teachers);
  return {
    exists: hasList,
    teachers: hasList ? stored.teachers : [],
    updatedAt: Number(stored.updatedAt) || 0,
    count: hasList ? stored.teachers.length : 0
  };
}

function saveTeachersDb(payload) {
  const teachers = Array.isArray(payload && payload.teachers) ? payload.teachers : [];
  const updatedAt = Number(payload && payload.updatedAt) || Date.now();
  const saved = writeStore_('teachers', {
    teachers: teachers,
    updatedAt: updatedAt,
    savedAt: new Date().toISOString()
  });
  return { success: true, count: teachers.length, updatedAt: updatedAt, fileId: saved.id };
}

function getSupervisorPage() {
  const stored = readStore_('supervisor');
  return {
    exists: !!stored.state,
    state: stored.state || null,
    updatedAt: Number(stored.updatedAt) || 0
  };
}

function saveSupervisorPage(payload) {
  const state = (payload && payload.state && typeof payload.state === 'object') ? payload.state : { bySupervisor: {} };
  const updatedAt = Number(payload && payload.updatedAt) || Date.now();
  const saved = writeStore_('supervisor', {
    state: state,
    updatedAt: updatedAt,
    savedAt: new Date().toISOString()
  });
  return { success: true, updatedAt: updatedAt, fileId: saved.id };
}

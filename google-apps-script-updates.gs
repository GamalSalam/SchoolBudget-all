/**
 * إضافات كود Google Apps Script لمشروع SchoolBudget-all
 * ----------------------------------------------------
 * 1) افتح مشروع Google Apps Script الحالي المرتبط بالتطبيق.
 * 2) ألصق الدوال التالية في أسفل ملف Code.gs.
 * 3) أضف الأسطر الموضحة داخل doGet(e) و doPost(e).
 * 4) تأكد من عمل Deploy -> Manage deployments -> Edit -> New version -> Deploy
 *    ليبقى نفس رابط API_URL كما هو دون تغيير.
 */

// === أضف داخل doGet(e) ===
/*
  if (action === 'getTeachersDb') {
    return jsonResponse_(handleGetTeachersDb_());
  }
  if (action === 'getSupervisorPage') {
    return jsonResponse_(handleGetSupervisorPage_());
  }
*/

// === أضف داخل doPost(e) ===
/*
  if (body.action === 'saveTeachersDb') {
    return jsonResponse_(handleSaveTeachersDb_(body));
  }
  if (body.action === 'saveSupervisorPage') {
    return jsonResponse_(handleSaveSupervisorPage_(body));
  }
*/

// === اسم المجلد/الملفات المحفوظة تلقائياً في Google Drive ===
var SB_META_FOLDER_NAME = 'SchoolBudget_System_Data';
var SB_TEACHERS_DB_FILE = 'teachers_db.json';
var SB_SUPERVISORS_FILE = 'supervisor_pages.json';

function sbGetOrCreateMetaFolder_() {
  var it = DriveApp.getFoldersByName(SB_META_FOLDER_NAME);
  if (it.hasNext()) return it.next();
  return DriveApp.createFolder(SB_META_FOLDER_NAME);
}

function sbReadJsonFile_(fileName) {
  var folder = sbGetOrCreateMetaFolder_();
  var it = folder.getFilesByName(fileName);
  if (!it.hasNext()) return null;
  var content = it.next().getBlob().getDataAsString('UTF-8');
  return JSON.parse(content);
}

function sbWriteJsonFile_(fileName, obj) {
  var folder = sbGetOrCreateMetaFolder_();
  var payload = JSON.stringify(obj);
  var it = folder.getFilesByName(fileName);
  if (it.hasNext()) {
    var file = it.next();
    file.setContent(payload);
    return file.getId();
  }
  var created = folder.createFile(fileName, payload, MimeType.PLAIN_TEXT);
  return created.getId();
}

function handleGetTeachersDb_() {
  try {
    var data = sbReadJsonFile_(SB_TEACHERS_DB_FILE);
    if (!data) {
      return { exists: false, teachers: [], updatedAt: 0 };
    }
    return {
      exists: true,
      teachers: Array.isArray(data.teachers) ? data.teachers : [],
      updatedAt: Number(data.updatedAt) || 0
    };
  } catch (err) {
    return { error: String(err) };
  }
}

function handleSaveTeachersDb_(body) {
  try {
    var teachers = Array.isArray(body.teachers) ? body.teachers : [];
    var updatedAt = Number(body.updatedAt) || Date.now();
    var fileId = sbWriteJsonFile_(SB_TEACHERS_DB_FILE, {
      teachers: teachers,
      updatedAt: updatedAt
    });
    return { ok: true, count: teachers.length, updatedAt: updatedAt, fileId: fileId };
  } catch (err) {
    return { error: String(err) };
  }
}

function handleGetSupervisorPage_() {
  try {
    var data = sbReadJsonFile_(SB_SUPERVISORS_FILE);
    if (!data) {
      return { exists: false, state: null, updatedAt: 0 };
    }
    return {
      exists: true,
      state: data.state || null,
      updatedAt: Number(data.updatedAt) || 0
    };
  } catch (err) {
    return { error: String(err) };
  }
}

function handleSaveSupervisorPage_(body) {
  try {
    var state = body.state && typeof body.state === 'object' ? body.state : { bySupervisor: {} };
    var updatedAt = Number(body.updatedAt) || Date.now();
    var fileId = sbWriteJsonFile_(SB_SUPERVISORS_FILE, {
      state: state,
      updatedAt: updatedAt
    });
    return { ok: true, updatedAt: updatedAt, fileId: fileId };
  } catch (err) {
    return { error: String(err) };
  }
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * ملاحظة مهمة بخصوص عمود «ندب» في شيت المدرسة:
 * في دالتي getSchoolData / saveSchoolData تأكد من تضمين العمود 'ندب'
 * ضمن مصفوفة الأعمدة (headers) ليتم حفظ واسترجاع حالة الانتداب في Google Sheets.
 */

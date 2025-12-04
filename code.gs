/**
 * نظام الإيجارات الزراعية 4 - النسخة الكاملة والمجربة
 * الكود المسؤول عن التعامل مع جداول البيانات ورفع الملفات
 */

// إعدادات أسماء الأوراق ورؤوس الأعمدة
const SHEETS_CONFIG = {
  MAIN: { name: "Data", headers: ['الجريدة', 'اسم المستأجر', 'الناحية', 'السهم', 'القيراط', 'الفدان', 'التعديات', 'واضع اليد', 'رابط الموقع', 'ملاحظات'] },
  DETAILS: { name: "تفاصيل المساحات", headers: ['الجريدة', 'اسم المستأجر', 'الناحية', 'الحوض', 'السهم', 'القيراط', 'الفدان', 'الموقع'] },
  VIOLATIONS: { name: "التعديات", headers: ['الجريدة', 'اسم المستأجر', 'اسم المتعدي', 'نوع التعدي', 'المساحة م2', 'وصف التعدي', 'الإجراء المتخذ', 'تاريخ التسجيل', 'الموقع', 'ملاحظات'] },
  DOCS: { name: "الوثائق", headers: ['الجريدة', 'اسم المستأجر', 'نوع الوثيقة', 'التاريخ', 'الجهة', 'رابط الوثيقة', 'ملاحظات'] },
  RENT: { name: "الإيجار", headers: ['الجريدة', 'اسم المستأجر', 'الايجار', 'التأمينات', 'البريد', 'الضريبة', 'جملة الايجار'] }
};

/**
 * دالة لتأكيد الصلاحيات بعد إضافة DriveApp (يتم تشغيلها يدوياً لمرة واحدة)
 */
function forceAuth() {
  DriveApp.getRootFolder();
  SpreadsheetApp.getActiveSpreadsheet();
  Logger.log("Authorization forced successfully.");
}

/**
 * نقطة الدخول عند فتح تطبيق الويب
 */
function doGet() {
  setupSheets(); // التأكد من وجود الأوراق
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('نظام الإيجارات الزراعية 4')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * دالة لإنشاء الأوراق تلقائياً إذا لم تكن موجودة
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  for (const key in SHEETS_CONFIG) {
    const config = SHEETS_CONFIG[key];
    let sheet = ss.getSheetByName(config.name);
    if (!sheet) {
      sheet = ss.insertSheet(config.name);
      sheet.setRightToLeft(true);
      sheet.appendRow(config.headers);
      sheet.getRange(1, 1, 1, config.headers.length).setFontWeight("bold").setBackground("#e0f2f1");
    }
  }
}

/**
 * دالة رفع الملفات إلى Google Drive
 * @param {string} data - البيانات بنظام Base64
 * @param {string} filename - اسم الملف
 * @param {string} mimeType - نوع الملف
 * @returns {string} رابط الملف المرفوع
 */
function uploadFileToDrive(data, filename, mimeType) {
  try {
    // التحقق من صلاحيات الوصول وبيانات الملف
    if (!data || !filename || !mimeType) {
      throw new Error("بيانات الملف غير مكتملة.");
    }

    // فك التشفير وإنشاء الـ Blob
    const decoded = Utilities.base64Decode(data);
    const blob = Utilities.newBlob(decoded, mimeType, filename);
    
    // الحفظ في الدرايف
    const file = DriveApp.createFile(blob);
    
    // ضبط المشاركة (للتأكد من إمكانية عرض الملف)
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    return file.getUrl();
  } catch (e) {
    // تسجيل الخطأ التفصيلي في سجلات Apps Script
    Logger.log("Upload Error Details: " + e.toString()); 
    // رمي خطأ واضح للواجهة
    throw new Error("فشل رفع الملف. تأكد من منح صلاحيات Drive والإنترنت. الخطأ: " + e.message);
  }
}

/**
 * البحث في الجدول الرئيسي
 */
function searchData(query) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEETS_CONFIG.MAIN.name);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, SHEETS_CONFIG.MAIN.headers.length).getValues();
  const results = [];
  
  data.forEach((row, index) => {
    // البحث في كامل الصف
    const rowString = row.map(c => String(c)).join(" ").toLowerCase();
    if (!query || rowString.includes(query.toLowerCase())) {
      results.push({
        data: row,
        rowIndex: index // الفهرس يبدأ من 0 بالنسبة لمصفوفة البيانات
      });
    }
  });
  
  return results;
}

/**
 * جلب البيانات الفرعية (تفاصيل، تعديات، وثائق، إيجار)
 */
function getSubRecords(sheetKey, newspaperId, tenantName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = SHEETS_CONFIG[sheetKey].name;
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  const filtered = [];
  
  data.forEach((row, idx) => {
    // مقارنة الجريدة واسم المستأجر
    if (String(row[0]) === String(newspaperId) && String(row[1]).trim() === String(tenantName).trim()) {
      filtered.push({ data: row, rowIndex: idx });
    }
  });
  
  return filtered;
}

/**
 * معالجة العمليات المجمعة القادمة من الواجهة (Sync / CRUD)
 */
function syncBatchOperations(operations) {
  if (!operations || operations.length === 0) return "No operations";
  
  operations.forEach(op => {
    try {
      switch (op.type) {
        case 'addMain':
          addRecord(SHEETS_CONFIG.MAIN.name, op.data);
          break;
        case 'updateMain':
          updateRecord(SHEETS_CONFIG.MAIN.name, op.rowIndex, op.data);
          break;
        case 'deleteMain':
          deleteMainRecordWithCascade(op.rowIndex, op.newspaperId, op.tenantName);
          break;
        case 'addDetail':
          addRecord(SHEETS_CONFIG.DETAILS.name, op.data);
          break;
        case 'addViolation':
          addRecord(SHEETS_CONFIG.VIOLATIONS.name, op.data);
          break;
        case 'addDoc':
          addRecord(SHEETS_CONFIG.DOCS.name, op.data);
          break;
        case 'addRent':
          addRecord(SHEETS_CONFIG.RENT.name, op.data);
          break;
        default:
          Logger.log("Unknown operation type: " + op.type);
      }
    } catch (e) {
      Logger.log("Error processing operation " + op.type + ": " + e.toString());
      throw new Error(`فشل تنفيذ عملية ${op.type}: ${e.message}`);
    }
  });
  return "Done";
}

function addRecord(sheetName, rowData) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  // تنظيف البيانات (null/undefined يتحول لنص فارغ)
  const cleanedData = rowData.map(c => (c === null || c === undefined) ? "" : c);
  sheet.appendRow(cleanedData);
}

function updateRecord(sheetName, dataRowIndex, newData) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  // dataRowIndex هو فهرس المصفوفة (يبدأ من 0)، نحتاج إضافة 2 للوصول لرقم الصف الفعلي (الصف 1 هو الرؤوس)
  const actualRow = parseInt(dataRowIndex) + 2; 
  const range = sheet.getRange(actualRow, 1, 1, newData.length);
  range.setValues([newData]);
}

function deleteMainRecordWithCascade(rowIndex, newspaperId, tenantName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. حذف من الجدول الرئيسي
  const mainSheet = ss.getSheetByName(SHEETS_CONFIG.MAIN.name);
  const actualRow = parseInt(rowIndex) + 2;
  mainSheet.deleteRow(actualRow);
  
  // 2. حذف البيانات المرتبطة من الجداول الفرعية
  const subSheets = [SHEETS_CONFIG.DETAILS.name, SHEETS_CONFIG.VIOLATIONS.name, SHEETS_CONFIG.DOCS.name, SHEETS_CONFIG.RENT.name];
  
  subSheets.forEach(sheetName => {
    const sheet = ss.getSheetByName(sheetName);
    if (sheet && sheet.getLastRow() > 1) {
      // قراءة فقط العمودين الرئيسيين (الجريدة واسم المستأجر)
      const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
      const rowsToDelete = [];
      
      for (let i = 0; i < data.length; i++) {
        // التحقق من تطابق رقم الجريدة واسم المستأجر
        if (String(data[i][0]) === String(newspaperId) && String(data[i][1]).trim() === String(tenantName).trim()) {
          // i + 2 يمثل رقم الصف الفعلي في الورقة (الصف 1 هو الرؤوس)
          rowsToDelete.push(i + 2);
        }
      }
      
      // الحذف من الأسفل للأعلى لتجنب تغيير أرقام الصفوف أثناء الحذف
      rowsToDelete.reverse().forEach(row => sheet.deleteRow(row));
    }
  });
}

/**
 * إضافة تفصيلة مساحة جديدة - النسخة النهائية والآمنة
 */
function addDetail(payload) {
  try {
    if (!payload || typeof payload !== 'object') {
      throw new Error("بيانات التفاصيل غير صحيحة");
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEETS_CONFIG.DETAILS.name);

    // لو الشيت مش موجود → نعمل كل الشيتات من جديد
    if (!sheet) {
      setupSheets();
      sheet = ss.getSheetByName(SHEETS_CONFIG.DETAILS.name);
    }

    // تحويل الـ object إلى array بالترتيب الصحيح (حسب الـ headers في CONFIG)
    const row = [
      payload.newspaper  || "",
      payload.tenant     || "",
      payload.district   || "",
      payload.basin      || "",
      Number(payload.sah) || 0,
      Number(payload.kir) || 0,
      Number(payload.fed) || 0,
      payload.loc        || ""
    ];

    sheet.appendRow(row);

    return "تم بنجاح";

  } catch (error) {
    console.error("خطأ في addDetail:", error);
    throw new Error("فشل إضافة التفاصيل: " + error.message);
  }
}
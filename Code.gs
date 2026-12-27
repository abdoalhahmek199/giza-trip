
// اسم المستخدم والباسورد: إعدادات المشروع ← خصائص النص البرمجي (ADMIN_USER و ADMIN_PASS)
const props = () => PropertiesService.getScriptProperties();

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('𝑬𝑵𝑮 𝑴𝑶𝑯𝑨𝑴𝑬𝑫 𝑶𝑺𝑴𝑨𝑵')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// شغّلها مرة واحدة للموافقة على الأذونات
function setup() {
  sheet_();
  folder_();
  MailApp.getRemainingDailyQuota();
}

function sheet_() {
  let id = props().getProperty('SHEET_ID');
  if (!id) {
    const ss = SpreadsheetApp.create('طلبات رحلة الجيزة');
    ss.getSheets()[0].appendRow(['التاريخ', 'النوع', 'الاسم', 'الموبايل', 'المجموعة', 'العنوان', 'طريقة الدفع', 'المبلغ', 'رقم العملية', 'الصورة']);
    id = ss.getId();
    props().setProperty('SHEET_ID', id);
  }
  return SpreadsheetApp.openById(id).getSheets()[0];
}

function folder_() {
  let id = props().getProperty('FOLDER_ID');
  if (!id) {
    id = DriveApp.createFolder('صور التحويلات').getId();
    props().setProperty('FOLDER_ID', id);
  }
  return DriveApp.getFolderById(id);
}

function clean_(v) {
  return String(v || '').slice(0, 200);
}

function submit(d) {
  const pay = d.kind === 'pay';
  if (!clean_(d.name).trim() || !/^01\d{9}$/.test(d.phone)) throw new Error('اكتب الاسم ورقم موبايل صحيح');
  if (pay && !(Number(d.amount) > 0)) throw new Error('اكتب المبلغ');
  let shot = '';
  if (pay && d.method !== 'نقدي') {
    const m = /^data:(image\/(?:jpeg|png));base64,(.+)$/.exec(d.shot || '');
    if (!m || m[2].length > 4000000) throw new Error('ارفع صورة التحويل');
    shot = folder_().createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], d.phone)).getId();
  }
  const row = [new Date().toLocaleString('ar-EG'), pay ? 'دفع' : 'مجموعة', d.name, d.phone, d.group, d.town, d.method, d.amount, d.operation]
    .map(v => "'" + clean_(v));
  row.push(shot);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  sheet_().appendRow(row);
  lock.releaseLock();
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'طلب جديد من ' + clean_(d.name), 'افتح لوحة الإدارة في الموقع.');
  return true;
}

function check_(u, p) {
  const user = props().getProperty('ADMIN_USER');
  const pass = props().getProperty('ADMIN_PASS');
  if (!user || !pass || u !== user || p !== pass) {
    Utilities.sleep(2000);
    throw new Error('الاسم أو الباسورد غلط');
  }
}

function adminList(u, p) {
  check_(u, p);
  return sheet_().getDataRange().getDisplayValues().slice(1).reverse();
}

function adminShot(u, p, id) {
  check_(u, p);
  const known = sheet_().getDataRange().getDisplayValues().some(r => r[9] === id);
  if (!id || !known) throw new Error('الصورة غير موجودة');
  const b = DriveApp.getFileById(id).getBlob();
  return 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
}
